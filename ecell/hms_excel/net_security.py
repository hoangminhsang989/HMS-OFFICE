"""Shared SSRF-hardened HTTP(S) validation and DNS-pinned fetching helpers."""

from __future__ import annotations

import base64
import http.client
import ipaddress
import re
import socket
import ssl
from typing import Any, Callable
from urllib.parse import urljoin, urlparse

_METADATA_IPS = frozenset({"169.254.169.254", "fd00:ec2::254"})
_METADATA_HOSTS = frozenset({"metadata.google.internal", "metadata.goog"})
_CGNAT_NET = ipaddress.ip_network("100.64.0.0/10")
_NAT64_NET = ipaddress.ip_network("64:ff9b::/96")


def is_disallowed_ip(ip_obj: ipaddress.IPv4Address | ipaddress.IPv6Address) -> bool:
    """Return True if *ip_obj* targets loopback, private, link-local, CGNAT, or reserved ranges."""
    if isinstance(ip_obj, ipaddress.IPv6Address):
        if ip_obj.ipv4_mapped is not None and is_disallowed_ip(ip_obj.ipv4_mapped):
            return True
        if ip_obj in _NAT64_NET:
            return True
    elif ip_obj in _CGNAT_NET:
        return True
    return bool(
        ip_obj.is_loopback
        or ip_obj.is_private
        or ip_obj.is_link_local
        or ip_obj.is_multicast
        or ip_obj.is_reserved
        or ip_obj.is_unspecified
    )


def unwrap_ip(
    ip_obj: ipaddress.IPv4Address | ipaddress.IPv6Address,
) -> ipaddress.IPv4Address | ipaddress.IPv6Address:
    """Unwrap IPv4-mapped IPv6 addresses to their underlying IPv4 form."""
    while isinstance(ip_obj, ipaddress.IPv6Address) and ip_obj.ipv4_mapped is not None:
        ip_obj = ip_obj.ipv4_mapped
    return ip_obj


_DEFAULT_SENSITIVE_HEADER_KEYS = frozenset(
    {"authorization", "cookie", "proxy-authorization", "x-api-key"}
)


def _parse_inet_aton_part(part: str) -> int | None:
    if not part:
        return None
    if re.fullmatch(r"0[xX][0-9a-fA-F]+", part):
        return int(part, 16)
    if re.fullmatch(r"0[0-7]+", part):
        return int(part, 8)
    if re.fullmatch(r"(?:0|[1-9][0-9]*)", part):
        return int(part, 10)
    return None


def _resolve_web_port(parsed: Any, scheme: str) -> int:
    try:
        raw_port = parsed.port
    except ValueError as exc:
        raise ValueError(f"Invalid port in Web URL: {exc}") from exc
    if raw_port is not None:
        if raw_port <= 0 or raw_port > 65535:
            raise ValueError(f"Invalid port in Web URL: {raw_port}")
        return int(raw_port)
    return 443 if scheme == "https" else 80


def parse_ip_literal(host: str) -> ipaddress.IPv4Address | ipaddress.IPv6Address | None:
    """Parse dotted, bracketed IPv6, decimal, hex, octal, or shorthand IPv4 literals."""
    bare = host.strip("[]").strip()
    if not bare:
        return None
    try:
        return unwrap_ip(ipaddress.ip_address(bare))
    except ValueError:
        pass
    bare_ipv4 = bare.rstrip(".")
    if not bare_ipv4:
        return None
    try:
        return unwrap_ip(ipaddress.ip_address(bare_ipv4))
    except ValueError:
        pass
    parts = bare_ipv4.split(".")
    if len(parts) == 1:
        num = _parse_inet_aton_part(parts[0])
        if num is not None and 0 <= num <= 0xFFFFFFFF:
            return ipaddress.IPv4Address(num)
    elif 2 <= len(parts) <= 4:
        nums = [_parse_inet_aton_part(p) for p in parts]
        if all(n is not None and n >= 0 for n in nums):
            vals = [int(n) for n in nums if n is not None]
            if len(vals) == 2 and vals[0] <= 255 and vals[1] <= 0xFFFFFF:
                return ipaddress.IPv4Address((vals[0] << 24) | vals[1])
            if len(vals) == 3 and vals[0] <= 255 and vals[1] <= 255 and vals[2] <= 0xFFFF:
                return ipaddress.IPv4Address((vals[0] << 24) | (vals[1] << 16) | vals[2])
            if len(vals) == 4 and all(v <= 255 for v in vals):
                return ipaddress.IPv4Address(
                    (vals[0] << 24) | (vals[1] << 16) | (vals[2] << 8) | vals[3]
                )
    return None


def is_metadata_target(
    host: str,
    ip_obj: ipaddress.IPv4Address | ipaddress.IPv6Address | None = None,
) -> bool:
    """Return True if *host* or *ip_obj* targets well-known cloud instance metadata endpoints."""
    low = host.strip("[]").rstrip(".").lower()
    if low in _METADATA_HOSTS:
        return True
    parsed_host = parse_ip_literal(host)
    if parsed_host is not None and str(parsed_host) in _METADATA_IPS:
        return True
    if ip_obj is not None and str(unwrap_ip(ip_obj)) in _METADATA_IPS:
        return True
    return False


def _parse_allowlist(
    lan_allowlist: list[str] | tuple[str, ...] | None,
) -> tuple[set[str], list[str], set[str], list[ipaddress.IPv4Network | ipaddress.IPv6Network]]:
    exact_hosts: set[str] = set()
    wildcard_suffixes: list[str] = []
    exact_ips: set[str] = set()
    cidrs: list[ipaddress.IPv4Network | ipaddress.IPv6Network] = []
    for raw in lan_allowlist or ():
        item = str(raw or "").strip()
        if not item:
            continue
        bare = item.strip("[]")
        ip_lit = parse_ip_literal(bare)
        if ip_lit is not None:
            exact_ips.add(str(ip_lit))
            continue
        if "/" in bare:
            try:
                cidrs.append(ipaddress.ip_network(bare, strict=False))
                continue
            except ValueError:
                pass
        low = bare.rstrip(".").lower()
        if low.startswith("*."):
            wildcard_suffixes.append(low[1:])
        else:
            exact_hosts.add(low)
    return exact_hosts, wildcard_suffixes, exact_ips, cidrs


def _host_in_allowlist(
    host: str,
    allow_hosts: set[str],
    wildcard_suffixes: list[str],
    allow_ips: set[str],
) -> bool:
    low = host.strip("[]").rstrip(".").lower()
    if low in allow_hosts or low in allow_ips:
        return True
    ip_lit = parse_ip_literal(host)
    if ip_lit is not None and str(ip_lit) in allow_ips:
        return True
    return any(low.endswith(sfx) for sfx in wildcard_suffixes)


def _ip_in_allowlist(
    host: str,
    ip_obj: ipaddress.IPv4Address | ipaddress.IPv6Address,
    allow_hosts: set[str],
    wildcard_suffixes: list[str],
    allow_ips: set[str],
    allow_cidrs: list[ipaddress.IPv4Network | ipaddress.IPv6Network],
) -> bool:
    unwrapped = unwrap_ip(ip_obj)
    if is_metadata_target(host, unwrapped):
        return _host_in_allowlist(host, allow_hosts, [], allow_ips) or str(unwrapped) in allow_ips
    if str(unwrapped) in allow_ips:
        return True
    if any(unwrapped in net or ip_obj in net for net in allow_cidrs):
        return True
    return _host_in_allowlist(host, allow_hosts, wildcard_suffixes, allow_ips)


def validate_web_url(
    url: str,
    *,
    allow_file: bool = False,
    allow_private_network: bool = False,
    lan_allowlist: list[str] | tuple[str, ...] | None = None,
) -> list[str]:
    """Validate *url* against scheme, userinfo, and SSRF rules; return pinned resolved IP strings."""
    text = str(url or "")
    if not text or any(ch.isspace() or ord(ch) < 32 for ch in text):
        raise ValueError("Invalid Web URL: empty or contains whitespace/control characters")
    parsed = urlparse(text)
    scheme = parsed.scheme.lower()
    if scheme == "file":
        if not allow_file:
            raise ValueError("file:// URLs are blocked by Web connector policy")
        return []
    if scheme not in ("http", "https"):
        raise ValueError(f"Unsupported Web URL scheme: {scheme!r}")
    if parsed.username is not None or parsed.password is not None or "@" in parsed.netloc:
        raise ValueError("Credentials in Web URL are not allowed")
    host = (parsed.hostname or "").strip()
    if not host:
        raise ValueError("Web URL missing hostname")

    port = _resolve_web_port(parsed, scheme)
    allow_hosts, wildcard_suffixes, allow_ips, allow_cidrs = _parse_allowlist(lan_allowlist)
    ip_direct = parse_ip_literal(host)
    if is_metadata_target(host, ip_direct) and not (
        _host_in_allowlist(host, allow_hosts, [], allow_ips)
        or (ip_direct is not None and str(ip_direct) in allow_ips)
    ):
        raise ValueError(f"Blocked metadata target in Web URL: {host!r}")
    if ip_direct is not None:
        if not allow_private_network and is_disallowed_ip(ip_direct) and not _ip_in_allowlist(
            host, ip_direct, allow_hosts, wildcard_suffixes, allow_ips, allow_cidrs
        ):
            raise ValueError(f"Blocked private/loopback IP target in Web URL: {host!r}")
        return [str(ip_direct)]

    try:
        infos = socket.getaddrinfo(host, port, type=socket.SOCK_STREAM)
    except OSError as exc:
        if allow_private_network:
            return []
        raise ValueError(f"Cannot resolve Web host {host!r}: {exc}") from exc
    if not infos:
        if allow_private_network:
            return []
        raise ValueError(f"No addresses resolved for Web host {host!r}")

    pinned_ips: list[str] = []
    seen: set[str] = set()
    for _fam, _kind, _proto, _canon, sockaddr in infos:
        ip_str = str(sockaddr[0]).split("%", 1)[0]
        ip_obj = unwrap_ip(ipaddress.ip_address(ip_str))
        if is_metadata_target(host, ip_obj) and not (
            _host_in_allowlist(host, allow_hosts, [], allow_ips) or str(ip_obj) in allow_ips
        ):
            raise ValueError(f"Blocked metadata resolved IP for {host!r}: {ip_str}")
        if not allow_private_network and is_disallowed_ip(ip_obj) and not _ip_in_allowlist(
            host, ip_obj, allow_hosts, wildcard_suffixes, allow_ips, allow_cidrs
        ):
            raise ValueError(f"Blocked private/loopback resolved IP for {host!r}: {ip_str}")
        canon_ip = str(ip_obj)
        if canon_ip not in seen:
            seen.add(canon_ip)
            pinned_ips.append(canon_ip)
    return pinned_ips


class _PinnedHTTPConnection(http.client.HTTPConnection):
    """HTTPConnection connecting directly to a pre-validated IP to prevent DNS rebinding."""

    def __init__(self, pinned_ip: str, port: int, timeout: float) -> None:
        super().__init__(pinned_ip, port=port, timeout=timeout)
        self._pinned_ip = pinned_ip

    def connect(self) -> None:
        self.sock = socket.create_connection((self._pinned_ip, self.port), self.timeout)


class _PinnedHTTPSConnection(http.client.HTTPSConnection):
    """HTTPSConnection connecting to a pinned IP while validating TLS cert for *sni_host*."""

    def __init__(self, pinned_ip: str, sni_host: str, port: int, timeout: float) -> None:
        super().__init__(sni_host, port=port, timeout=timeout)
        self._pinned_ip = pinned_ip
        self._sni_host = sni_host

    def connect(self) -> None:
        raw_sock = socket.create_connection((self._pinned_ip, self.port), self.timeout)
        try:
            ctx = ssl.create_default_context()
            self.sock = ctx.wrap_socket(raw_sock, server_hostname=self._sni_host)
        except Exception:
            try:
                raw_sock.close()
            except OSError:
                pass
            raise


def _read_http_response_bounded(
    resp: http.client.HTTPResponse,
    cap: int,
    cancel_check: Callable[[], None] | None,
) -> bytes:
    buf = bytearray()
    chunk_size = 8192
    while len(buf) <= cap:
        if cancel_check is not None:
            cancel_check()
        to_read = min(chunk_size, cap + 1 - len(buf))
        chunk = resp.read(to_read)
        if not chunk:
            break
        buf.extend(chunk)
    if len(buf) > cap:
        raise ValueError(f"Web response exceeded max allowed size of {cap} bytes")
    return bytes(buf)


def safe_http_fetch(
    url: str,
    *,
    method: str = "GET",
    headers: dict[str, str] | None = None,
    body: bytes | None = None,
    timeout: float = 10.0,
    max_bytes: int = 1_048_576,
    max_redirects: int = 5,
    allow_private_network: bool = False,
    lan_allowlist: list[str] | tuple[str, ...] | None = None,
    user_agent: str = "HMS-ECELL/1.0",
    sensitive_header_keys: set[str] | frozenset[str] | None = None,
    cancel_check: Callable[[], None] | None = None,
) -> tuple[bytes, dict[str, str], str]:
    """Fetch HTTP(S) resource using pinned-IP sockets, proxy isolation, and per-hop SSRF checks."""
    cap = max(1, int(max_bytes))
    cur_url = str(url or "")
    cur_method = str(method or "GET").upper()
    cur_body = body
    parsed0 = urlparse(cur_url)
    initial_origin = (parsed0.scheme.lower(), parsed0.netloc.lower())
    eff_sens = (
        _DEFAULT_SENSITIVE_HEADER_KEYS
        if sensitive_header_keys is None
        else sensitive_header_keys
    )
    sens_keys = {k.lower() for k in eff_sens}

    for hop in range(max(0, int(max_redirects)) + 1):
        if cancel_check is not None:
            cancel_check()
        pinned_ips = validate_web_url(
            cur_url,
            allow_file=False,
            allow_private_network=allow_private_network,
            lan_allowlist=lan_allowlist,
        )
        parsed = urlparse(cur_url)
        scheme = parsed.scheme.lower()
        host = (parsed.hostname or "").strip()
        port = _resolve_web_port(parsed, scheme)
        path = parsed.path or "/"
        if parsed.query:
            path = f"{path}?{parsed.query}"

        req_headers: dict[str, str] = {}
        cross_origin = (scheme, parsed.netloc.lower()) != initial_origin
        for hk, hv in (headers or {}).items():
            if cross_origin and hk.lower() in sens_keys:
                continue
            req_headers[hk] = hv
        req_headers.setdefault("User-Agent", user_agent)
        if not any(k.lower() == "host" for k in req_headers):
            req_headers["Host"] = parsed.netloc
        req_headers.setdefault("Accept-Encoding", "identity")
        if cur_method in ("GET", "HEAD") and "Content-Type" in req_headers and cur_body is None:
            req_headers.pop("Content-Type", None)

        targets = pinned_ips or ([host] if allow_private_network else [])
        if not targets:
            raise ValueError(f"No validated IP address available for {host!r}")

        last_err: OSError | None = None
        resp_bytes: bytes | None = None
        resp_headers: dict[str, str] = {}
        resp_status = 0
        resp_location: str | None = None

        for target_ip in targets:
            conn: http.client.HTTPConnection | None = None
            try:
                if scheme == "https":
                    conn = _PinnedHTTPSConnection(target_ip, host, port, timeout=float(timeout))
                else:
                    conn = _PinnedHTTPConnection(target_ip, port, timeout=float(timeout))
                conn.request(cur_method, path, body=cur_body, headers=req_headers)
                resp = conn.getresponse()
                resp_status = int(resp.status)
                resp_headers = {str(k).lower(): str(v) for k, v in resp.getheaders()}
                if resp_status in (301, 302, 303, 307, 308):
                    resp_location = resp.getheader("Location")
                else:
                    resp_bytes = _read_http_response_bounded(resp, cap, cancel_check)
                last_err = None
                break
            except OSError as exc:
                last_err = exc
            finally:
                if conn is not None:
                    try:
                        conn.close()
                    except OSError:
                        pass

        if last_err is not None:
            raise last_err

        if resp_status in (301, 302, 303, 307, 308):
            if not resp_location:
                raise ValueError(f"HTTP redirect {resp_status} missing Location header")
            if hop >= max_redirects:
                raise ValueError("Too many HTTP redirects")
            cur_url = urljoin(cur_url, resp_location)
            if resp_status in (301, 302, 303) and cur_method == "POST":
                cur_method = "GET"
                cur_body = None
            continue

        if resp_status >= 400:
            raise ValueError(f"HTTP error {resp_status} fetching {cur_url}")

        return resp_bytes or b"", resp_headers, cur_url

    raise ValueError("Too many HTTP redirects")


_DATA_IMAGE_URI_RE = re.compile(
    r"^data:image/(png|jpeg|jpg|gif|bmp|webp);base64,([A-Za-z0-9+/=]+)$",
    re.IGNORECASE,
)


def is_supported_raster_image_bytes(raw: bytes) -> bool:
    """Return True if *raw* starts with a supported raster image header."""
    if not raw or len(raw) < 6:
        return False
    if raw.startswith(b"\x89PNG\r\n\x1a\n"):
        return True
    if raw.startswith(b"\xff\xd8\xff"):
        return True
    if raw.startswith((b"GIF87a", b"GIF89a")):
        return True
    if raw.startswith(b"BM"):
        return True
    if len(raw) >= 12 and raw[:4] == b"RIFF" and raw[8:12] == b"WEBP":
        return True
    return False


def decode_data_image_uri(uri: str, *, max_bytes: int = 8_388_608) -> bytes | None:
    """Decode and validate an inline ``data:image/*;base64,...`` URI safely."""
    text = (uri or "").strip()
    if not text or len(text) > 16_000_000:
        return None
    m = _DATA_IMAGE_URI_RE.match(text)
    if m is None:
        return None
    try:
        raw = base64.b64decode(m.group(2), validate=True)
    except Exception:
        return None
    if not raw or len(raw) > int(max_bytes) or not is_supported_raster_image_bytes(raw):
        return None
    return raw


def safe_fetch_image_bytes(
    url: str,
    *,
    max_bytes: int = 8_388_608,
    timeout: float = 10.0,
) -> bytes:
    """Resolve an ``=IMAGE()`` source via validated data URI or SSRF-safe HTTP(S) fetch."""
    inline = decode_data_image_uri(url, max_bytes=max_bytes)
    if inline is not None:
        return inline
    text = (url or "").strip()
    parsed = urlparse(text)
    if parsed.scheme.lower() not in ("http", "https"):
        raise ValueError("Unsupported image source scheme")
    raw, _headers, _final_url = safe_http_fetch(
        text,
        method="GET",
        headers={"Accept": "image/png,image/jpeg,image/gif,image/bmp,image/webp,*/*;q=0.5"},
        timeout=float(timeout),
        max_bytes=int(max_bytes),
    )
    if not is_supported_raster_image_bytes(raw):
        raise ValueError("Remote response is not a valid raster image")
    return raw
