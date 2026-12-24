"""LAN shared-workbook lock sidecars, network path helpers, and UDP session discovery."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from contextlib import suppress
from dataclasses import dataclass, field
import ipaddress
import json
import os
from pathlib import Path
import secrets
import socket
import sys
import threading
import time
from typing import Any, Callable
from urllib.parse import urlparse
import uuid

SUPPORTED_LAN_WORKBOOK_SUFFIXES: frozenset[str] = frozenset(
    {".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"}
)
LOCK_HEARTBEAT_INTERVAL_SEC: float = 3.0
LOCK_HEARTBEAT_TTL_SEC: float = 12.0
# Windows retries a refused connection before reporting it, which takes 1-2 s even on loopback.
LOCK_PROBE_TIMEOUT_SEC: float = 3.0
LAN_DISCOVERY_PORT: int = 45871
_LOCK_FILE_VERSION: int = 1


def is_lan_shareable_workbook(path: str | Path | None) -> bool:
    """Return True when ``path`` has a workbook extension supported for LAN sharing."""
    if not path:
        return False
    return Path(path).suffix.lower() in SUPPORTED_LAN_WORKBOOK_SUFFIXES


def _win32_drive_type(drive_root: str) -> int:
    if sys.platform != "win32":
        return 0
    try:
        import ctypes

        return int(ctypes.windll.kernel32.GetDriveTypeW(str(drive_root)))
    except Exception:
        return 0


def _win32_universal_name(path_str: str) -> str | None:
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class _UniversalNameInfo(ctypes.Structure):
            _fields_ = [("lpUniversalName", wintypes.LPWSTR)]

        mpr = ctypes.windll.mpr
        buf_size = wintypes.DWORD(1024)
        buf = ctypes.create_string_buffer(buf_size.value)
        rc = mpr.WNetGetUniversalNameW(
            str(path_str),
            1,  # UNIVERSAL_NAME_INFO_LEVEL
            buf,
            ctypes.byref(buf_size),
        )
        if rc == 234:  # ERROR_MORE_DATA
            buf = ctypes.create_string_buffer(buf_size.value)
            rc = mpr.WNetGetUniversalNameW(str(path_str), 1, buf, ctypes.byref(buf_size))
        if rc == 0:
            info = _UniversalNameInfo.from_buffer(buf)
            if info.lpUniversalName:
                return str(info.lpUniversalName)
    except Exception:
        return None
    return None


def _win32_set_hidden(path: Path) -> None:
    if sys.platform != "win32":
        return
    try:
        import ctypes

        FILE_ATTRIBUTE_HIDDEN = 0x2
        attrs = ctypes.windll.kernel32.GetFileAttributesW(str(path))
        if attrs != -1 and not (attrs & FILE_ATTRIBUTE_HIDDEN):
            ctypes.windll.kernel32.SetFileAttributesW(str(path), attrs | FILE_ATTRIBUTE_HIDDEN)
    except Exception:
        pass


def _win32_clear_hidden(path: Path) -> None:
    if sys.platform != "win32":
        return
    try:
        import ctypes

        FILE_ATTRIBUTE_READONLY = 0x1
        FILE_ATTRIBUTE_HIDDEN = 0x2
        FILE_ATTRIBUTE_NORMAL = 0x80
        attrs = ctypes.windll.kernel32.GetFileAttributesW(str(path))
        if attrs != -1 and (attrs & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_READONLY)):
            cleaned = attrs & ~(FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_READONLY)
            ctypes.windll.kernel32.SetFileAttributesW(str(path), cleaned or FILE_ATTRIBUTE_NORMAL)
    except Exception:
        pass


def is_network_path(path: str | Path | None) -> bool:
    """Return True when ``path`` points to a UNC share or mapped Windows network drive."""
    if not path:
        return False
    raw = str(path).strip()
    if not raw:
        return False
    if raw.startswith("\\\\") or raw.startswith("//"):
        return True
    try:
        resolved = os.path.abspath(raw)
    except OSError:
        resolved = raw
    if resolved.startswith("\\\\"):
        return True
    drive, _ = os.path.splitdrive(resolved)
    if drive and len(drive) == 2 and drive[1] == ":":
        if _win32_drive_type(drive + "\\") == 4:  # DRIVE_REMOTE
            return True
    return False


def canonical_path_key(path: str | Path) -> str:
    """Resolve mapped drives/symlinks to a normalized canonical path key."""
    raw = os.path.abspath(str(path))
    if sys.platform == "win32":
        drive, _ = os.path.splitdrive(raw)
        if drive and len(drive) == 2 and drive[1] == ":" and _win32_drive_type(drive + "\\") == 4:
            unc = _win32_universal_name(raw)
            if unc:
                raw = unc
    try:
        raw = os.path.realpath(raw)
    except OSError:
        pass
    return os.path.normcase(raw)


def sidecar_lock_path(file_path: str | Path) -> Path:
    """Return deterministic sidecar LAN lock path alongside ``file_path``."""
    p = Path(file_path)
    return p.parent / f"~${p.name}.hms-lan.json"


def detect_lan_ipv4_addresses() -> list[str]:
    """Return non-loopback LAN IPv4 addresses sorted with the primary outbound IP first."""
    found: list[str] = []

    def _add_candidate(ip_str: str) -> None:
        s = ip_str.strip()
        if not s:
            return
        try:
            addr = ipaddress.IPv4Address(s)
        except ValueError:
            return
        if addr.is_loopback or addr.is_link_local or addr.is_unspecified or addr.is_multicast:
            return
        if s not in found:
            found.append(s)

    for target in (("192.168.1.1", 80), ("10.0.0.1", 80), ("192.0.2.1", 80)):
        sock: socket.socket | None = None
        try:
            sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            sock.settimeout(0.1)
            sock.connect(target)
            _add_candidate(sock.getsockname()[0])
        except OSError:
            pass
        finally:
            if sock is not None:
                with suppress(OSError):
                    sock.close()

    try:
        hostname = socket.gethostname()
        for info in socket.getaddrinfo(hostname, None, socket.AF_INET, socket.SOCK_STREAM):
            _add_candidate(str(info[4][0]))
    except OSError:
        pass

    return found


def choose_primary_lan_ip(bind_host: str = "0.0.0.0") -> str:
    """Return a concrete IPv4 address suitable for LAN clients to connect to."""
    cleaned = str(bind_host or "").strip()
    if cleaned and cleaned not in ("0.0.0.0", "::", "*"):
        return cleaned
    ips = detect_lan_ipv4_addresses()
    return ips[0] if ips else "127.0.0.1"


def probe_tcp_reachable(host: str, port: int, timeout: float = 0.4) -> tuple[bool, bool]:
    """Check if ``(host, port)`` is accepting TCP connections.

    Returns ``(reachable, explicitly_refused)``.
    """
    if not host or port <= 0:
        return False, True
    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            return True, False
    except ConnectionRefusedError:
        return False, True
    except (TimeoutError, OSError):
        return False, False


def generate_session_token() -> str:
    """Generate a cryptographic 256-bit hex session token for share-folder authentication."""
    return secrets.token_hex(32)


@dataclass
class LanHostLock:
    """Metadata persisted in ``~$<file>.hms-lan.json`` while a Host serves a shared workbook."""

    file_name: str
    canonical_path: str
    host_id: str
    host_name: str
    machine_name: str
    lan_ips: list[str]
    urls: list[str]
    port: int
    tls: bool
    session_token: str
    created_ts: float
    heartbeat_ts: float
    file_mtime: float = 0.0
    saved_rev: int = 0
    peer_count: int = 1
    allow_coedit: bool = True
    require_approval: bool = True
    cert_sha256: str = ""
    pid: int = field(default_factory=os.getpid)
    version: int = _LOCK_FILE_VERSION

    def to_dict(self) -> dict[str, Any]:
        return {
            "version": int(self.version),
            "file_name": str(self.file_name),
            "canonical_path": str(self.canonical_path),
            "host_id": str(self.host_id),
            "host_name": str(self.host_name),
            "machine_name": str(self.machine_name),
            "lan_ips": [str(x) for x in self.lan_ips],
            "urls": [str(x) for x in self.urls],
            "port": int(self.port),
            "tls": bool(self.tls),
            "session_token": str(self.session_token),
            "created_ts": float(self.created_ts),
            "heartbeat_ts": float(self.heartbeat_ts),
            "file_mtime": float(self.file_mtime),
            "saved_rev": int(self.saved_rev),
            "peer_count": int(self.peer_count),
            "allow_coedit": bool(self.allow_coedit),
            "require_approval": bool(self.require_approval),
            "cert_sha256": str(self.cert_sha256),
            "pid": int(self.pid),
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> LanHostLock | None:
        if not isinstance(data, dict) or not data.get("host_id") or not data.get("port"):
            return None
        try:
            return cls(
                version=int(data.get("version", _LOCK_FILE_VERSION)),
                file_name=str(data.get("file_name", "")),
                canonical_path=str(data.get("canonical_path", "")),
                host_id=str(data.get("host_id", "")),
                host_name=str(data.get("host_name", "Host")),
                machine_name=str(data.get("machine_name", "")),
                lan_ips=[str(x) for x in (data.get("lan_ips") or []) if str(x)],
                urls=[str(x) for x in (data.get("urls") or []) if str(x)],
                port=int(data.get("port", 0)),
                tls=bool(data.get("tls", False)),
                session_token=str(data.get("session_token", "")),
                created_ts=float(data.get("created_ts", 0.0)),
                heartbeat_ts=float(data.get("heartbeat_ts", 0.0)),
                file_mtime=float(data.get("file_mtime", 0.0)),
                saved_rev=int(data.get("saved_rev", 0)),
                peer_count=int(data.get("peer_count", 1)),
                allow_coedit=bool(data.get("allow_coedit", True)),
                require_approval=bool(data.get("require_approval", True)),
                cert_sha256=str(data.get("cert_sha256", "")),
                pid=int(data.get("pid", 0)),
            )
        except (TypeError, ValueError):
            return None

    def primary_url(self) -> str:
        if self.urls:
            return self.urls[0]
        scheme = "wss" if self.tls else "ws"
        ip = self.lan_ips[0] if self.lan_ips else "127.0.0.1"
        return f"{scheme}://{ip}:{self.port}/collab"

    def candidate_urls(self) -> list[str]:
        ordered: list[str] = []
        for u in self.urls:
            if u and u not in ordered:
                ordered.append(u)
        scheme = "wss" if self.tls else "ws"
        for ip in self.lan_ips:
            cand = f"{scheme}://{ip}:{self.port}/collab"
            if cand not in ordered:
                ordered.append(cand)
        if not ordered and self.port > 0:
            ordered.append(f"{scheme}://127.0.0.1:{self.port}/collab")
        return ordered


def read_sidecar_lock(file_path: str | Path) -> LanHostLock | None:
    """Read existing lock descriptor beside ``file_path`` if present and valid."""
    lock_path = sidecar_lock_path(file_path)
    if not lock_path.is_file():
        return None
    try:
        raw = json.loads(lock_path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return LanHostLock.from_dict(raw)


def write_atomic_json(
    target: Path,
    payload: dict[str, Any],
    *,
    hidden_win32: bool = False,
) -> None:
    """Atomically write JSON to ``target`` using a temp file in the same directory."""
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.parent / f".{target.name}.{uuid.uuid4().hex[:8]}.tmp"
    text = json.dumps(payload, indent=2, ensure_ascii=False)
    try:
        tmp.write_text(text, encoding="utf-8")
        if target.exists():
            _win32_clear_hidden(target)
        os.replace(tmp, target)
        if hidden_win32:
            _win32_set_hidden(target)
    finally:
        if tmp.exists():
            with suppress(OSError):
                tmp.unlink()


def _extract_probe_hosts(lock: LanHostLock) -> list[str]:
    hosts: list[str] = []
    for raw_url in lock.urls:
        parsed = urlparse(raw_url)
        if parsed.hostname and parsed.hostname not in hosts:
            hosts.append(parsed.hostname)
    for ip in lock.lan_ips:
        if ip and ip not in hosts:
            hosts.append(ip)
    if not hosts:
        hosts.append("127.0.0.1")
    return hosts


def is_lock_alive(
    lock: LanHostLock,
    *,
    now: float | None = None,
    ttl_sec: float = LOCK_HEARTBEAT_TTL_SEC,
    probe_port: bool = True,
) -> bool:
    """Return True when ``lock`` appears held by a live Host process."""
    cur_ts = time.time() if now is None else float(now)
    if (cur_ts - float(lock.heartbeat_ts)) > float(ttl_sec):
        return False
    if not probe_port or lock.port <= 0:
        return True
    hosts = _extract_probe_hosts(lock)
    any_refused = False
    # Probe all endpoints at once so blackholed adapters cost one timeout in total, not one each.
    pool = ThreadPoolExecutor(max_workers=min(len(hosts), 16), thread_name_prefix="lan-probe")
    try:
        probes = [pool.submit(probe_tcp_reachable, h, lock.port, LOCK_PROBE_TIMEOUT_SEC) for h in hosts]
        for probe in as_completed(probes):
            ok, refused = probe.result()
            if ok:
                return True
            any_refused = any_refused or refused
    finally:
        pool.shutdown(wait=False, cancel_futures=True)
    # Any explicit ConnectionRefused without any listening endpoint indicates Host crashed/exited
    # immediately rather than letting blackholed virtual adapters stall until heartbeat TTL.
    return not any_refused


def _try_acquire_stale_reap_guard(reap_path: Path) -> bool:
    try:
        st = reap_path.stat()
        if (time.time() - st.st_mtime) > 5.0:
            with suppress(OSError):
                reap_path.unlink()
    except OSError:
        pass
    try:
        fd = os.open(str(reap_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o666)
        os.close(fd)
        return True
    except OSError:
        return False


def claim_sidecar_lock(
    file_path: str | Path,
    lock: LanHostLock,
    *,
    ttl_sec: float = LOCK_HEARTBEAT_TTL_SEC,
    probe_port: bool = True,
) -> tuple[bool, LanHostLock | None]:
    """Atomically claim LAN Host lock for ``file_path``.

    Returns ``(True, lock)`` on ownership, or ``(False, active_owner_lock)`` if another
    live host holds the lock.
    """
    lock_path = sidecar_lock_path(file_path)
    lock_path.parent.mkdir(parents=True, exist_ok=True)
    payload_bytes = json.dumps(lock.to_dict(), indent=2, ensure_ascii=False).encode("utf-8")

    for attempt in range(12):
        existing = read_sidecar_lock(file_path)
        if existing is not None and existing.host_id != lock.host_id:
            if is_lock_alive(existing, ttl_sec=ttl_sec, probe_port=probe_port):
                return False, existing
            reap_path = lock_path.with_name(f".~reap_{existing.host_id[:16]}.lck")
            if not _try_acquire_stale_reap_guard(reap_path):
                time.sleep(0.05)
                continue
            try:
                cur_again = read_sidecar_lock(file_path)
                if cur_again is not None and cur_again.host_id == existing.host_id:
                    _win32_clear_hidden(lock_path)
                    with suppress(OSError):
                        lock_path.unlink()
                elif cur_again is not None and is_lock_alive(
                    cur_again, ttl_sec=ttl_sec, probe_port=probe_port
                ):
                    return False, cur_again
            finally:
                with suppress(OSError):
                    reap_path.unlink()
        elif existing is not None and existing.host_id == lock.host_id:
            write_atomic_json(lock_path, lock.to_dict(), hidden_win32=True)
            verified = read_sidecar_lock(file_path)
            if verified is not None and verified.host_id == lock.host_id:
                return True, verified
            return False, verified

        try:
            fd = os.open(str(lock_path), os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o666)
            try:
                os.write(fd, payload_bytes)
                with suppress(OSError):
                    os.fsync(fd)
            finally:
                os.close(fd)
            _win32_set_hidden(lock_path)
            verified = read_sidecar_lock(file_path)
            if verified is not None and verified.host_id == lock.host_id:
                return True, verified
            return False, verified
        except FileExistsError:
            for _ in range(5):
                raced = read_sidecar_lock(file_path)
                if raced is not None:
                    if raced.host_id == lock.host_id:
                        return True, raced
                    if is_lock_alive(raced, ttl_sec=ttl_sec, probe_port=probe_port):
                        return False, raced
                    break
                time.sleep(0.015)
        except OSError:
            if attempt >= 11:
                return False, read_sidecar_lock(file_path)
            time.sleep(0.04)

    verified = read_sidecar_lock(file_path)
    if verified is not None and verified.host_id == lock.host_id:
        return True, verified
    return False, verified


def refresh_sidecar_heartbeat(
    file_path: str | Path,
    host_id: str,
    *,
    peer_count: int | None = None,
    saved_rev: int | None = None,
    file_mtime: float | None = None,
    urls: list[str] | None = None,
) -> bool:
    """Update heartbeat timestamp and metadata only if ``host_id`` owns the lock."""
    cur = read_sidecar_lock(file_path)
    if cur is None or cur.host_id != host_id:
        return False
    cur.heartbeat_ts = time.time()
    if peer_count is not None:
        cur.peer_count = int(peer_count)
    if saved_rev is not None:
        cur.saved_rev = int(saved_rev)
    if file_mtime is not None:
        cur.file_mtime = float(file_mtime)
    if urls is not None:
        cur.urls = list(urls)
    write_atomic_json(sidecar_lock_path(file_path), cur.to_dict(), hidden_win32=True)
    return True


def release_sidecar_lock(file_path: str | Path, host_id: str) -> bool:
    """Remove sidecar lock only if it still belongs to ``host_id``."""
    lock_path = sidecar_lock_path(file_path)
    cur = read_sidecar_lock(file_path)
    if cur is None or cur.host_id != host_id:
        return False
    try:
        _win32_clear_hidden(lock_path)
        lock_path.unlink()
        return True
    except FileNotFoundError:
        return True
    except OSError:
        return False


def pick_best_connect_url(lock: LanHostLock, *, timeout: float = 0.4) -> str:
    """Probe advertised URLs in order and return the first TCP-reachable URL."""
    candidates = lock.candidate_urls()
    for url in candidates:
        parsed = urlparse(url)
        if parsed.hostname and parsed.port:
            ok, _refused = probe_tcp_reachable(parsed.hostname, int(parsed.port), timeout=timeout)
            if ok:
                return url
    return lock.primary_url()


class LanDiscoveryBeacon:
    """UDP LAN beacon advertising active shared sessions without leaking secrets or cell data."""

    def __init__(
        self,
        info_provider: Callable[[], dict[str, Any]],
        *,
        discovery_port: int = LAN_DISCOVERY_PORT,
        bind_ip: str = "0.0.0.0",
    ) -> None:
        self._info_provider = info_provider
        self._port = int(discovery_port)
        self._bind_ip = bind_ip
        self._sock: socket.socket | None = None
        self._stop_evt = threading.Event()
        self._thread: threading.Thread | None = None
        self._actual_port: int = 0

    @property
    def port(self) -> int:
        return self._actual_port

    def start(self) -> int:
        if self._sock is not None:
            return self._actual_port
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            if sys.platform == "win32":
                so_excl = getattr(socket, "SO_EXCLUSIVEADDRUSE", None)
                if so_excl is not None:
                    with suppress(OSError):
                        sock.setsockopt(socket.SOL_SOCKET, so_excl, 1)
            else:
                sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            sock.bind((self._bind_ip, self._port))
        except OSError:
            if self._port != 0:
                # Port already in use on this PC (another HMS-ECELL instance); disable beacon cleanly.
                with suppress(OSError):
                    sock.close()
                return 0
            raise
        sock.settimeout(0.25)
        self._sock = sock
        self._actual_port = int(sock.getsockname()[1])
        self._stop_evt.clear()
        self._thread = threading.Thread(
            target=self._serve_loop,
            name=f"hms-lan-beacon-{self._actual_port}",
            daemon=True,
        )
        self._thread.start()
        return self._actual_port

    def stop(self) -> None:
        self._stop_evt.set()
        if self._sock is not None:
            with suppress(OSError):
                self._sock.close()
            self._sock = None
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=1.0)
        self._thread = None
        self._actual_port = 0

    def _build_announce_packet(self) -> bytes:
        meta = dict(self._info_provider() or {})
        sanitized = {
            "op": "HMS_LAN_ANNOUNCE",
            "session_id": str(meta.get("session_id", "")),
            "file_name": str(meta.get("file_name", "Workbook")),
            "host_name": str(meta.get("host_name", "Host")),
            "machine_name": str(meta.get("machine_name", socket.gethostname())),
            "url": str(meta.get("url", "")),
            "urls": [str(u) for u in (meta.get("urls") or [])],
            "tls": bool(meta.get("tls", False)),
            "cert_sha256": str(meta.get("cert_sha256", "")),
            "require_approval": bool(meta.get("require_approval", True)),
            "requires_token": bool(meta.get("requires_token", False)),
            "peer_count": int(meta.get("peer_count", 1)),
        }
        return json.dumps(sanitized, separators=(",", ":")).encode("utf-8")

    def _serve_loop(self) -> None:
        assert self._sock is not None
        while not self._stop_evt.is_set():
            try:
                data, addr = self._sock.recvfrom(2048)
            except TimeoutError:
                continue
            except OSError:
                break
            try:
                req = json.loads(data.decode("utf-8"))
            except (UnicodeDecodeError, ValueError):
                continue
            if str(req.get("op", "")) != "HMS_LAN_DISCOVER":
                continue
            try:
                pkt = self._build_announce_packet()
                self._sock.sendto(pkt, addr)
            except OSError:
                continue


def scan_lan_sessions(
    *,
    timeout: float = 0.45,
    discovery_port: int = LAN_DISCOVERY_PORT,
    target_hosts: tuple[str, ...] | None = None,
) -> list[dict[str, Any]]:
    """Broadcast a LAN discovery probe and collect responding HMS-ECELL hosts."""
    if target_hosts is None:
        targets: list[str] = ["255.255.255.255", "127.0.0.1"]
        for ip in detect_lan_ipv4_addresses():
            try:
                net = ipaddress.IPv4Network(f"{ip}/24", strict=False)
                bcast = str(net.broadcast_address)
                if bcast not in targets:
                    targets.append(bcast)
            except ValueError:
                pass
    else:
        targets = list(target_hosts)

    probe = json.dumps({"op": "HMS_LAN_DISCOVER"}, separators=(",", ":")).encode("utf-8")
    results: dict[str, dict[str, Any]] = {}
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        sock.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
        sock.settimeout(0.1)
        for host in targets:
            with suppress(OSError):
                sock.sendto(probe, (host, int(discovery_port)))
        deadline = time.monotonic() + max(0.05, float(timeout))
        while time.monotonic() < deadline:
            try:
                data, addr = sock.recvfrom(4096)
            except TimeoutError:
                continue
            except OSError:
                break
            try:
                msg = json.loads(data.decode("utf-8"))
            except (UnicodeDecodeError, ValueError):
                continue
            if str(msg.get("op", "")) != "HMS_LAN_ANNOUNCE":
                continue
            url = str(msg.get("url", "")).strip()
            if not url:
                continue
            sid = str(msg.get("session_id") or url)
            msg.setdefault("source_ip", str(addr[0]))
            results[sid] = msg
    finally:
        with suppress(OSError):
            sock.close()
    return list(results.values())
