"""Pure-stdlib RFC 6455 WebSocket Co-Authoring hub, LAN coordinator client, and Qt controller."""

from __future__ import annotations

import base64
from collections.abc import Iterator
from contextlib import contextmanager, suppress
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
import gc
import hashlib
import ipaddress
import json
import logging
import os
from pathlib import Path
import queue
import secrets
import selectors
import socket
import ssl
import struct
import tempfile
import threading
import time
from typing import Any, Callable
from urllib.parse import urlparse
import uuid

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.x509.oid import NameOID
from PySide6.QtCore import QObject, QTimer, Signal

from hms_excel.collab.lan_share import (
    LAN_DISCOVERY_PORT,
    LOCK_HEARTBEAT_INTERVAL_SEC,
    LanDiscoveryBeacon,
    LanHostLock,
    canonical_path_key,
    claim_sidecar_lock,
    detect_lan_ipv4_addresses,
    generate_session_token,
    refresh_sidecar_heartbeat,
    release_sidecar_lock,
)

_WS_GUID = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11"
_LOG = logging.getLogger(__name__)
_MAX_SNAPSHOT_XLSX_RAW_BYTES = 22 * 1024 * 1024
_PEER_PALETTE: tuple[str, ...] = (
    "#0F6CBD",
    "#C42B1C",
    "#107C10",
    "#8764B8",
    "#CA5010",
    "#038387",
)


@contextmanager
def _gc_paused() -> Iterator[None]:
    """Hold off automatic garbage collection while the GUI thread waits on a hub.

    A collection on a hub thread may destroy a window that is unreferenced but still visible,
    which waits for the GUI thread.
    If the GUI thread is itself waiting for that hub to answer, both hang until the timeout.
    """
    was_enabled = gc.isenabled()
    gc.disable()
    try:
        yield
    finally:
        if was_enabled:
            gc.enable()


@dataclass
class CollabConflict:
    """Concurrent edit conflict awaiting manual choice when conflict_mode == 'manual'."""

    conflict_id: str
    sheet: str
    row: int
    col: int
    local_input: str
    remote_input: str
    remote_author: str
    remote_rev: int


@dataclass
class AccessRequest:
    """Pending Co-Edit access request sent by a remote PC awaiting Host confirmation."""

    peer_id: str
    display_name: str
    machine_name: str
    peer_ip: str
    has_share_token: bool
    via_udp: bool
    requested_ts: float


def _recv_exact(sock: socket.socket, n: int, rx_buf: bytearray | None = None) -> bytes:
    chunks: list[bytes] = []
    remaining = n
    if rx_buf:
        take = min(len(rx_buf), remaining)
        chunks.append(bytes(rx_buf[:take]))
        del rx_buf[:take]
        remaining -= take
    while remaining > 0:
        part = sock.recv(remaining)
        if not part:
            raise ConnectionError("socket closed during frame read")
        chunks.append(part)
        remaining -= len(part)
    return b"".join(chunks)


def encode_ws_frame(payload: bytes, *, opcode: int = 0x1, mask: bool = False) -> bytes:
    """Encode a single RFC 6455 WebSocket frame (text opcode=0x1, close=0x8, ping=0x9, pong=0xA)."""
    fin_op = 0x80 | (opcode & 0x0F)
    length = len(payload)
    mask_bit = 0x80 if mask else 0x00
    header = bytearray([fin_op])
    if length <= 125:
        header.append(mask_bit | length)
    elif length <= 0xFFFF:
        header.append(mask_bit | 126)
        header.extend(struct.pack("!H", length))
    else:
        header.append(mask_bit | 127)
        header.extend(struct.pack("!Q", length))
    if mask:
        mkey = os.urandom(4)
        header.extend(mkey)
        masked = bytes(b ^ mkey[i & 3] for i, b in enumerate(payload))
        return bytes(header) + masked
    return bytes(header) + payload


def read_ws_frame(sock: socket.socket, rx_buf: bytearray | None = None) -> tuple[int, bytes]:
    """Read and assemble one complete RFC 6455 message from ``sock``."""
    fragments: list[bytes] = []
    msg_opcode: int | None = None
    while True:
        hdr = _recv_exact(sock, 2, rx_buf)
        b0, b1 = hdr[0], hdr[1]
        fin = bool(b0 & 0x80)
        opcode = b0 & 0x0F
        masked = bool(b1 & 0x80)
        length = b1 & 0x7F
        if length == 126:
            length = struct.unpack("!H", _recv_exact(sock, 2, rx_buf))[0]
        elif length == 127:
            length = struct.unpack("!Q", _recv_exact(sock, 8, rx_buf))[0]
        if length > 32 * 1024 * 1024:
            raise ValueError(f"WebSocket payload exceeds 32 MiB limit: {length}")
        mask_key = _recv_exact(sock, 4, rx_buf) if masked else b""
        data = _recv_exact(sock, length, rx_buf) if length else b""
        if masked and data:
            data = bytes(b ^ mask_key[i & 3] for i, b in enumerate(data))
        if opcode in (0x9, 0xA):
            if fragments:
                continue
            return opcode, data
        if opcode == 0x8:
            return opcode, data
        if msg_opcode is None:
            msg_opcode = opcode
        fragments.append(data)
        if fin:
            return (msg_opcode or 0x1), b"".join(fragments)


def _read_http_headers(sock: socket.socket) -> tuple[str, dict[str, str], bytearray]:
    buf = bytearray()
    while b"\r\n\r\n" not in buf:
        chunk = sock.recv(4096)
        if not chunk:
            raise ConnectionError("EOF before HTTP headers")
        buf.extend(chunk)
        if len(buf) > 65536:
            raise ValueError("HTTP handshake headers too large")
    raw_head, rest = bytes(buf).split(b"\r\n\r\n", 1)
    lines = raw_head.decode("latin-1").split("\r\n")
    request_line = lines[0] if lines else ""
    headers: dict[str, str] = {}
    for line in lines[1:]:
        if ":" in line:
            k, v = line.split(":", 1)
            headers[k.strip().lower()] = v.strip()
    return request_line, headers, bytearray(rest)


def _generate_self_signed_tls_files() -> tuple[str, str, tempfile.TemporaryDirectory[str]]:
    """Create an ephemeral SAN certificate + key pair in a temp directory for local/LAN ``wss://``."""
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    now = datetime.now(timezone.utc)
    name = x509.Name(
        [
            x509.NameAttribute(NameOID.COMMON_NAME, "HMS-ECELL Co-Author Hub"),
            x509.NameAttribute(NameOID.ORGANIZATION_NAME, "HMS Engineering"),
        ]
    )
    san_entries: list[x509.GeneralName] = [
        x509.DNSName("localhost"),
        x509.IPAddress(ipaddress.IPv4Address("127.0.0.1")),
    ]
    seen_ips = {"127.0.0.1"}
    for ip_str in detect_lan_ipv4_addresses():
        if ip_str not in seen_ips:
            seen_ips.add(ip_str)
            with suppress(ValueError):
                san_entries.append(x509.IPAddress(ipaddress.IPv4Address(ip_str)))
    try:
        hostname = socket.gethostname()
        if hostname:
            san_entries.append(x509.DNSName(hostname))
    except OSError:
        pass
    cert = (
        x509.CertificateBuilder()
        .subject_name(name)
        .issuer_name(name)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - timedelta(minutes=5))
        .not_valid_after(now + timedelta(days=30))
        .add_extension(x509.SubjectAlternativeName(san_entries), critical=False)
        .sign(key, hashes.SHA256())
    )
    tmp_dir = tempfile.TemporaryDirectory(prefix="hms-collab-tls-")
    cert_path = Path(tmp_dir.name) / "hub.crt"
    key_path = Path(tmp_dir.name) / "hub.key"
    cert_path.write_bytes(cert.public_bytes(serialization.Encoding.PEM))
    key_path.write_bytes(
        key.private_bytes(
            encoding=serialization.Encoding.PEM,
            format=serialization.PrivateFormat.PKCS8,
            encryption_algorithm=serialization.NoEncryption(),
        )
    )
    return str(cert_path), str(key_path), tmp_dir


class CoAuthorHub:
    """In-process threaded RFC 6455 WebSocket Co-Authoring Hub bound to localhost or LAN."""

    def __init__(
        self,
        *,
        host: str = "127.0.0.1",
        port: int = 0,
        snapshot_provider: Callable[[], dict[str, Any]] | None = None,
        bytes_snapshot_provider: Callable[[], bytes | None] | None = None,
        tls: bool = False,
        certfile: str | None = None,
        keyfile: str | None = None,
        require_approval: bool = False,
        session_token: str | None = None,
        restrict_to_share_peers: bool = False,
        file_name: str = "Workbook",
        host_name: str = "Host",
        udp_announce: bool = False,
        udp_discovery_port: int = LAN_DISCOVERY_PORT,
        encryption_provider: Callable[[], tuple[bool, str | None]] | None = None,
    ) -> None:
        self._bind_host = host
        self._req_port = int(port)
        self._snapshot_provider = snapshot_provider
        self._bytes_snapshot_provider = bytes_snapshot_provider
        self._encryption_provider = encryption_provider
        self._tls = bool(tls)
        self._certfile = certfile
        self._keyfile = keyfile
        self._cert_sha256: str = ""
        self._require_approval = bool(require_approval)
        self._session_token = str(session_token) if session_token else None
        self._restrict_to_share_peers = bool(restrict_to_share_peers)
        self._file_name = str(file_name or "Workbook")
        self._host_name = str(host_name or "Host")
        self._udp_announce = bool(udp_announce)
        self._udp_discovery_port = int(udp_discovery_port)
        self._internal_host_secret = secrets.token_hex(16)
        self._session_id = str(uuid.uuid4())[:12]

        self._tls_tmpdir: tempfile.TemporaryDirectory[str] | None = None
        self._ssl_ctx: ssl.SSLContext | None = None
        self._sock: socket.socket | None = None
        self._beacon: LanDiscoveryBeacon | None = None
        self._port: int = 0
        self._stop_evt = threading.Event()
        self._accept_thread: threading.Thread | None = None
        self._lock = threading.Lock()
        self._clients: dict[str, socket.socket] = {}
        self._send_locks: dict[str, threading.Lock] = {}
        self._peer_threads: list[threading.Thread] = []
        self._peers: dict[str, dict[str, Any]] = {}
        self._access_states: dict[str, str] = {}
        self._pending_requests: dict[str, AccessRequest] = {}
        self._approved_machines: dict[str, str] = {}
        self._revision: int = 0
        self._bytes_stale: bool = False
        self._bytes_gen: int = 0
        self._sheets: list[str] = []
        self._cell_revs: dict[tuple[str, int, int], int] = {}
        self._cell_inputs: dict[tuple[str, int, int], tuple[str, str]] = {}
        self.host_events: queue.Queue[dict[str, Any]] = queue.Queue()

    @property
    def port(self) -> int:
        return self._port

    @property
    def host(self) -> str:
        return self._bind_host

    @property
    def internal_host_secret(self) -> str:
        return self._internal_host_secret

    @property
    def session_token(self) -> str | None:
        return self._session_token

    @property
    def cert_sha256(self) -> str:
        return self._cert_sha256

    @property
    def bytes_gen(self) -> int:
        with self._lock:
            return self._bytes_gen

    def mark_bytes_stale(self) -> None:
        with self._lock:
            self._bytes_stale = True
            self._bytes_gen += 1

    def clear_bytes_stale(self, expected_gen: int | None = None) -> None:
        with self._lock:
            if expected_gen is None or self._bytes_gen == expected_gen:
                self._bytes_stale = False

    def lan_urls(self) -> list[str]:
        """Return connectable LAN WebSocket URL(s) for peers."""
        if self._port <= 0:
            return []
        scheme = "wss" if self._tls else "ws"
        if self._bind_host in ("0.0.0.0", "::", "*", ""):
            ips = detect_lan_ipv4_addresses()
            if not ips:
                ips = ["127.0.0.1"]
            return [f"{scheme}://{ip}:{self._port}/collab" for ip in ips]
        return [f"{scheme}://{self._bind_host}:{self._port}/collab"]

    @property
    def local_url(self) -> str:
        scheme = "wss" if self._tls else "ws"
        host_val = "127.0.0.1" if self._bind_host in ("0.0.0.0", "::", "*", "") else self._bind_host
        return f"{scheme}://{host_val}:{self._port}/collab"

    @property
    def url(self) -> str:
        urls = self.lan_urls()
        if urls:
            return urls[0]
        scheme = "wss" if self._tls else "ws"
        return f"{scheme}://{self._bind_host}:{self._port}/collab"

    @property
    def revision(self) -> int:
        with self._lock:
            return self._revision

    @property
    def beacon_port(self) -> int:
        return self._beacon.port if self._beacon is not None else 0

    def start(self) -> str:
        if self._sock is not None:
            return self.url
        if self._tls:
            certfile = self._certfile
            keyfile = self._keyfile
            if not certfile or not keyfile:
                certfile, keyfile, self._tls_tmpdir = _generate_self_signed_tls_files()
            ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
            ctx.load_cert_chain(certfile=certfile, keyfile=keyfile)
            try:
                pem_bytes = Path(certfile).read_bytes()
                parsed_cert = x509.load_pem_x509_certificate(pem_bytes)
                self._cert_sha256 = hashlib.sha256(
                    parsed_cert.public_bytes(serialization.Encoding.DER)
                ).hexdigest()
            except Exception:
                self._cert_sha256 = ""
            self._ssl_ctx = ctx
        else:
            self._ssl_ctx = None
            self._cert_sha256 = ""

        if self._snapshot_provider is not None:
            try:
                init_snap = dict(self._snapshot_provider())
                with self._lock:
                    self._sheets = [str(s) for s in init_snap.get("sheets", []) if str(s)]
            except Exception:
                pass

        srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        srv.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        srv.bind((self._bind_host, self._req_port))
        srv.listen(16)
        srv.settimeout(0.2)
        self._sock = srv
        self._port = int(srv.getsockname()[1])
        self._stop_evt.clear()
        self._accept_thread = threading.Thread(
            target=self._accept_loop,
            name=f"hms-collab-hub-{self._port}",
            daemon=True,
        )
        self._accept_thread.start()

        if self._udp_announce:
            beacon = LanDiscoveryBeacon(
                self._beacon_metadata,
                discovery_port=self._udp_discovery_port,
            )
            beacon.start()
            self._beacon = beacon
        return self.url

    def _beacon_metadata(self) -> dict[str, Any]:
        with self._lock:
            approved_count = sum(
                1 for pid in self._peers if self._access_states.get(pid) == "approved"
            )
        return {
            "session_id": self._session_id,
            "file_name": self._file_name,
            "host_name": self._host_name,
            "machine_name": socket.gethostname(),
            "url": self.url,
            "urls": self.lan_urls(),
            "tls": self._tls,
            "cert_sha256": self._cert_sha256,
            "require_approval": self._require_approval,
            "requires_token": bool(self._restrict_to_share_peers and self._session_token),
            "peer_count": max(1, approved_count),
        }

    def notify_host_closing(self, *, saved: bool = True) -> None:
        """Broadcast ``host_closing`` cleanly to approved peers before shutting down sockets."""
        self._broadcast(
            {
                "type": "host_closing",
                "saved": bool(saved),
                "host_name": self._host_name,
            },
            only_approved=True,
        )

    def broadcast_save_committed(self, saved_by: str, ts_label: str, revision: int | None = None) -> None:
        with self._lock:
            rev = int(revision) if revision is not None else self._revision
        self._broadcast(
            {
                "type": "save_committed",
                "saved_by": str(saved_by),
                "timestamp": str(ts_label),
                "revision": rev,
            },
            only_approved=True,
        )

    def notify_host_save_failed(self, peer_id: str, reason: str) -> None:
        with self._lock:
            conn = self._clients.get(peer_id)
        if conn is not None:
            with suppress(OSError):
                self._send_to(
                    peer_id,
                    conn,
                    {
                        "type": "save_failed",
                        "reason": str(reason or "Không thể lưu file trên Máy chủ."),
                    },
                )

    def broadcast_encryption_state(self, encrypted: bool, password: str | None) -> None:
        payload: dict[str, Any] = {
            "type": "encryption_state",
            "encrypted": bool(encrypted),
            "password": str(password) if (self._tls and encrypted and password) else None,
        }
        self._broadcast(payload, only_approved=True)

    def push_fresh_snapshot(
        self,
        peer_id: str,
        raw_xlsx: bytes | None,
        sheets: list[str],
        revision: int,
        *,
        expected_gen: int | None = None,
        also_send_approve: dict[str, Any] | None = None,
        approve_peers: list[dict[str, Any]] | None = None,
    ) -> None:
        has_valid_xlsx = bool(raw_xlsx and 0 < len(raw_xlsx) <= _MAX_SNAPSHOT_XLSX_RAW_BYTES)
        with self._lock:
            conn = self._clients.get(peer_id)
            approved = self._access_states.get(peer_id) == "approved"
            if has_valid_xlsx and (expected_gen is None or self._bytes_gen == expected_gen):
                self._bytes_stale = False
            if sheets:
                self._sheets = list(sheets)
        if conn is not None and approved:
            with suppress(OSError):
                self._send_initial_snapshot(
                    peer_id,
                    conn,
                    revision,
                    raw_xlsx_override=raw_xlsx,
                )
                if also_send_approve is not None:
                    self._send_to(peer_id, conn, also_send_approve)
                    if approve_peers is not None:
                        self._broadcast({"type": "peers", "peers": approve_peers}, only_approved=True)

    def stop(self, *, announce_close: bool = False, saved: bool = True) -> None:
        if announce_close:
            with suppress(OSError):
                self.notify_host_closing(saved=saved)
        self._stop_evt.set()
        if self._beacon is not None:
            self._beacon.stop()
            self._beacon = None
        with self._lock:
            items = [
                (pid, cs, self._send_locks.get(pid))
                for pid, cs in self._clients.items()
            ]
            self._clients.clear()
            self._send_locks.clear()
            self._peers.clear()
            self._access_states.clear()
            self._pending_requests.clear()
            threads = list(self._peer_threads)
            self._peer_threads.clear()
        for _pid, cs, slock in items:
            try:
                if slock is not None:
                    with slock:
                        cs.sendall(encode_ws_frame(b"", opcode=0x8, mask=False))
                else:
                    cs.sendall(encode_ws_frame(b"", opcode=0x8, mask=False))
            except OSError:
                pass
            with suppress(OSError):
                cs.shutdown(socket.SHUT_RDWR)
            with suppress(OSError):
                cs.close()
        if self._sock is not None:
            with suppress(OSError):
                self._sock.shutdown(socket.SHUT_RDWR)
            with suppress(OSError):
                self._sock.close()
            self._sock = None
        if self._accept_thread is not None and self._accept_thread.is_alive():
            self._accept_thread.join(timeout=1.0)
        self._accept_thread = None
        self._ssl_ctx = None
        if self._tls_tmpdir is not None:
            with suppress(OSError):
                self._tls_tmpdir.cleanup()
            self._tls_tmpdir = None
        for pt in threads:
            if pt.is_alive() and pt is not threading.current_thread():
                pt.join(timeout=1.0)

    def _accept_loop(self) -> None:
        assert self._sock is not None
        while not self._stop_evt.is_set():
            try:
                conn, addr = self._sock.accept()
            except TimeoutError:
                continue
            except OSError:
                break
            t = threading.Thread(
                target=self._serve_client,
                args=(conn, addr),
                name="hms-collab-peer",
                daemon=True,
            )
            with self._lock:
                self._peer_threads = [pt for pt in self._peer_threads if pt.is_alive()]
                self._peer_threads.append(t)
            t.start()

    def _approved_peers_unlocked(self) -> list[dict[str, Any]]:
        return [
            dict(p)
            for pid, p in self._peers.items()
            if self._access_states.get(pid, "pending") == "approved"
        ]

    def _broadcast(
        self,
        msg: dict[str, Any],
        *,
        exclude_peer: str | None = None,
        only_approved: bool = True,
    ) -> None:
        frame = encode_ws_frame(json.dumps(msg, separators=(",", ":")).encode("utf-8"))
        with self._lock:
            items = [
                (pid, cs, self._send_locks.get(pid))
                for pid, cs in self._clients.items()
                if (exclude_peer is None or pid != exclude_peer)
                and (not only_approved or self._access_states.get(pid, "pending") == "approved")
            ]
        dead: list[tuple[str, socket.socket]] = []
        for pid, cs, slock in items:
            try:
                if slock is not None:
                    with slock:
                        cs.sendall(frame)
                else:
                    cs.sendall(frame)
            except OSError:
                dead.append((pid, cs))
        if dead:
            for _pid, cs in dead:
                with suppress(OSError):
                    cs.shutdown(socket.SHUT_RDWR)
                with suppress(OSError):
                    cs.close()

    def _send_to(self, peer_id: str, sock: socket.socket, msg: dict[str, Any]) -> None:
        frame = encode_ws_frame(json.dumps(msg, separators=(",", ":")).encode("utf-8"))
        with self._lock:
            slock = self._send_locks.get(peer_id)
        if slock is not None:
            with slock:
                sock.sendall(frame)
        else:
            sock.sendall(frame)

    def _send_initial_snapshot(
        self,
        peer_id: str,
        conn: socket.socket,
        rev_now: int,
        *,
        raw_xlsx_override: bytes | None = None,
    ) -> None:
        raw_xlsx = raw_xlsx_override
        if raw_xlsx is None and self._bytes_snapshot_provider is not None:
            try:
                raw_xlsx = self._bytes_snapshot_provider()
            except Exception:
                raw_xlsx = None
        enc_flag = False
        enc_pw: str | None = None
        if self._encryption_provider is not None:
            try:
                enc_flag, enc_pw = self._encryption_provider()
            except Exception:
                enc_flag, enc_pw = False, None
        if raw_xlsx and 0 < len(raw_xlsx) <= _MAX_SNAPSHOT_XLSX_RAW_BYTES:
            with self._lock:
                live_sheets = list(self._sheets)
            payload: dict[str, Any] = {
                "type": "snapshot_xlsx",
                "b64": base64.b64encode(raw_xlsx).decode("ascii"),
                "revision": rev_now,
                "sheets": live_sheets,
                "encrypted": bool(enc_flag),
                "password": str(enc_pw) if (self._tls and enc_flag and enc_pw) else None,
            }
            self._send_to(peer_id, conn, payload)
            return

        if self._snapshot_provider is not None:
            snap = dict(self._snapshot_provider())
            snap["type"] = "snapshot"
            snap["revision"] = rev_now
            with self._lock:
                live_overrides = dict(self._cell_inputs)
                live_revs = dict(self._cell_revs)
                live_sheets = list(self._sheets)
            if live_sheets:
                snap["sheets"] = live_sheets
            if live_overrides:
                merged_map: dict[tuple[str, int, int], tuple[str, int]] = {}
                for item in snap.get("cells", []):
                    merged_map[(str(item["sheet"]).lower(), int(item["row"]), int(item["col"]))] = (
                        str(item["input"]),
                        0,
                    )
                canonical_sheets = {s.lower(): s for s in snap.get("sheets", [])}
                for (s_low, r, c), (val, _pid) in live_overrides.items():
                    merged_map[(s_low, r, c)] = (val, live_revs.get((s_low, r, c), rev_now))
                snap["cells"] = [
                    {
                        "sheet": canonical_sheets.get(k[0], k[0]),
                        "row": k[1],
                        "col": k[2],
                        "input": v[0],
                    }
                    for k, v in merged_map.items()
                ]
            self._send_to(peer_id, conn, snap)

    def respond_access_request(
        self,
        peer_id: str,
        decision: str,
        *,
        remember_machine: bool = False,
        reason: str = "",
        expected_gen: int | None = None,
    ) -> bool:
        """Resolve a pending Co-Edit access request from Host UI (``approve``/``readonly``/``deny``)."""
        norm = str(decision or "deny").strip().lower()
        if norm == "read_only":
            norm = "readonly"
        issued_reconnect_tok: str | None = None
        need_fresh_snap = False
        with self._lock:
            conn = self._clients.get(peer_id)
            req = self._pending_requests.pop(peer_id, None)
            peer_info = self._peers.get(peer_id)
            if conn is None or peer_info is None:
                return False
            rev_now = self._revision
            if norm == "approve":
                self._access_states[peer_id] = "approved"
                mname = str(peer_info.get("machine_name", "")).strip()
                pip = str(peer_info.get("peer_ip", "")).strip()
                if (
                    remember_machine
                    and mname
                    and (req is None or req.has_share_token or not self._session_token)
                ):
                    issued_reconnect_tok = secrets.token_hex(16)
                    self._approved_machines[f"{pip}|{mname.lower()}"] = issued_reconnect_tok
                need_fresh_snap = bool(
                    self._bytes_stale
                    or (expected_gen is not None and self._bytes_gen != expected_gen)
                )
                if not need_fresh_snap:
                    self._bytes_stale = False
                peers_now = self._approved_peers_unlocked()
            else:
                self._access_states[peer_id] = "denied"
                peers_now = self._approved_peers_unlocked()

        if norm == "approve":
            dec_payload: dict[str, Any] = {
                "type": "access_decision",
                "decision": "approve",
                "reason": reason,
                "revision": rev_now,
                "peers": peers_now,
                "host_name": self._host_name,
                "session_id": self._session_id,
            }
            if issued_reconnect_tok:
                dec_payload["reconnect_token"] = issued_reconnect_tok
            if need_fresh_snap:
                self.host_events.put(
                    {
                        "type": "_hub_send_fresh_snapshot",
                        "peer_id": peer_id,
                        "revision": rev_now,
                        "also_send_approve": dec_payload,
                        "approve_peers": peers_now,
                    }
                )
            else:
                self._send_initial_snapshot(peer_id, conn, rev_now)
                self._send_to(peer_id, conn, dec_payload)
                self._broadcast({"type": "peers", "peers": peers_now}, only_approved=True)
        else:
            self._send_to(
                peer_id,
                conn,
                {
                    "type": "access_decision",
                    "decision": norm if norm in ("readonly", "deny") else "deny",
                    "reason": reason,
                    "host_name": self._host_name,
                    "session_id": self._session_id,
                },
            )
        return True

    def _serve_client(self, conn: socket.socket, addr: Any = None) -> None:
        peer_id = str(uuid.uuid4())[:8]
        peer_ip = str(addr[0]) if isinstance(addr, tuple) and addr else ""
        try:
            conn.settimeout(5.0)
            if self._ssl_ctx is not None:
                conn = self._ssl_ctx.wrap_socket(conn, server_side=True)
            _req, headers, rx_buf = _read_http_headers(conn)
            ws_key = headers.get("sec-websocket-key")
            if not ws_key:
                conn.sendall(b"HTTP/1.1 400 Bad Request\r\nConnection: close\r\n\r\n")
                return
            accept_raw = hashlib.sha1((ws_key + _WS_GUID).encode("ascii")).digest()
            accept_b64 = base64.b64encode(accept_raw).decode("ascii")
            resp = (
                "HTTP/1.1 101 Switching Protocols\r\n"
                "Upgrade: websocket\r\n"
                "Connection: Upgrade\r\n"
                f"Sec-WebSocket-Accept: {accept_b64}\r\n\r\n"
            ).encode("ascii")
            conn.sendall(resp)
            conn.settimeout(None)

            color = _PEER_PALETTE[hash(peer_id) % len(_PEER_PALETTE)]
            init_access = "pending" if self._require_approval else "approved"
            with self._lock:
                self._clients[peer_id] = conn
                self._send_locks[peer_id] = threading.Lock()
                self._access_states[peer_id] = init_access
                self._peers[peer_id] = {
                    "peer_id": peer_id,
                    "display_name": f"Peer-{peer_id[:4]}",
                    "machine_name": "",
                    "peer_ip": peer_ip,
                    "color": color,
                    "sheet": "Sheet1",
                    "r0": 0,
                    "c0": 0,
                    "r1": 0,
                    "c1": 0,
                }
                peers_snapshot = self._approved_peers_unlocked()
                rev_now = self._revision

            self._send_to(
                peer_id,
                conn,
                {
                    "type": "welcome",
                    "peer_id": peer_id,
                    "color": color,
                    "revision": rev_now,
                    "access_state": init_access,
                    "require_approval": self._require_approval,
                    "host_name": self._host_name,
                    "session_id": self._session_id,
                    "peers": peers_snapshot,
                },
            )
            if init_access == "approved":
                with self._lock:
                    stale_now = self._bytes_stale
                if stale_now:
                    self.host_events.put(
                        {
                            "type": "_hub_send_fresh_snapshot",
                            "peer_id": peer_id,
                            "revision": rev_now,
                        }
                    )
                else:
                    self._send_initial_snapshot(peer_id, conn, rev_now)

            while not self._stop_evt.is_set():
                opcode, data = read_ws_frame(conn, rx_buf)
                if opcode == 0x8:
                    with suppress(OSError):
                        with self._lock:
                            slock = self._send_locks.get(peer_id)
                        if slock is not None:
                            with slock:
                                conn.sendall(encode_ws_frame(b"", opcode=0x8, mask=False))
                        else:
                            conn.sendall(encode_ws_frame(b"", opcode=0x8, mask=False))
                    break
                if opcode == 0x9:
                    with self._lock:
                        slock = self._send_locks.get(peer_id)
                    if slock is not None:
                        with slock:
                            conn.sendall(encode_ws_frame(data, opcode=0xA, mask=False))
                    else:
                        conn.sendall(encode_ws_frame(data, opcode=0xA, mask=False))
                    continue
                if opcode != 0x1:
                    continue
                msg = json.loads(data.decode("utf-8"))
                mtype = str(msg.get("type", ""))

                if mtype in ("hello", "presence"):
                    with self._lock:
                        pinfo = self._peers.setdefault(peer_id, {"peer_id": peer_id, "color": color})
                        if msg.get("display_name"):
                            pinfo["display_name"] = str(msg["display_name"])
                        if msg.get("machine_name"):
                            pinfo["machine_name"] = str(msg["machine_name"])
                        for k in ("sheet", "r0", "c0", "r1", "c1"):
                            if k in msg:
                                pinfo[k] = msg[k]
                        st_now = self._access_states.get(peer_id, "pending")
                        peers_now = self._approved_peers_unlocked()
                    if st_now == "approved":
                        self._broadcast({"type": "peers", "peers": peers_now}, only_approved=True)
                    continue

                if mtype == "access_request":
                    host_secret = str(msg.get("_host_secret", ""))
                    if host_secret and secrets.compare_digest(host_secret, self._internal_host_secret):
                        with self._lock:
                            self._access_states[peer_id] = "approved"
                            pinfo = self._peers.setdefault(peer_id, {"peer_id": peer_id, "color": color})
                            if msg.get("display_name"):
                                pinfo["display_name"] = str(msg["display_name"])
                            if msg.get("machine_name"):
                                pinfo["machine_name"] = str(msg["machine_name"])
                            rev_now = self._revision
                            peers_now = self._approved_peers_unlocked()
                        self._send_to(
                            peer_id,
                            conn,
                            {
                                "type": "access_decision",
                                "decision": "approve",
                                "revision": rev_now,
                                "peers": peers_now,
                            },
                        )
                        self._broadcast({"type": "peers", "peers": peers_now}, only_approved=True)
                        continue

                    req_name = str(msg.get("display_name") or f"Peer-{peer_id[:4]}")
                    req_machine = str(msg.get("machine_name") or peer_ip or "LAN-PC")
                    req_tok = str(msg.get("session_token") or "")
                    has_tok = bool(
                        self._session_token
                        and req_tok
                        and secrets.compare_digest(req_tok, self._session_token)
                    )
                    if self._restrict_to_share_peers and self._session_token and not has_tok:
                        with self._lock:
                            self._access_states[peer_id] = "denied"
                        self._send_to(
                            peer_id,
                            conn,
                            {
                                "type": "access_decision",
                                "decision": "deny",
                                "reason": "Máy chủ yêu cầu mở file trực tiếp từ thư mục dùng chung.",
                            },
                        )
                        continue

                    req_rtok = str(msg.get("reconnect_token") or "")
                    need_fresh_snap = False
                    with self._lock:
                        pinfo = self._peers.setdefault(peer_id, {"peer_id": peer_id, "color": color})
                        pinfo["display_name"] = req_name
                        pinfo["machine_name"] = req_machine
                        expected_rtok = self._approved_machines.get(
                            f"{peer_ip}|{req_machine.lower()}", ""
                        )
                        tok_match = bool(
                            expected_rtok
                            and req_rtok
                            and secrets.compare_digest(req_rtok, expected_rtok)
                        )
                        auto_ok = (not self._require_approval) or (
                            tok_match and (not self._session_token or has_tok)
                        )
                        rev_now = self._revision
                        if auto_ok:
                            self._access_states[peer_id] = "approved"
                            need_fresh_snap = self._bytes_stale
                            peers_now = self._approved_peers_unlocked()
                        else:
                            self._access_states[peer_id] = "pending"
                            acc_req = AccessRequest(
                                peer_id=peer_id,
                                display_name=req_name,
                                machine_name=req_machine,
                                peer_ip=peer_ip,
                                has_share_token=has_tok,
                                via_udp=not has_tok,
                                requested_ts=time.time(),
                            )
                            self._pending_requests[peer_id] = acc_req
                    if auto_ok:
                        dec_payload = {
                            "type": "access_decision",
                            "decision": "approve",
                            "revision": rev_now,
                            "peers": peers_now,
                            "host_name": self._host_name,
                            "session_id": self._session_id,
                        }
                        if need_fresh_snap:
                            self.host_events.put(
                                {
                                    "type": "_hub_send_fresh_snapshot",
                                    "peer_id": peer_id,
                                    "revision": rev_now,
                                    "also_send_approve": dec_payload,
                                    "approve_peers": peers_now,
                                }
                            )
                        else:
                            self._send_initial_snapshot(peer_id, conn, rev_now)
                            self._send_to(peer_id, conn, dec_payload)
                            self._broadcast({"type": "peers", "peers": peers_now}, only_approved=True)
                    else:
                        self._send_to(
                            peer_id,
                            conn,
                            {
                                "type": "access_pending",
                                "host_name": self._host_name,
                            },
                        )
                        self.host_events.put({"type": "_hub_access_request", "request": acc_req})
                    continue

                with self._lock:
                    cur_access = self._access_states.get(peer_id, "pending")
                    author_name = str(
                        msg.get("display_name")
                        or self._peers.get(peer_id, {}).get("display_name", peer_id)
                    )
                if cur_access != "approved":
                    self._send_to(
                        peer_id,
                        conn,
                        {
                            "type": "access_denied",
                            "reason": "Chưa được máy chủ cho phép cùng chỉnh sửa.",
                        },
                    )
                    continue

                if mtype == "cell_edit":
                    sheet = str(msg.get("sheet", "Sheet1"))
                    row = int(msg.get("row", 0))
                    col = int(msg.get("col", 0))
                    new_input = str(msg.get("input", ""))
                    base_rev = int(msg.get("base_rev", 0))
                    op_id = str(msg.get("op_id") or "")
                    key = (sheet.lower(), row, col)
                    with self._lock:
                        prev_cell_rev = self._cell_revs.get(key, 0)
                        prev_val, prev_peer = self._cell_inputs.get(key, ("", ""))
                        prev_author_name = str(
                            self._peers.get(prev_peer, {}).get("display_name")
                            or prev_peer
                            or "Collaborator"
                        )
                        is_conflict = (
                            prev_cell_rev > base_rev
                            and prev_peer != peer_id
                            and prev_val != new_input
                        )
                        self._revision += 1
                        new_rev = self._revision
                        self._bytes_stale = True
                        self._bytes_gen += 1
                        self._cell_revs[key] = new_rev
                        self._cell_inputs[key] = (new_input, peer_id)
                    if is_conflict:
                        self._send_to(
                            peer_id,
                            conn,
                            {
                                "type": "conflict",
                                "op_id": op_id,
                                "sheet": sheet,
                                "row": row,
                                "col": col,
                                "local_input": new_input,
                                "remote_input": prev_val,
                                "remote_author": prev_author_name,
                                "remote_rev": new_rev,
                            },
                        )
                    self._broadcast(
                        {
                            "type": "cell_commit",
                            "op_id": op_id,
                            "peer_id": peer_id,
                            "display_name": author_name,
                            "sheet": sheet,
                            "row": row,
                            "col": col,
                            "input": new_input,
                            "revision": new_rev,
                        },
                        exclude_peer=peer_id,
                        only_approved=True,
                    )
                    self._send_to(
                        peer_id,
                        conn,
                        {
                            "type": "cell_ack",
                            "op_id": op_id,
                            "revision": new_rev,
                        },
                    )
                elif mtype == "sheet_op":
                    op = str(msg.get("op", ""))
                    op_id = str(msg.get("op_id") or "")
                    with self._lock:
                        if op == "add":
                            sh_name = str(msg.get("sheet", ""))
                            idx_val = msg.get("index")
                            if sh_name and not any(s.lower() == sh_name.lower() for s in self._sheets):
                                if isinstance(idx_val, int) and 0 <= idx_val <= len(self._sheets):
                                    self._sheets.insert(idx_val, sh_name)
                                else:
                                    self._sheets.append(sh_name)
                        elif op == "rename":
                            old_n = str(msg.get("old_name", ""))
                            new_n = str(msg.get("new_name", ""))
                            if old_n and new_n:
                                old_low = old_n.lower()
                                new_low = new_n.lower()
                                self._sheets = [
                                    new_n if s.lower() == old_low else s for s in self._sheets
                                ]
                                self._cell_inputs = {
                                    ((new_low if k[0] == old_low else k[0]), k[1], k[2]): v
                                    for k, v in self._cell_inputs.items()
                                }
                                self._cell_revs = {
                                    ((new_low if k[0] == old_low else k[0]), k[1], k[2]): v
                                    for k, v in self._cell_revs.items()
                                }
                        elif op == "delete":
                            sh_name = str(msg.get("sheet", ""))
                            sh_low = sh_name.lower()
                            self._sheets = [s for s in self._sheets if s.lower() != sh_low]
                            self._cell_inputs = {
                                k: v for k, v in self._cell_inputs.items() if k[0] != sh_low
                            }
                            self._cell_revs = {
                                k: v for k, v in self._cell_revs.items() if k[0] != sh_low
                            }
                        elif op == "reorder":
                            order = [str(s) for s in (msg.get("order") or []) if str(s)]
                            if order:
                                self._sheets = order
                        self._revision += 1
                        new_rev = self._revision
                        self._bytes_stale = True
                        self._bytes_gen += 1
                        sheets_now = list(self._sheets)
                    self._broadcast(
                        {
                            "type": "sheet_commit",
                            "op_id": op_id,
                            "op": op,
                            "peer_id": peer_id,
                            "sheet": msg.get("sheet", ""),
                            "old_name": msg.get("old_name", ""),
                            "new_name": msg.get("new_name", ""),
                            "index": msg.get("index"),
                            "order": sheets_now,
                            "sheets": sheets_now,
                            "revision": new_rev,
                        },
                        exclude_peer=peer_id,
                        only_approved=True,
                    )
                    self._send_to(
                        peer_id,
                        conn,
                        {
                            "type": "sheet_ack",
                            "op_id": op_id,
                            "revision": new_rev,
                        },
                    )
                elif mtype in (
                    "style_batch",
                    "merge_batch",
                    "dim_batch",
                    "comment_batch",
                    "hyperlink_batch",
                    "resync_snapshot",
                ):
                    op_id = str(msg.get("op_id") or "")
                    with self._lock:
                        self._revision += 1
                        new_rev = self._revision
                        self._bytes_stale = True
                        self._bytes_gen += 1
                        if mtype == "resync_snapshot":
                            self._cell_inputs.clear()
                            self._cell_revs.clear()
                            if isinstance(msg.get("sheets"), list):
                                self._sheets = [str(s) for s in msg["sheets"] if str(s)]
                    fwd = dict(msg)
                    fwd["peer_id"] = peer_id
                    fwd["display_name"] = author_name
                    fwd["revision"] = new_rev
                    self._broadcast(fwd, exclude_peer=peer_id, only_approved=True)
                    self._send_to(
                        peer_id,
                        conn,
                        {"type": "batch_ack", "op_id": op_id, "revision": new_rev},
                    )
                elif mtype == "encryption_state":
                    with self._lock:
                        self._bytes_stale = True
                        self._bytes_gen += 1
                    enc_flag = bool(msg.get("encrypted", False))
                    fwd_enc: dict[str, Any] = {
                        "type": "encryption_state",
                        "encrypted": enc_flag,
                        "password": (
                            str(msg["password"])
                            if (self._tls and enc_flag and msg.get("password"))
                            else None
                        ),
                        "peer_id": peer_id,
                    }
                    self._broadcast(fwd_enc, exclude_peer=peer_id, only_approved=True)
                elif mtype == "save_request":
                    self.host_events.put(
                        {
                            "type": "_hub_save_request",
                            "peer_id": peer_id,
                            "display_name": author_name,
                        }
                    )
        except (ConnectionError, OSError, ValueError):
            pass
        finally:
            with self._lock:
                self._clients.pop(peer_id, None)
                self._send_locks.pop(peer_id, None)
                was_approved = self._access_states.pop(peer_id, None) == "approved"
                removed_req = self._pending_requests.pop(peer_id, None)
                removed = self._peers.pop(peer_id, None)
                peers_left = self._approved_peers_unlocked()
            if removed_req is not None:
                self.host_events.put({"type": "_hub_request_cancelled", "peer_id": peer_id})
            with suppress(OSError):
                conn.shutdown(socket.SHUT_RDWR)
            with suppress(OSError):
                conn.close()
            if removed is not None and was_approved:
                self._broadcast({"type": "peers", "peers": peers_left}, only_approved=True)


class CoAuthorClient:
    """Thread-safe RFC 6455 WebSocket client queuing inbound JSON frames."""

    def __init__(
        self,
        url: str,
        display_name: str = "Collaborator",
        *,
        tls_cafile: str | None = None,
        tls_allow_self_signed: bool = True,
        tls_cert_sha256: str | None = None,
        machine_name: str | None = None,
    ) -> None:
        self._url = url
        self._display_name = display_name
        self._machine_name = machine_name or socket.gethostname()
        self._tls_cafile = tls_cafile
        self._tls_allow_self_signed = bool(tls_allow_self_signed)
        self._tls_cert_sha256 = str(tls_cert_sha256 or "").strip().lower()
        self._sock: socket.socket | None = None
        self._send_lock = threading.Lock()
        self._stop_evt = threading.Event()
        self._reader_thread: threading.Thread | None = None
        self._rx_buf: bytearray = bytearray()
        self.inbound: queue.Queue[dict[str, Any]] = queue.Queue()
        self.peer_id: str = ""
        self.color: str = _PEER_PALETTE[0]
        self.revision: int = 0
        self.connected: bool = False

    @_gc_paused()
    def connect(
        self,
        *,
        sheet: str = "Sheet1",
        timeout: float = 3.0,
        session_token: str | None = None,
        reconnect_token: str | None = None,
        request_approval: bool = False,
        host_secret: str | None = None,
    ) -> None:
        parsed = urlparse(self._url)
        host = parsed.hostname or "127.0.0.1"
        port = parsed.port or (443 if parsed.scheme == "wss" else 80)
        path = parsed.path or "/collab"
        sock: socket.socket = socket.create_connection((host, port), timeout=timeout)
        try:
            sock.settimeout(timeout)
            if parsed.scheme.lower() == "wss":
                if self._tls_cafile or not self._tls_allow_self_signed:
                    ctx = ssl.create_default_context(
                        ssl.Purpose.SERVER_AUTH, cafile=self._tls_cafile
                    )
                else:
                    ctx = ssl._create_unverified_context()
                sock = ctx.wrap_socket(sock, server_hostname=host)
                if self._tls_cert_sha256:
                    der = sock.getpeercert(binary_form=True)
                    actual_fp = hashlib.sha256(der).hexdigest().lower() if der else ""
                    if not actual_fp or not secrets.compare_digest(actual_fp, self._tls_cert_sha256):
                        raise ssl.SSLCertVerificationError(
                            "LAN server TLS certificate fingerprint mismatch"
                        )
            ws_key = base64.b64encode(os.urandom(16)).decode("ascii")
            req = (
                f"GET {path} HTTP/1.1\r\n"
                f"Host: {host}:{port}\r\n"
                "Upgrade: websocket\r\n"
                "Connection: Upgrade\r\n"
                f"Sec-WebSocket-Key: {ws_key}\r\n"
                "Sec-WebSocket-Version: 13\r\n\r\n"
            ).encode("ascii")
            sock.sendall(req)
            req_line, headers, rx_buf = _read_http_headers(sock)
            if "101" not in req_line:
                raise ConnectionError(f"WebSocket handshake failed: {req_line}")
            expected_accept = base64.b64encode(
                hashlib.sha1((ws_key + _WS_GUID).encode("ascii")).digest()
            ).decode("ascii")
            if headers.get("sec-websocket-accept", "") != expected_accept:
                raise ConnectionError("Invalid Sec-WebSocket-Accept header")
        except Exception:
            with suppress(OSError):
                sock.shutdown(socket.SHUT_RDWR)
            with suppress(OSError):
                sock.close()
            raise
        sock.settimeout(None)
        self._rx_buf = rx_buf
        self._sock = sock
        self.connected = True
        self._stop_evt.clear()
        self._reader_thread = threading.Thread(
            target=self._read_loop,
            name="hms-collab-client",
            daemon=True,
        )
        self._reader_thread.start()
        self.send_json(
            {
                "type": "hello",
                "display_name": self._display_name,
                "machine_name": self._machine_name,
                "sheet": sheet,
            }
        )
        if request_approval or host_secret or session_token or reconnect_token:
            payload: dict[str, Any] = {
                "type": "access_request",
                "display_name": self._display_name,
                "machine_name": self._machine_name,
            }
            if session_token:
                payload["session_token"] = session_token
            if reconnect_token:
                payload["reconnect_token"] = reconnect_token
            if host_secret:
                payload["_host_secret"] = host_secret
            self.send_json(payload)

    def send_json(self, msg: dict[str, Any]) -> None:
        frame = encode_ws_frame(
            json.dumps(msg, separators=(",", ":")).encode("utf-8"),
            opcode=0x1,
            mask=True,
        )
        with self._send_lock:
            sock = self._sock
            if sock is None or not self.connected:
                return
            try:
                sock.sendall(frame)
            except OSError:
                self.connected = False

    def close(self) -> None:
        self._stop_evt.set()
        self.connected = False
        if self._sock is not None:
            with self._send_lock:
                with suppress(OSError):
                    self._sock.sendall(encode_ws_frame(b"", opcode=0x8, mask=True))
                with suppress(OSError):
                    self._sock.shutdown(socket.SHUT_RDWR)
                with suppress(OSError):
                    self._sock.close()
            self._sock = None
        if self._reader_thread is not None and self._reader_thread.is_alive():
            self._reader_thread.join(timeout=1.0)
        self._reader_thread = None

    def _read_loop(self) -> None:
        assert self._sock is not None
        while not self._stop_evt.is_set():
            try:
                opcode, data = read_ws_frame(self._sock, self._rx_buf)
            except (ConnectionError, OSError, ValueError):
                break
            if opcode == 0x8:
                break
            if opcode == 0x9:
                try:
                    with self._send_lock:
                        self._sock.sendall(encode_ws_frame(data, opcode=0xA, mask=True))
                except OSError:
                    break
                continue
            if opcode != 0x1:
                continue
            try:
                msg = json.loads(data.decode("utf-8"))
            except ValueError:
                continue
            mtype = msg.get("type")
            if mtype == "welcome":
                self.peer_id = str(msg.get("peer_id", ""))
                self.color = str(msg.get("color", self.color))
                self.revision = int(msg.get("revision", 0))
            elif mtype in (
                "cell_ack",
                "cell_commit",
                "sheet_ack",
                "sheet_commit",
                "batch_ack",
                "style_batch",
                "merge_batch",
                "dim_batch",
                "comment_batch",
                "hyperlink_batch",
                "snapshot",
                "snapshot_xlsx",
                "resync_snapshot",
                "access_decision",
                "save_committed",
            ):
                if "revision" in msg:
                    self.revision = max(self.revision, int(msg["revision"]))
            self.inbound.put(msg)
        self.connected = False
        self.inbound.put({"type": "disconnected"})


class CoAuthorController(QObject):
    """Qt UI-thread coordinator syncing ``WorkbookBridge`` edits, peer cursors, and LAN locks."""

    session_changed = Signal()
    peers_changed = Signal(list)
    conflict_detected = Signal(object)
    status_message = Signal(str)
    access_requested = Signal(object)
    access_decision_received = Signal(str, str)
    host_save_requested = Signal(str, str)
    save_committed = Signal(str, str, int)
    save_failed_received = Signal(str)
    host_closing_received = Signal(bool, str)
    encryption_sync_received = Signal(bool)

    def __init__(self, bridge: Any, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._hub: CoAuthorHub | None = None
        self._client: CoAuthorClient | None = None
        self._peers: list[dict[str, Any]] = []
        self._conflicts: list[CollabConflict] = []
        self._conflict_mode: str = "last_writer_wins"
        self._suppress_outbound: bool = False
        self._last_single_commit: tuple[str, int, int] | None = None
        self._skip_next_cells_changed_sheet: str | None = None
        self._snapshot_lock = threading.Lock()
        self._cached_sheets: list[str] = []
        self._cached_cells_map: dict[tuple[str, int, int], tuple[str, str]] = {}
        self._cached_comments: dict[str, dict[tuple[int, int], dict[str, Any]]] = {}
        self._cached_hyperlinks: dict[str, dict[tuple[int, int], dict[str, Any]]] = {}
        self._cached_xlsx_bytes: bytes | None = None
        self._bytes_stale: bool = False

        self._access_state: str = "disconnected"
        self._shared_file_path: str | None = None
        self._lock_host_id: str | None = None
        self._session_token: str | None = None
        self._host_display_name: str = ""
        self._remote_file_encrypted: bool = bool(getattr(bridge, "has_encryption_password", False))
        self._remembered_reconnect_tokens: dict[str, str] = {}
        self._last_saved_rev: int = 0
        self._pending_access_requests: list[AccessRequest] = []
        self._last_structural_fp: Any = self._capture_structural_fingerprint()

        self._poll_timer = QTimer(self)
        self._poll_timer.setInterval(25)
        self._poll_timer.timeout.connect(self.pump_messages)

        self._heartbeat_timer = QTimer(self)
        self._heartbeat_timer.setInterval(int(LOCK_HEARTBEAT_INTERVAL_SEC * 1000))
        self._heartbeat_timer.timeout.connect(self._on_heartbeat_tick)

        self._resync_timer = QTimer(self)
        self._resync_timer.setSingleShot(True)
        self._resync_timer.setInterval(80)
        self._resync_timer.timeout.connect(self._emit_full_resync)
        self._resync_pending: bool = False

        self._bridge.cell_committed.connect(self._on_bridge_cell_committed)
        self._bridge.range_committed.connect(self._on_bridge_range_committed)
        self._bridge.cells_changed.connect(self._on_bridge_cells_changed)
        self._bridge.sheet_renamed.connect(self._on_bridge_sheet_renamed)
        self._bridge.sheets_modified.connect(self._on_bridge_sheets_modified)
        self._bridge.selection_changed.connect(self._on_bridge_selection_changed)
        self._bridge.style_range_applied.connect(self._on_bridge_style_range_applied)
        self._bridge.merge_op_applied.connect(self._on_bridge_merge_op_applied)
        self._bridge.axis_dimension_applied.connect(self._on_bridge_axis_dimension_applied)
        self._bridge.comments_changed.connect(self._on_bridge_comments_changed)
        self._bridge.hyperlinks_changed.connect(self._on_bridge_hyperlinks_changed)
        self._bridge.outline_changed.connect(self._on_bridge_outline_structural)
        if hasattr(self._bridge, "history_reverted"):
            self._bridge.history_reverted.connect(self._on_bridge_history_reverted)
        if hasattr(self._bridge, "encryption_changed"):
            self._bridge.encryption_changed.connect(self._on_bridge_encryption_changed)
        for sig_name in (
            "tables_changed",
            "filters_changed",
            "cf_rules_changed",
            "validation_changed",
            "charts_changed",
            "pivots_changed",
            "sparklines_changed",
            "drawings_changed",
            "defined_names_changed",
            "freeze_panes_changed",
            "split_panes_changed",
            "protection_changed",
            "page_setup_changed",
            "ink_changed",
        ):
            sig = getattr(self._bridge, sig_name, None)
            if sig is not None:
                sig.connect(self._on_bridge_rich_structural)

    @property
    def hub(self) -> CoAuthorHub | None:
        return self._hub

    @property
    def client(self) -> CoAuthorClient | None:
        return self._client

    @property
    def is_hosting(self) -> bool:
        return self._hub is not None

    @property
    def is_connected(self) -> bool:
        return self._client is not None and self._client.connected

    @property
    def is_approved(self) -> bool:
        return self.is_connected and self._access_state == "approved"

    @property
    def is_pending_approval(self) -> bool:
        return not self.is_hosting and self.is_connected and self._access_state == "pending"

    @property
    def is_guest_connected(self) -> bool:
        return self.is_approved and not self.is_hosting

    @property
    def access_state(self) -> str:
        return self._access_state

    @property
    def shared_file_path(self) -> str | None:
        return self._shared_file_path

    @property
    def host_display_name(self) -> str:
        return self._host_display_name

    @property
    def is_remote_encrypted(self) -> bool:
        return bool(self._remote_file_encrypted or getattr(self._bridge, "has_encryption_password", False))

    @property
    def session_token(self) -> str | None:
        return self._session_token

    @property
    def pending_access_requests(self) -> list[AccessRequest]:
        return list(self._pending_access_requests)

    @property
    def session_url(self) -> str:
        if self._hub is not None:
            return self._hub.url
        if self._client is not None:
            return self._client._url
        return ""

    @property
    def lan_urls(self) -> list[str]:
        if self._hub is not None:
            return self._hub.lan_urls()
        if self._client is not None:
            return [self._client._url]
        return []

    @property
    def remote_peers(self) -> list[dict[str, Any]]:
        self_id = self._client.peer_id if self._client is not None else ""
        return [p for p in self._peers if p.get("peer_id") != self_id]

    @property
    def all_peers(self) -> list[dict[str, Any]]:
        return list(self._peers)

    @property
    def conflicts(self) -> list[CollabConflict]:
        return list(self._conflicts)

    @property
    def conflict_mode(self) -> str:
        return self._conflict_mode

    def set_conflict_mode(self, mode: str) -> None:
        self._conflict_mode = "manual" if str(mode).strip().lower() == "manual" else "last_writer_wins"

    def _capture_structural_fingerprint(self) -> Any:
        """Return a value that changes whenever non-cell workbook content changes."""
        br = self._bridge
        try:
            return repr(br.list_defined_names()), tuple(
                (
                    sh,
                    repr(br.list_tables(sh)),
                    repr(br.list_cf_rules(sh)),
                    repr(br.list_validations(sh)),
                    repr(br.list_charts(sh)),
                    repr(br.list_pivot_tables(sh)),
                    repr(br.list_drawings(sh)),
                    repr(br.list_sparkline_groups(sh)),
                    repr(br.get_auto_filter_info(sheet=sh)),
                    br.get_freeze_panes(sh),
                    br.get_split_panes(sh),
                    br.get_tab_color(sh),
                    repr(br.get_protection_status(sh)),
                    repr(br.get_page_setup(sh)),
                    repr(br.list_ink_strokes(sh)),
                )
                for sh in br.sheet_names()
            )
        except Exception:
            # A fresh object never equals the previous one, so peers get a full resync
            _LOG.exception("Could not read workbook structure for co-editing")
            return object()

    def _capture_snapshot(self) -> dict[str, Any]:
        cells: list[dict[str, Any]] = []
        sheets = list(self._bridge.sheet_names())
        for sh in sheets:
            bounds = self._bridge.used_range(sh)
            if bounds is None:
                continue
            (r0, c0), (r1, c1) = bounds
            for r, c, _disp, _num in self._bridge.iter_non_empty_cells(r0, c0, r1, c1, sheet=sh):
                raw = self._bridge.get_cell_raw_input(r, c, sheet=sh)
                if raw is not None:
                    cells.append({"sheet": sh, "row": int(r), "col": int(c), "input": raw})
        return {"sheets": sheets, "cells": cells}

    def _get_encryption_pair(self) -> tuple[bool, str | None]:
        try:
            has_pw = bool(getattr(self._bridge, "has_encryption_password", False))
            pw = getattr(self._bridge, "_encryption_password", None)
            if has_pw:
                return True, str(pw) if pw else None
            path = getattr(self._bridge, "current_file_path", None)
            if path and hasattr(self._bridge, "looks_encrypted_file") and self._bridge.looks_encrypted_file(path):
                return True, str(pw) if pw else None
        except Exception:
            pass
        return bool(self._remote_file_encrypted), None

    def _mark_bytes_dirty(self) -> None:
        self._bytes_stale = True
        if self._hub is not None:
            self._hub.mark_bytes_stale()

    def _refresh_cached_bytes(self) -> bytes | None:
        gen_before = self._hub.bytes_gen if self._hub is not None else None
        try:
            raw = self._bridge.save_xlsx_bytes(password=None)
        except Exception:
            raw = None
        with self._snapshot_lock:
            self._cached_xlsx_bytes = raw
        valid_raw = bool(raw and 0 < len(raw) <= _MAX_SNAPSHOT_XLSX_RAW_BYTES)
        if valid_raw and (gen_before is None or self._hub is None or self._hub.bytes_gen == gen_before):
            self._bytes_stale = False
            if self._hub is not None:
                self._hub.clear_bytes_stale(gen_before)
        return raw

    def _get_cached_bytes(self) -> bytes | None:
        with self._snapshot_lock:
            return self._cached_xlsx_bytes

    def _refresh_comment_and_link_caches(self, sheets: list[str]) -> None:
        new_comments: dict[str, dict[tuple[int, int], dict[str, Any]]] = {}
        new_links: dict[str, dict[tuple[int, int], dict[str, Any]]] = {}
        for sh in sheets:
            key_sh = sh.lower()
            try:
                new_comments[key_sh] = {
                    (int(cm["row"]), int(cm["col"])): {
                        "row": int(cm["row"]),
                        "col": int(cm["col"]),
                        "text": str(cm.get("text", "")),
                        "author": cm.get("author"),
                    }
                    for cm in self._bridge.list_comments(sh)
                }
            except Exception:
                new_comments[key_sh] = {}
            try:
                new_links[key_sh] = {
                    (int(hl["row"]), int(hl["col"])): {
                        "row": int(hl["row"]),
                        "col": int(hl["col"]),
                        "target": hl.get("target"),
                        "location": hl.get("location"),
                        "display": hl.get("display"),
                        "tooltip": hl.get("tooltip"),
                    }
                    for hl in self._bridge.list_cell_hyperlinks(sh)
                }
            except Exception:
                new_links[key_sh] = {}
        with self._snapshot_lock:
            self._cached_comments = new_comments
            self._cached_hyperlinks = new_links

    def _refresh_cached_snapshot(self, *, refresh_bytes: bool = False) -> dict[str, Any]:
        snap = self._capture_snapshot()
        new_map: dict[tuple[str, int, int], tuple[str, str]] = {}
        for c in snap.get("cells", []):
            sh = str(c["sheet"])
            new_map[(sh.lower(), int(c["row"]), int(c["col"]))] = (sh, str(c["input"]))
        sheets_list = list(snap.get("sheets", []))
        with self._snapshot_lock:
            self._cached_sheets = sheets_list
            self._cached_cells_map = new_map
        self._refresh_comment_and_link_caches(sheets_list)
        if refresh_bytes:
            self._refresh_cached_bytes()
        self._last_structural_fp = self._capture_structural_fingerprint()
        return snap

    def _get_cached_snapshot(self) -> dict[str, Any]:
        with self._snapshot_lock:
            return {
                "sheets": list(self._cached_sheets),
                "cells": [
                    {"sheet": sh, "row": k[1], "col": k[2], "input": val}
                    for k, (sh, val) in self._cached_cells_map.items()
                ],
            }

    def _upsert_cached_cell(self, sheet: str, row: int, col: int, raw_input: str) -> None:
        sh = str(sheet)
        key = (sh.lower(), int(row), int(col))
        with self._snapshot_lock:
            if sh not in self._cached_sheets:
                self._cached_sheets = list(self._bridge.sheet_names())
            if raw_input == "":
                self._cached_cells_map.pop(key, None)
            else:
                self._cached_cells_map[key] = (sh, str(raw_input))

    @_gc_paused()
    def start_host(
        self,
        *,
        host: str = "127.0.0.1",
        port: int = 0,
        display_name: str = "Host",
        tls: bool = False,
        certfile: str | None = None,
        keyfile: str | None = None,
        require_approval: bool = False,
        session_token: str | None = None,
        restrict_to_share_peers: bool = False,
        shared_file_path: str | Path | None = None,
        udp_announce: bool = False,
        udp_discovery_port: int = LAN_DISCOVERY_PORT,
    ) -> str:
        """Start hosting a WebSocket Co-Authoring session (optionally backed by a shared file lock)."""
        self.disconnect_session()
        self._refresh_cached_snapshot(refresh_bytes=True)
        fname = Path(shared_file_path).name if shared_file_path else "Book1"
        hub = CoAuthorHub(
            host=host,
            port=port,
            snapshot_provider=self._get_cached_snapshot,
            bytes_snapshot_provider=self._get_cached_bytes,
            tls=tls,
            certfile=certfile,
            keyfile=keyfile,
            require_approval=require_approval,
            session_token=session_token,
            restrict_to_share_peers=restrict_to_share_peers,
            file_name=fname,
            host_name=display_name,
            udp_announce=udp_announce,
            udp_discovery_port=udp_discovery_port,
            encryption_provider=self._get_encryption_pair,
        )
        url = hub.start()
        self._hub = hub
        self._host_display_name = display_name
        self._session_token = session_token
        self._remote_file_encrypted = bool(getattr(self._bridge, "has_encryption_password", False))

        if shared_file_path:
            sp = str(shared_file_path)
            host_id = str(uuid.uuid4())
            try:
                mtime = Path(sp).stat().st_mtime
            except OSError:
                mtime = 0.0
            lock = LanHostLock(
                file_name=Path(sp).name,
                canonical_path=canonical_path_key(sp),
                host_id=host_id,
                host_name=display_name,
                machine_name=socket.gethostname(),
                lan_ips=detect_lan_ipv4_addresses() or ["127.0.0.1"],
                urls=hub.lan_urls(),
                port=hub.port,
                tls=tls,
                session_token=session_token or "",
                created_ts=time.time(),
                heartbeat_ts=time.time(),
                file_mtime=mtime,
                saved_rev=0,
                peer_count=1,
                allow_coedit=True,
                require_approval=require_approval,
                cert_sha256=hub.cert_sha256,
            )
            claimed, _owner = claim_sidecar_lock(sp, lock, probe_port=True)
            if claimed:
                self._shared_file_path = sp
                self._lock_host_id = host_id
                self._heartbeat_timer.start()
            else:
                # Lost race when starting lock -> clean up hub so caller can fall back safely
                self._hub = None
                hub.stop()
                raise RuntimeError("Another PC already holds the active Host lock for this file.")

        client = CoAuthorClient(
            hub.local_url,
            display_name=display_name,
            tls_cafile=certfile,
            tls_allow_self_signed=(certfile is None),
            tls_cert_sha256=hub.cert_sha256 or None,
        )
        self._access_state = "approved"
        client.connect(
            sheet=self._bridge.active_sheet(),
            host_secret=hub.internal_host_secret,
        )
        self._client = client
        self._poll_timer.start()
        self.pump_messages()
        self.session_changed.emit()
        self.status_message.emit(f"Co-Authoring session started at {url}")
        return url

    def start_lan_file_host(
        self,
        file_path: str | Path,
        *,
        display_name: str | None = None,
        tls: bool = True,
        require_approval: bool = True,
        port: int = 0,
        udp_announce: bool = True,
        udp_discovery_port: int = LAN_DISCOVERY_PORT,
    ) -> str:
        """Start a LAN Co-Authoring server bound on ``0.0.0.0`` with sidecar lock protection."""
        tok = generate_session_token()
        who = (display_name or "").strip() or os.environ.get("USERNAME") or socket.gethostname()
        return self.start_host(
            host="0.0.0.0",
            port=port,
            display_name=who,
            tls=tls,
            require_approval=require_approval,
            session_token=tok,
            shared_file_path=file_path,
            udp_announce=udp_announce,
            udp_discovery_port=udp_discovery_port,
        )

    def join_session(
        self,
        url: str,
        *,
        display_name: str = "Guest",
        tls_cafile: str | None = None,
        tls_allow_self_signed: bool = True,
        tls_cert_sha256: str | None = None,
        session_token: str | None = None,
        reconnect_token: str | None = None,
        request_approval: bool = False,
        shared_file_path: str | Path | None = None,
        host_name: str = "",
    ) -> None:
        """Connect to a Host session (pre-approved or awaiting approval when ``request_approval=True``)."""
        clean_url = url.strip()
        self.disconnect_session()
        self._refresh_cached_snapshot()
        self._shared_file_path = str(shared_file_path) if shared_file_path else None
        self._session_token = session_token
        self._host_display_name = host_name
        self._access_state = "pending" if request_approval else "approved"
        if request_approval:
            self._bridge.set_read_only(
                True,
                f"Đang chờ Máy chủ '{host_name or 'Host'}' xác nhận quyền cùng chỉnh sửa...",
            )
        stored_rtok = reconnect_token or self._remembered_reconnect_tokens.get(clean_url)
        client = CoAuthorClient(
            clean_url,
            display_name=display_name,
            tls_cafile=tls_cafile,
            tls_allow_self_signed=tls_allow_self_signed,
            tls_cert_sha256=tls_cert_sha256,
        )
        try:
            client.connect(
                sheet=self._bridge.active_sheet(),
                session_token=session_token,
                reconnect_token=stored_rtok,
                request_approval=request_approval,
            )
        except Exception:
            self._access_state = "disconnected"
            self._shared_file_path = None
            raise
        self._client = client
        self._poll_timer.start()
        self.pump_messages()
        self.session_changed.emit()
        if request_approval:
            self.status_message.emit(f"Đang chờ máy chủ xác nhận quyền chỉnh sửa ({clean_url})...")
        else:
            self.status_message.emit(f"Joined Co-Authoring session at {clean_url}")

    def respond_access_request(
        self,
        peer_id: str,
        decision: str,
        *,
        remember_machine: bool = False,
        reason: str = "",
    ) -> bool:
        """Approve, downgrade to read-only, or deny a remote Co-Edit request from Host."""
        if self._hub is None:
            return False
        norm = str(decision or "deny").strip().lower()
        if norm == "read_only":
            norm = "readonly"
        self._pending_access_requests = [
            r for r in self._pending_access_requests if r.peer_id != peer_id
        ]
        expected_gen = self._hub.bytes_gen
        if norm == "approve":
            self._refresh_cached_snapshot(refresh_bytes=True)
        ok = self._hub.respond_access_request(
            peer_id,
            norm,
            remember_machine=remember_machine,
            reason=reason,
            expected_gen=expected_gen,
        )
        self.session_changed.emit()
        return ok

    def request_remote_save(self) -> bool:
        """Send a coordinated Ctrl+S save request to Host."""
        if self._client is None or not self._client.connected or not self.is_approved:
            return False
        if self._resync_pending:
            self._resync_timer.stop()
            self._emit_full_resync()
        self._client.send_json(
            {
                "type": "save_request",
                "display_name": self._client._display_name,
            }
        )
        return True

    def notify_host_saved(self, saved_by: str | None = None) -> None:
        """Refresh sidecar metadata and broadcast save confirmation to all peers."""
        if self._hub is None:
            return
        who = saved_by or self._host_display_name or "Host"
        rev = self._hub.revision
        self._last_saved_rev = rev
        ts_str = datetime.now().strftime("%H:%M:%S")
        if self._shared_file_path and self._lock_host_id:
            try:
                mtime = Path(self._shared_file_path).stat().st_mtime
            except OSError:
                mtime = time.time()
            with suppress(OSError):
                refresh_sidecar_heartbeat(
                    self._shared_file_path,
                    self._lock_host_id,
                    peer_count=max(1, len(self._peers)),
                    saved_rev=rev,
                    file_mtime=mtime,
                )
        self._hub.broadcast_save_committed(who, ts_str, rev)
        self.save_committed.emit(who, ts_str, rev)

    def notify_host_save_failed(self, peer_id: str, reason: str) -> None:
        if self._hub is not None and peer_id:
            self._hub.notify_host_save_failed(peer_id, reason)

    def disconnect_session(self, *, announce_close: bool = False, saved: bool = True) -> None:
        self._poll_timer.stop()
        self._heartbeat_timer.stop()
        self._resync_timer.stop()
        self._resync_pending = False
        if self._hub is not None and announce_close:
            self._hub.notify_host_closing(saved=saved)
        if self._client is not None:
            self._client.close()
            self._client = None
        if self._hub is not None:
            self._hub.stop(announce_close=False)
            self._hub = None
        if self._shared_file_path and self._lock_host_id:
            release_sidecar_lock(self._shared_file_path, self._lock_host_id)
        self._shared_file_path = None
        self._lock_host_id = None
        self._session_token = None
        self._host_display_name = ""
        self._remote_file_encrypted = bool(getattr(self._bridge, "has_encryption_password", False))
        self._access_state = "disconnected"
        self._peers.clear()
        self._conflicts.clear()
        self._pending_access_requests.clear()
        self.peers_changed.emit([])
        self.session_changed.emit()

    def _on_heartbeat_tick(self) -> None:
        if not self.is_hosting or not self._shared_file_path or not self._lock_host_id:
            return
        try:
            mtime = Path(self._shared_file_path).stat().st_mtime
        except OSError:
            mtime = None
        try:
            refresh_sidecar_heartbeat(
                self._shared_file_path,
                self._lock_host_id,
                peer_count=max(1, len(self._peers)),
                saved_rev=self._last_saved_rev,
                file_mtime=mtime,
                urls=self.lan_urls,
            )
        except OSError:
            pass

    def push_cell_edit(self, sheet: str, row: int, col: int, raw_input: str) -> None:
        if self._client is None or not self.is_approved or self._suppress_outbound:
            return
        self._mark_bytes_dirty()
        self._client.send_json(
            {
                "type": "cell_edit",
                "op_id": str(uuid.uuid4())[:8],
                "base_rev": self._client.revision,
                "sheet": sheet,
                "row": int(row),
                "col": int(col),
                "input": raw_input,
                "display_name": self._client._display_name,
            }
        )

    def resolve_conflict(self, conflict_id: str, *, keep_local: bool) -> bool:
        target = next((c for c in self._conflicts if c.conflict_id == conflict_id), None)
        if target is None:
            return False
        self._conflicts = [c for c in self._conflicts if c.conflict_id != conflict_id]
        chosen = target.local_input if keep_local else target.remote_input
        try:
            self._apply_remote_edit(target.sheet, target.row, target.col, chosen)
        except (ValueError, RuntimeError) as exc:
            self.status_message.emit(f"Co-Author conflict resolve failed: {exc}")
            return False
        self.push_cell_edit(target.sheet, target.row, target.col, chosen)
        return True

    def _on_bridge_cell_committed(self, sheet: str, row: int, col: int) -> None:
        if self._suppress_outbound or not self.is_approved:
            return
        sh = str(sheet)
        self._last_single_commit = (sh, int(row), int(col))
        self._skip_next_cells_changed_sheet = sh.lower()
        raw = self._bridge.get_cell_raw_input(int(row), int(col), sheet=sheet) or ""
        self._upsert_cached_cell(sheet, int(row), int(col), raw)
        self.push_cell_edit(sheet, int(row), int(col), raw)

    def _sync_sheet_diff(self, sheet: str) -> None:
        """Diff only ``sheet`` cells without overwriting ``_cached_sheets`` during undo/redo."""
        if self._suppress_outbound or not self.is_approved or self._resync_pending:
            return
        target_sheet = str(sheet)
        target_low = target_sheet.lower()
        cur_cells: dict[tuple[str, int, int], tuple[str, str]] = {}
        if target_sheet in self._bridge.sheet_names():
            bounds = self._bridge.used_range(target_sheet)
            if bounds is not None:
                (r0, c0), (r1, c1) = bounds
                for r, c, _disp, _num in self._bridge.iter_non_empty_cells(
                    r0, c0, r1, c1, sheet=target_sheet
                ):
                    raw = self._bridge.get_cell_raw_input(r, c, sheet=target_sheet)
                    if raw is not None:
                        cur_cells[(target_low, int(r), int(c))] = (target_sheet, str(raw))

        with self._snapshot_lock:
            old_for_sheet = {
                k: v[1] for k, v in self._cached_cells_map.items() if k[0] == target_low
            }
            for k in list(self._cached_cells_map.keys()):
                if k[0] == target_low:
                    del self._cached_cells_map[k]
            self._cached_cells_map.update(cur_cells)

        for key, (canon_sh, new_val) in cur_cells.items():
            if old_for_sheet.get(key) != new_val:
                self.push_cell_edit(canon_sh, key[1], key[2], new_val)
        for key in old_for_sheet:
            if key not in cur_cells:
                self.push_cell_edit(target_sheet, key[1], key[2], "")

    def _on_bridge_range_committed(self, sheet: str) -> None:
        if self._suppress_outbound or not self.is_approved:
            return
        if self._last_single_commit is not None and self._last_single_commit[0].lower() == str(sheet).lower():
            self._last_single_commit = None
            return
        self._last_single_commit = None
        self._skip_next_cells_changed_sheet = str(sheet).lower()
        self._sync_sheet_diff(sheet)

    def _on_bridge_cells_changed(self, sheet: str) -> None:
        if self._suppress_outbound or not self.is_approved:
            self._skip_next_cells_changed_sheet = None
            return
        if (
            self._skip_next_cells_changed_sheet is not None
            and self._skip_next_cells_changed_sheet == str(sheet).lower()
        ):
            self._skip_next_cells_changed_sheet = None
            return
        self._skip_next_cells_changed_sheet = None
        self._sync_sheet_diff(sheet)

    def _on_bridge_style_range_applied(self, sheet: str, ranges: list[Any], patch: Any) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None or self._resync_pending:
            return
        self._mark_bytes_dirty()
        payload = patch if isinstance(patch, str) else json.dumps(patch)
        self._client.send_json(
            {
                "type": "style_batch",
                "op_id": str(uuid.uuid4())[:8],
                "sheet": str(sheet),
                "ranges": [list(r) for r in ranges],
                "patch": payload,
            }
        )

    def _on_bridge_merge_op_applied(self, sheet: str, op: str, rect: tuple[int, ...]) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None or self._resync_pending:
            return
        self._mark_bytes_dirty()
        self._client.send_json(
            {
                "type": "merge_batch",
                "op_id": str(uuid.uuid4())[:8],
                "sheet": str(sheet),
                "op": str(op),
                "rect": [int(x) for x in rect],
            }
        )

    def _on_bridge_axis_dimension_applied(
        self, sheet: str, kind: str, start_idx: int, end_idx: int, val: Any
    ) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None or self._resync_pending:
            return
        self._mark_bytes_dirty()
        self._client.send_json(
            {
                "type": "dim_batch",
                "op_id": str(uuid.uuid4())[:8],
                "sheet": str(sheet),
                "kind": str(kind),
                "start": int(start_idx),
                "end": int(end_idx),
                "val": val,
            }
        )

    def _on_bridge_comments_changed(self, sheet: str) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None or self._resync_pending:
            return
        self._mark_bytes_dirty()
        sh = str(sheet)
        sh_low = sh.lower()
        cur_map = {
            (int(cm["row"]), int(cm["col"])): {
                "row": int(cm["row"]),
                "col": int(cm["col"]),
                "text": str(cm.get("text", "")),
                "author": cm.get("author"),
            }
            for cm in self._bridge.list_comments(sh)
        }
        with self._snapshot_lock:
            old_map = dict(self._cached_comments.get(sh_low, {}))
            self._cached_comments[sh_low] = cur_map
        ops: list[dict[str, Any]] = []
        for coord in old_map:
            if coord not in cur_map:
                ops.append({"op": "delete", "row": coord[0], "col": coord[1]})
        for coord, cm in cur_map.items():
            if old_map.get(coord) != cm:
                ops.append({"op": "upsert", **cm})
        if not ops:
            return
        self._client.send_json(
            {
                "type": "comment_batch",
                "op_id": str(uuid.uuid4())[:8],
                "sheet": sh,
                "ops": ops,
            }
        )

    def _on_bridge_hyperlinks_changed(self, sheet: str) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None or self._resync_pending:
            return
        self._mark_bytes_dirty()
        sh = str(sheet)
        sh_low = sh.lower()
        cur_map = {
            (int(hl["row"]), int(hl["col"])): {
                "row": int(hl["row"]),
                "col": int(hl["col"]),
                "target": hl.get("target"),
                "location": hl.get("location"),
                "display": hl.get("display"),
                "tooltip": hl.get("tooltip"),
            }
            for hl in self._bridge.list_cell_hyperlinks(sh)
        }
        with self._snapshot_lock:
            old_map = dict(self._cached_hyperlinks.get(sh_low, {}))
            self._cached_hyperlinks[sh_low] = cur_map
        ops: list[dict[str, Any]] = []
        for coord in old_map:
            if coord not in cur_map:
                ops.append({"op": "delete", "row": coord[0], "col": coord[1]})
        for coord, hl in cur_map.items():
            if old_map.get(coord) != hl:
                ops.append({"op": "upsert", **hl})
        if not ops:
            return
        self._client.send_json(
            {
                "type": "hyperlink_batch",
                "op_id": str(uuid.uuid4())[:8],
                "sheet": sh,
                "ops": ops,
            }
        )

    def _on_bridge_history_reverted(self) -> None:
        if self._suppress_outbound or not self.is_approved:
            return
        self._mark_bytes_dirty()
        self._schedule_full_resync()

    def _on_bridge_encryption_changed(self, password: Any) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None:
            return
        self._mark_bytes_dirty()
        enc_flag = bool(password)
        self._remote_file_encrypted = enc_flag
        self.encryption_sync_received.emit(enc_flag)
        if self._hub is not None:
            self._hub.broadcast_encryption_state(enc_flag, str(password) if password else None)
            self._schedule_full_resync()
        else:
            is_wss = urlparse(self._client._url).scheme.lower() == "wss"
            self._client.send_json(
                {
                    "type": "encryption_state",
                    "encrypted": enc_flag,
                    "password": str(password) if (is_wss and enc_flag and password) else None,
                }
            )
            self._schedule_full_resync()

    def _on_bridge_outline_structural(self, _sheet: str = "") -> None:
        if self._suppress_outbound or not self.is_approved:
            return
        self._schedule_full_resync()

    def _on_bridge_rich_structural(self, *_args: Any) -> None:
        if self._suppress_outbound or not self.is_approved:
            return
        fp = self._capture_structural_fingerprint()
        if fp != self._last_structural_fp:
            self._last_structural_fp = fp
            self._schedule_full_resync()

    def _schedule_full_resync(self) -> None:
        self._resync_pending = True
        self._resync_timer.start()

    def _emit_full_resync(self) -> None:
        self._resync_pending = False
        if self._suppress_outbound or not self.is_approved or self._client is None:
            return
        self._refresh_cached_snapshot(refresh_bytes=True)
        raw_xlsx = self._get_cached_bytes()
        if not raw_xlsx or len(raw_xlsx) > _MAX_SNAPSHOT_XLSX_RAW_BYTES:
            return
        enc_flag, enc_pw = self._get_encryption_pair()
        is_wss = urlparse(self._client._url).scheme.lower() == "wss"
        payload: dict[str, Any] = {
            "type": "resync_snapshot",
            "op_id": str(uuid.uuid4())[:8],
            "sheets": list(self._bridge.sheet_names()),
            "b64": base64.b64encode(raw_xlsx).decode("ascii"),
            "is_dirty": bool(self._bridge.is_dirty),
            "encrypted": bool(enc_flag),
            "password": str(enc_pw) if (is_wss and enc_flag and enc_pw) else None,
        }
        self._client.send_json(payload)

    def _on_bridge_sheet_renamed(self, old_name: str, new_name: str) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None:
            return
        old_low = str(old_name).lower()
        new_low = str(new_name).lower()
        with self._snapshot_lock:
            self._cached_sheets = [
                str(new_name) if s.lower() == old_low else s for s in self._cached_sheets
            ]
            self._cached_cells_map = {
                ((new_low if k[0] == old_low else k[0]), k[1], k[2]): (
                    str(new_name) if k[0] == old_low else v[0],
                    v[1],
                )
                for k, v in self._cached_cells_map.items()
            }
        self._client.send_json(
            {
                "type": "sheet_op",
                "op": "rename",
                "op_id": str(uuid.uuid4())[:8],
                "old_name": str(old_name),
                "new_name": str(new_name),
            }
        )

    def _on_bridge_sheets_modified(self) -> None:
        if self._suppress_outbound or not self.is_approved or self._client is None or self._resync_pending:
            return
        with self._snapshot_lock:
            old_sheets = list(self._cached_sheets)
        cur_sheets = list(self._bridge.sheet_names())
        if cur_sheets == old_sheets:
            return

        old_low_set = {s.lower() for s in old_sheets}
        cur_low_set = {s.lower() for s in cur_sheets}

        for old_sh in old_sheets:
            if old_sh.lower() not in cur_low_set:
                self._client.send_json(
                    {
                        "type": "sheet_op",
                        "op": "delete",
                        "op_id": str(uuid.uuid4())[:8],
                        "sheet": old_sh,
                    }
                )

        added_sheets: list[str] = []
        for idx, cur_sh in enumerate(cur_sheets):
            if cur_sh.lower() not in old_low_set:
                self._client.send_json(
                    {
                        "type": "sheet_op",
                        "op": "add",
                        "op_id": str(uuid.uuid4())[:8],
                        "sheet": cur_sh,
                        "index": idx,
                    }
                )
                added_sheets.append(cur_sh)

        remaining_old = [s for s in old_sheets if s.lower() in cur_low_set]
        if not added_sheets and len(cur_sheets) == len(old_sheets) and cur_sheets != old_sheets:
            self._client.send_json(
                {
                    "type": "sheet_op",
                    "op": "reorder",
                    "op_id": str(uuid.uuid4())[:8],
                    "order": cur_sheets,
                }
            )
        elif remaining_old != [s for s in cur_sheets if s.lower() in old_low_set]:
            self._client.send_json(
                {
                    "type": "sheet_op",
                    "op": "reorder",
                    "op_id": str(uuid.uuid4())[:8],
                    "order": cur_sheets,
                }
            )

        self._refresh_cached_snapshot()
        for add_sh in added_sheets:
            bounds = self._bridge.used_range(add_sh)
            if bounds is not None:
                (r0, c0), (r1, c1) = bounds
                for r, c, _d, _n in self._bridge.iter_non_empty_cells(r0, c0, r1, c1, sheet=add_sh):
                    raw = self._bridge.get_cell_raw_input(r, c, sheet=add_sh)
                    if raw is not None:
                        self.push_cell_edit(add_sh, r, c, raw)

    def _on_bridge_selection_changed(self) -> None:
        if self._client is None or not self.is_approved:
            return
        r0, c0, r1, c1 = self._bridge.selection_range()
        self._client.send_json(
            {
                "type": "presence",
                "display_name": self._client._display_name,
                "machine_name": self._client._machine_name,
                "sheet": self._bridge.active_sheet(),
                "r0": int(r0),
                "c0": int(c0),
                "r1": int(r1),
                "c1": int(c1),
            }
        )

    def _apply_remote_edit(self, sheet: str, row: int, col: int, raw_input: str) -> None:
        self._suppress_outbound = True
        self._mark_bytes_dirty()
        try:
            with self._bridge.bypass_read_only():
                if sheet not in self._bridge.sheet_names():
                    self._bridge.add_sheet(sheet)
                self._bridge.set_cell_input(row, col, raw_input, sheet=sheet)
                self._upsert_cached_cell(sheet, int(row), int(col), raw_input)
        finally:
            self._suppress_outbound = False

    def _apply_remote_xlsx_bytes(
        self,
        b64_payload: str,
        *,
        is_resync: bool = False,
        sender_dirty: bool = False,
        encrypted: bool | None = None,
        tls_password: str | None = None,
    ) -> None:
        raw = base64.b64decode(b64_payload.encode("ascii"))
        was_dirty = bool(self._bridge.is_dirty)
        new_dirty = (was_dirty or sender_dirty) if is_resync else was_dirty
        gen_before = self._hub.bytes_gen if self._hub is not None else None
        self._suppress_outbound = True
        try:
            load_kwargs: dict[str, Any] = {
                "trusted_macros": bool(getattr(self._bridge, "trusted_macros", False)),
                "enable_external_webservice": bool(
                    getattr(self._bridge, "external_webservice_enabled", False)
                ),
                "preserve_view_state": True,
                "reset_read_only": False,
                "dirty": new_dirty,
            }
            if encrypted is False:
                load_kwargs["encryption_password"] = None
            elif (
                tls_password is not None
                and self._client is not None
                and urlparse(self._client._url).scheme.lower() == "wss"
            ):
                load_kwargs["encryption_password"] = str(tls_password) if tls_password else None
            self._bridge.load_workbook_bytes(raw, **load_kwargs)
            if encrypted is False:
                self._bridge._encryption_password = None
                self._remote_file_encrypted = False
            elif (
                tls_password is not None
                and self._client is not None
                and urlparse(self._client._url).scheme.lower() == "wss"
            ):
                self._bridge._encryption_password = str(tls_password) if tls_password else None
                self._remote_file_encrypted = bool(self._bridge._encryption_password)
            elif encrypted is not None:
                self._remote_file_encrypted = bool(encrypted)
            with self._snapshot_lock:
                self._cached_xlsx_bytes = raw
            self._bytes_stale = False
            if self._hub is not None:
                self._hub.clear_bytes_stale(gen_before)
            self._refresh_cached_snapshot(refresh_bytes=False)
        finally:
            self._suppress_outbound = False

    def pump_messages(self) -> int:
        processed = 0
        deferred_saves: list[tuple[str, str]] = []
        # 1. Drain Hub host-side control events; defer save requests until inbound ops are applied
        if self._hub is not None:
            while True:
                try:
                    hev = self._hub.host_events.get_nowait()
                except queue.Empty:
                    break
                processed += 1
                htype = hev.get("type")
                if htype == "_hub_access_request":
                    req = hev.get("request")
                    if isinstance(req, AccessRequest):
                        self._pending_access_requests.append(req)
                        self.access_requested.emit(req)
                        self.session_changed.emit()
                elif htype == "_hub_request_cancelled":
                    pid_gone = str(hev.get("peer_id", ""))
                    self._pending_access_requests = [
                        r for r in self._pending_access_requests if r.peer_id != pid_gone
                    ]
                    self.session_changed.emit()
                elif htype == "_hub_send_fresh_snapshot":
                    target_pid = str(hev.get("peer_id", ""))
                    gen_before = self._hub.bytes_gen
                    snap_now = self._refresh_cached_snapshot(refresh_bytes=True)
                    raw_xlsx = self._get_cached_bytes()
                    self._hub.push_fresh_snapshot(
                        target_pid,
                        raw_xlsx,
                        list(snap_now.get("sheets", [])),
                        int(hev.get("revision") or self._hub.revision),
                        expected_gen=gen_before,
                        also_send_approve=hev.get("also_send_approve"),
                        approve_peers=hev.get("approve_peers"),
                    )
                elif htype == "_hub_save_request":
                    deferred_saves.append(
                        (
                            str(hev.get("peer_id", "")),
                            str(hev.get("display_name", "Peer")),
                        )
                    )

        while self._client is not None:
            try:
                msg = self._client.inbound.get_nowait()
            except queue.Empty:
                break
            processed += 1
            mtype = msg.get("type")
            if mtype == "welcome":
                if not self.is_hosting:
                    self._access_state = str(msg.get("access_state", self._access_state))
                if msg.get("host_name") and not self._host_display_name:
                    self._host_display_name = str(msg["host_name"])
                self._peers = list(msg.get("peers", []))
                self.peers_changed.emit(self.remote_peers)
                self.session_changed.emit()
            elif mtype == "peers":
                self._peers = list(msg.get("peers", []))
                self.peers_changed.emit(self.remote_peers)
            elif mtype == "access_pending":
                self._access_state = "pending"
                if msg.get("host_name"):
                    self._host_display_name = str(msg["host_name"])
                self.session_changed.emit()
            elif mtype == "access_decision":
                decision = str(msg.get("decision", "deny")).lower()
                if decision == "read_only":
                    decision = "readonly"
                reason = str(msg.get("reason", ""))
                if msg.get("host_name"):
                    self._host_display_name = str(msg["host_name"])
                if decision == "approve":
                    self._access_state = "approved"
                    if msg.get("reconnect_token") and self._client is not None:
                        self._remembered_reconnect_tokens[self._client._url] = str(
                            msg["reconnect_token"]
                        )
                    if "peers" in msg:
                        self._peers = list(msg["peers"])
                        self.peers_changed.emit(self.remote_peers)
                    self._on_bridge_selection_changed()
                else:
                    self._access_state = "denied"
                self.access_decision_received.emit(decision, reason)
                self.session_changed.emit()
            elif mtype == "access_denied":
                if self._access_state == "pending":
                    self.status_message.emit(str(msg.get("reason") or "Chờ máy chủ xác nhận."))
            elif mtype in ("snapshot_xlsx", "resync_snapshot") and msg.get("b64"):
                try:
                    self._apply_remote_xlsx_bytes(
                        str(msg["b64"]),
                        is_resync=(mtype == "resync_snapshot"),
                        sender_dirty=bool(msg.get("is_dirty", False)),
                        encrypted=msg.get("encrypted"),
                        tls_password=msg.get("password"),
                    )
                except Exception as exc:
                    self.status_message.emit(f"Co-Author workbook sync failed: {exc}")
            elif mtype == "encryption_state":
                enc_flag = bool(msg.get("encrypted", False))
                self._remote_file_encrypted = enc_flag
                self._mark_bytes_dirty()
                if not enc_flag:
                    self._bridge._encryption_password = None
                elif (
                    msg.get("password")
                    and self._client is not None
                    and urlparse(self._client._url).scheme.lower() == "wss"
                ):
                    self._bridge._encryption_password = str(msg["password"])
                self.encryption_sync_received.emit(enc_flag)
            elif mtype == "snapshot":
                self._suppress_outbound = True
                try:
                    with self._bridge.bypass_read_only():
                        snap_sheets = [str(s) for s in msg.get("sheets", []) if str(s)]
                        for idx, sh in enumerate(snap_sheets):
                            if sh not in self._bridge.sheet_names():
                                self._bridge.add_sheet(sh, switch=False)
                            cur_names = list(self._bridge.sheet_names())
                            if sh in cur_names and cur_names.index(sh) != idx and idx < len(cur_names):
                                self._bridge.move_sheet(idx, sheet=sh)
                        by_sheet: dict[str, list[tuple[int, int, str]]] = {}
                        for item in msg.get("cells", []):
                            by_sheet.setdefault(str(item["sheet"]), []).append(
                                (int(item["row"]), int(item["col"]), str(item["input"]))
                            )
                        for sh, edits in by_sheet.items():
                            if edits:
                                self._bridge.set_range_inputs(edits, sheet=sh)
                        self._refresh_cached_snapshot()
                except (ValueError, RuntimeError) as exc:
                    self.status_message.emit(f"Co-Author snapshot sync skipped protected item: {exc}")
                finally:
                    self._suppress_outbound = False
            elif mtype == "sheet_commit":
                self._suppress_outbound = True
                try:
                    with self._bridge.bypass_read_only():
                        op = str(msg.get("op", ""))
                        if op == "add":
                            sh = str(msg.get("sheet", ""))
                            idx_val = msg.get("index")
                            if sh and sh not in self._bridge.sheet_names():
                                self._bridge.add_sheet(sh, switch=False)
                            cur_names = list(self._bridge.sheet_names())
                            if (
                                isinstance(idx_val, int)
                                and sh in cur_names
                                and 0 <= idx_val < len(cur_names)
                                and cur_names.index(sh) != idx_val
                            ):
                                self._bridge.move_sheet(idx_val, sheet=sh)
                        elif op == "rename":
                            old_n = str(msg.get("old_name", ""))
                            new_n = str(msg.get("new_name", ""))
                            cur_names = list(self._bridge.sheet_names())
                            if old_n in cur_names and new_n and new_n not in cur_names:
                                self._bridge.rename_sheet(old_n, new_n)
                        elif op == "delete":
                            sh = str(msg.get("sheet", ""))
                            cur_names = list(self._bridge.sheet_names())
                            if sh in cur_names and len(cur_names) > 1:
                                self._bridge.delete_sheet(sh)
                        elif op == "reorder":
                            order = [str(s) for s in (msg.get("order") or msg.get("sheets") or [])]
                            for target_idx, sh in enumerate(order):
                                cur_names = list(self._bridge.sheet_names())
                                if sh in cur_names and target_idx < len(cur_names) and cur_names.index(sh) != target_idx:
                                    self._bridge.move_sheet(target_idx, sheet=sh)
                        self._refresh_cached_snapshot()
                except (ValueError, RuntimeError) as exc:
                    self.status_message.emit(f"Co-Author sheet op skipped protected target: {exc}")
                finally:
                    self._suppress_outbound = False
            elif mtype == "cell_commit":
                try:
                    self._apply_remote_edit(
                        str(msg.get("sheet", "Sheet1")),
                        int(msg.get("row", 0)),
                        int(msg.get("col", 0)),
                        str(msg.get("input", "")),
                    )
                except (ValueError, RuntimeError) as exc:
                    self.status_message.emit(f"Co-Author edit skipped protected target: {exc}")
            elif mtype == "style_batch":
                self._suppress_outbound = True
                self._mark_bytes_dirty()
                try:
                    with self._bridge.bypass_read_only():
                        sh = str(msg.get("sheet", "Sheet1"))
                        if sh not in self._bridge.sheet_names():
                            self._bridge.add_sheet(sh, switch=False)
                        rngs = [(int(r[0]), int(r[1]), int(r[2]), int(r[3])) for r in (msg.get("ranges") or [])]
                        if rngs:
                            self._bridge.apply_style_ranges(rngs, str(msg.get("patch", "{}")), sheet=sh)
                except (ValueError, RuntimeError):
                    pass
                finally:
                    self._suppress_outbound = False
            elif mtype == "merge_batch":
                self._suppress_outbound = True
                self._mark_bytes_dirty()
                try:
                    with self._bridge.bypass_read_only():
                        sh = str(msg.get("sheet", "Sheet1"))
                        rect = msg.get("rect") or [0, 0, 0, 0]
                        r0, c0, r1, c1 = int(rect[0]), int(rect[1]), int(rect[2]), int(rect[3])
                        if msg.get("op") == "unmerge":
                            self._bridge.unmerge_cells(r0, c0, r1, c1, sheet=sh)
                        else:
                            self._bridge.merge_cells(r0, c0, r1, c1, sheet=sh)
                except (ValueError, RuntimeError):
                    pass
                finally:
                    self._suppress_outbound = False
            elif mtype == "dim_batch":
                self._suppress_outbound = True
                self._mark_bytes_dirty()
                try:
                    with self._bridge.bypass_read_only():
                        sh = str(msg.get("sheet", "Sheet1"))
                        kind = str(msg.get("kind", "col"))
                        s_i = int(msg.get("start", 0))
                        e_i = int(msg.get("end", s_i))
                        val = msg.get("val")
                        if kind == "col":
                            if s_i == e_i and val is not None:
                                self._bridge.set_col_width(s_i, float(val), sheet=sh)
                            else:
                                self._bridge.set_col_widths_range(
                                    s_i, e_i, None if val is None else float(val), sheet=sh
                                )
                        else:
                            if s_i == e_i and val is not None:
                                self._bridge.set_row_height(s_i, float(val), sheet=sh)
                            else:
                                self._bridge.set_row_heights_range(
                                    s_i, e_i, None if val is None else float(val), sheet=sh
                                )
                except (ValueError, RuntimeError):
                    pass
                finally:
                    self._suppress_outbound = False
            elif mtype == "comment_batch":
                self._suppress_outbound = True
                self._mark_bytes_dirty()
                try:
                    with self._bridge.bypass_read_only():
                        sh = str(msg.get("sheet", "Sheet1"))
                        if "ops" in msg:
                            for op_item in (msg.get("ops") or []):
                                rr = int(op_item["row"])
                                cc = int(op_item["col"])
                                if str(op_item.get("op")) == "delete":
                                    self._bridge.delete_comment(rr, cc, sheet=sh)
                                else:
                                    self._bridge.set_comment(
                                        rr,
                                        cc,
                                        str(op_item.get("text", "")),
                                        author=op_item.get("author"),
                                        sheet=sh,
                                    )
                        else:
                            incoming = {
                                (int(c["row"]), int(c["col"])): c
                                for c in (msg.get("comments") or [])
                            }
                            existing = {
                                (int(c["row"]), int(c["col"])): c
                                for c in self._bridge.list_comments(sh)
                            }
                            for coord in existing:
                                if coord not in incoming:
                                    self._bridge.delete_comment(coord[0], coord[1], sheet=sh)
                            for coord, cm in incoming.items():
                                prev = existing.get(coord)
                                if prev is None or prev.get("text") != cm.get("text"):
                                    self._bridge.set_comment(
                                        coord[0],
                                        coord[1],
                                        str(cm.get("text", "")),
                                        author=cm.get("author"),
                                        sheet=sh,
                                    )
                        self._refresh_comment_and_link_caches(list(self._bridge.sheet_names()))
                except (ValueError, RuntimeError):
                    pass
                finally:
                    self._suppress_outbound = False
            elif mtype == "hyperlink_batch":
                self._suppress_outbound = True
                self._mark_bytes_dirty()
                try:
                    with self._bridge.bypass_read_only():
                        sh = str(msg.get("sheet", "Sheet1"))
                        if "ops" in msg:
                            for op_item in (msg.get("ops") or []):
                                rr = int(op_item["row"])
                                cc = int(op_item["col"])
                                if str(op_item.get("op")) == "delete":
                                    self._bridge.remove_cell_hyperlink(rr, cc, sheet=sh)
                                else:
                                    self._bridge.set_cell_hyperlink(
                                        rr,
                                        cc,
                                        target=op_item.get("target"),
                                        location=op_item.get("location"),
                                        display=op_item.get("display"),
                                        tooltip=op_item.get("tooltip"),
                                        sheet=sh,
                                    )
                        else:
                            incoming = {
                                (int(h["row"]), int(h["col"])): h
                                for h in (msg.get("hyperlinks") or [])
                            }
                            existing = {
                                (int(h["row"]), int(h["col"])): h
                                for h in self._bridge.list_cell_hyperlinks(sh)
                            }
                            for coord in existing:
                                if coord not in incoming:
                                    self._bridge.remove_cell_hyperlink(coord[0], coord[1], sheet=sh)
                            for coord, hl in incoming.items():
                                prev = existing.get(coord)
                                if prev != hl:
                                    self._bridge.set_cell_hyperlink(
                                        coord[0],
                                        coord[1],
                                        target=hl.get("target"),
                                        location=hl.get("location"),
                                        display=hl.get("display"),
                                        tooltip=hl.get("tooltip"),
                                        sheet=sh,
                                    )
                        self._refresh_comment_and_link_caches(list(self._bridge.sheet_names()))
                except (ValueError, RuntimeError):
                    pass
                finally:
                    self._suppress_outbound = False
            elif mtype == "save_committed":
                saved_by = str(msg.get("saved_by", "Host"))
                ts_lbl = str(msg.get("timestamp", ""))
                rev = int(msg.get("revision", 0))
                self._last_saved_rev = max(self._last_saved_rev, rev)
                if not self.is_hosting:
                    self._bridge._set_dirty(False)
                self.save_committed.emit(saved_by, ts_lbl, rev)
            elif mtype == "save_failed":
                reason = str(msg.get("reason") or "Lưu file trên Máy chủ thất bại.")
                self.status_message.emit(reason)
                self.save_failed_received.emit(reason)
            elif mtype == "host_closing":
                saved = bool(msg.get("saved", True))
                hname = str(msg.get("host_name") or self._host_display_name or "Host")
                self._access_state = "disconnected"
                self._peers = []
                self.peers_changed.emit([])
                self.host_closing_received.emit(saved, hname)
                self.session_changed.emit()
            elif mtype == "conflict":
                conf = CollabConflict(
                    conflict_id=str(msg.get("op_id") or str(uuid.uuid4())[:8]),
                    sheet=str(msg.get("sheet", "Sheet1")),
                    row=int(msg.get("row", 0)),
                    col=int(msg.get("col", 0)),
                    local_input=str(msg.get("local_input", "")),
                    remote_input=str(msg.get("remote_input", "")),
                    remote_author=str(msg.get("remote_author", "Peer")),
                    remote_rev=int(msg.get("remote_rev", 0)),
                )
                if self._conflict_mode == "manual":
                    self._conflicts.append(conf)
                    self.conflict_detected.emit(conf)
                else:
                    self.status_message.emit(
                        f"Co-Author resolved conflict at {conf.sheet}!R{conf.row + 1}C{conf.col + 1} via Last-Writer-Wins"
                    )
            elif mtype == "disconnected":
                was_active = self._access_state in ("approved", "pending") and not self.is_hosting
                hname = self._host_display_name or "Host"
                self._access_state = "disconnected"
                self._peers = []
                self.peers_changed.emit([])
                if was_active:
                    self.host_closing_received.emit(False, hname)
                self.session_changed.emit()
        for save_pid, save_name in deferred_saves:
            self.host_save_requested.emit(save_pid, save_name)
        return processed
