"""Shared Multi-PC LAN co-authoring engine (Host-First + Approval / Read-Only) for HMS-OFICE."""

from __future__ import annotations

import asyncio
from contextlib import suppress
from dataclasses import asdict, dataclass, field
import datetime as _dt
import hashlib
import hmac
import ipaddress
import json
import os
from pathlib import Path
import secrets
import socket
import ssl
import sys
import tempfile
import threading
import time
from typing import Any, Callable
import uuid

from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from cryptography.x509.oid import NameOID
from PySide6.QtCore import QObject, Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_office.common.i18n import t
from hms_office.common.theme import ui_font

LAN_DISCOVERY_PORT = 45872
LOCK_HEARTBEAT_TTL = 12.0


def _win32_clear_hidden(path: Path) -> None:
    if sys.platform != "win32" or not path.exists():
        return
    try:
        import ctypes

        k32 = ctypes.windll.kernel32
        attrs = int(k32.GetFileAttributesW(str(path)))
        if attrs != -1 and (attrs & 0x06):
            k32.SetFileAttributesW(str(path), max(0x80, attrs & ~0x06))
    except OSError:
        pass


def _win32_set_hidden(path: Path) -> None:
    if sys.platform != "win32" or not path.exists():
        return
    try:
        import ctypes

        k32 = ctypes.windll.kernel32
        attrs = int(k32.GetFileAttributesW(str(path)))
        if attrs != -1:
            k32.SetFileAttributesW(str(path), attrs | 0x02)
    except OSError:
        pass


def is_network_path(path: str | Path) -> bool:
    """Return True if ``path`` points to a UNC share or Win32 DRIVE_REMOTE mapped drive."""
    raw = str(path).strip()
    if raw.startswith("\\\\") or raw.startswith("//"):
        return True
    if sys.platform != "win32":
        return False
    try:
        import ctypes

        drive = Path(raw).drive
        if len(drive) >= 2 and drive[1] == ":":
            dtype = int(ctypes.windll.kernel32.GetDriveTypeW(drive + "\\"))
            return dtype == 4  # DRIVE_REMOTE
    except OSError:
        pass
    return False


def detect_lan_ipv4_addresses() -> list[str]:
    ips: list[str] = []
    try:
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        try:
            sock.connect(("10.255.255.255", 1))
            ip = sock.getsockname()[0]
            if ip and not ip.startswith("127."):
                ips.append(ip)
        finally:
            sock.close()
    except OSError:
        pass
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = str(info[4][0])
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except OSError:
        pass
    if "127.0.0.1" not in ips:
        ips.append("127.0.0.1")
    return ips


def sidecar_lock_path(doc_path: str | Path) -> Path:
    p = Path(doc_path)
    return p.with_name(f"~${p.name}.hms-lan.json")


@dataclass(slots=True)
class LanHostLock:
    doc_path: str
    app_key: str
    host_machine: str
    host_user: str
    host_ips: list[str]
    port: int
    cert_sha256: str
    session_id: str
    pid: int
    heartbeat: float
    created_at: float

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, raw: dict[str, Any]) -> LanHostLock:
        return cls(
            doc_path=str(raw.get("doc_path", "")),
            app_key=str(raw.get("app_key", "")),
            host_machine=str(raw.get("host_machine", "")),
            host_user=str(raw.get("host_user", "")),
            host_ips=[str(x) for x in (raw.get("host_ips") or [])],
            port=int(raw.get("port", 0)),
            cert_sha256=str(raw.get("cert_sha256", "")),
            session_id=str(raw.get("session_id", "")),
            pid=int(raw.get("pid", 0)),
            heartbeat=float(raw.get("heartbeat", 0.0)),
            created_at=float(raw.get("created_at", 0.0)),
        )


def write_atomic_json(path: Path, payload: dict[str, Any], *, hidden: bool = True) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp")
    tmp.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    _win32_clear_hidden(path)
    os.replace(tmp, path)
    if hidden:
        _win32_set_hidden(path)


def read_sidecar_lock(doc_path: str | Path) -> LanHostLock | None:
    lp = sidecar_lock_path(doc_path)
    if not lp.is_file():
        return None
    try:
        raw = json.loads(lp.read_text(encoding="utf-8"))
        return LanHostLock.from_dict(raw) if isinstance(raw, dict) else None
    except (OSError, ValueError):
        return None


def _try_tcp_probe(ip: str, port: int, timeout: float = 1.5) -> str:
    if not ip or port <= 0:
        return "error"
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(timeout)
    try:
        err = s.connect_ex((ip, port))
        if err == 0:
            return "open"
        if err in (10061, 111, 61):
            return "refused"
        return "timeout"
    except TimeoutError:
        return "timeout"
    except OSError:
        return "error"
    finally:
        s.close()


def is_lock_alive(lock: LanHostLock | None, *, now: float | None = None) -> bool:
    if lock is None or lock.port <= 0 or not lock.host_ips:
        return False
    cur = time.time() if now is None else now
    if (cur - lock.heartbeat) > LOCK_HEARTBEAT_TTL * 2.0:
        return False
    any_refused = False
    for ip in lock.host_ips:
        res = _try_tcp_probe(ip, lock.port, timeout=1.5)
        if res == "open":
            return True
        if res == "refused":
            any_refused = True
    return (not any_refused) and ((cur - lock.heartbeat) <= LOCK_HEARTBEAT_TTL)


def _try_acquire_stale_reap_guard(lp: Path) -> Path | None:
    guard = lp.with_suffix(".reap.lock")
    for attempt in range(12):
        try:
            fd = os.open(str(guard), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, f"{os.getpid()}:{time.time()}".encode("ascii"))
            os.close(fd)
            return guard
        except FileExistsError:
            try:
                if time.time() - guard.stat().st_mtime > 5.0 and attempt >= 11:
                    guard.unlink(missing_ok=True)
            except OSError:
                pass
            time.sleep(0.05)
    return None


def claim_sidecar_lock(doc_path: str | Path, lock: LanHostLock, *, take_over_stale: bool = True) -> bool:
    lp = sidecar_lock_path(doc_path)
    lp.parent.mkdir(parents=True, exist_ok=True)
    for _ in range(4):
        try:
            _win32_clear_hidden(lp)
            fd = os.open(str(lp), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(lock.to_dict(), fh, indent=2, ensure_ascii=False)
            _win32_set_hidden(lp)
            return True
        except FileExistsError:
            existing = read_sidecar_lock(doc_path)
            if existing is not None and is_lock_alive(existing):
                return False
            if not take_over_stale:
                return False
            guard = _try_acquire_stale_reap_guard(lp)
            if guard is None:
                return False
            try:
                cur = read_sidecar_lock(doc_path)
                if cur is not None and is_lock_alive(cur):
                    return False
                _win32_clear_hidden(lp)
                lp.unlink(missing_ok=True)
            finally:
                guard.unlink(missing_ok=True)
    return False


def release_sidecar_lock(doc_path: str | Path, session_id: str) -> None:
    lp = sidecar_lock_path(doc_path)
    existing = read_sidecar_lock(doc_path)
    if existing is not None and existing.session_id == session_id:
        _win32_clear_hidden(lp)
        with suppress(OSError):
            lp.unlink(missing_ok=True)


def generate_self_signed_lan_cert(ips: list[str]) -> tuple[bytes, bytes, str]:
    """Generate self-signed RSA 2048 X.509 cert + PEM key + SHA256 fingerprint for LAN TLS."""
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    subject = issuer = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "HMS-ESUITE LAN Host")])
    now = _dt.datetime.now(_dt.timezone.utc)
    san_entries: list[x509.GeneralName] = [x509.DNSName("localhost")]
    for ip_str in ips:
        with suppress(ValueError):
            san_entries.append(x509.IPAddress(ipaddress.ip_address(ip_str)))
    cert = (
        x509.CertificateBuilder()
        .subject_name(subject)
        .issuer_name(issuer)
        .public_key(key.public_key())
        .serial_number(x509.random_serial_number())
        .not_valid_before(now - _dt.timedelta(minutes=5))
        .not_valid_after(now + _dt.timedelta(days=30))
        .add_extension(x509.SubjectAlternativeName(san_entries), critical=False)
        .sign(key, hashes.SHA256())
    )
    cert_pem = cert.public_bytes(serialization.Encoding.PEM)
    key_pem = key.private_bytes(
        encoding=serialization.Encoding.PEM,
        format=serialization.PrivateFormat.PKCS8,
        encryption_algorithm=serialization.NoEncryption(),
    )
    fp = hashlib.sha256(cert.public_bytes(serialization.Encoding.DER)).hexdigest().lower()
    return cert_pem, key_pem, fp


class LanDocumentHub(QObject):
    """TLS JSON-line server run by the first PC opening a shared LAN document."""

    access_requested = Signal(dict)
    remote_doc_updated = Signal(dict)
    remote_save_requested = Signal(dict)
    peer_count_changed = Signal(int)

    def __init__(self, app_key: str, doc_path: Path, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self.app_key = app_key
        self.doc_path = Path(doc_path)
        self.session_id = uuid.uuid4().hex
        self.ips = detect_lan_ipv4_addresses()
        self.cert_pem, self.key_pem, self.cert_sha256 = generate_self_signed_lan_cert(self.ips)
        self.port = 0
        self._loop: asyncio.AbstractEventLoop | None = None
        self._thread: threading.Thread | None = None
        self._stop_event = threading.Event()
        self._clients: dict[str, tuple[asyncio.StreamWriter, dict[str, Any]]] = {}
        self._pending: dict[str, tuple[asyncio.StreamWriter, dict[str, Any]]] = {}
        self._approved_tokens: dict[str, str] = {}
        self._snapshot_fn: Callable[[], dict[str, Any]] | None = None
        self._hb_timer = QTimer(self)
        self._hb_timer.setInterval(4000)
        self._hb_timer.timeout.connect(self._write_heartbeat)

    def start(self, snapshot_fn: Callable[[], dict[str, Any]]) -> LanHostLock:
        self._snapshot_fn = snapshot_fn
        ready = threading.Event()
        started_err: list[BaseException] = []

        def _runner() -> None:
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            self._loop = loop
            try:
                cert_tmp = Path(tempfile.mkdtemp(prefix="hms_lan_"))
                cpath = cert_tmp / "host.crt"
                kpath = cert_tmp / "host.key"
                cpath.write_bytes(self.cert_pem)
                kpath.write_bytes(self.key_pem)
                ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
                ctx.load_cert_chain(certfile=str(cpath), keyfile=str(kpath))

                async def _serve() -> None:
                    srv = await asyncio.start_server(self._handle_client, "0.0.0.0", 0, ssl=ctx)
                    self.port = int(srv.sockets[0].getsockname()[1])
                    ready.set()
                    while not self._stop_event.is_set():
                        await asyncio.sleep(0.15)
                    srv.close()
                    await srv.wait_closed()

                loop.run_until_complete(_serve())
            except BaseException as exc:  # pragma: no cover
                started_err.append(exc)
                ready.set()
            finally:
                with suppress(Exception):
                    loop.close()

        self._thread = threading.Thread(target=_runner, daemon=True)
        self._thread.start()
        ready.wait(timeout=5.0)
        if started_err:
            raise started_err[0]

        now = time.time()
        lock = LanHostLock(
            doc_path=str(self.doc_path),
            app_key=self.app_key,
            host_machine=socket.gethostname(),
            host_user=os.environ.get("USERNAME", "User"),
            host_ips=self.ips,
            port=self.port,
            cert_sha256=self.cert_sha256,
            session_id=self.session_id,
            pid=os.getpid(),
            heartbeat=now,
            created_at=now,
        )
        if not claim_sidecar_lock(self.doc_path, lock, take_over_stale=True):
            self.stop()
            raise RuntimeError("Không thể chiếm khóa LAN vì máy khác đang giữ quyền Host.")
        self._hb_timer.start()
        return lock

    def _write_heartbeat(self) -> None:
        cur = read_sidecar_lock(self.doc_path)
        if cur is not None and cur.session_id == self.session_id:
            cur.heartbeat = time.time()
            with suppress(OSError):
                write_atomic_json(sidecar_lock_path(self.doc_path), cur.to_dict())

    async def _send_msg(self, writer: asyncio.StreamWriter, msg: dict[str, Any]) -> None:
        data = (json.dumps(msg, ensure_ascii=False) + "\n").encode("utf-8")
        writer.write(data)
        await writer.drain()

    def _broadcast(self, msg: dict[str, Any], *, exclude_id: str | None = None) -> None:
        if self._loop is None:
            return

        async def _go() -> None:
            for cid, (w, _meta) in list(self._clients.items()):
                if exclude_id and cid == exclude_id:
                    continue
                with suppress(Exception):
                    await self._send_msg(w, msg)

        asyncio.run_coroutine_threadsafe(_go(), self._loop)

    def broadcast_doc_update(self, payload: dict[str, Any]) -> None:
        self._broadcast({"type": "doc_update", "payload": payload, "sender": "host"})

    def notify_save_committed(self, ok: bool, message: str = "") -> None:
        self._broadcast({"type": "save_committed" if ok else "save_failed", "message": message})

    def respond_access_request(self, req_id: str, decision: str) -> None:
        entry = self._pending.pop(req_id, None)
        if entry is None or self._loop is None:
            return
        writer, info = entry
        peer_ip = str(info.get("peer_ip", ""))
        machine = str(info.get("machine", "")).lower()

        async def _reply() -> None:
            if decision == "approve":
                snap = self._snapshot_fn() if self._snapshot_fn else {}
                token = secrets.token_hex(16)
                self._approved_tokens[token] = f"{peer_ip}|{machine}"
                await self._send_msg(writer, {"type": "snapshot", "payload": snap})
                await self._send_msg(writer, {"type": "access_decision", "decision": "approve", "reconnect_token": token})
                self._clients[req_id] = (writer, info)
                self.peer_count_changed.emit(len(self._clients))
            else:
                await self._send_msg(writer, {"type": "access_decision", "decision": decision})

        asyncio.run_coroutine_threadsafe(_reply(), self._loop)

    async def _handle_client(self, reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
        peer_info = writer.get_extra_info("peername")
        peer_ip = str(peer_info[0]) if isinstance(peer_info, tuple) and peer_info else ""
        cid = uuid.uuid4().hex[:12]
        try:
            while not self._stop_event.is_set():
                line = await reader.readline()
                if not line:
                    break
                msg = json.loads(line.decode("utf-8"))
                mtype = str(msg.get("type", ""))
                if mtype == "access_request":
                    machine = str(msg.get("machine", ""))
                    user = str(msg.get("user", ""))
                    tok = str(msg.get("reconnect_token", ""))
                    bind = f"{peer_ip}|{machine.lower()}"
                    if tok and tok in self._approved_tokens and hmac.compare_digest(self._approved_tokens[tok], bind):
                        snap = self._snapshot_fn() if self._snapshot_fn else {}
                        await self._send_msg(writer, {"type": "snapshot", "payload": snap})
                        await self._send_msg(writer, {"type": "access_decision", "decision": "approve", "reconnect_token": tok})
                        self._clients[cid] = (writer, {"machine": machine, "user": user, "peer_ip": peer_ip})
                        self.peer_count_changed.emit(len(self._clients))
                    else:
                        req_info = {"req_id": cid, "machine": machine, "user": user, "peer_ip": peer_ip}
                        self._pending[cid] = (writer, req_info)
                        self.access_requested.emit(req_info)
                elif mtype == "doc_update" and cid in self._clients:
                    payload = msg.get("payload") or {}
                    self.remote_doc_updated.emit({"cid": cid, "payload": payload})
                    self._broadcast({"type": "doc_update", "payload": payload, "sender": cid}, exclude_id=cid)
                elif mtype == "save_request" and cid in self._clients:
                    self.remote_save_requested.emit({"cid": cid, "payload": msg.get("payload") or {}})
        except (OSError, ValueError):
            pass
        finally:
            self._clients.pop(cid, None)
            self._pending.pop(cid, None)
            self.peer_count_changed.emit(len(self._clients))
            with suppress(Exception):
                writer.close()

    def stop(self) -> None:
        self._hb_timer.stop()
        self._broadcast({"type": "host_closing"})
        self._stop_event.set()
        release_sidecar_lock(self.doc_path, self.session_id)
        if self._thread is not None:
            self._thread.join(timeout=2.0)


class LanDocumentClient(QObject):
    """TLS JSON-line client for secondary PCs requesting co-edit approval."""

    decision_received = Signal(str, str)  # (decision, reconnect_token)
    snapshot_received = Signal(dict)
    doc_update_received = Signal(dict)
    save_status_received = Signal(bool, str)
    host_closed = Signal()

    def __init__(self, lock: LanHostLock, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self.lock = lock
        self._loop: asyncio.AbstractEventLoop | None = None
        self._writer: asyncio.StreamWriter | None = None
        self._thread: threading.Thread | None = None
        self._stop_event = threading.Event()
        self.reconnect_token = ""

    def connect_and_request(self) -> None:
        def _runner() -> None:
            loop = asyncio.new_event_loop()
            asyncio.set_event_loop(loop)
            self._loop = loop
            try:
                loop.run_until_complete(self._run())
            finally:
                with suppress(Exception):
                    loop.close()

        self._thread = threading.Thread(target=_runner, daemon=True)
        self._thread.start()

    async def _run(self) -> None:
        ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        reader: asyncio.StreamReader | None = None
        writer: asyncio.StreamWriter | None = None
        for ip in self.lock.host_ips:
            try:
                reader, writer = await asyncio.wait_for(asyncio.open_connection(ip, self.lock.port, ssl=ctx), timeout=3.0)
                ssl_obj = writer.get_extra_info("ssl_object")
                if ssl_obj is not None and self.lock.cert_sha256:
                    der = ssl_obj.getpeercert(binary_form=True)
                    actual_fp = hashlib.sha256(der).hexdigest().lower() if der else ""
                    if not hmac.compare_digest(actual_fp, self.lock.cert_sha256.lower()):
                        writer.close()
                        reader = writer = None
                        continue
                break
            except (OSError, TimeoutError):
                reader = writer = None
        if reader is None or writer is None:
            self.host_closed.emit()
            return

        self._writer = writer
        req = {
            "type": "access_request",
            "machine": socket.gethostname(),
            "user": os.environ.get("USERNAME", "Guest"),
            "reconnect_token": self.reconnect_token,
        }
        writer.write((json.dumps(req, ensure_ascii=False) + "\n").encode("utf-8"))
        await writer.drain()

        while not self._stop_event.is_set():
            line = await reader.readline()
            if not line:
                break
            msg = json.loads(line.decode("utf-8"))
            mtype = str(msg.get("type", ""))
            if mtype == "snapshot":
                self.snapshot_received.emit(msg.get("payload") or {})
            elif mtype == "access_decision":
                dec = str(msg.get("decision", "deny"))
                tok = str(msg.get("reconnect_token", ""))
                if tok:
                    self.reconnect_token = tok
                self.decision_received.emit(dec, tok)
            elif mtype == "doc_update":
                self.doc_update_received.emit(msg.get("payload") or {})
            elif mtype == "save_committed":
                self.save_status_received.emit(True, str(msg.get("message", "")))
            elif mtype == "save_failed":
                self.save_status_received.emit(False, str(msg.get("message", "")))
            elif mtype == "host_closing":
                self.host_closed.emit()
                break

    def _send(self, msg: dict[str, Any]) -> None:
        if self._loop is None or self._writer is None:
            return

        async def _w() -> None:
            assert self._writer is not None
            self._writer.write((json.dumps(msg, ensure_ascii=False) + "\n").encode("utf-8"))
            await self._writer.drain()

        with suppress(Exception):
            asyncio.run_coroutine_threadsafe(_w(), self._loop)

    def send_doc_update(self, payload: dict[str, Any]) -> None:
        self._send({"type": "doc_update", "payload": payload})

    def send_save_request(self, payload: dict[str, Any]) -> None:
        self._send({"type": "save_request", "payload": payload})

    def close(self) -> None:
        self._stop_event.set()
        if self._loop and self._writer:
            with suppress(Exception):
                self._loop.call_soon_threadsafe(self._writer.close)
        if self._thread is not None:
            self._thread.join(timeout=2.0)


class SharedLanOpenDialog(QDialog):
    """Prompt shown to a second PC opening an active LAN-locked document."""

    def __init__(self, doc_name: str, lock: LanHostLock, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("lan.open_title"))
        self.choice: str = "readonly"
        self.resize(460, 210)
        vl = QVBoxLayout(self)
        vl.setSpacing(12)
        lbl = QLabel(t("lan.open_body", doc=doc_name, host=lock.host_machine, user=lock.host_user))
        lbl.setWordWrap(True)
        lbl.setFont(ui_font(10))
        vl.addWidget(lbl)

        btns = QHBoxLayout()
        co_btn = QPushButton(t("lan.req_coedit"))
        co_btn.setProperty("accent", True)
        co_btn.clicked.connect(lambda: self._pick("coedit"))
        ro_btn = QPushButton(t("lan.open_ro"))
        ro_btn.clicked.connect(lambda: self._pick("readonly"))
        cancel_btn = QPushButton(t("lan.cancel"))
        cancel_btn.clicked.connect(lambda: self._pick("cancel"))
        btns.addWidget(co_btn)
        btns.addWidget(ro_btn)
        btns.addWidget(cancel_btn)
        vl.addLayout(btns)

    def _pick(self, mode: str) -> None:
        self.choice = mode
        self.accept() if mode != "cancel" else self.reject()


class HostApprovalDialog(QDialog):
    """Prompt shown on the LAN Host when another machine asks to co-edit."""

    def __init__(self, req: dict[str, Any], doc_name: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("lan.host_req_title"))
        self.decision: str = "readonly"
        self.resize(460, 190)
        vl = QVBoxLayout(self)
        lbl = QLabel(
            t(
                "lan.host_req_body",
                machine=req.get("machine", ""),
                user=req.get("user", ""),
                ip=req.get("peer_ip", ""),
                doc=doc_name,
            )
        )
        lbl.setWordWrap(True)
        vl.addWidget(lbl)
        row = QHBoxLayout()
        yes = QPushButton(t("lan.allow"))
        yes.setProperty("accent", True)
        yes.clicked.connect(lambda: self._pick("approve"))
        ro = QPushButton(t("lan.ro"))
        ro.clicked.connect(lambda: self._pick("readonly"))
        no = QPushButton(t("lan.deny"))
        no.clicked.connect(lambda: self._pick("deny"))
        row.addWidget(yes)
        row.addWidget(ro)
        row.addWidget(no)
        vl.addLayout(row)

    def _pick(self, d: str) -> None:
        self.decision = d
        self.accept()


class LanInfoBanner(QFrame):
    """Compact status banner for Host / Co-Editing / Read-Only LAN collaboration."""

    action_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedHeight(32)
        self.setVisible(False)
        hl = QHBoxLayout(self)
        hl.setContentsMargins(10, 2, 10, 2)
        self.msg_label = QLabel("", self)
        self.action_btn = QPushButton(t("status.lan_ro_action"), self)
        self.action_btn.setVisible(False)
        self.action_btn.clicked.connect(self.action_clicked)
        hl.addWidget(self.msg_label, 1)
        hl.addWidget(self.action_btn)

    def show_banner(self, text: str, *, action_label: str = "", bg: str = "#FFF4CE", fg: str = "#323130") -> None:
        self.setStyleSheet(f"QFrame {{ background: {bg}; border-bottom: 1px solid #E1DFDD; }} QLabel {{ color: {fg}; }}")
        self.msg_label.setText(text)
        self.action_btn.setVisible(bool(action_label))
        if action_label:
            self.action_btn.setText(action_label)
        self.setVisible(True)
