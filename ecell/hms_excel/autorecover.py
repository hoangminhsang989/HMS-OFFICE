"""Background AutoRecover snapshot management for HMS-ECELL.

Writes non-invasive atomic workbook recovery snapshots into ``RuntimePaths.recovery_dir``
without mutating ``WorkbookBridge.is_dirty``, ``current_file_path``, or Recent Files, and
cleanly removes session snapshots on normal close/file switches so only crashed sessions
are surfaced on subsequent startup.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
import ctypes
from ctypes import wintypes as _wt
import json
import os
from pathlib import Path
import re
import sys
from typing import TYPE_CHECKING, Any
import uuid

if sys.platform == "win32":
    _KERNEL32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _KERNEL32.OpenProcess.argtypes = [_wt.DWORD, _wt.BOOL, _wt.DWORD]
    _KERNEL32.OpenProcess.restype = _wt.HANDLE
    _KERNEL32.GetExitCodeProcess.argtypes = [_wt.HANDLE, ctypes.POINTER(_wt.DWORD)]
    _KERNEL32.GetExitCodeProcess.restype = _wt.BOOL
    _KERNEL32.CloseHandle.argtypes = [_wt.HANDLE]
    _KERNEL32.CloseHandle.restype = _wt.BOOL
else:  # pragma: no cover - non-Windows
    _KERNEL32 = None

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

DEFAULT_AUTORECOVER_ENABLED = True
DEFAULT_AUTORECOVER_INTERVAL_MINUTES = 10
MIN_AUTORECOVER_INTERVAL_MINUTES = 1
MAX_AUTORECOVER_INTERVAL_MINUTES = 120


def normalize_autorecover_interval(minutes: Any) -> int:
    """Clamp user-configured AutoRecover interval safely within 1..120 minutes."""
    try:
        val = int(minutes)
    except (TypeError, ValueError):
        return DEFAULT_AUTORECOVER_INTERVAL_MINUTES
    return max(MIN_AUTORECOVER_INTERVAL_MINUTES, min(MAX_AUTORECOVER_INTERVAL_MINUTES, val))


def is_pid_alive(pid: int) -> bool:
    """Return True if a host OS process with ``pid`` currently appears active."""
    if pid <= 0:
        return False
    if sys.platform == "win32" and _KERNEL32 is not None:
        process_query_limited_info = 0x1000
        ctypes.set_last_error(0)
        handle = _KERNEL32.OpenProcess(process_query_limited_info, False, int(pid))
        if not handle:
            err = int(ctypes.get_last_error() or 0)
            # ERROR_ACCESS_DENIED (5) means an elevated/other-session PID exists;
            # ERROR_INVALID_PARAMETER (87) means no such process.
            return err == 5
        try:
            exit_code = _wt.DWORD(0)
            if _KERNEL32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                return int(exit_code.value) == 259  # STILL_ACTIVE
            return False
        finally:
            _KERNEL32.CloseHandle(handle)
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False
    return True


@dataclass(frozen=True, slots=True)
class AutoRecoverSnapshot:
    """Descriptor for one orphaned AutoRecover snapshot stored on disk."""

    snapshot_id: str
    meta_path: Path
    workbook_path: Path
    source_path: str | None
    title: str
    saved_at_utc: str
    pid: int
    encrypted: bool = False


class AutoRecoverManager:
    """Manages periodic session snapshots and crash recovery discovery cleanly."""

    def __init__(
        self,
        recovery_dir: str | Path | None,
        *,
        session_id: str | None = None,
        pid: int | None = None,
    ) -> None:
        self._recovery_dir: Path | None = (
            Path(recovery_dir).resolve() if recovery_dir is not None else None
        )
        raw_sid = session_id or f"pid_{os.getpid()}_{uuid.uuid4().hex[:8]}"
        self._session_id = re.sub(r"[^A-Za-z0-9_.-]", "_", raw_sid)
        self._pid = int(pid if pid is not None else os.getpid())
        self._active_wb_path: Path | None = None

    @property
    def recovery_dir(self) -> Path | None:
        return self._recovery_dir

    @property
    def session_id(self) -> str:
        return self._session_id

    @property
    def meta_path(self) -> Path | None:
        if self._recovery_dir is None:
            return None
        return self._recovery_dir / f"{self._session_id}.meta.json"

    def save_snapshot(self, bridge: WorkbookBridge) -> AutoRecoverSnapshot | None:
        """Persist an atomic AutoRecover snapshot without altering bridge dirty/path state."""
        if self._recovery_dir is None:
            return None
        self._recovery_dir.mkdir(parents=True, exist_ok=True)
        ext = ".xlsm" if bridge.list_vba_modules() else ".xlsx"
        target_wb = self._recovery_dir / f"{self._session_id}.recover{ext}"
        tmp_wb = self._recovery_dir / f"{self._session_id}.tmp{ext}"
        if tmp_wb.exists():
            tmp_wb.unlink()

        bridge.export_autorecover_snapshot(tmp_wb)
        os.replace(tmp_wb, target_wb)

        # Clean up previous extension file if workbook switched between .xlsx <-> .xlsm
        other_ext = ".xlsx" if ext == ".xlsm" else ".xlsm"
        other_wb = self._recovery_dir / f"{self._session_id}.recover{other_ext}"
        if other_wb.exists():
            other_wb.unlink()

        src_path = bridge.current_file_path
        title = Path(src_path).name if src_path else "Book1"
        saved_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
        encrypted = bool(bridge.has_encryption_password)
        payload = {
            "snapshot_id": self._session_id,
            "workbook_file": target_wb.name,
            "source_path": src_path,
            "title": title,
            "saved_at_utc": saved_at,
            "pid": self._pid,
            "encrypted": encrypted,
        }
        meta_p = self._recovery_dir / f"{self._session_id}.meta.json"
        tmp_meta = self._recovery_dir / f"{self._session_id}.meta.tmp"
        tmp_meta.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        os.replace(tmp_meta, meta_p)
        self._active_wb_path = target_wb
        return AutoRecoverSnapshot(
            snapshot_id=self._session_id,
            meta_path=meta_p,
            workbook_path=target_wb,
            source_path=src_path,
            title=title,
            saved_at_utc=saved_at,
            pid=self._pid,
            encrypted=encrypted,
        )

    def clear_active_snapshot(self) -> None:
        """Delete active session recovery metadata and snapshot files cleanly."""
        if self._recovery_dir is None or not self._recovery_dir.exists():
            self._active_wb_path = None
            return
        for p in (
            self._recovery_dir / f"{self._session_id}.meta.json",
            self._recovery_dir / f"{self._session_id}.meta.tmp",
            self._recovery_dir / f"{self._session_id}.recover.xlsx",
            self._recovery_dir / f"{self._session_id}.recover.xlsm",
            self._recovery_dir / f"{self._session_id}.tmp.xlsx",
            self._recovery_dir / f"{self._session_id}.tmp.xlsm",
        ):
            try:
                if p.exists():
                    p.unlink()
            except OSError:
                pass
        self._active_wb_path = None

    @staticmethod
    def discard_snapshot(snapshot: AutoRecoverSnapshot) -> None:
        """Remove an orphaned recovery snapshot pair cleanly."""
        for p in (snapshot.meta_path, snapshot.workbook_path):
            try:
                if p.exists():
                    p.unlink()
            except OSError:
                pass

    @classmethod
    def find_orphaned_snapshots(
        cls,
        recovery_dir: str | Path | None,
        *,
        ignore_pid: int | None = None,
        pid_alive_fn: Any = None,
    ) -> list[AutoRecoverSnapshot]:
        """Return valid snapshots from terminated/crashed processes, newest first."""
        if recovery_dir is None:
            return []
        root = Path(recovery_dir).resolve()
        if not root.is_dir():
            return []
        cur_pid = int(os.getpid() if ignore_pid is None else ignore_pid)
        alive_check = pid_alive_fn or is_pid_alive
        found: list[AutoRecoverSnapshot] = []
        for meta_p in sorted(root.glob("*.meta.json")):
            try:
                data = json.loads(meta_p.read_text(encoding="utf-8"))
                if not isinstance(data, dict):
                    continue
                wb_rel = str(data.get("workbook_file", "")).strip()
                if not wb_rel:
                    continue
                wb_p = (root / wb_rel).resolve()
                wb_p.relative_to(root)
                if not wb_p.is_file():
                    continue
                snap_pid = int(data.get("pid", 0))
                if snap_pid == cur_pid or (snap_pid > 0 and alive_check(snap_pid)):
                    continue
                found.append(
                    AutoRecoverSnapshot(
                        snapshot_id=str(data.get("snapshot_id") or meta_p.stem),
                        meta_path=meta_p,
                        workbook_path=wb_p,
                        source_path=(str(data["source_path"]) if data.get("source_path") else None),
                        title=str(data.get("title") or "Book1"),
                        saved_at_utc=str(data.get("saved_at_utc") or ""),
                        pid=snap_pid,
                        encrypted=bool(data.get("encrypted", False)),
                    )
                )
            except Exception:  # noqa: BLE001
                continue
        found.sort(key=lambda s: s.saved_at_utc, reverse=True)
        return found
