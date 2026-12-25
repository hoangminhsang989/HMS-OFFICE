"""Portable/installed runtime path resolution for all HMS-OFICE applications."""

from __future__ import annotations

from dataclasses import dataclass
from functools import lru_cache
import json
import os
from pathlib import Path
import sys
import time
from typing import Any
import uuid

PORTABLE_VARIABLE = "HMS_ESUITE_PORTABLE"  # set by --portable


@dataclass(frozen=True, slots=True)
class SuiteRuntimePaths:
    """Resolved app root, resource root, and per-app writable data directory."""

    app_key: str
    install_dir: Path
    resource_root: Path
    data_dir: Path
    portable: bool


def _repo_root() -> Path:
    return Path(__file__).resolve().parents[2]


def resolve_resource_path(rel_path: str) -> Path | None:
    """Locate ``rel_path`` in frozen PyInstaller directory or repository root."""
    clean = rel_path.strip().lstrip("/\\")
    if not clean or ".." in clean:
        return None
    roots: list[Path] = []
    if getattr(sys, "frozen", False):
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            roots.append(Path(meipass))
        exe_dir = Path(sys.executable).resolve().parent
        roots.append(exe_dir)
        roots.append(exe_dir / "_internal")
    roots.append(_repo_root())
    for root in roots:
        cand = root / clean
        if cand.exists():
            return cand
    return None


@lru_cache(maxsize=8)
def _may_write_in(folder: Path) -> bool:
    probe = folder / f".~{uuid.uuid4().hex[:8]}"
    try:
        probe.write_bytes(b"")
        probe.unlink()
    except OSError:
        return False
    return True


def portable_data_root(*, cli_portable: bool = False) -> Path | None:
    """The ``Data`` folder beside the program when it runs portable, else None.

    A portable copy on a write-protected stick or a read-only share keeps its settings in AppData.
    """
    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _repo_root()
    if not (
        cli_portable
        or os.environ.get(PORTABLE_VARIABLE) == "1"
        or (exe_dir / ".portable").is_file()
        or (exe_dir / "portable.flag").is_file()
    ):
        return None
    root = exe_dir / "Data"
    return root if _may_write_in(root if root.is_dir() else exe_dir) else None


def write_small_json(path: Path, data: Any) -> bool:
    """Write settings or lists the program can do without: a failure must never stop the user's work."""
    tmp = path.with_name(f".{path.stem}.{os.getpid()}.tmp")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        for attempt in range(6):
            try:
                os.replace(tmp, path)
                return True
            except PermissionError:  # another app of the suite is reading it
                if attempt == 5:
                    raise
                time.sleep(0.03)
    except OSError:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
    return False


def resolve_runtime_paths(app_key: str, *, cli_portable: bool = False) -> SuiteRuntimePaths:
    """Resolve portable or AppData paths for ``app_key``."""
    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _repo_root()
    portable_root = portable_data_root(cli_portable=cli_portable)
    if portable_root is not None:
        data_dir = portable_root / app_key
    else:
        appdata = os.environ.get("APPDATA")
        base = Path(appdata) if appdata else Path.home()
        data_dir = base / "HMS-ESUITE" / app_key
    resource_root = resolve_resource_path("resources") or (_repo_root() / "resources")
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=exe_dir,
        resource_root=resource_root.parent if resource_root.name == "resources" else resource_root,
        data_dir=data_dir,
        portable=portable_root is not None,
    )
