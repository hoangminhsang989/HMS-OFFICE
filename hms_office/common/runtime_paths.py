"""Portable/installed runtime path resolution for all HMS-OFICE applications."""

from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import sys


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


def resolve_runtime_paths(app_key: str, *, cli_portable: bool = False) -> SuiteRuntimePaths:
    """Resolve portable or AppData paths for ``app_key``."""
    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else _repo_root()
    portable = bool(cli_portable or (exe_dir / ".portable").is_file() or (exe_dir / "portable.flag").is_file())
    if portable:
        data_dir = exe_dir / "Data" / app_key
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
        portable=portable,
    )
