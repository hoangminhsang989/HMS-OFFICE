"""Runtime storage & Portable Mode path resolution for HMS-ECELL."""

from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import sys


@dataclass(frozen=True, slots=True)
class RuntimePaths:
    """Resolved runtime storage directories for Standard or Portable execution."""

    portable: bool
    app_dir: Path
    data_dir: Path
    recent_files_path: Path
    settings_path: Path
    addins_dir: Path
    recovery_dir: Path


def resolve_app_dir(app_dir: str | Path | None = None) -> Path:
    """Resolve the application root directory (next to frozen EXE or repo root)."""
    if app_dir is not None:
        return Path(app_dir).resolve()
    env_app = os.environ.get("HMS_ECELL_APP_DIR", "").strip()
    if env_app:
        return Path(env_app).resolve()
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def is_portable_mode(
    *,
    cli_portable: bool = False,
    app_dir: str | Path | None = None,
) -> bool:
    """Return True if Portable Mode was activated via CLI flag, env var, or ``.portable`` marker."""
    if cli_portable:
        return True
    resolved_app = resolve_app_dir(app_dir)
    if (resolved_app / ".portable").exists():
        return True
    env_flag = os.environ.get("HMS_ECELL_PORTABLE", "").strip().lower()
    return env_flag in ("1", "true", "yes", "on")


def resolve_runtime_paths(
    *,
    cli_portable: bool = False,
    app_dir: str | Path | None = None,
) -> RuntimePaths:
    """Resolve config, MRU, add-in, and recovery paths purely without mutating env or disk."""
    resolved_app = resolve_app_dir(app_dir)
    marker_portable = (resolved_app / ".portable").exists()
    env_portable = os.environ.get("HMS_ECELL_PORTABLE", "").strip().lower() in (
        "1",
        "true",
        "yes",
        "on",
    )
    portable = bool(cli_portable or marker_portable or env_portable)

    env_data = os.environ.get("HMS_ECELL_DATA_DIR", "").strip()
    if cli_portable or marker_portable:
        # Explicit --portable or local .portable marker always binds storage next to the executable/app.
        data_dir = resolved_app / "portable_data"
    elif env_data and app_dir is None:
        data_dir = Path(env_data).resolve()
    elif portable:
        data_dir = resolved_app / "portable_data"
    else:
        appdata = os.environ.get("APPDATA", "").strip()
        base_dir = Path(appdata) if appdata else (Path.home() / "AppData" / "Roaming")
        data_dir = base_dir / "HMS-ECELL"

    return RuntimePaths(
        portable=portable,
        app_dir=resolved_app,
        data_dir=data_dir,
        recent_files_path=data_dir / "recent_files.json",
        settings_path=data_dir / "settings.json",
        addins_dir=data_dir / "addins",
        recovery_dir=data_dir / "recovery",
    )


def get_runtime_paths() -> RuntimePaths:
    """Return active runtime paths respecting process env and ``.portable`` marker."""
    return resolve_runtime_paths()
