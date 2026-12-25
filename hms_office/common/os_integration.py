"""Windows Registry file-association registration for HMS-OFICE applications."""

from __future__ import annotations

import ctypes
from pathlib import Path
import sys
from typing import Any

from hms_office.branding import APP_SPECS, AppBrandSpec, get_app_spec
from hms_office.common.runtime_paths import resolve_resource_path

if sys.platform == "win32":
    import winreg
else:
    winreg = None  # type: ignore[assignment]

# Dedicated document formats receive both primary ProgID assignment and OpenWithProgids;
# generic shared formats receive OpenWithProgids so we don't hijack browser/text editors.
_GENERIC_SHARED_EXTENSIONS = frozenset({".txt", ".html", ".sqlite", ".db"})
_MANAGED_MARKER_VALUE = "HMSEsuiteManaged"


def resolve_app_exe_for_registration(spec: AppBrandSpec) -> tuple[str, str]:
    """Return ``(executable_path, open_command_prefix)`` for ``spec``."""
    repo_root = Path(__file__).resolve().parents[2]
    candidates: list[Path] = []
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        candidates.append(exe_dir / spec.exe_name)
        candidates.append(exe_dir / spec.key / spec.exe_name)
        candidates.append(exe_dir.parent / spec.exe_name)
        candidates.append(exe_dir.parent / spec.key / spec.exe_name)
    candidates.append(repo_root / "dist" / "hms-esuite-win64" / spec.exe_name)
    candidates.append(repo_root / "dist" / "hms-esuite-win64" / spec.key / spec.exe_name)
    for cand in candidates:
        if cand.is_file():
            exe_s = str(cand.resolve())
            return exe_s, f'"{exe_s}" "%1"'
    py_exe = str(Path(sys.executable).resolve())
    return py_exe, f'"{py_exe}" -m {spec.module_entry} "%1"'


def resolve_filetype_icon_path(spec: AppBrandSpec, ext: str) -> str:
    """Resolve filetype `.ico` for ``ext``, falling back to ``spec``'s app `.ico`."""
    ext_slug = ext.lstrip(".").lower()
    ft_ico = resolve_resource_path(f"resources/icons/filetypes/hms_{ext_slug}.ico")
    if ft_ico is not None and ft_ico.is_file():
        return f"{ft_ico.resolve()},0"
    app_ico = resolve_resource_path(f"resources/icons/{spec.icon_filename}")
    if app_ico is not None and app_ico.is_file():
        return f"{app_ico.resolve()},0"
    exe_path, _ = resolve_app_exe_for_registration(spec)
    return f"{exe_path},0"


def _classes_base(all_users: bool, class_prefix: str = "") -> tuple[Any, str]:
    assert winreg is not None
    if class_prefix:
        clean = class_prefix.strip("\\")
        return winreg.HKEY_CURRENT_USER, clean
    if all_users:
        return winreg.HKEY_LOCAL_MACHINE, r"Software\Classes"
    return winreg.HKEY_CURRENT_USER, r"Software\Classes"


def _software_base(all_users: bool, class_prefix: str = "") -> tuple[Any, str]:
    assert winreg is not None
    if class_prefix:
        clean = class_prefix.strip("\\")
        return winreg.HKEY_CURRENT_USER, f"{clean}\\_Software"
    if all_users:
        return winreg.HKEY_LOCAL_MACHINE, r"Software"
    return winreg.HKEY_CURRENT_USER, r"Software"


def _suite_owned_specs(*, include_ecell: bool = False) -> list[AppBrandSpec]:
    specs: list[AppBrandSpec] = []
    for spec in APP_SPECS:
        if spec.key == "esuite":
            continue
        if spec.key == "ecell" and not include_ecell:
            continue
        specs.append(spec)
    return specs


def _notify_shell_associations_changed() -> None:
    if sys.platform != "win32":
        return
    try:
        # SHCNE_ASSOCCHANGED = 0x08000000, SHCNF_IDLIST = 0x0000
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
    except Exception:
        pass


def register_suite_file_associations(
    *,
    all_users: bool = False,
    include_ecell: bool = False,
    class_prefix: str = "",
) -> dict[str, int]:
    """Register ProgIDs, icons, and extension mappings for HMS-OFICE applications."""
    if winreg is None:
        return {"apps": 0, "extensions": 0}
    root_hive, base_subkey = _classes_base(all_users, class_prefix)
    sw_hive, sw_base = _software_base(all_users, class_prefix)
    apps_count = 0
    exts_count = 0
    capabilities_count = 0
    for spec in _suite_owned_specs(include_ecell=include_ecell):
        exe_path, open_cmd = resolve_app_exe_for_registration(spec)
        app_ico_path = resolve_filetype_icon_path(spec, "")
        with winreg.CreateKey(root_hive, f"{base_subkey}\\{spec.prog_id}") as pk:
            winreg.SetValueEx(pk, "", 0, winreg.REG_SZ, f"{spec.name} ({spec.replaces_label})")
            winreg.SetValueEx(pk, _MANAGED_MARKER_VALUE, 0, winreg.REG_SZ, "1")
        with winreg.CreateKey(root_hive, f"{base_subkey}\\{spec.prog_id}\\DefaultIcon") as dk:
            winreg.SetValueEx(dk, "", 0, winreg.REG_SZ, app_ico_path)
        with winreg.CreateKey(root_hive, f"{base_subkey}\\{spec.prog_id}\\shell\\open\\command") as ck:
            winreg.SetValueEx(ck, "", 0, winreg.REG_SZ, open_cmd)

        with winreg.CreateKey(root_hive, f"{base_subkey}\\Applications\\{spec.exe_name}") as ak:
            winreg.SetValueEx(ak, "FriendlyAppName", 0, winreg.REG_SZ, spec.name)
            winreg.SetValueEx(ak, _MANAGED_MARKER_VALUE, 0, winreg.REG_SZ, "1")
        with winreg.CreateKey(root_hive, f"{base_subkey}\\Applications\\{spec.exe_name}\\shell\\open\\command") as ac:
            winreg.SetValueEx(ac, "", 0, winreg.REG_SZ, open_cmd)
        _delete_tree_safe(root_hive, f"{base_subkey}\\Applications\\{spec.exe_name}\\SupportedTypes")
        with winreg.CreateKey(root_hive, f"{base_subkey}\\Applications\\{spec.exe_name}\\SupportedTypes") as st:
            for ext in spec.extensions:
                winreg.SetValueEx(st, ext, 0, winreg.REG_SZ, "")

        # Windows 10/11 Default Apps Capabilities & RegisteredApplications (Office 16 parity)
        cap_subkey = f"{sw_base}\\HMS Engineering\\HMS-ESUITE\\{spec.name}\\Capabilities"
        if spec.extensions:
            with winreg.CreateKey(sw_hive, cap_subkey) as capk:
                winreg.SetValueEx(capk, "ApplicationName", 0, winreg.REG_SZ, spec.name)
                winreg.SetValueEx(capk, "ApplicationDescription", 0, winreg.REG_SZ, spec.tagline)
                winreg.SetValueEx(capk, "ApplicationIcon", 0, winreg.REG_SZ, app_ico_path)
                winreg.SetValueEx(capk, _MANAGED_MARKER_VALUE, 0, winreg.REG_SZ, "1")
            _delete_tree_safe(sw_hive, f"{cap_subkey}\\FileAssociations")
            with winreg.CreateKey(sw_hive, f"{cap_subkey}\\FileAssociations") as fak:
                for ext in spec.extensions:
                    ext_prog_id = f"{spec.prog_id}.{ext.lstrip('.').upper()}"
                    winreg.SetValueEx(fak, ext, 0, winreg.REG_SZ, ext_prog_id)
            with winreg.CreateKey(sw_hive, f"{sw_base}\\RegisteredApplications") as rak:
                winreg.SetValueEx(rak, spec.name, 0, winreg.REG_SZ, cap_subkey)
            capabilities_count += 1

        for ext in spec.refused_extensions:  # version 0.1.1 took them although it could not read them
            _remove_extension(root_hive, base_subkey, spec, ext)
        for ext in spec.extensions:
            ext_prog_id = f"{spec.prog_id}.{ext.lstrip('.').upper()}"
            ft_icon = resolve_filetype_icon_path(spec, ext)
            with winreg.CreateKey(root_hive, f"{base_subkey}\\{ext_prog_id}") as epk:
                winreg.SetValueEx(epk, "", 0, winreg.REG_SZ, f"{spec.name} {ext.upper()} Document")
                winreg.SetValueEx(epk, _MANAGED_MARKER_VALUE, 0, winreg.REG_SZ, "1")
            with winreg.CreateKey(root_hive, f"{base_subkey}\\{ext_prog_id}\\DefaultIcon") as edk:
                winreg.SetValueEx(edk, "", 0, winreg.REG_SZ, ft_icon)
            with winreg.CreateKey(root_hive, f"{base_subkey}\\{ext_prog_id}\\shell\\open\\command") as eck:
                winreg.SetValueEx(eck, "", 0, winreg.REG_SZ, open_cmd)

            with winreg.CreateKey(root_hive, f"{base_subkey}\\{ext}") as ek:
                if ext not in _GENERIC_SHARED_EXTENSIONS:
                    try:
                        prev_val, _ = winreg.QueryValueEx(ek, "")
                    except OSError:
                        prev_val = ""
                    if prev_val and prev_val != ext_prog_id:
                        winreg.SetValueEx(ek, "HMSEsuitePrevDefault", 0, winreg.REG_SZ, str(prev_val))
                    winreg.SetValueEx(ek, "", 0, winreg.REG_SZ, ext_prog_id)
            with winreg.CreateKey(root_hive, f"{base_subkey}\\{ext}\\OpenWithProgids") as owp:
                winreg.SetValueEx(owp, ext_prog_id, 0, winreg.REG_NONE, b"")
            exts_count += 1
        _ = exe_path
        apps_count += 1

    if not class_prefix:
        _notify_shell_associations_changed()
    return {"apps": apps_count, "extensions": exts_count, "capabilities": capabilities_count}


def _delete_tree_safe(root_hive: Any, subkey: str) -> None:
    assert winreg is not None
    try:
        with winreg.OpenKey(root_hive, subkey, 0, winreg.KEY_ALL_ACCESS) as key:
            while True:
                try:
                    child = winreg.EnumKey(key, 0)
                except OSError:
                    break
                _delete_tree_safe(root_hive, f"{subkey}\\{child}")
        winreg.DeleteKey(root_hive, subkey)
    except OSError:
        pass


def _remove_extension(root_hive: Any, base_subkey: str, spec: AppBrandSpec, ext: str) -> None:
    assert winreg is not None
    ext_prog_id = f"{spec.prog_id}.{ext.lstrip('.').upper()}"
    _delete_tree_safe(root_hive, f"{base_subkey}\\{ext_prog_id}")
    try:
        with winreg.OpenKey(root_hive, f"{base_subkey}\\{ext}\\OpenWithProgids", 0, winreg.KEY_SET_VALUE) as owp:
            try:
                winreg.DeleteValue(owp, ext_prog_id)
            except OSError:
                pass
    except OSError:
        pass
    try:
        with winreg.OpenKey(root_hive, f"{base_subkey}\\{ext}", 0, winreg.KEY_ALL_ACCESS) as ek:
            try:
                cur_val, _ = winreg.QueryValueEx(ek, "")
            except OSError:
                cur_val = ""
            if cur_val == ext_prog_id:
                try:
                    prev_val, _ = winreg.QueryValueEx(ek, "HMSEsuitePrevDefault")
                    winreg.SetValueEx(ek, "", 0, winreg.REG_SZ, str(prev_val))
                    winreg.DeleteValue(ek, "HMSEsuitePrevDefault")
                except OSError:
                    try:
                        winreg.DeleteValue(ek, "")
                    except OSError:
                        pass
    except OSError:
        pass


def unregister_suite_file_associations(
    *,
    all_users: bool = False,
    include_ecell: bool = False,
    class_prefix: str = "",
) -> dict[str, int]:
    """Remove HMS-OFICE file associations and restore previous extension defaults."""
    if winreg is None:
        return {"apps": 0, "extensions": 0}
    root_hive, base_subkey = _classes_base(all_users, class_prefix)
    sw_hive, sw_base = _software_base(all_users, class_prefix)
    apps_count = 0
    exts_count = 0
    capabilities_count = 0
    for spec in _suite_owned_specs(include_ecell=include_ecell):
        _delete_tree_safe(root_hive, f"{base_subkey}\\{spec.prog_id}")
        _delete_tree_safe(root_hive, f"{base_subkey}\\Applications\\{spec.exe_name}")
        _delete_tree_safe(sw_hive, f"{sw_base}\\HMS Engineering\\HMS-ESUITE\\{spec.name}")
        if spec.extensions:
            capabilities_count += 1
        try:
            with winreg.OpenKey(sw_hive, f"{sw_base}\\RegisteredApplications", 0, winreg.KEY_SET_VALUE) as rak:
                try:
                    winreg.DeleteValue(rak, spec.name)
                except OSError:
                    pass
        except OSError:
            pass
        for ext in spec.refused_extensions:
            _remove_extension(root_hive, base_subkey, spec, ext)
        for ext in spec.extensions:
            _remove_extension(root_hive, base_subkey, spec, ext)
            exts_count += 1
        apps_count += 1

    if not class_prefix:
        _notify_shell_associations_changed()
    return {"apps": apps_count, "extensions": exts_count, "capabilities": capabilities_count}
