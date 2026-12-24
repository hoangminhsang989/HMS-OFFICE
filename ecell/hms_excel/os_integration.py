"""Windows OS shell file association and COM LocalServer registration helpers."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any

try:
    import winreg
except ImportError:  # pragma: no cover - non-Windows
    winreg = None  # type: ignore[assignment]

from .automation.com_server import (
    CLSID_HMS_EXCEL_APP,
    COM_APP_DESC,
    PROGID_HMS_EXCEL_APP,
    PROGID_HMS_EXCEL_APP_VER,
    resolve_bundled_typelib_path,
)
from .automation.typelib_builder import TYPELIB_DOC, TYPELIB_GUID
from .spec_loader import resolve_resource_path

SUPPORTED_EXTENSIONS: tuple[str, ...] = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb", ".xls", ".ods", ".csv")

EXTENSION_METADATA: dict[str, tuple[str, str]] = {
    ".xlsx": ("HMS-ECELL.xlsx", "HMS-ECELL Spreadsheet Workbook"),
    ".xlsm": ("HMS-ECELL.xlsm", "HMS-ECELL Macro-Enabled Workbook"),
    ".xltx": ("HMS-ECELL.xltx", "HMS-ECELL Spreadsheet Template"),
    ".xltm": ("HMS-ECELL.xltm", "HMS-ECELL Macro-Enabled Template"),
    ".xlsb": ("HMS-ECELL.xlsb", "HMS-ECELL Binary Workbook"),
    ".xls": ("HMS-ECELL.xls", "HMS-ECELL Legacy 97-2003 Workbook"),
    ".ods": ("HMS-ECELL.ods", "HMS-ECELL OpenDocument Spreadsheet"),
    ".csv": ("HMS-ECELL.csv", "HMS-ECELL Comma-Separated Values"),
}

EXTENSION_ICON_FILES: dict[str, str] = {
    ".xlsx": "resources/icons/filetypes/hms_xlsx.ico",
    ".xlsm": "resources/icons/filetypes/hms_xlsm.ico",
    ".xltx": "resources/icons/filetypes/hms_xltx.ico",
    ".xltm": "resources/icons/filetypes/hms_xltm.ico",
    ".xlsb": "resources/icons/filetypes/hms_xlsb.ico",
    ".xls": "resources/icons/filetypes/hms_xls.ico",
    ".ods": "resources/icons/filetypes/hms_ods.ico",
    ".csv": "resources/icons/filetypes/hms_csv.ico",
}


def resolve_icon_path(ext: str | None = None) -> str:
    """Resolve the bundled HMS-ECELL application or per-extension `.ico` path (frozen or source tree)."""
    rel = "resources/icons/hms_ecell.ico"
    if ext:
        norm = ext.strip().lower()
        if not norm.startswith("."):
            norm = f".{norm}"
        rel = EXTENSION_ICON_FILES.get(norm, rel)
    found = resolve_resource_path(rel)
    if found is not None and found.exists():
        return str(found)
    if rel != "resources/icons/hms_ecell.ico":
        app_found = resolve_resource_path("resources/icons/hms_ecell.ico")
        if app_found is not None and app_found.exists():
            return str(app_found)
    if getattr(sys, "frozen", False):
        return str(Path(sys.executable).resolve())
    return str(Path(__file__).resolve().parent.parent / rel)


def resolve_launch_command(command_path: str | None = None) -> str:
    """Build shell open command string for frozen `.exe` or Python module execution."""
    if command_path:
        raw = command_path.strip()
        if "%1" in raw:
            return raw
        return f'"{raw}" "%1"'
    if getattr(sys, "frozen", False):
        return f'"{Path(sys.executable).resolve()}" "%1"'
    return f'"{Path(sys.executable).resolve()}" -m hms_excel "%1"'


def resolve_com_server_command(executable_args: list[str] | None = None) -> str:
    """Build LocalServer32 command string launching ``--com-server`` cleanly."""
    if executable_args:
        parts = []
        for idx, a in enumerate(executable_args):
            already_quoted = a.startswith('"') and a.endswith('"')
            if not already_quoted and (idx == 0 or " " in a):
                parts.append(f'"{a}"')
            else:
                parts.append(a)
        return " ".join(parts)
    if getattr(sys, "frozen", False):
        return f'"{Path(sys.executable).resolve()}" --com-server'
    return f'"{Path(sys.executable).resolve()}" -m hms_excel --com-server'


def _root_hive(scope: str) -> Any:
    if winreg is None:
        raise RuntimeError("Windows Registry (winreg) is unavailable on this platform")
    norm = scope.strip().lower()
    if norm in ("machine", "system", "hklm", "all_users"):
        return winreg.HKEY_LOCAL_MACHINE
    if norm in ("user", "hkcu", "current_user"):
        return winreg.HKEY_CURRENT_USER
    raise ValueError(f"Unsupported registration scope: {scope!r}")


def _normalize_subkey(base_subkey: str, leaf: str) -> str:
    clean_base = base_subkey.strip("\\/")
    clean_leaf = leaf.strip("\\/")
    return f"{clean_base}\\{clean_leaf}" if clean_base else clean_leaf


def _set_reg_value(
    hive: Any,
    subkey: str,
    name: str | None,
    value: str,
) -> None:
    with winreg.CreateKeyEx(hive, subkey, 0, winreg.KEY_SET_VALUE | winreg.KEY_WOW64_64KEY) as key:
        winreg.SetValueEx(key, name or "", 0, winreg.REG_SZ, value)


def _delete_reg_value_if_exists(hive: Any, subkey: str, value_name: str) -> bool:
    try:
        with winreg.OpenKeyEx(hive, subkey, 0, winreg.KEY_SET_VALUE | winreg.KEY_WOW64_64KEY) as key:
            winreg.DeleteValue(key, value_name)
            return True
    except FileNotFoundError:
        return False


def _delete_reg_tree_if_exists(hive: Any, subkey: str) -> bool:
    try:
        with winreg.OpenKeyEx(hive, subkey, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as key:
            subkeys: list[str] = []
            idx = 0
            while True:
                try:
                    subkeys.append(winreg.EnumKey(key, idx))
                    idx += 1
                except OSError:
                    break
        for child in subkeys:
            _delete_reg_tree_if_exists(hive, f"{subkey}\\{child}")
        winreg.DeleteKeyEx(hive, subkey, winreg.KEY_WOW64_64KEY, 0)
        return True
    except FileNotFoundError:
        return False


def register_file_associations(
    *,
    command_path: str | None = None,
    icon_path: str | None = None,
    scope: str = "user",
    base_subkey: str = r"Software\Classes",
) -> dict[str, str]:
    """Register HMS-ECELL ProgIDs, OpenWithProgids entries, and Applications shell verbs."""
    hive = _root_hive(scope)
    cmd = resolve_launch_command(command_path)
    app_ico = str(icon_path) if icon_path else resolve_icon_path()
    written: dict[str, str] = {}

    for ext, (progid, desc) in EXTENSION_METADATA.items():
        ext_ico = str(icon_path) if icon_path else resolve_icon_path(ext)
        progid_key = _normalize_subkey(base_subkey, progid)
        _set_reg_value(hive, progid_key, None, desc)
        _set_reg_value(hive, f"{progid_key}\\DefaultIcon", None, f'"{ext_ico}",0')
        _set_reg_value(hive, f"{progid_key}\\shell\\open\\command", None, cmd)
        written[progid_key] = cmd

        # Preserve existing default extension owner; advertise via OpenWithProgids cleanly.
        owp_key = _normalize_subkey(base_subkey, f"{ext}\\OpenWithProgids")
        _set_reg_value(hive, owp_key, progid, "")
        written[f"{owp_key}\\{progid}"] = ""

    app_name = Path(sys.executable).name if getattr(sys, "frozen", False) else "hms-ecell.exe"
    app_key = _normalize_subkey(base_subkey, f"Applications\\{app_name}")
    _set_reg_value(hive, app_key, "FriendlyAppName", "HMS-ECELL")
    _set_reg_value(hive, f"{app_key}\\DefaultIcon", None, f'"{app_ico}",0')
    _set_reg_value(hive, f"{app_key}\\shell\\open\\command", None, cmd)
    for ext in SUPPORTED_EXTENSIONS:
        _set_reg_value(hive, f"{app_key}\\SupportedTypes", ext, "")
    written[app_key] = cmd

    return written


def unregister_file_associations(
    *,
    scope: str = "user",
    base_subkey: str = r"Software\Classes",
) -> list[str]:
    """Remove HMS-ECELL shell keys & OpenWithProgids entries without deleting shared extension keys."""
    hive = _root_hive(scope)
    removed: list[str] = []

    for ext, (progid, _) in EXTENSION_METADATA.items():
        progid_key = _normalize_subkey(base_subkey, progid)
        if _delete_reg_tree_if_exists(hive, progid_key):
            removed.append(progid_key)
        owp_key = _normalize_subkey(base_subkey, f"{ext}\\OpenWithProgids")
        if _delete_reg_value_if_exists(hive, owp_key, progid):
            removed.append(f"{owp_key}\\{progid}")

    app_names = {"hms-ecell.exe"}
    if getattr(sys, "frozen", False):
        app_names.add(Path(sys.executable).name)
    for app_name in sorted(app_names):
        app_key = _normalize_subkey(base_subkey, f"Applications\\{app_name}")
        if _delete_reg_tree_if_exists(hive, app_key):
            removed.append(app_key)

    return removed


def register_com_server(
    *,
    executable_args: list[str] | None = None,
    scope: str = "user",
    alias_excel: bool = False,
    classes_root_subkey: str = r"Software\Classes",
    clsid: str = CLSID_HMS_EXCEL_APP,
    progid: str = PROGID_HMS_EXCEL_APP,
    ver_progid: str = PROGID_HMS_EXCEL_APP_VER,
    typelib_path: str | Path | None = None,
    typelib_guid: str = TYPELIB_GUID,
) -> dict[str, str]:
    """Register HMSExcel.Application LocalServer32 CLSID + ProgID + TypeLib in Windows Registry."""
    hive = _root_hive(scope)
    local_cmd = resolve_com_server_command(executable_args)
    written: dict[str, str] = {}

    clsid_key = _normalize_subkey(classes_root_subkey, f"CLSID\\{clsid}")
    _set_reg_value(hive, clsid_key, None, COM_APP_DESC)
    _set_reg_value(hive, f"{clsid_key}\\LocalServer32", None, local_cmd)
    _set_reg_value(hive, f"{clsid_key}\\ProgID", None, ver_progid)
    _set_reg_value(hive, f"{clsid_key}\\VersionIndependentProgID", None, progid)
    _set_reg_value(
        hive,
        f"{clsid_key}\\PythonCOM",
        None,
        "hms_excel.automation.com_server.ComExcelApplication",
    )
    _set_reg_value(
        hive,
        f"{clsid_key}\\PythonCOMPolicy",
        None,
        "hms_excel.automation.com_server.TypeLibDynamicPolicy",
    )
    _set_reg_value(hive, f"{clsid_key}\\PythonCOMPath", None, os.fspath(Path(__file__).resolve().parent.parent))
    written[f"{clsid_key}\\LocalServer32"] = local_cmd

    should_write_tlb = (
        clsid.lower() == CLSID_HMS_EXCEL_APP.lower()
        or typelib_path is not None
        or typelib_guid.lower() != TYPELIB_GUID.lower()
    )
    tlb = Path(typelib_path).resolve() if typelib_path is not None else resolve_bundled_typelib_path()
    if should_write_tlb and tlb is not None and tlb.is_file():
        _set_reg_value(hive, f"{clsid_key}\\TypeLib", None, typelib_guid)
        _set_reg_value(hive, f"{clsid_key}\\Version", None, "1.0")
        tlb_base = _normalize_subkey(classes_root_subkey, f"TypeLib\\{typelib_guid}\\1.0")
        _set_reg_value(hive, tlb_base, None, TYPELIB_DOC)
        _set_reg_value(hive, f"{tlb_base}\\FLAGS", None, "0")
        _set_reg_value(hive, f"{tlb_base}\\HELPDIR", None, str(tlb.parent))
        _set_reg_value(hive, f"{tlb_base}\\0\\win64", None, str(tlb))
        written[f"{tlb_base}\\0\\win64"] = str(tlb)

    progid_key = _normalize_subkey(classes_root_subkey, progid)
    _set_reg_value(hive, progid_key, None, COM_APP_DESC)
    _set_reg_value(hive, f"{progid_key}\\CLSID", None, clsid)
    _set_reg_value(hive, f"{progid_key}\\CurVer", None, ver_progid)
    written[progid_key] = clsid

    ver_key = _normalize_subkey(classes_root_subkey, ver_progid)
    _set_reg_value(hive, ver_key, None, COM_APP_DESC)
    _set_reg_value(hive, f"{ver_key}\\CLSID", None, clsid)
    written[ver_key] = clsid

    # Explicit opt-in only: never touch Microsoft Office Excel.Application unless commanded
    if alias_excel:
        xl_key = _normalize_subkey(classes_root_subkey, "Excel.Application")
        _set_reg_value(hive, xl_key, None, COM_APP_DESC)
        _set_reg_value(hive, f"{xl_key}\\CLSID", None, clsid)
        _set_reg_value(hive, f"{xl_key}\\CurVer", None, progid)
        written[xl_key] = clsid

    return written


def unregister_com_server(
    *,
    scope: str = "user",
    alias_excel: bool = False,
    classes_root_subkey: str = r"Software\Classes",
    clsid: str = CLSID_HMS_EXCEL_APP,
    progid: str = PROGID_HMS_EXCEL_APP,
    ver_progid: str = PROGID_HMS_EXCEL_APP_VER,
    typelib_guid: str = TYPELIB_GUID,
    remove_typelib: bool | None = None,
) -> list[str]:
    """Unregister HMSExcel.Application CLSID, ProgID, and TypeLib keys cleanly."""
    hive = _root_hive(scope)
    removed: list[str] = []

    rels = [f"CLSID\\{clsid}", progid, ver_progid]
    should_remove_tlb = (
        remove_typelib
        if remove_typelib is not None
        else (clsid.lower() == CLSID_HMS_EXCEL_APP.lower() or typelib_guid.lower() != TYPELIB_GUID.lower())
    )
    if should_remove_tlb:
        rels.append(f"TypeLib\\{typelib_guid}")

    for rel in rels:
        full = _normalize_subkey(classes_root_subkey, rel)
        if _delete_reg_tree_if_exists(hive, full):
            removed.append(full)

    if alias_excel:
        xl_key = _normalize_subkey(classes_root_subkey, "Excel.Application")
        try:
            with winreg.OpenKeyEx(hive, f"{xl_key}\\CLSID", 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as key:
                val, _ = winreg.QueryValueEx(key, "")
            if str(val).lower() == clsid.lower():
                if _delete_reg_tree_if_exists(hive, xl_key):
                    removed.append(xl_key)
        except FileNotFoundError:
            pass

    return removed
