"""CLI entrypoint for HMS-ECELL."""

from __future__ import annotations

from collections.abc import Sequence
import argparse
import ctypes
import json
import os
import sys
import time

import hms_excel_core

_CLI_STDOUT_FLAGS = ("--version", "--headless-check", "--smoke", "--profile-boot", "--help", "-h")


def _attach_parent_console_if_cli(argv: Sequence[str] | None) -> None:
    """Attach to parent console for GUI-subsystem CLI flags when stdio streams are unbound."""
    if sys.platform != "win32":
        return
    raw_args = list(sys.argv[1:] if argv is None else argv)
    wants_cli = any(arg in _CLI_STDOUT_FLAGS for arg in raw_args)
    stdout_missing = getattr(sys, "stdout", None) is None
    stderr_missing = getattr(sys, "stderr", None) is None
    if not stdout_missing and not stderr_missing:
        return
    if not wants_cli and not stdout_missing and not stderr_missing:
        return
    try:
        kernel32 = ctypes.windll.kernel32
        if wants_cli:
            kernel32.AttachConsole(0xFFFFFFFF)  # ATTACH_PARENT_PROCESS
        if stdout_missing:
            try:
                sys.stdout = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
            except OSError:
                sys.stdout = open(os.devnull, "w", encoding="utf-8")
        if stderr_missing:
            try:
                sys.stderr = open("CONOUT$", "w", encoding="utf-8", errors="replace", buffering=1)
            except OSError:
                sys.stderr = open(os.devnull, "w", encoding="utf-8")
    except OSError:
        pass


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="hms_excel", description="HMS-ECELL desktop spreadsheet")
    parser.add_argument(
        "file",
        nargs="?",
        default=None,
        help="Optional .xlsx, .xlsm, .xlsb, .xls, .csv, or .tsv file to open on launch",
    )
    parser.add_argument(
        "--version",
        action="store_true",
        help="Print core version and Excel grid limits, then exit",
    )
    parser.add_argument(
        "--smoke",
        action="store_true",
        help="Construct ExcelMainWindow cleanly and exit 0",
    )
    parser.add_argument(
        "--headless-check",
        action="store_true",
        help="Run headless SpecLoader, automation, and parallel recalc verification and exit 0",
    )
    parser.add_argument(
        "--portable",
        action="store_true",
        help="Enable Portable Mode (store config & MRU in ./portable_data instead of %%APPDATA%%)",
    )
    parser.add_argument(
        "--profile-boot",
        action="store_true",
        help="Print millisecond cold-boot stage breakdown JSON as [BOOT_PROFILE]",
    )
    parser.add_argument(
        "--com-server",
        "-Embedding",
        "--embedding",
        dest="com_server",
        action="store_true",
        help="Run HMSExcel.Application out-of-process Win32 COM LocalServer loop",
    )
    parser.add_argument(
        "--com-clsid",
        default=None,
        help="Optional override CLSID when hosting --com-server",
    )
    parser.add_argument(
        "--register-files",
        action="store_true",
        help="Register .xlsx/.xlsm/.xlsb/.xls/.csv shell file associations",
    )
    parser.add_argument(
        "--unregister-files",
        action="store_true",
        help="Remove HMS-ECELL shell file associations",
    )
    parser.add_argument(
        "--register-com",
        action="store_true",
        help="Register HMSExcel.Application LocalServer32 COM server in Windows Registry",
    )
    parser.add_argument(
        "--unregister-com",
        action="store_true",
        help="Remove HMSExcel.Application COM registration from Windows Registry",
    )
    parser.add_argument(
        "--all-users",
        action="store_true",
        help="Target HKEY_LOCAL_MACHINE instead of HKEY_CURRENT_USER for registration",
    )
    parser.add_argument(
        "--alias-excel-progid",
        action="store_true",
        help="Opt-in: also map Excel.Application ProgID during --register-com/--unregister-com",
    )
    parser.add_argument(
        "--lang",
        choices=["vi", "en", "ko"],
        default=None,
        help="UI language: vi (Tiếng Việt - default), en (English), ko (한국어)",
    )
    return parser


def _run_headless_check() -> int:
    from hms_excel.automation import Application, XlCalculation
    from hms_excel.spec_loader import SpecLoader
    from hms_excel.ui.ribbon import resolve_app_icon_path

    spec = SpecLoader.default()
    if spec.typelib_type_count != 1036:
        raise RuntimeError(f"Unexpected typelib_type_count: {spec.typelib_type_count}")
    if "XlCalculation" not in spec.enums:
        raise RuntimeError("Missing XlCalculation enum in spec")
    if resolve_app_icon_path(spec) is None:
        raise RuntimeError(f"Missing bundled app_icon: {spec.app_icon}")

    app = Application()
    ws = app.ActiveSheet
    ws.Range("A1").Value = 10
    ws.Range("A2").Formula = "=A1*3+5"
    app.Calculation = XlCalculation.xlCalculationAutomatic
    app.Calculate()
    val = ws.Range("A2").Value
    if val != 35.0:
        raise RuntimeError(f"Unexpected A2 value: {val!r}")
    wf_sum = app.WorksheetFunction.Sum(1, 2, 3, 4)
    if wf_sum != 10.0:
        raise RuntimeError(f"Unexpected WorksheetFunction.Sum result: {wf_sum!r}")
    stats = app.ActiveWorkbook._bridge.recalc_stats()
    if stats["formula_cell_count"] != 1:
        raise RuntimeError(f"Unexpected formula_cell_count: {stats}")
    print(f"HEADLESS_CHECK_OK (typelib={spec.typelib_type_count}, sum={wf_sum})")
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    _attach_parent_console_if_cli(argv)
    t_start = time.perf_counter()
    parser = _build_parser()
    args, _unknown = parser.parse_known_args(list(argv) if argv is not None else None)

    if args.version:
        rows, cols = hms_excel_core.grid_limits()
        print(f"HMS-ECELL v{hms_excel_core.version()} (grid: {rows}x{cols})")
        return 0

    from hms_excel.i18n import set_language
    from hms_excel.runtime_paths import resolve_runtime_paths

    runtime_paths = resolve_runtime_paths(cli_portable=bool(args.portable))
    if args.lang:
        set_language(args.lang, runtime_paths, persist=False)
    t_runtime = time.perf_counter()

    scope = "machine" if args.all_users else "user"
    if args.register_files or args.unregister_files or args.register_com or args.unregister_com:
        from hms_excel.os_integration import (
            register_com_server,
            register_file_associations,
            unregister_com_server,
            unregister_file_associations,
        )

        if args.register_files:
            register_file_associations(scope=scope)
        if args.register_com:
            register_com_server(scope=scope, alias_excel=args.alias_excel_progid)
        if args.unregister_com:
            unregister_com_server(scope=scope, alias_excel=args.alias_excel_progid)
        if args.unregister_files:
            unregister_file_associations(scope=scope)
        return 0

    if args.com_server:
        from hms_excel.automation.com_server import CLSID_HMS_EXCEL_APP, run_com_local_server

        return run_com_local_server(args.com_clsid or CLSID_HMS_EXCEL_APP)

    if args.headless_check:
        return _run_headless_check()

    from PySide6.QtWidgets import QApplication

    app = QApplication.instance()
    if app is None:
        app = QApplication([sys.argv[0] if sys.argv else "hms_excel"])
    t_qt = time.perf_counter()

    from hms_excel.app import ExcelMainWindow

    t_import_app = time.perf_counter()

    from PySide6.QtCore import QLocale

    from hms_excel.bridge import WorkbookBridge

    if QLocale.system().measurementSystem() == QLocale.MeasurementSystem.MetricSystem:
        WorkbookBridge.default_paper = "a4"

    persist_dir = runtime_paths.data_dir if (runtime_paths.portable or not args.smoke) else None
    window = ExcelMainWindow(user_data_dir=persist_dir, runtime_paths=runtime_paths)
    if args.file:
        try:
            window.open_file(args.file)
        except (OSError, ValueError) as exc:
            window.report_open_error(args.file, exc)
    t_win = time.perf_counter()

    window.show()
    app.processEvents()
    t_show = time.perf_counter()

    if not args.smoke and (not args.file or window.bridge.current_file_path is None):
        window.check_and_offer_autorecover()

    if args.profile_boot:
        payload = {
            "runtime_ms": round((t_runtime - t_start) * 1000.0, 2),
            "qt_init_ms": round((t_qt - t_runtime) * 1000.0, 2),
            "app_import_ms": round((t_import_app - t_qt) * 1000.0, 2),
            "window_init_ms": round((t_win - t_import_app) * 1000.0, 2),
            "first_paint_ms": round((t_show - t_win) * 1000.0, 2),
            "total_ms": round((t_show - t_start) * 1000.0, 2),
            "portable": runtime_paths.portable,
            "data_dir": str(runtime_paths.data_dir),
        }
        print(f"[BOOT_PROFILE] {json.dumps(payload, sort_keys=True)}")

    if args.smoke:
        window.close()
        app.processEvents()
        return 0

    return int(app.exec())


if __name__ == "__main__":
    raise SystemExit(main())
