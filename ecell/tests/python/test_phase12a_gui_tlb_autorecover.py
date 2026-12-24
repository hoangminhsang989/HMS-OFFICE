"""Phase 12A tests: GUI-subsystem AttachConsole, COM TypeLib (.tlb) PowerShell dot-notation, and AutoRecover."""

from __future__ import annotations

import gc
import json
import os
from pathlib import Path
import struct
import subprocess
import sys
import time
import uuid
import winreg

from PySide6.QtCore import qInstallMessageHandler
from PySide6.QtWidgets import QApplication
import pytest

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture()
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


@pytest.fixture()
def qt_warnings():
    captured: list[str] = []

    def handler(msg_type, _ctx, msg):  # noqa: ANN001, ANN202
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if QApplication.platformName() == "offscreen" and (
                "This plugin does not support" in msg
                or "Point size <= 0 (-0.750000)" in msg
            ):
                return
            captured.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield captured
    finally:
        qInstallMessageHandler(prev)


def _read_pe_subsystem(exe_path: Path) -> int:
    data = exe_path.read_bytes()
    pe_offset = struct.unpack_from("<I", data, 0x3C)[0]
    assert data[pe_offset : pe_offset + 4] == b"PE\x00\x00"
    opt_offset = pe_offset + 24
    # PE32+ IMAGE_OPTIONAL_HEADER64.Subsystem sits at offset +68
    return int(struct.unpack_from("<H", data, opt_offset + 68)[0])


def test_phase12a_gui_subsystem_spec_and_cli_attach_console(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    spec_text = (REPO_ROOT / "hms_excel.spec").read_text(encoding="utf-8")
    assert "console=False," in spec_text

    iss_text = (REPO_ROOT / "scripts" / "installer.iss").read_text(encoding="utf-8")
    assert ".xltx, .xltm" in iss_text and ".ods" in iss_text

    import ctypes
    import io
    from hms_excel import __main__ as cli_main

    attached_calls: list[int] = []
    monkeypatch.setattr(ctypes.windll.kernel32, "AttachConsole", lambda pid: attached_calls.append(pid) or 0)
    orig_stdout, orig_stderr = sys.stdout, sys.stderr
    monkeypatch.setattr(sys, "stdout", None)
    monkeypatch.setattr(sys, "stderr", None)
    try:
        rc = cli_main.main(["--version"])
        assert rc == 0
        assert attached_calls == [0xFFFFFFFF]
        assert sys.stdout is not None and sys.stderr is not None
    finally:
        for stream, orig in ((sys.stdout, orig_stdout), (sys.stderr, orig_stderr)):
            if stream is not None and stream is not orig and not getattr(stream, "closed", True):
                stream.close()

    # Partial redirection: stdout is already bound while stderr is None (--version > file.txt)
    buf_out = io.StringIO()
    monkeypatch.setattr(sys, "stdout", buf_out)
    monkeypatch.setattr(sys, "stderr", None)
    try:
        rc_partial = cli_main.main(["--version"])
        assert rc_partial == 0
        assert "HMS-ECELL" in buf_out.getvalue()
        assert sys.stderr is not None
    finally:
        if sys.stderr is not None and sys.stderr is not orig_stderr and not getattr(sys.stderr, "closed", True):
            sys.stderr.close()

    # Source --headless-check + --smoke --profile-boot remain quiet-import and fast
    proc_hl = subprocess.run(
        [sys.executable, "-m", "hms_excel", "--headless-check"],
        cwd=str(REPO_ROOT),
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert proc_hl.returncode == 0, proc_hl.stderr
    assert "HEADLESS_CHECK_OK" in proc_hl.stdout

    # Check packaged EXE when built (present on main after package_release.bat)
    pkg_exe = REPO_ROOT / "dist" / "hms-ecell-windows-x64" / "hms-ecell.exe"
    if pkg_exe.is_file():
        assert _read_pe_subsystem(pkg_exe) == 2  # IMAGE_SUBSYSTEM_WINDOWS_GUI (zero console window)
        assert (pkg_exe.parent / "_internal" / "hms_excel" / "bin" / "hms_excel.tlb").is_file()
        assert (pkg_exe.parent / "_internal" / "hms_excel" / "bin" / "WebView2Loader.dll").is_file()

        ver_res = subprocess.run([str(pkg_exe), "--version"], capture_output=True, text=True, timeout=20)
        assert ver_res.returncode == 0
        assert "HMS-ECELL v" in ver_res.stdout

        hl_res = subprocess.run([str(pkg_exe), "--headless-check"], capture_output=True, text=True, timeout=20)
        assert hl_res.returncode == 0
        assert "HEADLESS_CHECK_OK" in hl_res.stdout

        smoke_res = subprocess.run(
            [str(pkg_exe), "--smoke", "--profile-boot"],
            capture_output=True,
            text=True,
            timeout=30,
        )
        assert smoke_res.returncode == 0
        assert "[BOOT_PROFILE]" in smoke_res.stdout


def test_phase12a_typelib_inproc_registry_and_powershell_dot_notation(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import pythoncom
    from hms_excel.automation import com_server
    from hms_excel.automation.typelib_builder import TYPELIB_GUID, build_typelib_file
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.os_integration import (
        _delete_reg_tree_if_exists,
        register_com_server,
        unregister_com_server,
    )

    tlb_path = build_typelib_file(tmp_path / "hms_excel_test.tlb")
    assert tlb_path.is_file() and tlb_path.stat().st_size > 10_000
    # Rebuilding over an existing .tlb succeeds atomically
    tlb_path = build_typelib_file(tlb_path)
    assert tlb_path.is_file() and tlb_path.stat().st_size > 10_000

    loaded = pythoncom.LoadTypeLib(str(tlb_path))
    ti_names = {loaded.GetTypeInfo(i).GetDocumentation(-1)[0] for i in range(loaded.GetTypeInfoCount())}
    assert {"_Application", "Application", "Workbooks", "_Workbook", "_Worksheet", "Range", "Areas", "WorksheetFunction"} <= ti_names

    # Reset cached typelib transiently via monkeypatch so process state is restored cleanly
    monkeypatch.setenv("HMS_EXCEL_TYPELIB_PATH", str(tlb_path))
    monkeypatch.setattr(com_server, "_CACHED_TYPELIB", None)
    monkeypatch.setattr(com_server, "_CACHED_TYPELIB_FAILED", False)
    monkeypatch.setattr(com_server, "_TYPELIB_INDEXED", False)
    monkeypatch.setattr(com_server, "_CACHED_TYPEINFOS", {})

    pythoncom.CoInitialize()
    try:
        app = com_server.make_inproc_dispatch_app()
        assert app._oleobj_.GetTypeInfoCount() == 1
        assert app._oleobj_.GetTypeInfo(0).GetDocumentation(-1)[0] == "_Application"
        assert app.Workbooks._oleobj_.GetTypeInfoCount() == 1
        assert app.ActiveSheet.Range("A1").Areas._oleobj_.GetTypeInfoCount() == 1
        assert app.WorksheetFunction.Sum(1, 2, 3, 4) == 10.0
        app.Quit()
    finally:
        pythoncom.CoUninitialize()

    # Non-default CLSID without typelib_path must NOT overwrite shared default TYPELIB_GUID
    isolated_root = rf"Software\HMSExcelTest_{uuid.uuid4().hex[:8]}"
    other_clsid = "{" + str(uuid.uuid4()).upper() + "}"
    try:
        wrote_no_tlb = register_com_server(
            executable_args=[sys.executable, "-m", "hms_excel", "--com-server", "--com-clsid", other_clsid],
            scope="user",
            classes_root_subkey=isolated_root,
            clsid=other_clsid,
            progid="HMSExcel.NoTlbPollute",
            ver_progid="HMSExcel.NoTlbPollute.1",
        )
        assert not any("TypeLib" in k for k in wrote_no_tlb)
        with pytest.raises(FileNotFoundError):
            winreg.OpenKeyEx(
                winreg.HKEY_CURRENT_USER,
                rf"{isolated_root}\TypeLib\{TYPELIB_GUID}",
                0,
                winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
            )
    finally:
        unregister_com_server(
            scope="user",
            classes_root_subkey=isolated_root,
            clsid=other_clsid,
            progid="HMSExcel.NoTlbPollute",
            ver_progid="HMSExcel.NoTlbPollute.1",
        )
        _delete_reg_tree_if_exists(winreg.HKEY_CURRENT_USER, isolated_root)

    # Verify TypeLib + Policy registry write & clean removal under isolated HKCU prefix
    reg_root = rf"Software\HMSExcelTest_{uuid.uuid4().hex[:8]}"
    test_clsid = "{" + str(uuid.uuid4()).upper() + "}"
    test_tlb_guid = "{" + str(uuid.uuid4()).upper() + "}"
    written = register_com_server(
        executable_args=[sys.executable, "-m", "hms_excel", "--com-server"],
        scope="user",
        classes_root_subkey=reg_root,
        clsid=test_clsid,
        progid="HMSExcel.TlbRegTest",
        ver_progid="HMSExcel.TlbRegTest.1",
        typelib_path=tlb_path,
        typelib_guid=test_tlb_guid,
    )
    try:
        with winreg.OpenKeyEx(
            winreg.HKEY_CURRENT_USER,
            rf"{reg_root}\TypeLib\{test_tlb_guid}\1.0\0\win64",
            0,
            winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
        ) as k:
            val, _ = winreg.QueryValueEx(k, "")
            assert Path(str(val)) == tlb_path
        with winreg.OpenKeyEx(
            winreg.HKEY_CURRENT_USER,
            rf"{reg_root}\CLSID\{test_clsid}\PythonCOMPolicy",
            0,
            winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
        ) as k2:
            pol_val, _ = winreg.QueryValueEx(k2, "")
            assert pol_val == "hms_excel.automation.com_server.TypeLibDynamicPolicy"
        assert any("win64" in k for k in written)
    finally:
        unregister_com_server(
            scope="user",
            classes_root_subkey=reg_root,
            clsid=test_clsid,
            progid="HMSExcel.TlbRegTest",
            ver_progid="HMSExcel.TlbRegTest.1",
            typelib_guid=test_tlb_guid,
            remove_typelib=True,
        )
        with pytest.raises(FileNotFoundError):
            winreg.OpenKeyEx(
                winreg.HKEY_CURRENT_USER,
                rf"{reg_root}\TypeLib\{test_tlb_guid}",
                0,
                winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
            )
        with pytest.raises(FileNotFoundError):
            winreg.OpenKeyEx(
                winreg.HKEY_CURRENT_USER,
                rf"{reg_root}\CLSID\{test_clsid}",
                0,
                winreg.KEY_READ | winreg.KEY_WOW64_64KEY,
            )
        _delete_reg_tree_if_exists(winreg.HKEY_CURRENT_USER, reg_root)

    # Real PowerShell 5.1 dot-notation COM integration test (zero InvokeMember!)
    ps_clsid = "{" + str(uuid.uuid4()).upper() + "}"
    ps_progid = f"HMSExcel.PSDot.{uuid.uuid4().hex[:8]}"
    ps_tlb_guid = "{" + str(uuid.uuid4()).upper() + "}"
    ready_file = tmp_path / "ps_com_ready.txt"
    register_com_server(
        executable_args=[sys.executable, "-m", "hms_excel", "--com-server", "--com-clsid", ps_clsid],
        scope="user",
        clsid=ps_clsid,
        progid=ps_progid,
        ver_progid=f"{ps_progid}.1",
        typelib_path=tlb_path,
        typelib_guid=ps_tlb_guid,
    )
    saved_xlsx = tmp_path / "ps_dot_out.xlsx"
    server_proc: subprocess.Popen[str] | None = None
    try:
        full_env = os.environ.copy()
        prev_pp = full_env.get("PYTHONPATH", "")
        full_env["PYTHONPATH"] = (
            f"{REPO_ROOT}{os.pathsep}{prev_pp}" if prev_pp else str(REPO_ROOT)
        )
        full_env["HMS_EXCEL_TYPELIB_PATH"] = str(tlb_path)
        full_env["HMS_EXCEL_COM_READY_FILE"] = str(ready_file)
        server_proc = subprocess.Popen(
            [sys.executable, "-m", "hms_excel", "--com-server", "--com-clsid", ps_clsid],
            cwd=str(REPO_ROOT),
            env=full_env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        deadline = time.monotonic() + 12.0
        while time.monotonic() < deadline and not ready_file.exists():
            assert server_proc.poll() is None, (
                f"COM server exited early: {server_proc.stderr.read() if server_proc.stderr else ''}"
            )
            time.sleep(0.05)
        assert ready_file.exists(), "COM LocalServer did not become ready in time"

        ps_cmd = f"""
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject '{ps_progid}'
$wb = $xl.Workbooks.Add()
$ws = $wb.ActiveSheet
$ws.Name = 'PowerShellOK'
$ws.Range('A1').Value = 25
$ws.Range('B1').Formula = '=A1*4'
$ws.Cells.Item(2, 1).Value = 10
$ws.Cells(2, 2).Formula = '=A2*5'
$areas = $ws.Range('A1:B2').Areas.Count
$xl.Calculate()
$b1 = $ws.Range('B1').Value
$b2 = $ws.Cells(2, 2).Value
$wf = $xl.WorksheetFunction.Sum(1, 2, 3, 4)
$sname = $ws.Name
$rng = $ws.Range('A1:B2')
$cells_cnt = $rng.Cells.Count
$cells_addr = $rng.Cells.Address($false, $false)
$item_val = $rng.Cells.Item(2, 2).Value
$cell_direct = $rng.Cells(2, 1).Value
$ws.Range('A1').Borders.Item(9).LineStyle = 1
$border_ls = $ws.Range('A1').Borders.Item(9).LineStyle
$wb.SaveAs('{str(saved_xlsx)}', 51)
$xl.Quit()
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($rng)
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($ws)
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
Write-Output "DOT_OK:$b1`:$b2`:$wf`:$areas`:$sname`:$cells_cnt`:$cells_addr`:$item_val`:$cell_direct`:$border_ls"
"""
        res = subprocess.run(
            ["powershell.exe", "-NoProfile", "-Command", ps_cmd],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            timeout=35,
        )
        assert res.returncode == 0, res.stderr or res.stdout
        assert "DOT_OK:100:50:10:1:PowerShellOK:4:A1:B2:50:10:1" in res.stdout, res.stdout
        assert saved_xlsx.is_file()
        assert server_proc.wait(timeout=10) == 0

        verify_wb = WorkbookBridge()
        verify_wb.open_file(saved_xlsx)
        assert verify_wb.get_cell_value(0, 1) == 100.0
        assert verify_wb.get_cell_value(1, 1) == 50.0
        assert "PowerShellOK" in verify_wb.sheet_names()
    finally:
        if server_proc is not None and server_proc.poll() is None:
            server_proc.kill()
            server_proc.wait(timeout=5)
        unregister_com_server(
            scope="user",
            clsid=ps_clsid,
            progid=ps_progid,
            ver_progid=f"{ps_progid}.1",
            typelib_guid=ps_tlb_guid,
            remove_typelib=True,
        )
        gc.collect()


def test_phase12a_autorecover_portable_backstage_and_crash_recovery(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    from hms_excel.app import ExcelMainWindow
    from hms_excel.autorecover import AutoRecoverManager, is_pid_alive
    from hms_excel.bridge import WorkbookBridge
    from hms_excel.runtime_paths import resolve_runtime_paths

    # Real Win32 PID liveness: current PID, elevated System PID 4 (ERROR_ACCESS_DENIED == 5), dead PID
    assert is_pid_alive(os.getpid()) is True
    assert is_pid_alive(4) is True
    assert is_pid_alive(999_999_999) is False

    # 1. Portable mode routes recovery_dir strictly under app_dir/portable_data/recovery
    port_app = tmp_path / "portable_bundle"
    port_app.mkdir(parents=True)
    (port_app / ".portable").write_text("portable\n", encoding="utf-8")
    rt = resolve_runtime_paths(app_dir=port_app)
    assert rt.portable is True
    assert rt.recovery_dir == (port_app / "portable_data" / "recovery").resolve()

    # 2. AutoRecoverManager preserves dirty/current_file_path and detects only dead PIDs cleanly
    br = WorkbookBridge()
    br.set_cell_input(0, 0, "CrashVal")
    br.set_cell_input(0, 1, "=12*4")
    br.set_vba_source_module("Mod1", "Standard", "Public Function F() As Long\nF = 7\nEnd Function\n")
    assert br.is_dirty is True
    assert br.current_file_path is None

    dead_mgr = AutoRecoverManager(rt.recovery_dir, session_id="crashed_sess", pid=999_999)
    snap = dead_mgr.save_snapshot(br)
    assert snap is not None and snap.workbook_path.suffix == ".xlsm" and snap.workbook_path.is_file()
    assert br.is_dirty is True
    assert br.current_file_path is None

    # Path traversal in crafted .meta.json must be ignored cleanly
    evil_meta = rt.recovery_dir / "evil.meta.json"
    evil_meta.write_text(
        json.dumps({"snapshot_id": "evil", "workbook_file": "../../outside.xlsx", "pid": 999998}),
        encoding="utf-8",
    )

    live_mgr = AutoRecoverManager(rt.recovery_dir, session_id="live_sess", pid=os.getpid())
    live_snap = live_mgr.save_snapshot(br)
    assert live_snap is not None

    orphans = AutoRecoverManager.find_orphaned_snapshots(
        rt.recovery_dir,
        ignore_pid=os.getpid(),
        pid_alive_fn=lambda pid: pid == os.getpid(),
    )
    assert [o.snapshot_id for o in orphans] == ["crashed_sess"]
    live_mgr.clear_active_snapshot()
    evil_meta.unlink()

    # 3. ExcelMainWindow Backstage Options + ui_prefs.json persistence + startup crash recovery
    win = ExcelMainWindow(user_data_dir=rt.data_dir, runtime_paths=rt)
    assert win.autorecover_enabled() is True
    assert win.autorecover_interval_minutes() == 10

    win.open_backstage("Options")
    win.backstage.autorecover_spin.setValue(3)
    win.backstage.autorecover_chk.setChecked(False)
    win.backstage.autorecover_chk.setChecked(True)
    win.close_backstage()
    assert win.autorecover_interval_minutes() == 3

    prefs = json.loads((rt.data_dir / "ui_prefs.json").read_text(encoding="utf-8"))
    assert prefs["autorecover_enabled"] is True
    assert prefs["autorecover_interval_minutes"] == 3

    # Recover crashed snapshot cleanly without auto-trusting VBA or polluting Recent Files
    offered_titles: list[str] = []
    outcome = win.check_and_offer_autorecover(
        prompt_handler=lambda lst: offered_titles.extend(s.title for s in lst) or "recover"
    )
    assert outcome == "recovered"
    assert offered_titles == ["Book1"]
    assert win.bridge.get_cell_value(0, 0) == "CrashVal"
    assert win.bridge.get_cell_value(0, 1) == 48.0
    assert win.bridge.trusted_macros is False
    assert win.bridge.is_dirty is True
    assert win.bridge.current_file_path is None
    assert not any(".recover." in p for p in win.bridge.recent_files)
    assert win.list_orphaned_autorecover() == []

    # Active session snapshot is written on trigger_autorecover_save() and cleaned up on save / normal close
    cur_snap = win.trigger_autorecover_save(force=True)
    assert cur_snap is not None and cur_snap.meta_path.is_file()
    win.save_file(tmp_path / "saved_clean.xlsx")
    assert not cur_snap.meta_path.exists()
    assert not cur_snap.workbook_path.exists()

    win.bridge.set_cell_input(0, 2, "SecondUnsaved")
    cur_snap2 = win.trigger_autorecover_save(force=True)
    assert cur_snap2 is not None and cur_snap2.meta_path.is_file()
    win.close()
    assert not cur_snap2.meta_path.exists()
    assert not cur_snap2.workbook_path.exists()

    # New instance picks up persisted AutoRecover interval = 3 cleanly (even before open_backstage)
    win2 = ExcelMainWindow(user_data_dir=rt.data_dir, runtime_paths=rt)
    assert win2.autorecover_enabled() is True
    assert win2.autorecover_interval_minutes() == 3
    assert win2.backstage.autorecover_spin.value() == 3
    win2.close()

    # 4. Password-encrypted workbooks keep snapshots encrypted on disk & preserve encryption password
    secret_src = tmp_path / "secret_src.xlsx"
    enc_src = WorkbookBridge()
    enc_src.set_cell_input(0, 0, "OriginalSecret")
    enc_src.save_xlsx(secret_src, password="TopSecret99")

    win_enc = ExcelMainWindow(user_data_dir=rt.data_dir, runtime_paths=rt)
    win_enc.open_file(secret_src, password="TopSecret99")
    win_enc.bridge.set_cell_input(0, 0, "ModifiedSecret")
    enc_mgr = AutoRecoverManager(rt.recovery_dir, session_id="enc_crash", pid=999_998)
    enc_snap = enc_mgr.save_snapshot(win_enc.bridge)
    assert enc_snap is not None and enc_snap.encrypted is True
    assert "TopSecret99" not in enc_snap.meta_path.read_text(encoding="utf-8")
    with pytest.raises(ValueError):
        WorkbookBridge().open_file(enc_snap.workbook_path)
    win_enc.close()

    win_enc2 = ExcelMainWindow(user_data_dir=rt.data_dir, runtime_paths=rt)
    # Wrong password preserves orphaned snapshot without deleting user recovery data
    deferred_res = win_enc2.check_and_offer_autorecover(
        prompt_handler=lambda _: "recover",
        password="WrongPassword",
    )
    assert deferred_res == "deferred"
    assert enc_snap.meta_path.is_file() and enc_snap.workbook_path.is_file()

    # Correct password recovers contents, preserves encryption password & source path, leaves MRU clean
    rec_res = win_enc2.check_and_offer_autorecover(
        prompt_handler=lambda _: "recover",
        password="TopSecret99",
    )
    assert rec_res == "recovered"
    assert win_enc2.bridge.get_cell_value(0, 0) == "ModifiedSecret"
    assert win_enc2.bridge.has_encryption_password is True
    assert win_enc2.bridge.current_file_path == str(secret_src)
    assert not any(".recover." in p for p in win_enc2.bridge.recent_files)
    assert not enc_snap.meta_path.exists()
    win_enc2.save_file()
    win_enc2.close()

    with pytest.raises(ValueError):
        WorkbookBridge().open_file(secret_src)
    verify_enc = WorkbookBridge()
    verify_enc.open_file(secret_src, password="TopSecret99")
    assert verify_enc.get_cell_value(0, 0) == "ModifiedSecret"

    assert not qt_warnings, f"Unexpected Qt warnings: {qt_warnings}"
