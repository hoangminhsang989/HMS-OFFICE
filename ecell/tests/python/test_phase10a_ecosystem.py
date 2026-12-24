from __future__ import annotations

import subprocess
import sys
import time
import uuid
import winreg
import zipfile
from pathlib import Path

import pythoncom
import pytest
import win32com.client

from hms_excel.automation import (
    CLSID_HMS_EXCEL_APP,
    PROGID_HMS_EXCEL_APP,
    make_inproc_dispatch_app,
)
from hms_excel.bridge import WorkbookBridge
from hms_excel.os_integration import (
    EXTENSION_METADATA,
    register_com_server,
    register_file_associations,
    unregister_com_server,
    unregister_file_associations,
)


def _read_reg_default(subkey: str) -> str:
    with winreg.OpenKeyEx(winreg.HKEY_CURRENT_USER, subkey, 0, winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as k:
        val, _ = winreg.QueryValueEx(k, "")
        return str(val)


def test_python_native_xls_and_xlsb_write_and_encrypted_roundtrip(tmp_path: Path):
    bridge = WorkbookBridge()
    bridge.add_sheet("Second")
    bridge.set_cell_input(0, 0, "Báo cáo", sheet="Sheet1")
    bridge.set_cell_input(1, 0, "40", sheet="Sheet1")
    bridge.set_cell_input(1, 1, "=A2*3+SUM(Second!A1:A2)", sheet="Sheet1")
    bridge.set_cell_input(0, 0, "10", sheet="Second")
    bridge.set_cell_input(1, 0, "20", sheet="Second")
    bridge.merge_cells(3, 0, 3, 2, sheet="Sheet1")
    bridge.set_freeze_panes(1, 1, sheet="Sheet1")

    xls_path = tmp_path / "out.xls"
    xlsb_path = tmp_path / "out.xlsb"
    assert Path(bridge.save_xls(xls_path)) == xls_path
    assert Path(bridge.save_xlsb(xlsb_path)) == xlsb_path
    assert xls_path.read_bytes()[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    assert zipfile.is_zipfile(xlsb_path)

    for p in (xls_path, xlsb_path):
        b2 = WorkbookBridge()
        b2.open_file(p)
        assert b2.get_cell_value(0, 0) == "Báo cáo"
        assert b2.get_cell_value(1, 1) == 150.0
        assert b2.get_freeze_panes() == (1, 1)
        assert (3, 0, 3, 2) in b2.merged_ranges()

    # Encrypted .xls and .xlsb roundtrips via save_file(..., password=...)
    enc_xls = tmp_path / "secret.xls"
    enc_xlsb = tmp_path / "secret.xlsb"
    bridge.save_file(enc_xls, password="pw1")
    bridge.save_file(enc_xlsb, password="pw2")

    with pytest.raises(ValueError):
        WorkbookBridge().open_file(enc_xls, password="bad")
    with pytest.raises(ValueError):
        WorkbookBridge().open_file(enc_xlsb, password="bad")

    dec1 = WorkbookBridge()
    dec1.open_file(enc_xls, password="pw1")
    assert dec1.get_cell_value(1, 1) == 150.0

    dec2 = WorkbookBridge()
    dec2.open_file(enc_xlsb, password="pw2")
    assert dec2.get_cell_value(1, 1) == 150.0


def test_inproc_win32_com_idispatch_excel_object_model(tmp_path: Path):
    pythoncom.CoInitialize()
    try:
        app = make_inproc_dispatch_app()
        assert app.Name == "HMS-ECELL"
        assert app.Visible is False
        app.Visible = True
        assert app.Visible is True
        assert app.Workbooks.Count == 1
        wb = app.ActiveWorkbook
        ws = app.ActiveSheet
        ws.Name = "Revenue"
        ws.Range("A1").Value = 25
        ws.Range("B1").Formula = "=A1*4"
        ws.Cells(2, 1).Value = "Total"
        ws.Cells(2, 2).Formula = "=B1+50"
        app.Calculate()
        assert ws.Range("B1").Value == 100.0
        assert ws.Cells(2, 2).Value == 150.0
        assert app.WorksheetFunction.Sum(1, 2, 3, 4) == 10.0

        arr = ws.Range("A1:B2").Value
        assert isinstance(arr, tuple)
        assert arr[0][0] == 25.0 and arr[1][1] == 150.0

        out_xls = tmp_path / "com_out.xls"
        out_xlsb = tmp_path / "com_out.xlsb"
        wb.SaveAs(str(out_xls), 56)
        wb.SaveAs(str(out_xlsb), 50)
        app.Quit()

        reloaded = WorkbookBridge()
        reloaded.open_file(out_xlsb)
        assert reloaded.sheet_names() == ["Revenue"]
        assert reloaded.get_cell_value(1, 1) == 150.0
    finally:
        pythoncom.CoUninitialize()


def test_outproc_localserver_win32_com_dispatch_and_clean_exit(tmp_path: Path):
    test_clsid = "{" + str(uuid.uuid4()).upper() + "}"
    test_progid = f"HMSExcel.TestLocal.{uuid.uuid4().hex[:8]}"
    test_ver_progid = f"{test_progid}.1"
    ready_file = tmp_path / "com_ready.txt"
    out_xlsb = tmp_path / "outproc_saved.xlsb"

    register_com_server(
        executable_args=[
            sys.executable,
            "-m",
            "hms_excel",
            "--com-server",
            "--com-clsid",
            test_clsid,
        ],
        scope="user",
        alias_excel=False,
        clsid=test_clsid,
        progid=test_progid,
        ver_progid=test_ver_progid,
    )
    server_proc: subprocess.Popen[str] | None = None
    pythoncom.CoInitialize()
    try:
        env = {"HMS_EXCEL_COM_READY_FILE": str(ready_file)}
        import os

        full_env = os.environ.copy()
        full_env.update(env)
        server_proc = subprocess.Popen(
            [sys.executable, "-m", "hms_excel", "--com-server", "--com-clsid", test_clsid],
            env=full_env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        deadline = time.monotonic() + 10.0
        while time.monotonic() < deadline and not ready_file.exists():
            assert server_proc.poll() is None, f"COM server exited early: {server_proc.stderr.read() if server_proc.stderr else ''}"
            time.sleep(0.05)
        assert ready_file.exists(), "COM LocalServer did not become ready in time"

        xl = win32com.client.Dispatch(test_progid)
        assert xl.Visible is False
        xl.Visible = True
        assert xl.Visible is True
        ws = xl.ActiveSheet
        ws.Range("A1").Value = 12
        ws.Range("A2").Formula = "=A1*5+3"
        xl.Calculate()
        assert ws.Range("A2").Value == 63.0
        xl.ActiveWorkbook.SaveAs(str(out_xlsb))
        xl.Quit()
        del ws, xl
        import gc

        gc.collect()

        rc = server_proc.wait(timeout=8)
        assert rc == 0

        check = WorkbookBridge()
        check.open_file(out_xlsb)
        assert check.get_cell_value(1, 0) == 63.0
    finally:
        if server_proc is not None and server_proc.poll() is None:
            server_proc.kill()
            server_proc.wait(timeout=5)
        unregister_com_server(
            scope="user",
            alias_excel=False,
            clsid=test_clsid,
            progid=test_progid,
            ver_progid=test_ver_progid,
        )
        pythoncom.CoUninitialize()


def test_isolated_hkcu_file_associations_and_com_registration_cleanup():
    base_subkey = rf"Software\HMS-ECELL-Test-{uuid.uuid4().hex[:8]}\Classes"
    # Pre-seed an unrelated third-party extension owner that unregister must preserve
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, f"{base_subkey}\\.xlsx", 0, winreg.KEY_SET_VALUE) as k:
        winreg.SetValueEx(k, "", 0, winreg.REG_SZ, "ThirdParty.Sheet")

    try:
        reg_files = register_file_associations(
            command_path=r'"C:\Apps\HMS-ECELL\hms-ecell.exe" "%1"',
            icon_path=r"C:\Apps\HMS-ECELL\hms_ecell.ico",
            scope="user",
            base_subkey=base_subkey,
        )
        assert len(reg_files) >= 5
        for ext, (progid, _desc) in EXTENSION_METADATA.items():
            assert (
                _read_reg_default(f"{base_subkey}\\{progid}\\shell\\open\\command")
                == r'"C:\Apps\HMS-ECELL\hms-ecell.exe" "%1"'
            )
            assert (
                _read_reg_default(f"{base_subkey}\\{progid}\\DefaultIcon")
                == r'"C:\Apps\HMS-ECELL\hms_ecell.ico",0'
            )
            with winreg.OpenKeyEx(
                winreg.HKEY_CURRENT_USER, f"{base_subkey}\\{ext}\\OpenWithProgids", 0, winreg.KEY_READ
            ) as owp:
                val, _ = winreg.QueryValueEx(owp, progid)
                assert val == ""

        reg_com = register_com_server(
            executable_args=[r"C:\Apps\HMS-ECELL\hms-ecell.exe", "--com-server"],
            scope="user",
            alias_excel=False,
            classes_root_subkey=base_subkey,
        )
        assert reg_com
        assert _read_reg_default(f"{base_subkey}\\{PROGID_HMS_EXCEL_APP}\\CLSID") == CLSID_HMS_EXCEL_APP
        assert (
            _read_reg_default(f"{base_subkey}\\CLSID\\{CLSID_HMS_EXCEL_APP}\\LocalServer32")
            == r'"C:\Apps\HMS-ECELL\hms-ecell.exe" --com-server'
        )
        with pytest.raises(FileNotFoundError):
            winreg.OpenKeyEx(winreg.HKEY_CURRENT_USER, f"{base_subkey}\\Excel.Application", 0, winreg.KEY_READ)

        # Unregister cleanly restores state while preserving ThirdParty.Sheet
        unregister_com_server(scope="user", alias_excel=False, classes_root_subkey=base_subkey)
        unregister_file_associations(scope="user", base_subkey=base_subkey)
        assert _read_reg_default(f"{base_subkey}\\.xlsx") == "ThirdParty.Sheet"
        with pytest.raises(FileNotFoundError):
            winreg.OpenKeyEx(winreg.HKEY_CURRENT_USER, f"{base_subkey}\\HMS-ECELL.xlsx", 0, winreg.KEY_READ)
        with pytest.raises(FileNotFoundError):
            winreg.OpenKeyEx(winreg.HKEY_CURRENT_USER, f"{base_subkey}\\{PROGID_HMS_EXCEL_APP}", 0, winreg.KEY_READ)
    finally:
        # Remove temporary test root hive subkey
        root_test_key = base_subkey.rsplit("\\", 1)[0]
        from hms_excel.os_integration import _delete_reg_tree_if_exists

        _delete_reg_tree_if_exists(winreg.HKEY_CURRENT_USER, root_test_key)
