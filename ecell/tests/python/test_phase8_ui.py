from __future__ import annotations

import io
import os
from pathlib import Path
import struct
import subprocess
import zipfile

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtGui import QKeySequence
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.automation import Application, run_automation_script
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import (
    AutomationConsoleDialog,
    RecalcDiagnosticsDialog,
    VbaInspectorDialog,
    XllManagerDialog,
)
from hms_excel_core import PyWorkbook


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, _ctx, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if "This plugin does not support propagateSizeHints()" in msg:
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def _compress_ovba_literals(raw: bytes) -> bytes:
    out = bytearray([0x01])
    pos = 0
    while pos < len(raw):
        chunk = raw[pos : pos + 2048]
        pos += len(chunk)
        payload = bytearray()
        idx = 0
        while idx < len(chunk):
            block = chunk[idx : idx + 8]
            idx += len(block)
            payload.append(0x00)
            payload.extend(block)
        header = 0xB000 | (len(payload) - 1)
        out.extend(struct.pack("<H", header))
        out.extend(payload)
    return bytes(out)


def _build_local_xlsm(module_name: str, source_text: str, *, include_document_mod: bool = False) -> bytes:
    dir_buf = bytearray()

    def rec_u32(rec_id: int, val: int) -> None:
        dir_buf.extend(struct.pack("<HII", rec_id, 4, val))

    def rec_u16(rec_id: int, val: int) -> None:
        dir_buf.extend(struct.pack("<HIH", rec_id, 2, val))

    def rec_bytes(rec_id: int, data: bytes) -> None:
        dir_buf.extend(struct.pack("<HI", rec_id, len(data)))
        dir_buf.extend(data)

    rec_u32(0x0001, 3)
    rec_u32(0x0002, 0x0409)
    rec_u32(0x0014, 0x0409)
    rec_u16(0x0003, 1252)
    rec_bytes(0x0004, b"UiVbaBook")
    dir_buf.extend(struct.pack("<HIHI", 0x0005, 0, 0x0040, 0))
    dir_buf.extend(struct.pack("<HIHI", 0x0006, 0, 0x003D, 0))
    rec_u32(0x0007, 0)
    rec_u32(0x0008, 0)
    dir_buf.extend(struct.pack("<HIIH", 0x0009, 4, 1, 0))
    dir_buf.extend(struct.pack("<HIHI", 0x000C, 0, 0x003C, 0))
    rec_u16(0x000F, 2 if include_document_mod else 1)
    rec_u16(0x0013, 0xFFFF)

    def _emit_mod_dir(name: str, is_doc: bool) -> None:
        nb = name.encode("ascii")
        nu = name.encode("utf-16-le")
        rec_bytes(0x0019, nb)
        rec_bytes(0x0047, nu)
        dir_buf.extend(struct.pack("<HI", 0x001A, len(nb)) + nb)
        dir_buf.extend(struct.pack("<HI", 0x0032, len(nu)) + nu)
        dir_buf.extend(struct.pack("<HIHI", 0x001C, 0, 0x0048, 0))
        rec_u32(0x0031, 0)
        rec_u32(0x001E, 0)
        rec_u16(0x002C, 0xFFFF)
        type_rec = 0x0022 if is_doc else 0x0021
        dir_buf.extend(struct.pack("<HIHI", type_rec, 0, 0x002B, 0))

    _emit_mod_dir(module_name, False)
    if include_document_mod:
        _emit_mod_dir("ThisWorkbook", True)
    dir_buf.extend(struct.pack("<HI", 0x0010, 0))

    dir_stream = _compress_ovba_literals(bytes(dir_buf))
    mod_stream = _compress_ovba_literals(source_text.encode("cp1252"))
    doc_stream = _compress_ovba_literals(b"Private Sub Workbook_Open()\r\nEnd Sub\r\n")
    proj_lines = [f"Module={module_name}", 'Name="UiVbaBook"']
    if include_document_mod:
        proj_lines.insert(0, "Document=ThisWorkbook/&H00000000")
    project_stream = ("\r\n".join(proj_lines) + "\r\n").encode("ascii")

    sec_sz = 512
    mini_sec_sz = 64
    mini_sectors: list[bytes] = []
    mini_fat: list[int] = []

    def alloc_mini(data: bytes) -> tuple[int, int]:
        start = len(mini_sectors)
        chunks = [data[i : i + mini_sec_sz].ljust(mini_sec_sz, b"\x00") for i in range(0, len(data), mini_sec_sz)]
        for idx, blk in enumerate(chunks):
            ms_id = len(mini_sectors)
            mini_sectors.append(blk)
            mini_fat.append(ms_id + 1 if idx + 1 < len(chunks) else 0xFFFFFFFE)
        return start, len(data)

    m_dir_start, m_dir_sz = alloc_mini(dir_stream)
    m_mod_start, m_mod_sz = alloc_mini(mod_stream)
    m_doc_start, m_doc_sz = alloc_mini(doc_stream)
    m_proj_start, m_proj_sz = alloc_mini(project_stream)
    mini_stream_bytes = b"".join(mini_sectors)
    while len(mini_fat) < 128:
        mini_fat.append(0xFFFFFFFF)
    mini_fat_sec = struct.pack("<128I", *mini_fat[:128])

    data_sectors: list[bytes] = [b"\x00" * sec_sz, b"\x00" * sec_sz, b"\x00" * sec_sz]
    fat_entries: list[int] = [0xFFFFFFFD, 2, 0xFFFFFFFE]

    def alloc_regular(data: bytes) -> int:
        start = len(data_sectors)
        chunks = [data[i : i + sec_sz].ljust(sec_sz, b"\x00") for i in range(0, len(data), sec_sz)] or [b"\x00" * sec_sz]
        for idx, blk in enumerate(chunks):
            sec_id = len(data_sectors)
            data_sectors.append(blk)
            fat_entries.append(sec_id + 1 if idx + 1 < len(chunks) else 0xFFFFFFFE)
        return start

    mini_fat_sec_start = alloc_regular(mini_fat_sec)
    mini_stream_sec_start = alloc_regular(mini_stream_bytes)

    def dir_entry(name: str, obj_type: int, left: int, right: int, child: int, start_sec: int, size: int) -> bytes:
        raw_name = name.encode("utf-16-le") + b"\x00\x00"
        buf = bytearray(128)
        buf[0:64] = raw_name[:64].ljust(64, b"\x00")
        struct.pack_into("<HBBIII", buf, 64, len(raw_name), obj_type, 1, left, right, child)
        struct.pack_into("<IQ", buf, 116, start_sec, size)
        return bytes(buf)

    NOSTREAM = 0xFFFFFFFF
    entries = [
        dir_entry("Root Entry", 5, NOSTREAM, NOSTREAM, 1, mini_stream_sec_start, len(mini_stream_bytes)),
        dir_entry("PROJECT", 2, 2, NOSTREAM, NOSTREAM, m_proj_start, m_proj_sz),
        dir_entry("VBA", 1, NOSTREAM, NOSTREAM, 3, 0, 0),
        dir_entry("dir", 2, NOSTREAM, 4, NOSTREAM, m_dir_start, m_dir_sz),
        dir_entry(module_name, 2, NOSTREAM, 5 if include_document_mod else NOSTREAM, NOSTREAM, m_mod_start, m_mod_sz),
    ]
    if include_document_mod:
        entries.append(dir_entry("ThisWorkbook", 2, NOSTREAM, NOSTREAM, NOSTREAM, m_doc_start, m_doc_sz))
    dir_bytes = b"".join(entries).ljust(2 * sec_sz, b"\x00")
    data_sectors[1] = dir_bytes[:sec_sz]
    data_sectors[2] = dir_bytes[sec_sz : 2 * sec_sz]
    while len(fat_entries) < 128:
        fat_entries.append(0xFFFFFFFF)
    data_sectors[0] = struct.pack("<128I", *fat_entries[:128])

    header = bytearray(sec_sz)
    header[0:8] = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
    struct.pack_into("<HHHHHH", header, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
    struct.pack_into("<II", header, 44, 1, 1)
    struct.pack_into("<III", header, 56, 4096, mini_fat_sec_start, 1)
    struct.pack_into("<II", header, 68, 0xFFFFFFFE, 0)
    struct.pack_into("<109I", header, 76, 0, *([0xFFFFFFFF] * 108))
    vba_bin = bytes(header) + b"".join(data_sectors)

    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "50")
    wb.set_cell_input("Sheet1", 1, 0, "=DoublePlus(A1, 7)")
    base = bytes(wb.save_xlsx_bytes())
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                text = data.decode("utf-8").replace(
                    "</Types>",
                    '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                )
                text = text.replace(
                    "spreadsheetml.sheet.main+xml",
                    "spreadsheetml.sheet.macroEnabled.main+xml",
                )
                data = text.encode("utf-8")
            elif info.filename == "xl/_rels/workbook.xml.rels":
                text = data.decode("utf-8").replace(
                    "</Relationships>",
                    '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
                )
                data = text.encode("utf-8")
            zout.writestr(info.filename, data)
        zout.writestr("xl/vbaProject.bin", vba_bin)
    return out.getvalue()


def test_developer_ribbon_statusbar_record_toggle_and_automation_console(qapp, tmp_path: Path, qt_warnings) -> None:
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    assert win.ribbon.tab_labels() == [
        "Trang chủ",
        "Chèn",
        "Bố cục trang",
        "Công thức",
        "Dữ liệu",
        "Xem lại",
        "Hiển thị",
        "Trợ giúp",
        "Nhà phát triển",
    ]
    win.ribbon.select_tab("Developer")
    assert win.ribbon.current_tab() == "Nhà phát triển"

    for cid in (
        "developer.automation",
        "developer.record_macro",
        "developer.vba_inspector",
        "developer.xll_manager",
        "developer.perf_stats",
    ):
        btn = win.ribbon.command_button(cid)
        assert btn is not None, f"Missing Developer button {cid}"
        assert not btn.icon().isNull()
        assert btn.toolTip()

    rec_ribbon_btn = win.ribbon.command_button("developer.record_macro")
    assert rec_ribbon_btn is not None
    assert rec_ribbon_btn.isCheckable() is True
    assert rec_ribbon_btn.isChecked() is False

    rec_status_btn = win.status_bar.macro_record_btn
    assert rec_status_btn.isCheckable() is True
    assert rec_status_btn.isChecked() is False
    assert "Ghi" in rec_status_btn.text()

    # Toggle recording ON from StatusBar -> Ribbon button syncs automatically
    rec_status_btn.click()
    qapp.processEvents()
    assert win.bridge.is_macro_recording() is True
    assert rec_status_btn.isChecked() is True
    assert "Đang ghi" in rec_status_btn.text()
    assert rec_ribbon_btn.isChecked() is True
    assert "Dừng" in rec_ribbon_btn.text()

    # Perform real UI edits while recording
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.commit_edit("10")
    win.grid_canvas.jump_to_a1("A2")
    win.grid_canvas.commit_edit("25")
    win.grid_canvas.jump_to_a1("A3")
    win.grid_canvas.commit_edit("=SUM(A1:A2)")
    win.grid_canvas.jump_to_a1("A1:A3")
    win.ribbon.command_button("home.bold").click()
    qapp.processEvents()

    # Toggle recording OFF from Ribbon -> StatusBar syncs automatically
    rec_ribbon_btn.click()
    qapp.processEvents()
    assert win.bridge.is_macro_recording() is False
    assert rec_ribbon_btn.isChecked() is False
    assert rec_status_btn.isChecked() is False
    assert "Ghi" in rec_status_btn.text()

    # Open Automation Console from Ribbon
    win.ribbon.trigger_command("developer.automation")
    qapp.processEvents()
    console = win.automation_console_dialog()
    assert isinstance(console, AutomationConsoleDialog)
    assert console.isVisible() is True

    # Load Recorded Macro
    console.load_macro_btn.click()
    qapp.processEvents()
    script = console.script_edit.toPlainText()
    assert 'ws.Range("A1").Value = 10' in script
    assert "=SUM(A1:A2)" in script
    assert ".Font.Bold = True" in script

    # Save & reopen .py file cleanly
    py_file = tmp_path / "recorded_macro.py"
    assert console.save_script_file(py_file) is True
    assert py_file.read_text(encoding="utf-8") == script

    # Replay recorded macro onto a fresh bridge via AutomationConsoleDialog
    replay_bridge = WorkbookBridge()
    replay_console = AutomationConsoleDialog(replay_bridge)
    assert replay_console.open_script_file(py_file) is True
    assert replay_console.run_script() is True
    assert replay_bridge.get_cell_value(2, 0) == 35.0
    assert replay_bridge.get_cell_style(0, 0)["font"]["bold"] is True
    replay_console.close()

    # Test snippet selector, Clear Macro, script stdout, and blocked import error handling
    if console.snippet_combo.count() > 1:
        console.snippet_combo.setCurrentIndex(1)
        qapp.processEvents()
        assert len(console.script_edit.toPlainText().strip()) > 0

    console.script_edit.setPlainText('ws.Range("C1").Value = 77\nprint("SCRIPT_OK", ws.Range("C1").Value)')
    assert console.run_script() is True
    assert win.bridge.get_cell_value(0, 2) == 77.0
    assert "SCRIPT_OK" in console.output_log.toPlainText()

    console.script_edit.setPlainText("import os\nprint(os.getcwd())")
    assert console.run_script() is False
    assert "blocked" in console.output_log.toPlainText().lower()

    console.clear_macro_btn.click()
    qapp.processEvents()
    assert win.bridge.recorded_macro_actions() == []

    console.close()
    win.close()
    assert qt_warnings == []


def test_macro_recorder_set_cells_bulk_undo_baseline_via_python() -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "PreEdit")
    bridge.start_macro_recording()
    bridge.set_cell_input(1, 0, "KeepAction")
    assert len(bridge.recorded_macro_actions()) == 1

    # Bulk insert resets undo stack without corrupting recorder baseline
    assert bridge.set_cells_bulk([(2, 0, "BulkCell")]) == 1
    assert bridge.can_undo() is False
    assert bridge.is_macro_recording() is True
    assert len(bridge.recorded_macro_actions()) == 1

    bridge.set_cell_input(3, 0, "RevertiblePostBulk")
    assert len(bridge.recorded_macro_actions()) == 2
    assert bridge.undo() is True
    actions = bridge.recorded_macro_actions()
    assert len(actions) == 1
    assert actions[0]["target"] == "A2"


def test_vba_inspector_dialog_xlsm_modules_udf_eval_and_add_module(qapp, tmp_path: Path, qt_warnings) -> None:
    vba_src = (
        'Attribute VB_Name = "MathUdf"\r\n'
        "Public Function DoublePlus(ByVal x As Double, Optional ByVal bias As Double = 1) As Double\r\n"
        "    DoublePlus = x * 2 + bias\r\n"
        "End Function\r\n"
        "Public Function BadExec() As String\r\n"
        '    BadExec = Shell("calc.exe")\r\n'
        "End Function\r\n"
    )
    xlsm_path = tmp_path / "ui_vba_test.xlsm"
    xlsm_path.write_bytes(_build_local_xlsm("MathUdf", vba_src))

    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    win.open_file(xlsm_path)
    qapp.processEvents()

    assert win.bridge.get_cell_value(1, 0) == 107.0

    win.ribbon.trigger_command("developer.vba_inspector")
    qapp.processEvents()
    dlg = win.vba_inspector_dialog()
    assert isinstance(dlg, VbaInspectorDialog)
    assert dlg.isVisible() is True
    assert "UiVbaBook" in dlg.project_info_label.text()
    assert dlg.module_list.count() == 1
    assert "DoublePlus" in dlg.source_edit.toPlainText()
    assert "VB_Name" in dlg.metadata_edit.toPlainText()
    assert dlg.procedures_list.count() >= 2

    # Evaluate UDF via interactive tester
    dlg.udf_name_edit.setText("DoublePlus")
    dlg.udf_args_edit.setText("10, 5")
    dlg.eval_udf_btn.click()
    qapp.processEvents()
    assert "25" in dlg.udf_result_label.text()

    # Sandbox blocked function shows error without crashing
    dlg.udf_name_edit.setText("BadExec")
    dlg.udf_args_edit.setText("")
    dlg.eval_udf_btn.click()
    qapp.processEvents()
    assert "blocked" in dlg.udf_result_label.text().lower() or "error" in dlg.udf_result_label.text().lower()

    # Add a new Standard VBA module and recalculate formula cell
    dlg.module_name_edit.setText("CustomMod")
    dlg.add_module_btn.click()
    qapp.processEvents()
    dlg.source_edit.setPlainText(
        "Public Function AddTen(ByVal v As Double) As Double\n    AddTen = v + 10\nEnd Function\n"
    )
    dlg.save_module_btn.click()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 1, "=AddTen(32)")
    assert win.bridge.get_cell_value(0, 1) == 42.0

    dlg.close()
    win.close()
    assert qt_warnings == []


def test_xll_manager_dialog_load_calculate_x86_rejection_and_unload(qapp, tmp_path: Path, qt_warnings) -> None:
    xll_rs = tmp_path / "ui_test_xll.rs"
    xll_bin = tmp_path / "ui_test_xll.xll"
    xll_rs.write_text(
        r"""
use std::ffi::c_void;

const XLTYPE_NUM: u32 = 0x0001;
const XLTYPE_STR: u32 = 0x0002;
const XLTYPE_ERR: u32 = 0x0010;
const XLTYPE_MISSING: u32 = 0x0080;
const XLTYPE_NIL: u32 = 0x0100;
const XL_FREE: i32 = 0x4000;
const XL_GET_NAME: i32 = 0x4009;
const XLF_REGISTER: i32 = 149;

#[repr(C)]
#[derive(Copy, Clone)]
pub union XlVal12 {
    pub num: f64,
    pub str_ptr: *mut u16,
    pub err: i32,
    pub w: i32,
    pub _pad: [u64; 3],
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlOper12 {
    pub val: XlVal12,
    pub xltype: u32,
}

type MdCallBack12Fn = unsafe extern "C" fn(i32, i32, *mut *mut XlOper12, *mut XlOper12) -> i32;

extern "system" {
    fn GetModuleHandleA(lpModuleName: *const u8) -> *mut c_void;
    fn GetProcAddress(hModule: *mut c_void, lpProcName: *const u8) -> *mut c_void;
}

unsafe fn resolve_md12() -> Option<MdCallBack12Fn> {
    let hmod = GetModuleHandleA(b"hms_excel_core.pyd\0".as_ptr());
    if hmod.is_null() { return None; }
    let sym = GetProcAddress(hmod, b"MdCallBack12\0".as_ptr());
    if sym.is_null() { return None; }
    Some(std::mem::transmute::<*mut c_void, MdCallBack12Fn>(sym))
}

fn xlstr(s: &str) -> (*mut u16, usize, XlOper12) {
    let chars: Vec<u16> = s.encode_utf16().collect();
    let cap = chars.len() + 2;
    let mut v = Vec::with_capacity(cap);
    v.push(chars.len() as u16);
    v.extend_from_slice(&chars);
    v.push(0);
    let ptr = Box::into_raw(v.into_boxed_slice()) as *mut u16;
    (ptr, cap, XlOper12 { val: XlVal12 { str_ptr: ptr }, xltype: XLTYPE_STR })
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoOpen() -> i32 {
    let Some(cb) = resolve_md12() else { return 0; };
    let mut x_dll = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    if cb(XL_GET_NAME, 0, std::ptr::null_mut(), &mut x_dll) != 0 { return 0; }
    let (p1, l1, mut o_proc) = xlstr("UiXllDouble");
    let (p2, l2, mut o_type) = xlstr("BB$");
    let (p3, l3, mut o_fn) = xlstr("UiXllDouble");
    let (p4, l4, mut o_args) = xlstr("x");
    let mut o_macro = XlOper12 { val: XlVal12 { num: 1.0 }, xltype: XLTYPE_NUM };
    let mut o_miss = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_MISSING };
    let mut res1 = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut reg1: [*mut XlOper12; 7] = [&mut x_dll, &mut o_proc, &mut o_type, &mut o_fn, &mut o_args, &mut o_macro, &mut o_miss];
    let rc1 = cb(XLF_REGISTER, 7, reg1.as_mut_ptr(), &mut res1);

    let (q1, ql1, mut q_proc) = xlstr("UiXllVol");
    let (q2, ql2, mut q_type) = xlstr("BB!");
    let (q3, ql3, mut q_fn) = xlstr("UiXllVol");
    let (q4, ql4, mut q_args) = xlstr("x");
    let mut res2 = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut reg2: [*mut XlOper12; 7] = [&mut x_dll, &mut q_proc, &mut q_type, &mut q_fn, &mut q_args, &mut o_macro, &mut o_miss];
    let rc2 = cb(XLF_REGISTER, 7, reg2.as_mut_ptr(), &mut res2);

    let mut free_res = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut free_args: [*mut XlOper12; 1] = [&mut x_dll];
    cb(XL_FREE, 1, free_args.as_mut_ptr(), &mut free_res);

    for (p, l) in [(p1, l1), (p2, l2), (p3, l3), (p4, l4), (q1, ql1), (q2, ql2), (q3, ql3), (q4, ql4)] {
        let _ = Box::from_raw(std::slice::from_raw_parts_mut(p, l));
    }
    if rc1 == 0 && rc2 == 0 && (res1.xltype & 0x0FFF) != XLTYPE_ERR && (res2.xltype & 0x0FFF) != XLTYPE_ERR { 1 } else { 0 }
}

#[no_mangle]
pub extern "C" fn xlAutoClose() -> i32 { 1 }

#[no_mangle]
pub extern "C" fn UiXllDouble(x: f64) -> f64 { x * 2.0 }

#[no_mangle]
pub extern "C" fn UiXllVol(x: f64) -> f64 { x + 1.0 }
""",
        encoding="utf-8",
    )
    proc = subprocess.run(
        ["rustc", "--crate-type", "cdylib", "-O", "-o", str(xll_bin), str(xll_rs)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr

    # Synthetic minimal 32-bit x86 (0x014c) PE stub to always test x86 architectural rejection
    x86_stub = tmp_path / "dummy_x86.xll"
    pe_hdr = bytearray(0x100)
    pe_hdr[0:2] = b"MZ"
    struct.pack_into("<I", pe_hdr, 0x3C, 0x80)
    pe_hdr[0x80:0x84] = b"PE\x00\x00"
    struct.pack_into("<H", pe_hdr, 0x84, 0x014C)
    x86_stub.write_bytes(bytes(pe_hdr))

    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.ribbon.trigger_command("developer.xll_manager")
    qapp.processEvents()
    dlg = win.xll_manager_dialog()
    assert isinstance(dlg, XllManagerDialog)
    assert dlg.isVisible() is True

    # 32-bit x86 binary displays inline error banner cleanly without crashing
    dlg.path_edit.setText(str(x86_stub))
    dlg.load_btn.click()
    qapp.processEvents()
    assert dlg.error_banner.isVisible() is True
    assert "32-bit" in dlg.error_banner.text() or "0x014c" in dlg.error_banner.text()
    assert dlg.addins_table.rowCount() == 0

    office_xlcall = Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\XLCALL32.DLL")
    if office_xlcall.exists():
        # Phase 10D supports valid 32-bit x86 PEs via out-of-process hms_xll_host32 IPC
        dlg.path_edit.setText(str(office_xlcall))
        dlg.load_btn.click()
        qapp.processEvents()
        assert dlg.error_banner.isVisible() is False
        assert dlg.addins_table.rowCount() == 1
        assert dlg.addins_table.item(0, 1).text() == "x86 (32-bit IPC)"
        dlg.addins_table.selectRow(0)
        dlg.unload_btn.click()
        qapp.processEvents()
        assert dlg.addins_table.rowCount() == 0

    # Load real 64-bit XLL
    dlg.path_edit.setText(str(xll_bin))
    dlg.load_btn.click()
    qapp.processEvents()
    assert dlg.error_banner.isVisible() is False
    assert dlg.addins_table.rowCount() == 1
    assert dlg.functions_table.rowCount() == 2

    udf_rows = {
        dlg.functions_table.item(r, 0).text(): (
            dlg.functions_table.item(r, 1).text(),
            dlg.functions_table.item(r, 2).text(),
            dlg.functions_table.item(r, 3).text(),
        )
        for r in range(dlg.functions_table.rowCount())
    }
    assert udf_rows["UiXllDouble"][0] == "BB$"
    assert "yes" in udf_rows["UiXllDouble"][1].lower()
    assert "no" in udf_rows["UiXllDouble"][2].lower()
    assert udf_rows["UiXllVol"][0] == "BB!"
    assert "no" in udf_rows["UiXllVol"][1].lower()
    assert "yes" in udf_rows["UiXllVol"][2].lower()

    win.bridge.set_cell_input(0, 0, "=UiXllDouble(21)")
    win.bridge.set_cell_input(0, 1, "=UiXllVol(9)")
    assert win.bridge.get_cell_value(0, 0) == 42.0
    assert win.bridge.get_cell_value(0, 1) == 10.0

    # Unload selected add-in
    dlg.addins_table.selectRow(0)
    dlg.unload_btn.click()
    qapp.processEvents()
    assert dlg.addins_table.rowCount() == 0
    assert dlg.functions_table.rowCount() == 0
    assert win.bridge.get_cell_display(0, 0) == "#NAME?"

    dlg.close()
    win.close()
    assert qt_warnings == []


def test_recalc_diagnostics_and_backstage_developer_hooks(qapp, qt_warnings) -> None:
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 0, "5")
    win.bridge.set_cell_input(1, 0, "=A1*4")
    win.ribbon.trigger_command("developer.perf_stats")
    qapp.processEvents()

    perf_dlg = win.recalc_diagnostics_dialog()
    assert isinstance(perf_dlg, RecalcDiagnosticsDialog)
    assert perf_dlg.isVisible() is True
    assert "1" in perf_dlg.formula_count_label.text()
    assert "ms" in perf_dlg.recalc_ms_label.text().lower()
    assert "Recalc:" in win.status_bar.notice_text()

    perf_dlg.parallel_chk.setChecked(False)
    perf_dlg.recalc_btn.click()
    qapp.processEvents()
    assert win.bridge.is_parallel_recalc_enabled() is False
    perf_dlg.parallel_chk.setChecked(True)
    perf_dlg.recalc_btn.click()
    qapp.processEvents()
    assert win.bridge.is_parallel_recalc_enabled() is True
    perf_dlg.close()

    # Backstage Info Developer shortcuts close backstage cleanly and launch dialogs
    win.open_backstage("Info")
    qapp.processEvents()
    assert win.is_backstage_open() is True
    win.backstage.automation_console_btn.click()
    qapp.processEvents()
    assert win.is_backstage_open() is False
    assert win.automation_console_dialog() is not None and win.automation_console_dialog().isVisible()
    win.automation_console_dialog().close()

    win.open_backstage("Info")
    win.backstage.vba_inspector_btn.click()
    qapp.processEvents()
    assert win.is_backstage_open() is False
    assert win.vba_inspector_dialog() is not None and win.vba_inspector_dialog().isVisible()
    win.vba_inspector_dialog().close()

    win.open_backstage("Info")
    win.backstage.xll_manager_btn.click()
    qapp.processEvents()
    assert win.is_backstage_open() is False
    assert win.xll_manager_dialog() is not None and win.xll_manager_dialog().isVisible()
    win.xll_manager_dialog().close()

    win.close()
    assert qt_warnings == []


def test_vba_inspector_readonly_non_standard_and_add_standard_plus_console_reset(
    qapp, tmp_path: Path, qt_warnings
) -> None:
    vba_src = (
        'Attribute VB_Name = "MathUdf"\r\n'
        "Public Function DoublePlus(ByVal x As Double) As Double\r\n"
        "    DoublePlus = x * 2 + 1\r\n"
        "End Function\r\n"
    )
    xlsm_path = tmp_path / "ui_doc_vba_test.xlsm"
    xlsm_path.write_bytes(_build_local_xlsm("MathUdf", vba_src, include_document_mod=True))

    bridge = WorkbookBridge()
    bridge.open_file(str(xlsm_path))

    dlg = VbaInspectorDialog(bridge)
    dlg.show()
    qapp.processEvents()

    assert dlg.module_list.count() == 2
    doc_row = next(
        r for r in range(dlg.module_list.count())
        if "ThisWorkbook" in dlg.module_list.item(r).text()
    )
    dlg.module_list.setCurrentRow(doc_row)
    qapp.processEvents()

    assert dlg.source_edit.isReadOnly() is True
    assert dlg.save_module_btn.isEnabled() is False
    assert dlg.remove_module_btn.isEnabled() is False
    assert "read-only" in dlg.status_label.text().lower()

    # Adding a Standard module while Document module was selected must create Standard cleanly
    dlg.module_name_edit.setText("NewStd")
    assert dlg.add_module() is True
    qapp.processEvents()
    assert dlg.source_edit.isReadOnly() is False
    assert dlg.save_module_btn.isEnabled() is True
    assert dlg.remove_module_btn.isEnabled() is True
    mods = {m["name"]: m["kind"] for m in bridge.list_vba_modules()}
    assert mods["NewStd"] == "Standard"

    bridge.set_cell_input(0, 1, "=NewStdFn(9)")
    assert bridge.get_cell_value(0, 1) == 9.0
    dlg.close()

    # AutomationConsoleDialog updates status immediately when workbook_reset fires
    rec_bridge = WorkbookBridge()
    rec_bridge.start_macro_recording()
    rec_bridge.set_cell_input(0, 0, "42")
    console = AutomationConsoleDialog(rec_bridge)
    console.show()
    qapp.processEvents()
    assert "1 action(s)" in console.status_label.text() or "1 recorded" in console.status_label.text()

    rec_bridge.new_workbook()
    qapp.processEvents()
    assert "0 recorded macro action(s)" in console.status_label.text()
    console.close()
    assert qt_warnings == []
