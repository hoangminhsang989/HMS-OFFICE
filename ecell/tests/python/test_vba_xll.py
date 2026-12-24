"""Tests for Phase 8 Task 2: VBA Project Reader/Sandbox & Native X64 XLL C-API Bridge."""

from __future__ import annotations

import io
import os
from pathlib import Path
import struct
import subprocess
import zipfile

import pytest

from hms_excel.automation import Application
from hms_excel.bridge import WorkbookBridge
from hms_excel_core import PyWorkbook


def _compress_ovba_uncompressed_or_literals(raw: bytes) -> bytes:
    """Build a valid MS-OVBA 2.4.1 compressed container using literal tokens/chunks."""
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


def _u16le_bytes(text: str) -> bytes:
    return text.encode("utf-16-le")


def _build_cfbf_vba_bin(project_name: str, module_name: str, source_text: str) -> bytes:
    """Construct a real OLE2 CFBF vbaProject.bin binary using pure Python OLE2/MS-OVBA."""
    dir_buf = bytearray()

    def rec_u32(rec_id: int, val: int) -> None:
        dir_buf.extend(struct.pack("<HII", rec_id, 4, val))

    def rec_u16(rec_id: int, val: int) -> None:
        dir_buf.extend(struct.pack("<HIH", rec_id, 2, val))

    def rec_bytes(rec_id: int, data: bytes) -> None:
        dir_buf.extend(struct.pack("<HI", rec_id, len(data)))
        dir_buf.extend(data)

    rec_u32(0x0001, 3)  # PROJECTSYSKIND Win64
    rec_u32(0x0002, 0x0409)  # PROJECTLCID
    rec_u32(0x0014, 0x0409)  # PROJECTLCIDINVOKE
    rec_u16(0x0003, 1252)  # PROJECTCODEPAGE
    rec_bytes(0x0004, project_name.encode("ascii"))  # PROJECTNAME
    # PROJECTDOCSTRING
    dir_buf.extend(struct.pack("<HI", 0x0005, 0))
    dir_buf.extend(struct.pack("<HI", 0x0040, 0))
    # PROJECTHELPFILEPATH
    dir_buf.extend(struct.pack("<HI", 0x0006, 0))
    dir_buf.extend(struct.pack("<HI", 0x003D, 0))
    rec_u32(0x0007, 0)
    rec_u32(0x0008, 0)
    # PROJECTVERSION
    dir_buf.extend(struct.pack("<HIIH", 0x0009, 4, 1, 0))
    # PROJECTCONSTANTS
    dir_buf.extend(struct.pack("<HI", 0x000C, 0))
    dir_buf.extend(struct.pack("<HI", 0x003C, 0))

    # PROJECTMODULES
    rec_u16(0x000F, 1)
    rec_u16(0x0013, 0xFFFF)

    mod_b = module_name.encode("ascii")
    mod_u = _u16le_bytes(module_name)
    rec_bytes(0x0019, mod_b)
    rec_bytes(0x0047, mod_u)
    dir_buf.extend(struct.pack("<HI", 0x001A, len(mod_b)))
    dir_buf.extend(mod_b)
    dir_buf.extend(struct.pack("<HI", 0x0032, len(mod_u)))
    dir_buf.extend(mod_u)
    dir_buf.extend(struct.pack("<HI", 0x001C, 0))
    dir_buf.extend(struct.pack("<HI", 0x0048, 0))
    rec_u32(0x0031, 0)  # MODULEOFFSET = 0
    rec_u32(0x001E, 0)
    rec_u16(0x002C, 0xFFFF)
    dir_buf.extend(struct.pack("<HI", 0x0021, 0))  # Standard module
    dir_buf.extend(struct.pack("<HI", 0x002B, 0))  # Module terminator
    dir_buf.extend(struct.pack("<HI", 0x0010, 0))  # Project terminator

    dir_stream = _compress_ovba_uncompressed_or_literals(bytes(dir_buf))
    mod_stream = _compress_ovba_uncompressed_or_literals(source_text.encode("cp1252"))
    project_stream = f'Module={module_name}\r\nName="{project_name}"\r\n'.encode("ascii")

    # Build minimal valid OLE2 Compound File (v3, 512-byte sectors + 64-byte MiniStream)
    sec_sz = 512
    mini_sec_sz = 64
    mini_cutoff = 4096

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
    m_proj_start, m_proj_sz = alloc_mini(project_stream)
    mini_stream_bytes = b"".join(mini_sectors)
    while len(mini_fat) < 128:
        mini_fat.append(0xFFFFFFFF)
    mini_fat_sec = struct.pack("<128I", *mini_fat[:128])

    data_sectors: list[bytes] = []
    fat_entries: list[int] = []

    def alloc_regular(data: bytes) -> tuple[int, int]:
        start = len(data_sectors)
        chunks = [data[i : i + sec_sz].ljust(sec_sz, b"\x00") for i in range(0, len(data), sec_sz)]
        if not chunks:
            chunks = [b"\x00" * sec_sz]
        for idx, blk in enumerate(chunks):
            sec_id = len(data_sectors)
            data_sectors.append(blk)
            fat_entries.append(sec_id + 1 if idx + 1 < len(chunks) else 0xFFFFFFFE)
        return start, len(data)

    # Sector 0 = FAT sector
    data_sectors.append(b"\x00" * sec_sz)
    fat_entries.append(0xFFFFFFFD)  # FATSECT
    # Sector 1..2 = Directory sectors (2 sectors = 8 entries)
    dir_sec_start = len(data_sectors)
    data_sectors.append(b"\x00" * sec_sz)
    fat_entries.append(dir_sec_start + 1)
    data_sectors.append(b"\x00" * sec_sz)
    fat_entries.append(0xFFFFFFFE)
    # MiniFAT sector + MiniStream sectors
    mini_fat_sec_start, _ = alloc_regular(mini_fat_sec)
    mini_stream_sec_start, _ = alloc_regular(mini_stream_bytes)

    def dir_entry(
        name: str,
        obj_type: int,
        left: int,
        right: int,
        child: int,
        start_sec: int,
        size: int,
    ) -> bytes:
        raw_name = name.encode("utf-16-le") + b"\x00\x00"
        name_field = raw_name[:64].ljust(64, b"\x00")
        buf = bytearray(128)
        buf[0:64] = name_field
        struct.pack_into("<HBB", buf, 64, len(raw_name), obj_type, 1)  # color=black(1)
        struct.pack_into("<III", buf, 68, left, right, child)
        struct.pack_into("<IQ", buf, 116, start_sec, size)
        return bytes(buf)

    NOSTREAM = 0xFFFFFFFF
    # MS-CFB orders siblings by (len(name), upper(name)):
    # len("VBA")=3 < len("PROJECT")=7 -> VBA goes in PROJECT.left
    # len("dir")=3 < len("MathUdf")=7 -> MathUdf goes in dir.right
    entries = [
        dir_entry("Root Entry", 5, NOSTREAM, NOSTREAM, 1, mini_stream_sec_start, len(mini_stream_bytes)),
        dir_entry("PROJECT", 2, 2, NOSTREAM, NOSTREAM, m_proj_start, m_proj_sz),
        dir_entry("VBA", 1, NOSTREAM, NOSTREAM, 3, 0, 0),
        dir_entry("dir", 2, NOSTREAM, 4, NOSTREAM, m_dir_start, m_dir_sz),
        dir_entry(module_name, 2, NOSTREAM, NOSTREAM, NOSTREAM, m_mod_start, m_mod_sz),
    ]
    dir_bytes = b"".join(entries).ljust(2 * sec_sz, b"\x00")
    data_sectors[dir_sec_start] = dir_bytes[:sec_sz]
    data_sectors[dir_sec_start + 1] = dir_bytes[sec_sz : 2 * sec_sz]

    while len(fat_entries) < 128:
        fat_entries.append(0xFFFFFFFF)
    fat_sec = struct.pack("<128I", *fat_entries[:128])
    data_sectors[0] = fat_sec

    header = bytearray(sec_sz)
    header[0:8] = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
    struct.pack_into("<HHHHHH", header, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
    struct.pack_into("<II", header, 44, 1, dir_sec_start)  # 1 FAT sector, first dir sector
    struct.pack_into("<III", header, 56, mini_cutoff, mini_fat_sec_start, 1)
    struct.pack_into("<II", header, 68, 0xFFFFFFFE, 0)
    difat = [0] + [0xFFFFFFFF] * 108
    struct.pack_into("<109I", header, 76, *difat)

    return bytes(header) + b"".join(data_sectors)


def _build_xlsm_from_vba(vba_bin: bytes) -> bytes:
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "50")
    wb.set_cell_input("Sheet1", 1, 0, "=DoublePlus(A1, 7)")
    base = bytes(wb.save_xlsx_bytes())
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(base), "r") as zin, zipfile.ZipFile(
        out, "w", zipfile.ZIP_DEFLATED
    ) as zout:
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


def test_python_xlsm_vba_inspection_sandbox_and_com_eval(tmp_path: Path) -> None:
    vba_src = (
        'Attribute VB_Name = "MathUdf"\r\n'
        "Public Function DoublePlus(ByVal x As Double, Optional ByVal bias As Double = 1) As Double\r\n"
        "    DoublePlus = x * 2 + bias\r\n"
        "End Function\r\n"
        "Public Function BadExec() As String\r\n"
        '    BadExec = Shell("calc.exe")\r\n'
        "End Function\r\n"
    )
    vba_bin = _build_cfbf_vba_bin("PyVbaBook", "MathUdf", vba_src)
    xlsm_bytes = _build_xlsm_from_vba(vba_bin)
    xlsm_path = tmp_path / "book_with_vba.xlsm"
    xlsm_path.write_bytes(xlsm_bytes)

    bridge = WorkbookBridge()
    vba_signals: list[str] = []
    bridge.vba_changed.connect(lambda: vba_signals.append("vba"))
    bridge.load_xlsx(xlsm_path)

    info = bridge.vba_project_info()
    assert info is not None
    assert info["project_name"] == "PyVbaBook"
    mods = bridge.list_vba_modules()
    assert len(mods) == 1
    assert mods[0]["name"] == "MathUdf"
    assert mods[0]["kind"] == "Standard"
    assert "DoublePlus" in bridge.get_vba_module_source("MathUdf")
    assert bridge.get_cell_value("Sheet1", 1, 0) == 107.0

    # Sandboxed security rejection & COM Application integration
    with pytest.raises(ValueError):
        bridge.eval_vba_function("BadExec", [])

    app = Application(bridge)
    ws = app.ActiveSheet
    ws.Range("C1").Formula = "=BadExec()"
    assert ws.Range("C1").Value == "#VALUE!"
    assert app.Evaluate("DoublePlus(10, 5)") == 25.0
    assert app.WorksheetFunction.Sum(ws.Range("A1:A2")) == 157.0
    assert bridge.eval_vba_function("DoublePlus", [10, 5]) == 25.0

    # Jagged 2D VBA array must raise ValueError cleanly
    bridge.set_vba_source_module(
        "ArrMod",
        "Standard",
        "Public Function ArrRows(ByVal r As Variant) As Long\nArrRows = UBound(r, 1)\nEnd Function",
    )
    with pytest.raises(ValueError, match="jagged"):
        bridge.eval_vba_function("ArrRows", [[[1, 2], [3]]])

    # Programmatic VBA module update triggers vba_changed + formula recalc
    bridge.set_vba_source_module(
        "ExtraMod",
        "Standard",
        "Public Function Tripler(ByVal n As Double) As Double\nTripler = n * 3\nEnd Function",
    )
    assert len(vba_signals) >= 1
    ws.Range("D1").Formula = "=Tripler(14)"
    assert ws.Range("D1").Value == 42.0


def test_python_load_real_x64_xll_through_bridge_and_calculate(tmp_path: Path) -> None:
    xll_rs = tmp_path / "py_test_addin.rs"
    xll_bin = tmp_path / "py_test_addin.xll"
    xll_rs.write_text(
        r"""
use std::ffi::c_void;

const XLTYPE_NUM: u32 = 0x0001;
const XLTYPE_STR: u32 = 0x0002;
const XLTYPE_ERR: u32 = 0x0010;
const XLTYPE_MISSING: u32 = 0x0080;
const XLTYPE_NIL: u32 = 0x0100;
const XLBIT_DLL_FREE: u32 = 0x4000;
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
    if hmod.is_null() {
        return None;
    }
    let sym = GetProcAddress(hmod, b"MdCallBack12\0".as_ptr());
    if sym.is_null() {
        return None;
    }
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
    if cb(XL_GET_NAME, 0, std::ptr::null_mut(), &mut x_dll) != 0 {
        return 0;
    }
    let (p1, l1, mut o_proc) = xlstr("PyXllScale");
    let (p2, l2, mut o_type) = xlstr("BBB$");
    let (p3, l3, mut o_fn) = xlstr("PyXllScale");
    let (p4, l4, mut o_args) = xlstr("val, factor");
    let mut o_macro = XlOper12 { val: XlVal12 { num: 1.0 }, xltype: XLTYPE_NUM };
    let mut o_miss = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_MISSING };
    let mut res = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut reg_args: [*mut XlOper12; 7] = [&mut x_dll, &mut o_proc, &mut o_type, &mut o_fn, &mut o_args, &mut o_macro, &mut o_miss];
    let rc = cb(XLF_REGISTER, reg_args.len() as i32, reg_args.as_mut_ptr(), &mut res);

    let (q1, ql1, mut q_proc) = xlstr("PyXllBanner");
    let (q2, ql2, mut q_type) = xlstr("QC%");
    let (q3, ql3, mut q_fn) = xlstr("PyXllBanner");
    let (q4, ql4, mut q_args) = xlstr("tag");
    let mut res2 = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut reg_args2: [*mut XlOper12; 7] = [&mut x_dll, &mut q_proc, &mut q_type, &mut q_fn, &mut q_args, &mut o_macro, &mut o_miss];
    let rc2 = cb(XLF_REGISTER, reg_args2.len() as i32, reg_args2.as_mut_ptr(), &mut res2);

    let mut free_res = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut free_args: [*mut XlOper12; 1] = [&mut x_dll];
    cb(XL_FREE, 1, free_args.as_mut_ptr(), &mut free_res);

    for (p, l) in [(p1, l1), (p2, l2), (p3, l3), (p4, l4), (q1, ql1), (q2, ql2), (q3, ql3), (q4, ql4)] {
        let _ = Box::from_raw(std::slice::from_raw_parts_mut(p, l));
    }
    if rc == 0 && rc2 == 0 && (res.xltype & 0x0FFF) != XLTYPE_ERR && (res2.xltype & 0x0FFF) != XLTYPE_ERR { 1 } else { 0 }
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoFree12(px: *mut XlOper12) {
    if px.is_null() { return; }
    let boxed = Box::from_raw(px);
    if (boxed.xltype & 0x0FFF) == XLTYPE_STR && !boxed.val.str_ptr.is_null() {
        let len = *boxed.val.str_ptr as usize;
        let _ = Box::from_raw(std::slice::from_raw_parts_mut(boxed.val.str_ptr, len + 2));
    }
}

#[no_mangle]
pub extern "C" fn xlAutoClose() -> i32 { 1 }

#[no_mangle]
pub extern "C" fn PyXllScale(val: f64, factor: f64) -> f64 {
    val * factor
}

#[no_mangle]
pub unsafe extern "C" fn PyXllBanner(tag: *const u16) -> *mut XlOper12 {
    let mut s = String::from("XLL:");
    if !tag.is_null() {
        let mut n = 0usize;
        while *tag.add(n) != 0 && n < 256 { n += 1; }
        s.push_str(&String::from_utf16_lossy(std::slice::from_raw_parts(tag, n)));
    }
    let (_p, _l, mut op) = xlstr(&s);
    op.xltype |= XLBIT_DLL_FREE;
    Box::into_raw(Box::new(op))
}
""",
        encoding="utf-8",
    )

    proc = subprocess.run(
        ["rustc", "--crate-type", "cdylib", "-O", "-o", str(xll_bin), str(xll_rs)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"rustc stderr: {proc.stderr}"

    bridge = WorkbookBridge()
    xll_events: list[str] = []
    bridge.xll_addins_changed.connect(lambda: xll_events.append("changed"))

    # Verify malformed PE32 stub rejected cleanly, while real 32-bit PE loads via x86 IPC bridge
    bad_x86 = tmp_path / "bad_x86_stub.xll"
    stub_bytes = bytearray(0x200)
    stub_bytes[0:2] = b"MZ"
    stub_bytes[0x3C:0x40] = (0x80).to_bytes(4, "little")
    stub_bytes[0x80:0x84] = b"PE\x00\x00"
    stub_bytes[0x84:0x86] = (0x014C).to_bytes(2, "little")
    bad_x86.write_bytes(bytes(stub_bytes))
    with pytest.raises(ValueError):
        bridge.load_xll_addin(str(bad_x86))

    office_xlcall = Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\XLCALL32.DLL")
    if office_xlcall.exists():
        x86_info = bridge.load_xll_addin(str(office_xlcall))
        assert x86_info["arch"] == "x86 (32-bit IPC)"
        bridge.unload_xll_addin(x86_info["name"])
    xll_events.clear()

    info = bridge.load_xll_addin(str(xll_bin))
    assert len(info["functions"]) == 2
    assert len(bridge.list_xll_addins()) == 1
    assert len(xll_events) == 1

    app = Application(bridge)
    ws = app.ActiveSheet
    ws.Range("A1").Value = 12.5
    ws.Range("B1").Formula = "=PyXllScale(A1, 4)"
    ws.Range("C1").Formula = '=PyXllBanner("OK")'
    ws.Calculate()
    assert ws.Range("B1").Value == 50.0
    assert ws.Range("C1").Value == "XLL:OK"

    bridge.unload_xll_addin("py_test_addin.xll")
    assert bridge.list_xll_addins() == []
    ws.Calculate()
    assert ws.Range("B1").Value == "#NAME?"

    # Also verify hms_excel_core.pyd exports C-API symbols
    import ctypes
    import hms_excel_core

    pyd_path = Path(hms_excel_core.__file__).with_name("hms_excel_core.pyd")
    if pyd_path.exists():
        lib = ctypes.CDLL(str(pyd_path))
        assert lib.XLCallVer() == 0x0C00
        for sym in ("MdCallBack12", "MdCallBack", "Excel12v", "Excel4v", "Excel12", "Excel4", "LPenHelper"):
            assert hasattr(lib, sym), f"Missing exported XLL symbol: {sym}"
