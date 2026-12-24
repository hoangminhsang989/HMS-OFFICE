from __future__ import annotations

import struct
import zipfile
from io import BytesIO
from pathlib import Path

import pytest

from hms_excel.bridge import WorkbookBridge
from hms_excel_core import (
    PyWorkbook,
    read_workbook_bytes_with_password,
    read_workbook_path_with_password,
)


def _brt_rec(rec_id: int, payload: bytes) -> bytes:
    out = bytearray()
    if rec_id < 0x80:
        out.append(rec_id)
    else:
        out.append((rec_id & 0x7F) | 0x80)
        out.append(rec_id >> 7)
    length = len(payload)
    while True:
        b = length & 0x7F
        length >>= 7
        if length:
            b |= 0x80
        out.append(b)
        if not length:
            break
    out.extend(payload)
    return bytes(out)


def _brt_str(s: str) -> bytes:
    u16 = s.encode("utf-16-le")
    return struct.pack("<I", len(u16) // 2) + u16


def _build_minimal_xlsb_bytes() -> bytes:
    wb = bytearray()
    wb += _brt_rec(0x0083, b"")
    wb += _brt_rec(0x008F, b"")
    wb += _brt_rec(0x009C, struct.pack("<II", 0, 1) + _brt_str("rId1") + _brt_str("BaoCao"))
    wb += _brt_rec(0x0090, b"")
    wb += _brt_rec(0x0084, b"")

    sst = bytearray()
    sst += _brt_rec(0x009F, struct.pack("<II", 1, 1))
    sst += _brt_rec(0x0013, b"\x00" + _brt_str("Xin chào XLSB"))
    sst += _brt_rec(0x00A0, b"")

    sh = bytearray()
    sh += _brt_rec(0x0081, b"")
    sh += _brt_rec(0x0091, b"")
    sh += _brt_rec(0x0000, b"\x00" * 17)
    sh += _brt_rec(0x0007, struct.pack("<III", 0, 0, 0))
    sh += _brt_rec(0x0005, struct.pack("<II", 1, 0) + struct.pack("<d", 42.5))
    # C1 = B1*2
    rgce = b"\x24" + struct.pack("<IH", 0, 0xC001) + b"\x1e" + struct.pack("<H", 2) + b"\x05"
    fml = (
        struct.pack("<II", 2, 0)
        + struct.pack("<d", 85.0)
        + struct.pack("<H", 0)
        + struct.pack("<I", len(rgce))
        + rgce
        + struct.pack("<I", 0)
    )
    sh += _brt_rec(0x0009, fml)
    sh += _brt_rec(0x0092, b"")
    sh += _brt_rec(0x0082, b"")

    buf = BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.bin"/></Relationships>',
        )
        zf.writestr(
            "xl/_rels/workbook.bin.rels",
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"/></Relationships>',
        )
        zf.writestr("xl/workbook.bin", bytes(wb))
        zf.writestr("xl/sharedStrings.bin", bytes(sst))
        zf.writestr("xl/worksheets/sheet1.bin", bytes(sh))
    return buf.getvalue()


def test_python_biff12_xlsb_unified_open_recalc_and_export(tmp_path: Path):
    xlsb_bytes = _build_minimal_xlsb_bytes()
    xlsb_path = tmp_path / "sample.xlsb"
    xlsb_path.write_bytes(xlsb_bytes)

    pywb = PyWorkbook.from_file(str(xlsb_path))
    assert pywb.sheet_names() == ["BaoCao"]
    assert pywb.get_cell_value("BaoCao", 0, 0) == "Xin chào XLSB"
    assert pywb.get_cell_formula("BaoCao", 0, 2) == "=B1*2"

    bridge = WorkbookBridge()
    bridge.open_file(xlsb_path)
    assert bridge.sheet_names() == ["BaoCao"]
    assert bridge.get_cell_value(0, 1) == 42.5
    bridge.set_cell_input(0, 1, "50")
    assert bridge.get_cell_value(0, 2) == 100.0

    # Roundtrip to .xlsx cleanly
    xlsx_out = tmp_path / "roundtrip.xlsx"
    bridge.save_xlsx(xlsx_out)
    assert zipfile.is_zipfile(xlsx_out)
    bridge2 = WorkbookBridge()
    bridge2.open_file(xlsx_out)
    assert bridge2.get_cell_value(0, 2) == 100.0

    # read_workbook_* helpers
    pywb2 = read_workbook_bytes_with_password(xlsb_bytes)
    assert pywb2.sheet_names() == ["BaoCao"]
    pywb3 = read_workbook_path_with_password(str(xlsb_path))
    assert pywb3.sheet_names() == ["BaoCao"]


def test_python_bridge_requires_password_for_offcrypto(tmp_path: Path):
    xlsb_bytes = _build_minimal_xlsb_bytes()
    wb = PyWorkbook.from_file_bytes(xlsb_bytes)
    assert wb.sheet_names() == ["BaoCao"]
    enc_path = tmp_path / "locked.xlsx"
    wb.save_xlsx(str(enc_path), password="pw1")
    with pytest.raises(ValueError, match="password required"):
        read_workbook_path_with_password(str(enc_path))
    with pytest.raises(ValueError, match="invalid password"):
        read_workbook_path_with_password(str(enc_path), password="wrong")
    ok = read_workbook_path_with_password(str(enc_path), password="pw1")
    assert ok.sheet_names() == ["BaoCao"]


def _biff8_rec(rec_id: int, payload: bytes) -> bytes:
    return struct.pack("<HH", rec_id, len(payload)) + payload


def _biff8_unicode_str16(text: str) -> bytes:
    raw = text.encode("utf-16-le")
    return struct.pack("<HB", len(text), 0x01) + raw


def _wrap_ole2_workbook(wb_stream: bytes) -> bytes:
    """Build a minimal valid OLE2 Compound File containing a 'Workbook' stream."""
    sector_sz = 512
    # Pad stream to >= 4096 bytes so regular FAT (no MiniFAT) is valid.
    padded_len = max(4096, ((len(wb_stream) + sector_sz - 1) // sector_sz) * sector_sz)
    stream_sec_count = padded_len // sector_sz
    padded_stream = wb_stream.ljust(padded_len, b"\x00")

    ENDOFCHAIN = 0xFFFFFFFE
    FREESECT = 0xFFFFFFFF
    FATSECT = 0xFFFFFFFD

    # Header (sector -1): dir starts at sector 0, FAT is sector 1, stream starts at sector 2
    hdr = bytearray(sector_sz)
    hdr[0:8] = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
    struct.pack_into("<HHHHHH", hdr, 24, 0x003E, 0x0003, 0xFFFE, 9, 6, 0)
    struct.pack_into("<IIIIII", hdr, 44, 1, 0, 0, 4096, ENDOFCHAIN, 0)
    struct.pack_into("<II", hdr, 68, ENDOFCHAIN, 0)
    difat = [FREESECT] * 109
    difat[0] = 1
    struct.pack_into("<109I", hdr, 76, *difat)

    # Sector 0: Directory (4 x 128B entries)
    dir_sec = bytearray(sector_sz)
    # Entry 0: Root Entry
    root_name = "Root Entry\x00".encode("utf-16-le")
    dir_sec[0 : len(root_name)] = root_name
    struct.pack_into("<HBBIII", dir_sec, 64, len(root_name), 5, 1, FREESECT, FREESECT, 1)
    struct.pack_into("<II", dir_sec, 116, ENDOFCHAIN, 0)
    # Entry 1: Workbook
    wb_name = "Workbook\x00".encode("utf-16-le")
    e1 = 128
    dir_sec[e1 : e1 + len(wb_name)] = wb_name
    struct.pack_into("<HBBIII", dir_sec, e1 + 64, len(wb_name), 2, 1, FREESECT, FREESECT, FREESECT)
    struct.pack_into("<II", dir_sec, e1 + 116, 2, padded_len)
    # Entries 2..3 empty
    for idx in (2, 3):
        off = idx * 128
        struct.pack_into("<III", dir_sec, off + 68, FREESECT, FREESECT, FREESECT)

    # Sector 1: FAT (128 x u32)
    fat = [FREESECT] * 128
    fat[0] = ENDOFCHAIN
    fat[1] = FATSECT
    for i in range(stream_sec_count):
        fat[2 + i] = (2 + i + 1) if (i + 1 < stream_sec_count) else ENDOFCHAIN
    fat_sec = struct.pack("<128I", *fat)

    return bytes(hdr) + bytes(dir_sec) + fat_sec + padded_stream


def _build_minimal_biff8_xls_bytes() -> bytes:
    # Two-phase offset calculation for BOUNDSHEET
    sh_payload = bytearray()
    sh_payload += _biff8_rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x0010, 0, 0, 0, 0))
    # LABELSST A1 -> sst[0]
    sh_payload += _biff8_rec(0x00FD, struct.pack("<HHHI", 0, 0, 0, 0))
    # NUMBER B1 = 21.0
    sh_payload += _biff8_rec(0x0203, struct.pack("<HHHd", 0, 1, 0, 21.0))
    # FORMULA C1 = B1*3 (= 63.0): PtgRef(0x24: row 0, col 1|0xC000) + PtgInt(3) + PtgMul
    rgce = b"\x24" + struct.pack("<HH", 0, 0xC001) + b"\x1e" + struct.pack("<H", 3) + b"\x05"
    sh_payload += _biff8_rec(
        0x0006,
        struct.pack("<HHH", 0, 2, 0)
        + struct.pack("<d", 63.0)
        + struct.pack("<H", 0)
        + b"\x00\x00\x00\x00"
        + struct.pack("<H", len(rgce))
        + rgce,
    )
    sh_payload += _biff8_rec(0x000A, b"")

    def build_globals(sheet_offset: int) -> bytes:
        g = bytearray()
        g += _biff8_rec(0x0809, struct.pack("<HHHHII", 0x0600, 0x0005, 0, 0, 0, 0))
        g += _biff8_rec(0x0042, struct.pack("<H", 1200))
        # Minimal BOUNDSHEET: pos(4), hsState(1)=0, dt(1)=0, cch(1), grbit(1), utf16 name
        nm = "DoanhThu"
        bs = struct.pack("<IBBBB", sheet_offset, 0, 0, len(nm), 0x00) + nm.encode("ascii")
        g += _biff8_rec(0x0085, bs)
        # SST with 1 string ("Tổng hợp XLS")
        sst = struct.pack("<II", 1, 1) + _biff8_unicode_str16("Tổng hợp XLS")
        g += _biff8_rec(0x00FC, sst)
        g += _biff8_rec(0x000A, b"")
        return bytes(g)

    placeholder = build_globals(0)
    globals_bytes = build_globals(len(placeholder))
    assert len(globals_bytes) == len(placeholder)
    return _wrap_ole2_workbook(globals_bytes + bytes(sh_payload))


def test_python_biff8_xls_unified_open_recalc_and_export(tmp_path: Path):
    xls_bytes = _build_minimal_biff8_xls_bytes()
    xls_path = tmp_path / "legacy.xls"
    xls_path.write_bytes(xls_bytes)

    bridge = WorkbookBridge()
    bridge.open_file(xls_path)
    assert bridge.sheet_names() == ["DoanhThu"]
    assert bridge.get_cell_value(0, 0) == "Tổng hợp XLS"
    assert bridge.get_cell_value(0, 1) == 21.0
    assert bridge.get_cell_formula(0, 2) == "=B1*3"
    assert bridge.get_cell_value(0, 2) == 63.0

    bridge.set_cell_input(0, 1, "100")
    assert bridge.get_cell_value(0, 2) == 300.0

    xlsx_out = tmp_path / "legacy_roundtrip.xlsx"
    bridge.save_xlsx(xlsx_out)
    bridge2 = WorkbookBridge()
    bridge2.open_file(xlsx_out)
    assert bridge2.sheet_names() == ["DoanhThu"]
    assert bridge2.get_cell_value(0, 0) == "Tổng hợp XLS"
    assert bridge2.get_cell_value(0, 2) == 300.0


def test_python_bridge_save_file_roundtrips_native_xls_and_xlsb(tmp_path: Path):
    xlsb_path = tmp_path / "sample.xlsb"
    xlsb_raw = _build_minimal_xlsb_bytes()
    xlsb_path.write_bytes(xlsb_raw)

    xls_path = tmp_path / "legacy.xls"
    xls_raw = _build_minimal_biff8_xls_bytes()
    xls_path.write_bytes(xls_raw)

    for legacy_path in (xlsb_path, xls_path):
        bridge = WorkbookBridge()
        bridge.open_file(legacy_path)
        assert bridge.current_file_path == str(legacy_path)
        bridge.set_cell_input(0, 1, "99")

        # save_xlsx stays OOXML-only and refuses .xls/.xlsb destinations
        with pytest.raises(ValueError, match=r"Legacy \.xls/\.xlsb"):
            bridge.save_xlsx(legacy_path)

        # Native save_file writes BIFF8 (.xls) or BIFF12 (.xlsb) cleanly in-place
        out = bridge.save_file()
        assert Path(out) == legacy_path
        assert not bridge.is_dirty

        reloaded = WorkbookBridge()
        reloaded.open_file(legacy_path)
        assert reloaded.get_cell_value(0, 1) == 99.0

    # Explicit .xlsx Save As works cleanly too
    converted = tmp_path / "converted.xlsx"
    out = bridge.save_file(converted)
    assert Path(out) == converted
    assert zipfile.is_zipfile(converted)
