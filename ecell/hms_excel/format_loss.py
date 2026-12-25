"""Finds the content that an older file format, or this app's writer for it, cannot keep."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from hms_excel.i18n import tr

LOSSY_SUFFIXES = (".xls", ".xlsb", ".ods", ".csv", ".tsv", ".txt")
_TEXT_SUFFIXES = (".csv", ".tsv", ".txt")

_LABELS = {
    "sheets": ("các trang tính khác", "the other sheets", "다른 시트"),
    "charts": ("biểu đồ", "charts", "차트"),
    "drawings": ("hình ảnh và hình vẽ", "pictures and shapes", "그림 및 도형"),
    "pivots": ("bảng Pivot", "PivotTables", "피벗 테이블"),
    "tables": ("bảng", "tables", "표"),
    "filters": ("bộ lọc", "filters", "필터"),
    "cond_formats": ("định dạng có điều kiện", "conditional formatting", "조건부 서식"),
    "validation": ("kiểm tra dữ liệu và danh sách chọn", "data validation and drop-down lists", "데이터 유효성 검사"),
    "sparklines": ("đồ thị nhỏ", "sparklines", "스파크라인"),
    "macros": ("macro", "macros", "매크로"),
    "comments": ("chú thích", "comments", "메모"),
    "links": ("siêu liên kết", "hyperlinks", "하이퍼링크"),
    "names": ("tên đã đặt", "defined names", "정의된 이름"),
    "panes": ("cố định ngăn", "frozen panes", "틀 고정"),
    "password": ("mật khẩu bảo vệ tệp", "the file's password", "파일 암호"),
    "size": ("dữ liệu quá hàng 65.536 hoặc cột IV", "data beyond row 65,536 or column IV", "65,536행 또는 IV열을 넘는 데이터"),
    "formats": ("định dạng số nhiều phần (số âm, chữ)", "number formats with several parts", "여러 구역 표시 형식"),
}


def describe(keys: list[str], lang: str | None = None) -> str:
    return ", ".join(tr(*_LABELS[k], lang=lang) for k in keys)


def _in_workbook(bridge: Any, suffix: str) -> set[str]:
    names = bridge.sheet_names()
    lost: set[str] = set()
    if suffix in _TEXT_SUFFIXES:
        active = bridge.active_sheet().lower()
        if any(bridge._wb.used_range(n) is not None for n in names if n.lower() != active):
            lost.add("sheets")
    if bridge.list_pivot_tables():
        lost.add("pivots")
    for name in names:
        if suffix in _TEXT_SUFFIXES and name.lower() != bridge.active_sheet().lower():
            continue
        checks = {
            "charts": bridge.list_charts(name),
            "drawings": [d for d in bridge.list_drawings(name) if d.get("kind") != "chart"],
            "tables": bridge.list_tables(name),
            "filters": bridge.get_auto_filter_info(sheet=name),
            "cond_formats": bridge.list_cf_rules(name),
            "validation": bridge.list_validations(name),
            "sparklines": bridge.list_sparkline_groups(name),
        }
        if suffix == ".ods":
            checks["comments"] = bridge.list_comments(name)
            checks["links"] = bridge.list_cell_hyperlinks(name)
            checks["panes"] = any(bridge._wb.get_freeze_panes(name))
        lost.update(key for key, found in checks.items() if found)
        bounds = bridge._wb.used_range(name)
        if suffix == ".xls" and bounds is not None and (bounds[1][0] > 65535 or bounds[1][1] > 255):
            lost.add("size")
        if suffix == ".ods" and bounds is not None:
            (r0, c0), (r1, c1) = bounds
            sids = {row[4] for row in bridge.iter_styled_cells(r0, c0, r1, c1, sheet=name)}
            if any(";" in str(bridge.get_style_by_id(s).get("num_format", "")) for s in sids):
                lost.add("formats")
    if suffix == ".ods":
        if bridge.list_defined_names():
            lost.add("names")
        if bridge._encryption_password:
            lost.add("password")
    if bridge.vba_project_info():
        lost.add("macros")
    return lost


def _xlsb_sheet_parts(data: bytes) -> set[str]:
    """Kinds of records after the cells of a BIFF12 sheet that this app does not read."""
    kinds = {161: "filters", 573: "validation", 461: "cond_formats"}
    start = data.find(b"\x92\x01\x00")  # BrtEndSheetData
    while start >= 0:
        found: set[str] = set()
        pos = start
        while pos < len(data):
            kind = data[pos]
            pos += 1
            if kind & 0x80 and pos < len(data):
                kind = (kind & 0x7F) | (data[pos] << 7)
                pos += 1
            size = shift = 0
            while pos < len(data):
                byte = data[pos]
                pos += 1
                size |= (byte & 0x7F) << shift
                shift += 7
                if not byte & 0x80 or shift == 28:
                    break
            pos += size
            if kind in kinds:
                found.add(kinds[kind])
        if pos == len(data):
            return found
        start = data.find(b"\x92\x01\x00", start + 1)  # it was part of a cell
    return set()


def _not_read_from(path: Path, suffix: str) -> set[str]:
    """Content of the file on disk that was left out when it was opened."""
    import zipfile

    if suffix == ".xls":
        from hms_excel_core import xls_parts_not_read

        return set(xls_parts_not_read(path.read_bytes()))
    if suffix not in (".xlsb", ".ods") or not zipfile.is_zipfile(path):
        return set()
    found: set[str] = set()
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        if suffix == ".xlsb":
            marks = {
                "xl/charts/": "charts", "xl/media/": "drawings", "xl/pivotTables/": "pivots",
                "xl/tables/": "tables", "xl/vbaProject": "macros",
            }
            found = {key for mark, key in marks.items() if any(n.startswith(mark) for n in names)}
            for name in names:
                if name.startswith("xl/worksheets/") and name.endswith(".bin"):
                    found |= _xlsb_sheet_parts(zf.read(name))
            return found
        if any(n.startswith("Object ") for n in names):
            found.add("charts")
        if any(n.startswith("Pictures/") for n in names):
            found.add("drawings")
        if any(n.startswith("Basic/") and n.endswith(".xml") for n in names):
            found.add("macros")
        content = zf.read("content.xml") if "content.xml" in names else b""
        marks_xml = {
            b"<table:data-pilot-table ": "pivots", b"<table:content-validation ": "validation",
            b"<calcext:conditional-format ": "cond_formats", b"<office:annotation": "comments",
            b"<table:named-": "names", b'xlink:type="simple" xlink:href=': "links",
            b"<table:database-range ": "filters",
        }
        found.update(key for mark, key in marks_xml.items() if mark in content)
        if b"<text:a " not in content:
            found.discard("links")
    return found


def lost_content(bridge: Any, target: str | Path) -> list[str]:
    """Keys of what saving ``bridge`` as ``target`` would lose, in the order of the messages."""
    path = Path(target)
    suffix = path.suffix.lower()
    if suffix not in LOSSY_SUFFIXES:
        return []
    lost = _in_workbook(bridge, suffix)
    source = bridge.current_file_path
    if source and Path(source).suffix.lower() in (".xls", ".xlsb", ".ods"):
        from zipfile import BadZipFile

        try:
            lost |= _not_read_from(Path(source), Path(source).suffix.lower())
        except (OSError, ValueError, BadZipFile):
            pass
    return [key for key in _LABELS if key in lost]
