"""Shared coordinate, color, unit, and formula helpers for HMS-ECELL automation."""

from __future__ import annotations

import datetime as dt
import re
from typing import Any

import hms_excel_core

MAX_ROWS: int = int(getattr(hms_excel_core, "MAX_ROWS", 1_048_576))
MAX_COLS: int = int(getattr(hms_excel_core, "MAX_COLS", 16_384))

_CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COL_RANGE_RE = re.compile(r"^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$")
_ROW_RANGE_RE = re.compile(r"^(\$?)(\d+):(\$?)(\d+)$")
_R1C1_TOKEN_RE = re.compile(
    r'("(?:""|[^"])*")'
    r"|((?:'(?:''|[^'])*'|[A-Za-z_][A-Za-z0-9_.]*)!)"
    r"|(?<![A-Za-z0-9_])(R(?:\[(-?\d+)\]|(\d+))?C(?:\[(-?\d+)\]|(\d+))?)(?![A-Za-z0-9_(])",
    re.IGNORECASE,
)
_A1_TOKEN_RE = re.compile(
    r'("(?:""|[^"])*")'
    r"|(\b(?:[A-Za-z_][A-Za-z0-9_.]*)\s*\()"
    r"|((?:'(?:''|[^'])*'|[A-Za-z_][A-Za-z0-9_.]*)!)"
    r"|(?<![A-Za-z0-9_])(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])",
)


def col_to_letters(col0: int) -> str:
    """Convert 0-based column index to Excel column letters (e.g. ``0 -> 'A'``)."""
    if col0 < 0 or col0 >= MAX_COLS:
        raise ValueError(f"Column index out of range: {col0}")
    n = col0 + 1
    out: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def letters_to_col(letters: str) -> int:
    """Convert Excel column letters (case-insensitive) to 0-based column index."""
    s = letters.strip().upper()
    if not s or not s.isalpha():
        raise ValueError(f"Invalid column letters: {letters!r}")
    acc = 0
    for ch in s:
        acc = acc * 26 + (ord(ch) - ord("A") + 1)
    col0 = acc - 1
    if col0 < 0 or col0 >= MAX_COLS:
        raise ValueError(f"Column out of bounds: {letters!r}")
    return col0


def _split_sheet_prefix(text: str, default_sheet: str) -> tuple[str, str]:
    s = text.strip()
    if s.startswith("="):
        s = s[1:].strip()
    if "!" not in s:
        return default_sheet, s
    # Split on last '!' outside quotes
    in_quotes = False
    bang_idx = -1
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "'":
            if in_quotes and i + 1 < len(s) and s[i + 1] == "'":
                i += 2
                continue
            in_quotes = not in_quotes
        elif ch == "!" and not in_quotes:
            bang_idx = i
        i += 1
    if bang_idx < 0:
        return default_sheet, s
    raw_sheet = s[:bang_idx].strip()
    if len(raw_sheet) >= 2 and raw_sheet[0] == "'" and raw_sheet[-1] == "'":
        raw_sheet = raw_sheet[1:-1].replace("''", "'")
    return raw_sheet or default_sheet, s[bang_idx + 1 :].strip()


def _parse_single_cell(token: str) -> tuple[int, int]:
    m = _CELL_RE.match(token.strip())
    if not m:
        raise ValueError(f"Invalid cell reference: {token!r}")
    col0 = letters_to_col(m.group(2))
    row1 = int(m.group(4))
    if row1 < 1 or row1 > MAX_ROWS:
        raise ValueError(f"Row out of range: {row1}")
    return row1 - 1, col0


def _split_top_level_areas(text: str) -> list[str]:
    parts: list[str] = []
    cur: list[str] = []
    in_quotes = False
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "'":
            if in_quotes and i + 1 < len(text) and text[i + 1] == "'":
                cur.append("''")
                i += 2
                continue
            in_quotes = not in_quotes
            cur.append(ch)
        elif ch == "," and not in_quotes:
            seg = "".join(cur).strip()
            if not seg:
                raise ValueError(f"Empty area inside range reference: {text!r}")
            parts.append(seg)
            cur = []
        else:
            cur.append(ch)
        i += 1
    tail = "".join(cur).strip()
    if not tail:
        raise ValueError(f"Invalid trailing comma in range reference: {text!r}")
    parts.append(tail)
    return parts


def _parse_single_area_body(target_sheet: str, body: str) -> tuple[str, int, int, int, int]:
    m_col = _COL_RANGE_RE.match(body)
    if m_col:
        c0 = letters_to_col(m_col.group(2))
        c1 = letters_to_col(m_col.group(4))
        return target_sheet, 0, min(c0, c1), MAX_ROWS - 1, max(c0, c1)
    m_row = _ROW_RANGE_RE.match(body)
    if m_row:
        r0 = int(m_row.group(2)) - 1
        r1 = int(m_row.group(4)) - 1
        if r0 < 0 or r1 >= MAX_ROWS or r1 < 0 or r0 >= MAX_ROWS:
            raise ValueError(f"Row range out of bounds: {body!r}")
        return target_sheet, min(r0, r1), 0, max(r0, r1), MAX_COLS - 1
    if ":" in body:
        left, right = body.split(":", 1)
        r0, c0 = _parse_single_cell(left)
        r1, c1 = _parse_single_cell(right)
        return target_sheet, min(r0, r1), min(c0, c1), max(r0, r1), max(c0, c1)
    r0, c0 = _parse_single_cell(body)
    return target_sheet, r0, c0, r0, c0


def parse_a1_areas(
    default_sheet: str, ref_str: str
) -> list[tuple[str, int, int, int, int]]:
    """Parse single or comma-separated multi-area A1 reference into 0-based rects."""
    raw = ref_str.strip()
    if raw.startswith("="):
        raw = raw[1:].strip()
    segments = _split_top_level_areas(raw)
    areas: list[tuple[str, int, int, int, int]] = []
    cur_sheet = default_sheet
    for seg in segments:
        target_sheet, body = _split_sheet_prefix(seg, cur_sheet)
        cur_sheet = target_sheet
        areas.append(_parse_single_area_body(target_sheet, body))
    return areas


def parse_a1_ref(default_sheet: str, ref_str: str) -> tuple[str, int, int, int, int]:
    """Parse contiguous ``A1``, ``A1:B2``, ``1:3``, ``A:C``, or ``Sheet2!A1:B2`` into ``(sheet, r0, c0, r1, c1)``."""
    areas = parse_a1_areas(default_sheet, ref_str)
    if len(areas) != 1:
        raise ValueError(
            f"Multi-area reference {ref_str!r} requires multi-area Range / parse_a1_areas"
        )
    return areas[0]


def format_cell_a1(row0: int, col0: int, row_abs: bool = True, col_abs: bool = True) -> str:
    c_pfx = "$" if col_abs else ""
    r_pfx = "$" if row_abs else ""
    return f"{c_pfx}{col_to_letters(col0)}{r_pfx}{row0 + 1}"


def format_range_a1(
    r0: int,
    c0: int,
    r1: int,
    c1: int,
    *,
    row_abs: bool = True,
    col_abs: bool = True,
    sheet_prefix: str | None = None,
) -> str:
    r0, r1 = min(r0, r1), max(r0, r1)
    c0, c1 = min(c0, c1), max(c0, c1)
    r_pfx = "$" if row_abs else ""
    c_pfx = "$" if col_abs else ""
    if c0 == 0 and c1 == MAX_COLS - 1 and not (r0 == 0 and r1 == MAX_ROWS - 1):
        core = f"{r_pfx}{r0 + 1}:{r_pfx}{r1 + 1}"
    elif r0 == 0 and r1 == MAX_ROWS - 1 and not (c0 == 0 and c1 == MAX_COLS - 1):
        core = f"{c_pfx}{col_to_letters(c0)}:{c_pfx}{col_to_letters(c1)}"
    elif r0 == r1 and c0 == c1:
        core = format_cell_a1(r0, c0, row_abs=row_abs, col_abs=col_abs)
    else:
        tl = format_cell_a1(r0, c0, row_abs=row_abs, col_abs=col_abs)
        br = format_cell_a1(r1, c1, row_abs=row_abs, col_abs=col_abs)
        core = f"{tl}:{br}"
    if sheet_prefix:
        return f"{format_sheet_prefix(sheet_prefix)}!{core}"
    return core


def format_sheet_prefix(sheet_name: str) -> str:
    if not sheet_name:
        return "''"
    simple = (
        (sheet_name[0].isalpha() or sheet_name[0] == "_")
        and all(ch.isalnum() or ch in ("_", ".") for ch in sheet_name)
        and sheet_name.upper() not in ("TRUE", "FALSE")
        and _CELL_RE.match(sheet_name) is None
    )
    if simple:
        return sheet_name
    return "'" + sheet_name.replace("'", "''") + "'"


def rgb_to_bgr(rgb: int) -> int:
    """Convert ``0xRRGGBB`` RGB integer to Win32 COM ``0xBBGGRR`` COLORREF."""
    v = int(rgb) & 0xFFFFFF
    return ((v & 0xFF) << 16) | (v & 0xFF00) | ((v >> 16) & 0xFF)


def bgr_to_rgb(bgr: int) -> int:
    """Convert Win32 COM ``0xBBGGRR`` COLORREF to ``0xRRGGBB`` RGB integer."""
    return rgb_to_bgr(bgr)


def coerce_color_to_rgb(val: Any) -> int | None:
    """Convert COM BGR int, ``#RRGGBB`` hex str, or ``(r, g, b)`` tuple to 24-bit RGB."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return None
        if s.startswith("#"):
            s = s[1:]
        elif s.lower().startswith("0x"):
            s = s[2:]
        if len(s) == 6:
            return int(s, 16) & 0xFFFFFF
        raise ValueError(f"Invalid hex RGB color: {val!r}")
    if isinstance(val, (tuple, list)) and len(val) == 3:
        r, g, b = (int(x) & 0xFF for x in val)
        return (r << 16) | (g << 8) | b
    code = int(val)
    if code in (-4142, -4105, -1):
        return None
    return bgr_to_rgb(code & 0xFFFFFF)


def py_value_to_cell_input(
    val: Any, *, date_1904: bool = False
) -> tuple[str, str | None]:
    """Convert a Python COM value assignment into ``(raw_input, suggested_num_fmt)``."""
    if val is None:
        return "", None
    if isinstance(val, bool):
        return ("TRUE" if val else "FALSE"), None
    if isinstance(val, dt.datetime):
        serial = hms_excel_core.datetime_parts_to_serial(
            val.year,
            val.month,
            val.day,
            val.hour,
            val.minute,
            val.second,
            date_1904,
        )
        fmt = (
            "yyyy-mm-dd hh:mm:ss"
            if (val.hour or val.minute or val.second)
            else "yyyy-mm-dd"
        )
        return repr(float(serial)), fmt
    if isinstance(val, dt.date):
        serial = hms_excel_core.datetime_parts_to_serial(
            val.year, val.month, val.day, 0, 0, 0, date_1904
        )
        return repr(float(serial)), "yyyy-mm-dd"
    if isinstance(val, (int, float)):
        return repr(val), None
    return str(val), None


def cell_value_to_com(
    val: Any,
    *,
    num_format: str = "General",
    date_1904: bool = False,
    preserve_date: bool = True,
) -> Any:
    """Convert Rust scalar cell value into COM ``Value`` (with datetime) or ``Value2``."""
    if (
        preserve_date
        and isinstance(val, (int, float))
        and not isinstance(val, bool)
        and num_format
        and hms_excel_core.is_date_number_format(num_format)
    ):
        try:
            y, m, d, hh, mm, ss = hms_excel_core.serial_to_datetime_parts(
                float(val), date_1904
            )
            return dt.datetime(y, m, d, hh, mm, ss)
        except Exception:
            return val
    return val


def r1c1_to_a1(formula: str, anchor_row0: int, anchor_col0: int) -> str:
    """Translate an Excel R1C1 formula string anchored at ``(anchor_row0, anchor_col0)`` to A1."""
    if not formula:
        return ""

    def _repl(match: re.Match[str]) -> str:
        str_lit = match.group(1)
        if str_lit is not None:
            return str_lit
        sheet_pfx = match.group(2)
        if sheet_pfx is not None:
            return sheet_pfx
        rel_r = match.group(4)
        abs_r = match.group(5)
        rel_c = match.group(6)
        abs_c = match.group(7)
        if rel_r is not None:
            r0 = anchor_row0 + int(rel_r)
            r_abs = False
        elif abs_r is not None:
            r0 = int(abs_r) - 1
            r_abs = True
        else:
            r0 = anchor_row0
            r_abs = False
        if rel_c is not None:
            c0 = anchor_col0 + int(rel_c)
            c_abs = False
        elif abs_c is not None:
            c0 = int(abs_c) - 1
            c_abs = True
        else:
            c0 = anchor_col0
            c_abs = False
        if r0 < 0 or r0 >= MAX_ROWS or c0 < 0 or c0 >= MAX_COLS:
            return "#REF!"
        return format_cell_a1(r0, c0, row_abs=r_abs, col_abs=c_abs)

    return _R1C1_TOKEN_RE.sub(_repl, formula)


def a1_to_r1c1(formula: str, anchor_row0: int, anchor_col0: int) -> str:
    """Translate an Excel A1 formula string anchored at ``(anchor_row0, anchor_col0)`` to R1C1."""
    if not formula:
        return ""

    def _repl(match: re.Match[str]) -> str:
        str_lit = match.group(1)
        if str_lit is not None:
            return str_lit
        func_call = match.group(2)
        if func_call is not None:
            return func_call
        sheet_pfx = match.group(3)
        if sheet_pfx is not None:
            return sheet_pfx
        col_dollar = match.group(4)
        col_letters = match.group(5)
        row_dollar = match.group(6)
        row_digits = match.group(7)
        try:
            c0 = letters_to_col(col_letters)
        except ValueError:
            return match.group(0)
        r0 = int(row_digits) - 1
        if r0 < 0 or r0 >= MAX_ROWS:
            return match.group(0)
        if row_dollar == "$":
            r_part = f"R{r0 + 1}"
        else:
            dr = r0 - anchor_row0
            r_part = "R" if dr == 0 else f"R[{dr}]"
        if col_dollar == "$":
            c_part = f"C{c0 + 1}"
        else:
            dc = c0 - anchor_col0
            c_part = "C" if dc == 0 else f"C[{dc}]"
        return f"{r_part}{c_part}"

    return _A1_TOKEN_RE.sub(_repl, formula)


def parse_print_row_range(spec: str | None) -> tuple[int, int] | None:
    if spec is None:
        return None
    s = spec.strip()
    if not s:
        return None
    _, body = _split_sheet_prefix(s, "")
    m = _ROW_RANGE_RE.match(body)
    if not m:
        raise ValueError(f"Invalid PrintTitleRows specification: {spec!r}")
    r0 = int(m.group(2)) - 1
    r1 = int(m.group(4)) - 1
    if r0 < 0 or r1 >= MAX_ROWS or r1 < 0 or r0 >= MAX_ROWS:
        raise ValueError(f"PrintTitleRows out of bounds: {spec!r}")
    return (min(r0, r1), max(r0, r1))


def parse_print_col_range(spec: str | None) -> tuple[int, int] | None:
    if spec is None:
        return None
    s = spec.strip()
    if not s:
        return None
    _, body = _split_sheet_prefix(s, "")
    m = _COL_RANGE_RE.match(body)
    if not m:
        raise ValueError(f"Invalid PrintTitleColumns specification: {spec!r}")
    c0 = letters_to_col(m.group(2))
    c1 = letters_to_col(m.group(4))
    return (min(c0, c1), max(c0, c1))
