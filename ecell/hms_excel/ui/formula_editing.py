"""Shared Excel formula editing helpers (F4 cycling, point-and-click, and ScreenTip)."""

from __future__ import annotations

import html
import re
from typing import TYPE_CHECKING, Callable
import weakref

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import QApplication, QFrame, QHBoxLayout, QLabel, QMenu, QWidget
from shiboken6 import isValid as _is_qt_valid

from hms_excel.bridge import MAX_COLS, MAX_ROWS, col_to_letters, coord_to_a1, letters_to_col
from hms_excel.ui.theme import UI_FONT_FAMILY

if TYPE_CHECKING:
    from hms_excel.spec_loader import SpecLoader

_EXCEL_PARAM_OVERRIDES: dict[str, tuple[list[str], int, bool]] = {
    "ABS": (["number"], 1, False),
    "ADDRESS": (["row_num", "column_num", "abs_num", "a1", "sheet_text"], 2, False),
    "AGGREGATE": (["function_num", "options", "ref1", "ref2"], 3, True),
    "AND": (["logical1", "logical2"], 1, True),
    "AVERAGE": (["number1", "number2"], 1, True),
    "AVERAGEIF": (["range", "criteria", "average_range"], 2, False),
    "AVERAGEIFS": (["average_range", "criteria_range1", "criteria1", "criteria_range2", "criteria2"], 3, True),
    "BYCOL": (["array", "function"], 2, False),
    "BYROW": (["array", "function"], 2, False),
    "CHOOSE": (["index_num", "value1", "value2"], 2, True),
    "CLEAN": (["text"], 1, False),
    "COLUMN": (["reference"], 0, False),
    "COLUMNS": (["array"], 1, False),
    "CONCAT": (["text1", "text2"], 1, True),
    "CONCATENATE": (["text1", "text2"], 1, True),
    "CORREL": (["array1", "array2"], 2, False),
    "COUNT": (["value1", "value2"], 1, True),
    "COUNTA": (["value1", "value2"], 1, True),
    "COUNTBLANK": (["range"], 1, False),
    "COUNTIF": (["range", "criteria"], 2, False),
    "COUNTIFS": (["criteria_range1", "criteria1", "criteria_range2", "criteria2"], 2, True),
    "DATE": (["year", "month", "day"], 3, False),
    "DATEDIF": (["start_date", "end_date", "unit"], 3, False),
    "DAY": (["serial_number"], 1, False),
    "DROP": (["array", "rows", "columns"], 2, False),
    "EDATE": (["start_date", "months"], 2, False),
    "EOMONTH": (["start_date", "months"], 2, False),
    "EXACT": (["text1", "text2"], 2, False),
    "FILTER": (["array", "include", "if_empty"], 2, False),
    "FIND": (["find_text", "within_text", "start_num"], 2, False),
    "FORECAST.ETS": (["target_date", "values", "timeline", "seasonality", "data_completion", "aggregation"], 3, False),
    "FORECAST.ETS.CONFINT": (["target_date", "values", "timeline", "confidence_level", "seasonality", "data_completion", "aggregation"], 3, False),
    "GROUPBY": (["row_fields", "values", "function", "field_headers", "total_depth", "sort_order", "filter_array", "field_relationship"], 3, False),
    "IMAGE": (["source", "alt_text", "sizing", "height", "width"], 1, False),
    "JIS": (["text"], 1, False),
    "PERCENTOF": (["data_subset", "data_all"], 2, False),
    "PIVOTBY": (["row_fields", "col_fields", "values", "function", "field_headers", "row_total_depth", "row_sort_order", "col_total_depth", "col_sort_order", "filter_array", "relative_to"], 4, False),
    "REGEXEXTRACT": (["text", "pattern", "return_mode", "case_sensitivity"], 2, False),
    "REGEXREPLACE": (["text", "pattern", "replacement", "occurrence", "case_sensitivity"], 3, False),
    "REGEXTEST": (["text", "pattern", "case_sensitivity"], 2, False),
    "TRIMRANGE": (["range", "trim_rows", "trim_cols"], 1, False),
    "AREAS": (["reference"], 1, False),
    "FIELDVALUE": (["data_type", "field_name"], 2, False),
    "WEBSERVICE": (["url"], 1, False),
    "STOCKHISTORY": (["stock", "start_date", "end_date", "interval", "headers"], 2, True),
    "RTD": (["prog_id", "server", "topic1"], 3, True),
    "FV": (["rate", "nper", "pmt", "pv", "type"], 3, False),
    "HLOOKUP": (["lookup_value", "table_array", "row_index_num", "range_lookup"], 3, False),
    "HOUR": (["serial_number"], 1, False),
    "HYPERLINK": (["link_location", "friendly_name"], 1, False),
    "IF": (["logical_test", "value_if_true", "value_if_false"], 2, False),
    "IFERROR": (["value", "value_if_error"], 2, False),
    "IFNA": (["value", "value_if_na"], 2, False),
    "IFS": (["logical_test1", "value_if_true1", "logical_test2", "value_if_true2"], 2, True),
    "INDEX": (["array", "row_num", "column_num"], 2, False),
    "INDIRECT": (["ref_text", "a1"], 1, False),
    "INT": (["number"], 1, False),
    "IRR": (["values", "guess"], 1, False),
    "LAMBDA": (["parameter_or_calculation", "calculation"], 1, True),
    "LARGE": (["array", "k"], 2, False),
    "LEFT": (["text", "num_chars"], 1, False),
    "LEN": (["text"], 1, False),
    "LET": (["name1", "name_value1", "calculation_or_name2"], 3, True),
    "LOOKUP": (["lookup_value", "lookup_vector", "result_vector"], 2, False),
    "LOWER": (["text"], 1, False),
    "MAKEARRAY": (["rows", "columns", "lambda"], 3, False),
    "MAP": (["array1", "lambda_or_array2"], 2, True),
    "MATCH": (["lookup_value", "lookup_array", "match_type"], 2, False),
    "MAX": (["number1", "number2"], 1, True),
    "MAXIFS": (["max_range", "criteria_range1", "criteria1"], 3, True),
    "MID": (["text", "start_num", "num_chars"], 3, False),
    "MIN": (["number1", "number2"], 1, True),
    "MINIFS": (["min_range", "criteria_range1", "criteria1"], 3, True),
    "MINUTE": (["serial_number"], 1, False),
    "MOD": (["number", "divisor"], 2, False),
    "MONTH": (["serial_number"], 1, False),
    "NETWORKDAYS": (["start_date", "end_date", "holidays"], 2, False),
    "NOT": (["logical"], 1, False),
    "NOW": ([], 0, False),
    "NPER": (["rate", "pmt", "pv", "fv", "type"], 3, False),
    "NPV": (["rate", "value1", "value2"], 2, True),
    "NUMBERVALUE": (["text", "decimal_separator", "group_separator"], 1, False),
    "OFFSET": (["reference", "rows", "cols", "height", "width"], 3, False),
    "OR": (["logical1", "logical2"], 1, True),
    "PERCENTILE.INC": (["array", "k"], 2, False),
    "PMT": (["rate", "nper", "pv", "fv", "type"], 3, False),
    "POWER": (["number", "power"], 2, False),
    "PROPER": (["text"], 1, False),
    "PV": (["rate", "nper", "pmt", "fv", "type"], 3, False),
    "RAND": ([], 0, False),
    "RANDBETWEEN": (["bottom", "top"], 2, False),
    "RANK": (["number", "ref", "order"], 2, False),
    "RATE": (["nper", "pmt", "pv", "fv", "type", "guess"], 3, False),
    "REDUCE": (["initial_value", "array", "lambda"], 3, False),
    "REPLACE": (["old_text", "start_num", "num_chars", "new_text"], 4, False),
    "RIGHT": (["text", "num_chars"], 1, False),
    "ROUND": (["number", "num_digits"], 2, False),
    "ROUNDDOWN": (["number", "num_digits"], 2, False),
    "ROUNDUP": (["number", "num_digits"], 2, False),
    "ROW": (["reference"], 0, False),
    "ROWS": (["array"], 1, False),
    "SCAN": (["initial_value", "array", "lambda"], 3, False),
    "SEARCH": (["find_text", "within_text", "start_num"], 2, False),
    "SECOND": (["serial_number"], 1, False),
    "SEQUENCE": (["rows", "columns", "start", "step"], 1, False),
    "SMALL": (["array", "k"], 2, False),
    "SORT": (["array", "sort_index", "sort_order", "by_col"], 1, False),
    "SORTBY": (["array", "by_array1", "sort_order1"], 2, True),
    "SQRT": (["number"], 1, False),
    "STDEV.S": (["number1", "number2"], 1, True),
    "SUBSTITUTE": (["text", "old_text", "new_text", "instance_num"], 3, False),
    "SUBTOTAL": (["function_num", "ref1", "ref2"], 2, True),
    "SUM": (["number1", "number2"], 1, True),
    "SUMIF": (["range", "criteria", "sum_range"], 2, False),
    "SUMIFS": (["sum_range", "criteria_range1", "criteria1", "criteria_range2", "criteria2"], 3, True),
    "SWITCH": (["expression", "value1", "result1", "default_or_value2"], 3, True),
    "TAKE": (["array", "rows", "columns"], 2, False),
    "TEXT": (["value", "format_text"], 2, False),
    "TEXTAFTER": (["text", "delimiter", "instance_num", "match_mode", "match_end", "if_not_found"], 2, False),
    "TEXTBEFORE": (["text", "delimiter", "instance_num", "match_mode", "match_end", "if_not_found"], 2, False),
    "TEXTJOIN": (["delimiter", "ignore_empty", "text1", "text2"], 3, True),
    "TEXTSPLIT": (["text", "col_delimiter", "row_delimiter", "ignore_empty", "match_mode", "pad_with"], 2, False),
    "TIME": (["hour", "minute", "second"], 3, False),
    "TODAY": ([], 0, False),
    "TRIM": (["text"], 1, False),
    "UNIQUE": (["array", "by_col", "exactly_once"], 1, False),
    "UPPER": (["text"], 1, False),
    "VALUE": (["text"], 1, False),
    "VAR.S": (["number1", "number2"], 1, True),
    "VLOOKUP": (["lookup_value", "table_array", "col_index_num", "range_lookup"], 3, False),
    "WEEKDAY": (["serial_number", "return_type"], 1, False),
    "WORKDAY": (["start_date", "days", "holidays"], 2, False),
    "XLOOKUP": (["lookup_value", "lookup_array", "return_array", "if_not_found", "match_mode", "search_mode"], 3, False),
    "XMATCH": (["lookup_value", "lookup_array", "match_mode", "search_mode"], 2, False),
    "XOR": (["logical1", "logical2"], 1, True),
    "YEAR": (["serial_number"], 1, False),
}

_FUNCTION_SIGNATURES_CACHE: dict[str, tuple[list[str], int, bool]] | None = None
_CALL_IDENT_RE = re.compile(r"([A-Za-z_][A-Za-z0-9_.]*)$")

_OPT_SHEET_PREFIX = r"(?:'(?:[^']|'')*'!|[A-Za-z0-9_.\u0080-\uffff]+!)?"
_CELL_REF = r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]*"
_COL_REF = r"\$?[A-Za-z]{1,3}"
_ROW_REF = r"\$?[1-9][0-9]*"
_REF_TOKEN_RE = re.compile(rf"({_OPT_SHEET_PREFIX})({_CELL_REF})(?::({_CELL_REF}))?")
_HIGHLIGHT_REF_RE = re.compile(
    rf"({_OPT_SHEET_PREFIX})(?:"
    rf"({_CELL_REF})(?::({_CELL_REF}))?"
    rf"|({_COL_REF}):({_COL_REF})"
    rf"|({_ROW_REF}):({_ROW_REF})"
    rf")"
)
_TRAILING_FUNC_RE = re.compile(r"(?:^|[=+\-*/^&(,;:<>\s])([A-Za-z_][A-Za-z0-9_.]*)$")

MODERN_FORMULA_FUNCTIONS: tuple[str, ...] = (
    "XLOOKUP",
    "XMATCH",
    "FILTER",
    "SORT",
    "SORTBY",
    "UNIQUE",
    "SEQUENCE",
    "RANDARRAY",
    "LET",
    "LAMBDA",
    "MAP",
    "REDUCE",
    "SCAN",
    "BYROW",
    "BYCOL",
    "MAKEARRAY",
    "ISOMITTED",
    "TEXTSPLIT",
    "TEXTBEFORE",
    "TEXTAFTER",
    "TEXTJOIN",
    "ARRAYTOTEXT",
    "VALUETOTEXT",
    "TAKE",
    "DROP",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "WRAPROWS",
    "WRAPCOLS",
    "VSTACK",
    "HSTACK",
    "EXPAND",
    "TOCOL",
    "TOROW",
    "INDIRECT",
    "OFFSET",
    "ADDRESS",
    "SINGLE",
    "NUMBERVALUE",
    "HYPERLINK",
    "REGEXTEST",
    "REGEXEXTRACT",
    "REGEXREPLACE",
    "GROUPBY",
    "PIVOTBY",
    "PERCENTOF",
    "TRIMRANGE",
    "AREAS",
    "JIS",
    "IMAGE",
    "WEBSERVICE",
    "STOCKHISTORY",
    "FIELDVALUE",
    "RTD",
    "FORECAST.ETS",
    "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY",
    "FORECAST.ETS.STAT",
)

FORMULA_REF_PALETTE: tuple[int, ...] = (
    0x0F6CBD,
    0xC42B1C,
    0x8764B8,
    0x107C10,
    0xD83B01,
    0x008272,
)

_CYCLE_ORDER: tuple[tuple[bool, bool], ...] = (
    (False, False),  # A1
    (True, True),    # $A$1
    (False, True),   # A$1
    (True, False),   # $A1
)

_POINT_BEFORE_RE = re.compile(r"(?:^=|[=(,;+\-*/^&<>])\s*$")


def without_array_braces(text: str) -> str:
    """The formula itself of the ``{=…}`` the formula bar shows for an array formula."""
    return text[1:-1] if text.startswith("{=") and text.endswith("}") else text


def _parse_single_ref(token: str) -> tuple[bool, int, bool, int] | None:
    m = re.fullmatch(r"(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]*)", token)
    if not m:
        return None
    abs_col = m.group(1) == "$"
    col_letters = m.group(2).upper()
    abs_row = m.group(3) == "$"
    row_1based = int(m.group(4))
    if row_1based < 1 or row_1based > MAX_ROWS:
        return None
    try:
        col_idx = letters_to_col(col_letters)
    except ValueError:
        return None
    if col_idx < 0 or col_idx >= MAX_COLS:
        return None
    return abs_col, col_idx, abs_row, row_1based


def _format_single_ref(abs_col: bool, col_idx: int, abs_row: bool, row_1based: int) -> str:
    return f"{'$' if abs_col else ''}{col_to_letters(col_idx)}{'$' if abs_row else ''}{row_1based}"


def _next_abs_flags(abs_col: bool, abs_row: bool) -> tuple[bool, bool]:
    try:
        idx = _CYCLE_ORDER.index((abs_col, abs_row))
    except ValueError:
        return (True, True)
    return _CYCLE_ORDER[(idx + 1) % len(_CYCLE_ORDER)]


def _syntax_masks(text: str) -> tuple[list[bool], list[bool], list[bool]]:
    """Return ``(in_string, in_single_quote, in_brackets)`` boolean masks."""
    n = len(text)
    str_mask = [False] * n
    sq_mask = [False] * n
    brk_mask = [False] * n
    in_str = False
    in_sq = False
    bracket_depth = 0
    i = 0
    while i < n:
        ch = text[i]
        if not in_sq and ch == '"':
            str_mask[i] = True
            if in_str and i + 1 < n and text[i + 1] == '"':
                str_mask[i + 1] = True
                i += 2
                continue
            in_str = not in_str
        elif in_str:
            str_mask[i] = True
        elif ch == "'":
            sq_mask[i] = True
            if in_sq and i + 1 < n and text[i + 1] == "'":
                sq_mask[i + 1] = True
                i += 2
                continue
            in_sq = not in_sq
        elif in_sq:
            sq_mask[i] = True
        elif ch == "[":
            bracket_depth += 1
            brk_mask[i] = True
        elif ch == "]":
            if bracket_depth > 0:
                brk_mask[i] = True
                bracket_depth -= 1
        elif bracket_depth > 0:
            brk_mask[i] = True
        i += 1
    return str_mask, sq_mask, brk_mask


_R1C1_SINGLE_RE = re.compile(
    r"[Rr](?:\[(-?[0-9]+)\]|([1-9][0-9]*))?[Cc](?:\[(-?[0-9]+)\]|([1-9][0-9]*))?"
)
_R1C1_TOKEN_RE = re.compile(
    rf"({_OPT_SHEET_PREFIX})"
    rf"([Rr](?:\[-?[0-9]+\]|[1-9][0-9]*)?[Cc](?:\[-?[0-9]+\]|[1-9][0-9]*)?)"
    rf"(?::([Rr](?:\[-?[0-9]+\]|[1-9][0-9]*)?[Cc](?:\[-?[0-9]+\]|[1-9][0-9]*)?))?"
)


def _parse_r1c1_single_ref(
    token: str, anchor: tuple[int, int]
) -> tuple[bool, int, bool, int] | None:
    m = _R1C1_SINGLE_RE.fullmatch(token)
    if not m:
        return None
    rel_r, abs_r, rel_c, abs_c = m.groups()
    ar, ac = anchor
    if abs_r is not None:
        r_abs = True
        r0 = int(abs_r) - 1
    elif rel_r is not None:
        r_abs = False
        r0 = ar + int(rel_r)
    else:
        r_abs = False
        r0 = ar
    if abs_c is not None:
        c_abs = True
        c0 = int(abs_c) - 1
    elif rel_c is not None:
        c_abs = False
        c0 = ac + int(rel_c)
    else:
        c_abs = False
        c0 = ac
    if r0 < 0 or r0 >= MAX_ROWS or c0 < 0 or c0 >= MAX_COLS:
        return None
    return c_abs, c0, r_abs, r0 + 1


def _format_r1c1_single_ref(
    abs_col: bool,
    col_idx: int,
    abs_row: bool,
    row_1based: int,
    anchor: tuple[int, int],
) -> str:
    ar, ac = anchor
    r0 = row_1based - 1
    if abs_row:
        r_part = f"R{row_1based}"
    else:
        dr = r0 - ar
        r_part = "R" if dr == 0 else f"R[{dr}]"
    if abs_col:
        c_part = f"C{col_idx + 1}"
    else:
        dc = col_idx - ac
        c_part = "C" if dc == 0 else f"C[{dc}]"
    return f"{r_part}{c_part}"


def cycle_a1_reference_at_cursor(
    text: str,
    cursor_pos: int,
    *,
    r1c1: bool = False,
    anchor: tuple[int, int] | None = None,
) -> tuple[str, int, int] | None:
    """Cycle relative/absolute flags (`A1 -> $A$1 -> A$1 -> $A1 -> A1` or R1C1) at ``cursor_pos``.

    Returns ``(updated_text, span_start, span_end)`` or ``None`` if not on a valid ref.
    """
    if not text.startswith("="):
        return None
    pos = max(0, min(len(text), int(cursor_pos)))
    str_mask, sq_mask, brk_mask = _syntax_masks(text)
    anc = (int(anchor[0]), int(anchor[1])) if anchor is not None else (0, 0)

    token_re = _R1C1_TOKEN_RE if r1c1 else _REF_TOKEN_RE
    for m in token_re.finditer(text):
        start, end = m.start(), m.end()
        if start <= 0 or any(str_mask[start:end]):
            continue
        if not (start <= pos <= end):
            continue
        # Ensure identifier boundaries (e.g. skip Q1Sales / B2_total) and not LOG10(...) or Table[A1]
        prev_ch = text[start - 1]
        if (prev_ch.isalnum() or prev_ch == "_") and not m.group(1):
            continue
        if end < len(text) and (text[end].isalnum() or text[end] == "_" or text[end] == "!"):
            continue
        left_start_check = start + len(m.group(1) or "")
        if any(sq_mask[left_start_check:end]) or (not r1c1 and any(brk_mask[left_start_check:end])):
            continue
        rest = text[end:].lstrip()
        if rest.startswith("("):
            continue

        prefix = m.group(1) or ""
        left_tok = m.group(2)
        right_tok = m.group(3)
        left_parsed = (
            _parse_r1c1_single_ref(left_tok, anc) if r1c1 else _parse_single_ref(left_tok)
        )
        if left_parsed is None:
            continue

        fmt_single = (
            (lambda ac, ci, ar, ri: _format_r1c1_single_ref(ac, ci, ar, ri, anc))
            if r1c1
            else _format_single_ref
        )

        left_start = start + len(prefix)
        left_end = left_start + len(left_tok)

        if right_tok is None:
            ac, ci, ar, ri = left_parsed
            nac, nar = _next_abs_flags(ac, ar)
            replacement = f"{prefix}{fmt_single(nac, ci, nar, ri)}"
            new_text = text[:start] + replacement + text[end:]
            return new_text, start, start + len(replacement)

        right_parsed = (
            _parse_r1c1_single_ref(right_tok, anc) if r1c1 else _parse_single_ref(right_tok)
        )
        if right_parsed is None:
            continue
        lac, lci, lar, lri = left_parsed
        rac, rci, rar, rri = right_parsed

        if pos <= left_end:
            nac, nar = _next_abs_flags(lac, lar)
            new_left = fmt_single(nac, lci, nar, lri)
            new_right = right_tok
        elif (lac, lar) == (rac, rar):
            nac, nar = _next_abs_flags(lac, lar)
            new_left = fmt_single(nac, lci, nar, lri)
            new_right = fmt_single(nac, rci, nar, rri)
        else:
            nac, nar = _next_abs_flags(rac, rar)
            new_left = left_tok
            new_right = fmt_single(nac, rci, nar, rri)

        replacement = f"{prefix}{new_left}:{new_right}"
        new_text = text[:start] + replacement + text[end:]
        return new_text, start, start + len(replacement)

    return None


def is_formula_point_position(
    text: str,
    cursor_pos: int,
    active_point_span: tuple[int, int] | None = None,
) -> tuple[int, int] | None:
    """Return replacement ``(start, end)`` span if clicking a cell should insert/update a ref."""
    if not text.startswith("="):
        return None
    pos = max(0, min(len(text), int(cursor_pos)))
    if (
        active_point_span is not None
        and 1 <= active_point_span[0] <= active_point_span[1] <= len(text)
        and active_point_span[0] <= pos <= active_point_span[1]
    ):
        return active_point_span

    mask, sq_mask, brk_mask = _syntax_masks(text[:pos])
    if (mask and mask[-1]) or (sq_mask and sq_mask[-1]) or (brk_mask and brk_mask[-1]):
        return None
    before = text[:pos]
    if _POINT_BEFORE_RE.search(before):
        return (pos, pos)
    return None


def _fmt_rel_axis(prefix: str, idx: int, base: int) -> str:
    delta = idx - base
    return prefix if delta == 0 else f"{prefix}[{delta}]"


def format_point_ref(
    r0: int,
    c0: int,
    r1: int,
    c1: int,
    *,
    r1c1: bool = False,
    anchor: tuple[int, int] | None = None,
) -> str:
    """Format a normalized point-and-click selection as A1 or relative R1C1."""
    nr0, nr1 = min(r0, r1), max(r0, r1)
    nc0, nc1 = min(c0, c1), max(c0, c1)
    if r1c1:
        ar, ac = (int(anchor[0]), int(anchor[1])) if anchor is not None else (nr0, nc0)
        if nr0 == 0 and nr1 == MAX_ROWS - 1:
            return f"{_fmt_rel_axis('C', nc0, ac)}:{_fmt_rel_axis('C', nc1, ac)}"
        if nc0 == 0 and nc1 == MAX_COLS - 1:
            return f"{_fmt_rel_axis('R', nr0, ar)}:{_fmt_rel_axis('R', nr1, ar)}"
        tl = f"{_fmt_rel_axis('R', nr0, ar)}{_fmt_rel_axis('C', nc0, ac)}"
        if nr0 == nr1 and nc0 == nc1:
            return tl
        br = f"{_fmt_rel_axis('R', nr1, ar)}{_fmt_rel_axis('C', nc1, ac)}"
        return f"{tl}:{br}"
    if nr0 == 0 and nr1 == MAX_ROWS - 1:
        return f"{col_to_letters(nc0)}:{col_to_letters(nc1)}"
    if nc0 == 0 and nc1 == MAX_COLS - 1:
        return f"{nr0 + 1}:{nr1 + 1}"
    if nr0 == nr1 and nc0 == nc1:
        return coord_to_a1(nr0, nc0)
    return f"{coord_to_a1(nr0, nc0)}:{coord_to_a1(nr1, nc1)}"


def function_signature_map(loader: SpecLoader | None = None) -> dict[str, tuple[list[str], int, bool]]:
    """Return cached ``NAME -> (param_names, min_args, variadic)`` map (lazy-loaded on first use)."""
    global _FUNCTION_SIGNATURES_CACHE
    use_default_cache = loader is None
    if use_default_cache and _FUNCTION_SIGNATURES_CACHE is not None:
        return _FUNCTION_SIGNATURES_CACHE

    if loader is None:
        from hms_excel.spec_loader import SpecLoader

        loader = SpecLoader.default()

    sigs: dict[str, tuple[list[str], int, bool]] = {}
    try:
        wf_attr = loader.worksheet_functions
        specs = wf_attr() if callable(wf_attr) else wf_attr
    except FileNotFoundError:
        specs = ()
    for spec in specs:
        key = spec.name.upper()
        params = list(spec.params)
        variadic = spec.max_args >= 29 or (len(params) > 0 and spec.max_args > len(params))
        if variadic and len(params) > 4 and all(p.startswith("Arg") for p in params):
            params = [*params[:2]]
        sigs[key] = (params, max(0, int(spec.min_args)), variadic)

    for key, val in _EXCEL_PARAM_OVERRIDES.items():
        sigs[key] = (list(val[0]), val[1], val[2])

    if use_default_cache:
        _FUNCTION_SIGNATURES_CACHE = sigs
    return sigs


def active_formula_call(text: str, cursor_pos: int) -> tuple[str, int, int] | None:
    """Return ``(FUNC_NAME, arg_index, open_paren_pos)`` at ``cursor_pos``, or ``None``."""
    if not text.startswith("="):
        return None
    pos = max(0, min(len(text), int(cursor_pos)))
    prefix = text[:pos]

    stack: list[tuple[str | None, int, int]] = []
    in_dq = False
    in_sq = False
    bracket_depth = 0
    brace_depth = 0
    i = 1
    while i < pos:
        ch = prefix[i]
        if in_dq:
            if ch == '"':
                if i + 1 < pos and prefix[i + 1] == '"':
                    i += 2
                    continue
                in_dq = False
        elif in_sq:
            if ch == "'":
                if i + 1 < pos and prefix[i + 1] == "'":
                    i += 2
                    continue
                in_sq = False
        else:
            if ch == '"':
                in_dq = True
            elif ch == "'":
                in_sq = True
            elif ch == "[":
                bracket_depth += 1
            elif ch == "]":
                if bracket_depth > 0:
                    bracket_depth -= 1
            elif bracket_depth == 0:
                if ch == "{":
                    brace_depth += 1
                elif ch == "}":
                    if brace_depth > 0:
                        brace_depth -= 1
                elif ch == "(":
                    fn_name: str | None = None
                    if brace_depth == 0:
                        m = _CALL_IDENT_RE.search(prefix[:i])
                        if m is not None:
                            start_idx = m.start(1)
                            if start_idx == 0 or prefix[start_idx - 1] != "!":
                                ident = m.group(1).upper()
                                if ident.startswith("_XLFN."):
                                    ident = ident[6:]
                                fn_name = ident
                    stack.append((fn_name, 0, i))
                elif ch == ")":
                    if stack:
                        stack.pop()
                elif ch in ",;" and brace_depth == 0 and stack:
                    fn, cnt, p_pos = stack[-1]
                    stack[-1] = (fn, cnt + 1, p_pos)
        i += 1

    for fn, cnt, p_pos in reversed(stack):
        if fn is not None:
            return fn, cnt, p_pos
    return None


def format_function_screentip(
    func_name: str,
    arg_index: int,
    sigs: dict[str, tuple[list[str], int, bool]] | None = None,
) -> tuple[str, str] | None:
    """Return ``(plain_text, rich_html)`` for ``func_name`` highlighting ``arg_index``, or ``None``."""
    table = sigs if sigs is not None else function_signature_map()
    key = func_name.upper().removeprefix("_XLFN.")
    entry = table.get(key)
    if entry is None:
        return None
    params, min_args, variadic = entry
    if not params:
        plain = f"{key}()"
        return plain, f"<span style='color:#323130;'><b>{html.escape(key)}</b>()</span>"

    active_idx: int | None = arg_index
    if arg_index >= len(params):
        active_idx = len(params) - 1 if variadic else None

    plain_parts: list[str] = []
    html_parts: list[str] = []
    for idx, raw_name in enumerate(params):
        tok = raw_name if idx < min_args else f"[{raw_name}]"
        plain_parts.append(tok)
        esc = html.escape(tok)
        if active_idx is not None and idx == active_idx:
            html_parts.append(f"<b style='color:#000000;'>{esc}</b>")
        else:
            html_parts.append(esc)
    if variadic:
        plain_parts.append("...")
        html_parts.append("...")

    plain = f"{key}({', '.join(plain_parts)})"
    rich = (
        f"<span style='color:#323130;'>"
        f"{html.escape(key)}({', '.join(html_parts)})"
        f"</span>"
    )
    return plain, rich


def _on_screentip_owner_destroyed(
    tip_ref: weakref.ref[FormulaScreenTip],
    owner_ref: weakref.ref[QWidget],
) -> None:
    tip = tip_ref()
    if tip is None or not _is_qt_valid(tip):
        return
    try:
        tip.hide()
        owner = owner_ref()
        if tip.parentWidget() is not owner:
            tip.deleteLater()
    except RuntimeError:
        pass


class FormulaScreenTip(QFrame):
    """Non-focus-stealing Excel function syntax ScreenTip popup."""

    def __init__(self, parent: QWidget | None = None) -> None:
        is_offscreen = QApplication.platformName() == "offscreen"
        flags = (
            Qt.WindowType.Widget
            if is_offscreen
            else (Qt.WindowType.ToolTip | Qt.WindowType.FramelessWindowHint)
        )
        super().__init__(parent, flags)
        self._offscreen_child = is_offscreen
        self._owner = parent
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating, True)
        self.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        self.setFrameShape(QFrame.Shape.Box)
        self.setStyleSheet(
            "FormulaScreenTip {"
            "  background-color: #FFFDF2;"
            "  border: 1px solid #A6A6A6;"
            "  border-radius: 2px;"
            "}"
        )
        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 2, 6, 2)
        lay.setSpacing(0)
        self._label = QLabel(self)
        self._label.setFont(QFont(UI_FONT_FAMILY, 9))
        self._label.setTextFormat(Qt.TextFormat.RichText)
        self._label.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        lay.addWidget(self._label)
        self._func_name: str | None = None
        self._arg_index: int = -1
        self._plain_text: str = ""
        if parent is not None:
            tip_ref = weakref.ref(self)
            owner_ref = weakref.ref(parent)
            parent.destroyed.connect(
                lambda _obj=None, tr=tip_ref, orf=owner_ref: _on_screentip_owner_destroyed(tr, orf)
            )
        self.hide()

    def current_function(self) -> str | None:
        return self._func_name

    def current_arg_index(self) -> int:
        return self._arg_index

    def tip_text(self) -> str:
        return self._plain_text

    def rich_html(self) -> str:
        if not _is_qt_valid(self) or not _is_qt_valid(self._label):
            return ""
        return self._label.text()

    def dismiss(self) -> None:
        self._func_name = None
        self._arg_index = -1
        self._plain_text = ""
        if not _is_qt_valid(self):
            return
        try:
            if self.isVisible():
                self.hide()
        except RuntimeError:
            pass

    def release_native_handle(self) -> None:
        """Dismiss tip and tear down any native Win32 owned HWND before host reparenting."""
        self.dismiss()
        if not self._offscreen_child and _is_qt_valid(self):
            try:
                self.destroy()
            except RuntimeError:
                pass

    def update_for_editor(
        self,
        editor: QWidget,
        text: str,
        cursor_pos: int,
        *,
        sigs: dict[str, tuple[list[str], int, bool]] | None = None,
    ) -> bool:
        """Update and position the ScreenTip beneath ``editor``, or hide when outside a call."""
        if not _is_qt_valid(self) or not _is_qt_valid(editor):
            return False
        call = active_formula_call(text, cursor_pos)
        if call is None:
            self.dismiss()
            return False
        func_name, arg_idx, _ = call
        formatted = format_function_screentip(func_name, arg_idx, sigs)
        if formatted is None:
            self.dismiss()
            return False
        plain, rich = formatted
        self._func_name = func_name
        self._arg_index = arg_idx
        self._plain_text = plain
        self._label.setText(rich)
        self.adjustSize()
        if editor.isVisible():
            gpos = editor.mapToGlobal(QPoint(0, editor.height() + 2))
            if self._offscreen_child:
                host = editor.window()
                if host is not None and _is_qt_valid(host):
                    if self.parentWidget() is not host:
                        self.setParent(host, Qt.WindowType.Widget)
                    self.move(host.mapFromGlobal(gpos))
                self.raise_()
            else:
                self.move(gpos)
            if not self.isVisible():
                self.show()
        return True


def extract_function_prefix(text_before_cursor: str) -> str:
    """Return partial function identifier before the cursor for formula autocomplete."""
    if not text_before_cursor:
        return ""
    stripped = text_before_cursor.lstrip()
    if stripped.startswith("="):
        if stripped.count('"') % 2 == 1:
            return ""
        match = _TRAILING_FUNC_RE.search(stripped)
        if not match:
            return ""
        token_start = match.start(1)
        if token_start > 0 and stripped[token_start - 1] == "!":
            return ""
        return match.group(1).upper()

    candidate = text_before_cursor.strip()
    if candidate and re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", candidate):
        return candidate.upper()
    return ""


def load_default_function_names() -> list[str]:
    """Return sorted Excel + modern dynamic-array worksheet function names lazily."""
    from hms_excel.spec_loader import SpecLoader

    try:
        base = SpecLoader.default().worksheet_function_names()
    except FileNotFoundError:
        base = []
    return sorted(set(base) | set(MODERN_FORMULA_FUNCTIONS))


def _prefix_matches_sheet(prefix: str, active_sheet: str) -> bool:
    if not prefix:
        return True
    raw = prefix[:-1]
    if raw.startswith("'") and raw.endswith("'") and len(raw) >= 2:
        name = raw[1:-1].replace("''", "'")
        # Excel forbids ':' and '['/']' in single-sheet names; presence denotes 3D or external refs.
        if ":" in name or "[" in name or "]" in name:
            return False
        return name.casefold() == active_sheet.casefold()
    if ":" in raw or "[" in raw or "]" in raw:
        return False
    return raw.casefold() == active_sheet.casefold()


def extract_formula_references(
    text: str,
    active_sheet: str,
) -> list[tuple[tuple[int, int, int, int], int]]:
    """Extract active-sheet referenced ranges from formula ``text`` with cycling Office colors."""
    if not text.startswith("="):
        return []
    str_mask, sq_mask, brk_mask = _syntax_masks(text)
    color_map: dict[tuple[int, int, int, int], int] = {}

    for m in _HIGHLIGHT_REF_RE.finditer(text):
        start, end = m.start(), m.end()
        if start <= 0 or any(str_mask[start:end]):
            continue
        prefix = m.group(1) or ""
        prev_ch = text[start - 1]
        if prefix:
            # Exclude 3D sheet ranges (Sheet1:Sheet3!A1) & external workbook prefixes ([Book]Sheet1!A1).
            if prev_ch in (":", "]"):
                continue
        elif prev_ch == "!":
            # Unmatched sheet prefix ending in '!' (e.g. Jan:Mar!A1 or invalid external sheet).
            continue
        if not _prefix_matches_sheet(prefix, active_sheet):
            continue
        body_start = start + len(prefix)
        if any(sq_mask[body_start:end]) or any(brk_mask[body_start:end]):
            continue
        if (prev_ch.isalnum() or prev_ch == "_") and not prefix:
            continue
        if end < len(text) and (text[end].isalnum() or text[end] in ("_", "!", ":")):
            continue
        if text[end:].lstrip().startswith("("):
            continue

        c_left, c_right = m.group(2), m.group(3)
        col_left, col_right = m.group(4), m.group(5)
        row_left, row_right = m.group(6), m.group(7)

        rng: tuple[int, int, int, int] | None = None
        if c_left is not None:
            lp = _parse_single_ref(c_left)
            if lp is None:
                continue
            if c_right is None:
                rng = (lp[3] - 1, lp[1], lp[3] - 1, lp[1])
            else:
                rp = _parse_single_ref(c_right)
                if rp is None:
                    continue
                rng = (
                    min(lp[3] - 1, rp[3] - 1),
                    min(lp[1], rp[1]),
                    max(lp[3] - 1, rp[3] - 1),
                    max(lp[1], rp[1]),
                )
        elif col_left is not None and col_right is not None:
            try:
                c0 = letters_to_col(col_left.lstrip("$").upper())
                c1 = letters_to_col(col_right.lstrip("$").upper())
            except ValueError:
                continue
            if not (0 <= c0 < MAX_COLS and 0 <= c1 < MAX_COLS):
                continue
            rng = (0, min(c0, c1), MAX_ROWS - 1, max(c0, c1))
        elif row_left is not None and row_right is not None:
            r0 = int(row_left.lstrip("$")) - 1
            r1 = int(row_right.lstrip("$")) - 1
            if not (0 <= r0 < MAX_ROWS and 0 <= r1 < MAX_ROWS):
                continue
            rng = (min(r0, r1), 0, max(r0, r1), MAX_COLS - 1)

        if rng is not None and rng not in color_map:
            color_map[rng] = FORMULA_REF_PALETTE[len(color_map) % len(FORMULA_REF_PALETTE)]

    return list(color_map.items())


def collect_paste_name_items(bridge: object | None) -> list[tuple[str, str]]:
    """Return in-scope defined names and workbook tables for F3 Paste Name."""
    if bridge is None:
        return []
    active = bridge.active_sheet().casefold()  # type: ignore[attr-defined]
    out: list[tuple[str, str]] = []
    seen: set[str] = set()
    for dn in bridge.list_defined_names_detailed():  # type: ignore[attr-defined]
        if bool(dn.get("hidden", False)):
            continue
        scope = dn.get("scope")
        if scope is not None and str(scope).casefold() != active:
            continue
        name = str(dn.get("name", ""))
        if name.lower().startswith("_xlnm."):
            continue
        ref = str(dn.get("formula_or_ref") or dn.get("refers_to") or "")
        if name and name.casefold() not in seen:
            seen.add(name.casefold())
            out.append((name, ref))
    for tbl in bridge.list_tables():  # type: ignore[attr-defined]
        name = str(tbl.get("name", ""))
        if name and name.casefold() not in seen:
            seen.add(name.casefold())
            out.append((name, "Table"))
    return out


def close_popup_menu(menu: QMenu | None) -> None:
    """Safely close a transient popup QMenu if still alive."""
    if menu is not None:
        try:
            menu.close()
        except RuntimeError:
            pass


def open_paste_name_menu(
    parent: QWidget,
    anchor_widget: QWidget,
    items: list[tuple[str, str]],
    on_pick: Callable[[str], None],
    *,
    existing_menu: QMenu | None = None,
    on_created: Callable[[QMenu], None] | None = None,
    on_clear: Callable[[QMenu], None] | None = None,
) -> QMenu | None:
    """Open Excel's F3 'Paste Name' popup listing Defined Names & Tables to insert at cursor."""
    close_popup_menu(existing_menu)
    if not items:
        return None
    menu = QMenu(parent)
    menu.setAttribute(Qt.WidgetAttribute.WA_DeleteOnClose, True)
    for name, detail in items:
        label = f"{name}\t{detail}" if detail else name
        act = menu.addAction(label)
        act.triggered.connect(lambda _checked=False, n=name: on_pick(n))
    if on_clear is not None:
        menu.destroyed.connect(lambda _obj=None, m=menu: on_clear(m))
    if on_created is not None:
        on_created(menu)
    if anchor_widget.isVisible():
        gpos = anchor_widget.mapToGlobal(QPoint(0, anchor_widget.height() + 2))
    else:
        gpos = QPoint(40, 40)
    menu.popup(gpos)
    return menu
