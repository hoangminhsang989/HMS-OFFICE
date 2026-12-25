"""What people type or import, turned into what the database stores."""

from __future__ import annotations

from collections.abc import Iterable
import csv
import io
from pathlib import Path
import re
from typing import Any

from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.safe_files import UserFileError

_INT64 = 2**63


def number_kind(column_type: str) -> str:
    """``"int"``, ``"real"`` or ``""`` for a column that is not meant for numbers."""
    ctype = column_type.upper()
    if "INT" in ctype:
        return "int"
    return "real" if any(k in ctype for k in ("REAL", "NUM", "FLOA", "DOUB", "DEC", "MONEY", "CURRENCY")) else ""


def is_text_type(column_type: str) -> bool:
    return any(k in column_type.upper() for k in ("CHAR", "CLOB", "TEXT"))


def decimal_mark(text: str) -> str | None:
    """The decimal mark this one number proves: ``"."``, ``","``, or ``None`` when it could be either (1.250)."""
    dots, commas = text.count("."), text.count(",")
    if dots and commas:
        return "." if text.rfind(".") > text.rfind(",") else ","
    if dots > 1:
        return ","
    if commas > 1:
        return "."
    if dots or commas:
        mark = "." if dots else ","
        head, tail = text.strip().lstrip("+-").split(mark)
        if len(tail) != 3 or head in ("", "0") or len(head) > 3:
            return mark
    return None


def common_decimal_mark(texts: Iterable[Any]) -> str | None:
    """The mark a whole column uses, if its numbers agree."""
    marks = {decimal_mark(t) for t in texts if isinstance(t, str) and re.fullmatch(r"\s*[+-]?[\d.,\s]+", t)} - {None}
    return marks.pop() if len(marks) == 1 else None


def parse_number(text: str, mark: str | None = None, *, lang: str | None = None) -> int | float | None:
    """Read 12,5 / 1.234,56 / 12,500,000 / 12.500.000. ``None`` if it is not a number.

    One comma and three digits is a group, as the grid itself shows numbers. One dot and three digits is a
    group in Vietnamese and a decimal in the other languages, unless ``mark`` says what is used here.
    """
    s = text.strip()
    if re.fullmatch(r"[+-]?\d{1,3}([ \u00a0\u202f']\d{3})+([.,]\d+)?", s):
        s = re.sub(r"[^\d.,+-]", "", s)
    if re.fullmatch(r"[+-]?\d+(\.\d+)?[eE][+-]\d+", s):
        return float(s)
    if not re.fullmatch(r"[+-]?[\d.,]*\d[\d.,]*", s, re.ASCII):
        return None
    vietnamese = (lang or get_suite_language()) == "vi"
    mark = decimal_mark(s) or mark or ("," if "." in s and vietnamese else ".")
    group = "," if mark == "." else "."
    whole, has_mark, fraction = s.partition(mark)
    if not re.fullmatch(r"\d*", fraction):
        return None
    if group in whole:
        if not re.fullmatch(rf"[+-]?\d{{1,3}}({re.escape(group)}\d{{3}})+", whole):
            return None
        whole = whole.replace(group, "")
    return float(f"{whole}.{fraction}") if has_mark else int(whole)


def typed_value(text: str, column_type: str, column: str, mark: str | None = None) -> Any:
    """The value for a column. Raises ``ValueError`` with a message for the user if it does not fit."""
    kind = number_kind(column_type)
    if not text.strip():
        return text if is_text_type(column_type) else None
    if not kind:
        return text
    number = parse_number(text, mark)
    if number is None:
        raise UserFileError(
            tr(f"Cột '{column}' chỉ nhận số, không nhận '{text}'.", f"Column '{column}' takes numbers, not '{text}'.", f"'{column}' 열에는 숫자만 입력할 수 있습니다: '{text}'")
        )
    if kind == "int":
        if number != int(number):
            raise UserFileError(
                tr(f"Cột '{column}' chỉ nhận số nguyên, không nhận '{text}'.", f"Column '{column}' takes whole numbers, not '{text}'.", f"'{column}' 열에는 정수만 입력할 수 있습니다: '{text}'")
            )
        number = int(number)
        if not -_INT64 <= number < _INT64:
            raise UserFileError(tr(f"Số quá lớn cho cột '{column}': {text}", f"The number is too large for column '{column}': {text}", f"'{column}' 열에 비해 숫자가 너무 큽니다: {text}"))
        return number
    return float(number)


def read_csv_rows(path: Path) -> list[list[str]]:
    """Rows of a CSV as Excel writes it: any of the usual separators, UTF-8, UTF-16 or old Windows text."""
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1258", errors="replace")
    lines = list(io.StringIO(text, newline=""))
    if lines and (told := re.fullmatch(r"sep=(.)\s*", lines[0])):
        return [r for r in csv.reader(lines[1:], delimiter=told[1]) if r]
    first = next((ln for ln in lines if ln.strip()), "")
    delimiter = max(",;\t|", key=lambda d: len(next(csv.reader([first], delimiter=d), [])))
    return [r for r in csv.reader(lines, delimiter=delimiter) if r]
