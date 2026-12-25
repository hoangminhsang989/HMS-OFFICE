"""Reads what the user types as Excel does: numbers, dates, percent and formulas in the Windows locale.

The core keeps its own fixed input form ("1234.5", "=SUM(A1,B1)"). It is also used by macros, COM and
files, so only text typed or pasted by the user goes through this module.
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from typing import Any


@dataclass(frozen=True)
class EntryLocale:
    decimal: str = "."
    thousands: str = ","
    date_order: str = "mdy"
    date_sep: str = "/"
    date_format: str = "m/d/yyyy"


EN_US = EntryLocale()
VI_VN = EntryLocale(",", ".", "dmy", "/", "dd/mm/yyyy")


@dataclass(frozen=True)
class Entry:
    raw: str
    """Input for the core."""
    num_format: str | None = None
    """Format to give to a cell that still has the General format."""
    as_text: bool = False
    """The user typed an apostrophe: keep the text whatever the cell's format is."""


_locale: EntryLocale | None = None


def set_entry_locale(locale: EntryLocale | None) -> None:
    """Use ``locale`` instead of the Windows one (``None`` reads Windows again)."""
    global _locale
    _locale = locale


def entry_locale() -> EntryLocale:
    global _locale
    if _locale is None:
        _locale = _windows_locale()
    return _locale


def _windows_locale() -> EntryLocale:
    if os.name != "nt":
        return EN_US
    import ctypes

    def info(code: int) -> str:
        buf = ctypes.create_unicode_buffer(85)
        n = ctypes.windll.kernel32.GetLocaleInfoEx(None, code, buf, len(buf))
        return buf.value if n else ""

    # LOCALE_SDECIMAL, LOCALE_STHOUSAND, LOCALE_SSHORTDATE
    pattern = info(0x1F)
    parts = "".join(dict.fromkeys(c for c in pattern.lower() if c in "dmy"))
    if parts not in ("dmy", "mdy", "ymd"):
        return EntryLocale(info(0xE) or ".", info(0xF) or ",")
    sep = re.search(r"[/.\-]", pattern)
    words = re.fullmatch(r"[dMy/.\- ]+", pattern)
    return EntryLocale(
        decimal=info(0xE) or ".",
        thousands=info(0xF) or ",",
        date_order=parts,
        date_sep=sep.group() if sep else "/",
        date_format=pattern.lower() if words else {"dmy": "dd/mm/yyyy", "mdy": "m/d/yyyy"}.get(parts, "yyyy-mm-dd"),
    )


# ---- numbers -------------------------------------------------------------------------------------

_SPACES = "\u00a0\u202f\u2009"
_CURRENCIES = {
    "$": '"$"#,##0{}',
    "₩": '"₩"#,##0{}',
    "£": '"£"#,##0{}',
    "€": '#,##0{} "€"',
    "₫": '#,##0{} "₫"',
    "đ": '#,##0{} "đ"',
}
_VND = re.compile(r"(?i)\s*(?:vnđ|vnd|đồng|đ|₫)$")


def _parse_number(text: str, loc: EntryLocale) -> tuple[Decimal, bool, int] | None:
    """``(value, written with thousands separators, decimals)``."""
    m = re.fullmatch(r"([+-]?)(\S(?:.*\S)?)", text)
    if m is None:
        return None
    sign, body = m.groups()
    grouped = False
    thousands = [loc.thousands]
    if loc.thousands in _SPACES or loc.thousands == " ":
        thousands = [" ", *_SPACES]
    whole, dec_mark, dec = body.partition(loc.decimal)
    if dec_mark and not re.fullmatch(r"\d*(?:[eE][+-]?\d+)?", dec):
        return None
    for sep in thousands:
        if sep and sep in whole:
            if not re.fullmatch(rf"\d{{1,3}}(?:{re.escape(sep)}\d{{3}})+", whole):
                # "1.5" where "." groups thousands: no other meaning fits.
                if sep == "." and not dec_mark and re.fullmatch(r"\d*\.\d+(?:[eE][+-]?\d+)?", whole):
                    dec = whole.partition(".")[2]
                    break
                return None
            whole = whole.replace(sep, "")
            grouped = True
            break
    else:
        if not dec_mark and not re.fullmatch(r"\d+(?:[eE][+-]?\d+)?", whole):
            return None
    number = f"{whole}.{dec}" if dec_mark else whole
    if not re.fullmatch(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", number):
        return None
    try:
        value = Decimal(sign + number)
    except InvalidOperation:
        return None
    return value, grouped, len(re.match(r"\d*", dec).group())


def _number_entry(text: str, loc: EntryLocale) -> Entry | None:
    body = text
    negative = False
    if body.startswith("(") and body.endswith(")"):
        body, negative = body[1:-1].strip(), True
    percent = body.endswith("%")
    if percent:
        body = body[:-1].rstrip()
    symbol = ""
    if not percent:
        m = _VND.search(body)
        lead = re.match(r"([+-]?)\s*([$₩£€])\s*", body)
        if m is not None:
            symbol = "₫" if m.group().strip() == "₫" else "đ"
            body = body[: m.start()].rstrip()
            if re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", body):
                # The đồng has no decimals: "500.000 đ" is always five hundred thousand.
                body = body.replace(".", "" if loc.thousands != "." else ".")
                if loc.thousands != ".":
                    return Entry(body, _CURRENCIES[symbol].format(""))
        elif lead is not None:
            symbol = lead.group(2)
            body = lead.group(1) + body[lead.end() :]
        elif body.endswith("€"):
            symbol = "€"
            body = body[:-1].rstrip()
    if negative and body[:1] in ("+", "-"):
        return None
    parsed = _parse_number(body, loc)
    if parsed is None:
        return None
    value, grouped, decimals = parsed
    if negative:
        value = -value
    if percent:
        return Entry(_plain(value / 100), "0.00%" if decimals else "0%")
    dec_format = ".00" if decimals else ""
    if symbol:
        return Entry(_plain(value), _CURRENCIES[symbol].format(dec_format))
    if grouped:
        return Entry(_plain(value), f"#,##0{dec_format}")
    if negative or loc.decimal in body or "." in body:
        return Entry(_plain(value))
    return Entry(text)


def _plain(value: Decimal) -> str:
    text = format(value, "f") if -20 < value.adjusted() < 20 else str(value)
    return (text.rstrip("0").rstrip(".") or "0") if "." in text and "E" not in text else text


def _fraction_entry(text: str) -> Entry | None:
    m = re.fullmatch(r"(-?)(\d+) (\d{1,2})/(\d{1,2})", text)
    if m is None or int(m.group(4)) == 0:
        return None
    value = int(m.group(2)) + int(m.group(3)) / int(m.group(4))
    return Entry(repr(-value if m.group(1) else value), "# ?/?" if len(m.group(4)) == 1 else "# ??/??")


# ---- dates and times -----------------------------------------------------------------------------

_MONTHS = tuple(
    (name, name[:3])
    for name in (
        "january", "february", "march", "april", "may", "june", "july", "august",
        "september", "october", "november", "december",
    )
)


def date_to_serial(day: date, date_1904: bool = False) -> int:
    if date_1904:
        return (day - date(1904, 1, 1)).days
    serial = (day - date(1899, 12, 30)).days
    return serial if serial > 60 else serial - 1


def serial_to_date(serial: int, date_1904: bool = False) -> date | None:
    try:
        if date_1904:
            return date(1904, 1, 1) + timedelta(days=serial)
        return date(1899, 12, 30) + timedelta(days=serial if serial > 60 else serial + 1)
    except OverflowError:
        return None


def _year(text: str) -> int | None:
    if len(text) == 4:
        return int(text) if int(text) >= 1900 else None
    if len(text) > 2:
        return None
    return int(text) + (2000 if int(text) < 30 else 1900)


def _make_date(y: int | None, m: int, d: int) -> date | None:
    try:
        return date(y, m, d) if y is not None else None
    except ValueError:
        return None


def _parse_date(text: str, loc: EntryLocale) -> tuple[date, str] | None:
    m = re.fullmatch(r"(\d{1,2})[ -]([A-Za-z]{3,9})\.?(?:[ ,-]+(\d{4}|\d{2}))?", text)
    if m is not None:
        name = m.group(2).lower()
        month = next((i for i, names in enumerate(_MONTHS, 1) if name in names), None)
        if month is None:
            return None
        day = _make_date(_year(m.group(3)) if m.group(3) else date.today().year, month, int(m.group(1)))
        return (day, "d-mmm-yy" if m.group(3) else "d-mmm") if day else None

    seps = r"[/.\-]" if loc.date_sep == "." else r"[/\-]"
    m = re.fullmatch(rf"(\d{{1,4}})({seps})(\d{{1,4}})(?:\2(\d{{1,4}}))?", text)
    if m is None:
        return None
    a, b, c = m.group(1), m.group(3), m.group(4)
    if c is not None:
        if len(b) > 2:
            return None
        if len(a) == 4:
            day = _make_date(_year(a), int(b), int(c)) if len(c) <= 2 else None
        elif len(a) > 2:
            return None
        elif loc.date_order == "dmy":
            day = _make_date(_year(c), int(b), int(a))
        elif loc.date_order == "ymd" and len(c) <= 2:
            day = _make_date(_year(a), int(b), int(c))
        else:
            day = _make_date(_year(c), int(a), int(b))
        return (day, loc.date_format) if day else None
    if len(a) == 4 and len(b) <= 2:
        day = _make_date(_year(a), int(b), 1)
        return (day, _month_year_format(loc)) if day else None
    if len(a) > 2 or len(b) == 3:
        return None
    if len(b) <= 2:
        d, mo = (a, b) if loc.date_order == "dmy" else (b, a)
        day = _make_date(date.today().year, int(mo), int(d))
        if day is not None:
            return day, "dd/mm" if loc.date_order == "dmy" else "d-mmm"
        if len(b) != 2:
            return None
    day = _make_date(_year(b), int(a), 1)
    return (day, _month_year_format(loc)) if day else None


def _month_year_format(loc: EntryLocale) -> str:
    return "mm/yyyy" if loc.date_order == "dmy" else "mmm-yy"


def _parse_time(text: str) -> tuple[float, str] | None:
    m = re.fullmatch(r"(\d{1,4}):(\d{1,2})(?::(\d{1,2}(?:[.,]\d+)?))?(?:\s*([AaPp])[Mm]?)?", text)
    if m is None:
        return None
    h, mi, s = int(m.group(1)), int(m.group(2)), float((m.group(3) or "0").replace(",", "."))
    if mi > 59 or s >= 60:
        return None
    fmt = "h:mm:ss" if m.group(3) else "h:mm"
    if m.group(4):
        if not 0 <= h <= 12:
            return None
        h = h % 12 + (12 if m.group(4).lower() == "p" else 0)
        fmt += " AM/PM"
    elif h > 23:
        fmt = "[h]:mm:ss"
    return (h * 3600 + mi * 60 + s) / 86400.0, fmt


def _date_entry(text: str, loc: EntryLocale, date_1904: bool) -> Entry | None:
    clock = _parse_time(text)
    if clock is not None:
        return Entry(repr(clock[0]), clock[1])
    found = _parse_date(text, loc)
    clock_part = 0.0
    if found is None:
        head, _, tail = text.partition(" ")
        clock = _parse_time(tail.strip()) if tail else None
        found = _parse_date(head, loc) if clock is not None else None
        if found is None or clock is None or clock[0] >= 1:
            return None
        clock_part = clock[0]
        found = (found[0], f"{found[1]} h:mm")
    serial = date_to_serial(found[0], date_1904)
    if serial < 0:
        return None
    return Entry(repr(serial + clock_part) if clock_part else str(serial), found[1])


# ---- entry ---------------------------------------------------------------------------------------


def parse_user_entry(text: str, loc: EntryLocale | None = None, date_1904: bool = False) -> Entry:
    """Turns typed text into the core's input and the number format Excel would give to the cell."""
    loc = loc or entry_locale()
    if text.startswith("="):
        return Entry(formula_from_user(text, loc))
    if text.startswith("'"):
        return Entry(text[1:], "@", as_text=True)
    body = text.strip()
    if not body or "\n" in body:
        return Entry(text)
    if not re.search(r"\d", body):
        return Entry(text)
    return (
        _number_entry(body, loc)
        or _fraction_entry(body)
        or _date_entry(body, loc, date_1904)
        or Entry(text)
    )


def is_date_format(num_format: str) -> bool:
    bare = re.sub(r'"[^"]*"|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]', "", num_format.split(";")[0], flags=re.I)
    return bool(re.search(r"[ymdhs]", bare, re.I)) and "general" not in bare.lower()


def edit_text(raw: str, value: Any, num_format: str, loc: EntryLocale | None = None, date_1904: bool = False) -> str:
    """The text shown for editing a cell; typing it again gives the same cell."""
    loc = loc or entry_locale()
    if raw.startswith("="):
        return formula_for_user(raw, loc)
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return raw
    if num_format and is_date_format(num_format) and 0 <= value < 2958466:
        serial = int(value)
        secs = round((value - serial) * 86400)
        if secs == 86400:
            serial, secs = serial + 1, 0
        clock = f"{secs // 3600}:{secs // 60 % 60:02}:{secs % 60:02}"
        if serial == 0 and not date_1904:
            return clock
        day = serial_to_date(serial, date_1904)
        if day is not None and (date_1904 or serial != 60):
            return format_date(day, loc) + (f" {clock}" if secs else "")
    if "%" in num_format and "E" not in raw.upper():
        try:
            return _plain(Decimal(raw) * 100).replace(".", loc.decimal) + "%"
        except InvalidOperation:
            return raw
    return raw.replace(".", loc.decimal)


def format_date(day: date, loc: EntryLocale | None = None) -> str:
    loc = loc or entry_locale()
    parts = {
        "yyyy": f"{day.year:04}", "yy": f"{day.year % 100:02}", "y": f"{day.year % 100}",
        "mm": f"{day.month:02}", "m": str(day.month), "dd": f"{day.day:02}", "d": str(day.day),
    }
    # A two-digit year would come back as another century for old dates.
    pattern = re.sub(r"(?<!y)y{1,2}(?!y)", "yyyy", loc.date_format)
    return re.sub(r"y+|m+|d+", lambda m: parts.get(m.group(), m.group()), pattern)


def show_number_text(display: str, loc: EntryLocale | None = None) -> str:
    """Swaps the separators of a formatted number for the Windows ones."""
    loc = loc or entry_locale()
    if loc.decimal == ".":
        return display
    swap = {".": loc.decimal, ",": loc.thousands}
    return re.sub(r"(?<=\d)[.,](?=\d)|(?<![\w.])\.(?=\d)", lambda m: swap[m.group()], display)


# ---- formulas ------------------------------------------------------------------------------------


def _formula_parts(text: str) -> list[tuple[str, str]]:
    """``(kind, text)``: kind is ``""`` (code), ``"{"`` (array constant) or ``"q"`` (kept as is)."""
    parts: list[tuple[str, str]] = []
    i = start = 0
    n = len(text)

    def flush(end: int) -> None:
        if end > start:
            parts.append(("", text[start:end]))

    while i < n:
        ch = text[i]
        if ch in "\"'":
            end = i + 1
            while end < n:
                if text[end] == ch:
                    if text[end + 1 : end + 2] != ch:
                        break
                    end += 1
                end += 1
            kind = "q"
        elif ch == "[":
            depth, end = 1, i + 1
            while end < n and depth:
                depth += {"[": 1, "]": -1}.get(text[end], 0)
                end += 1
            end -= 1
            kind = "q"
        elif ch == "{":
            end = text.find("}", i)
            end = n - 1 if end < 0 else end
            kind = "{"
        else:
            i += 1
            continue
        flush(i)
        parts.append((kind, text[i : end + 1]))
        i = start = end + 1
    flush(n)
    return parts


_LITERAL_COMMA = re.compile(r"(?<![\w.,$\])}])(\d+),(\d+)(?![\w.,]|\()")


def formula_from_user(text: str, loc: EntryLocale | None = None) -> str:
    """Accepts ``;`` between arguments and a decimal comma, as Excel does in most of Europe and Vietnam.

    A formula written in the English way stays as it is.
    """
    if not text.startswith("="):
        return text
    loc = loc or entry_locale()
    parts = _formula_parts(text)
    code = [p for kind, p in parts if not kind]
    semicolons = any(";" in p for p in code)
    if not semicolons:
        if loc.decimal != ",":
            return text
        if any("," in _LITERAL_COMMA.sub("", p) for p in code):
            return text
    out = []
    for kind, part in parts:
        if not kind:
            part = _LITERAL_COMMA.sub(r"\1.\2", part).replace(";", ",")
        elif kind == "{" and (loc.decimal == "," or "\\" in part):
            part = "".join(
                p if p.startswith('"') else re.sub(r"(?<=\d),(?=\d)", ".", p).replace("\\", ",")
                for p in re.split(r'("(?:[^"]|"")*")', part)
            )
        out.append(part)
    return "".join(out)


def formula_for_user(text: str, loc: EntryLocale | None = None) -> str:
    """The formula as the user of a decimal-comma locale writes it."""
    loc = loc or entry_locale()
    if loc.decimal != ",":
        return text
    out = []
    for kind, part in _formula_parts(text):
        if not kind:
            part = part.replace(",", ";")
            part = re.sub(r"(?<![\w.$])(\d*)\.(\d+)", r"\1,\2", part)
        elif kind == "{":
            part = "".join(
                p if p.startswith('"') else re.sub(r"(?<=\d)\.(?=\d)", "\0", p).replace(",", "\\").replace("\0", ",")
                for p in re.split(r'("(?:[^"]|"")*")', part)
            )
        out.append(part)
    return "".join(out)
