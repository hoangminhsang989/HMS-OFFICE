"""Smart Excel AutoFill series detection for numbers, dates, months, weekdays, quarters, and text+number patterns."""

from __future__ import annotations

from datetime import date, timedelta
import math
import re
from typing import Any

_ISO_DATE_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
_TEXT_NUM_RE = re.compile(r"^(.*?)(\d+)([^\d]*)$")

_FULL_MONTHS: tuple[str, ...] = (
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
)
_SHORT_MONTHS: tuple[str, ...] = (
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
)
_FULL_DAYS: tuple[str, ...] = (
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
    "Sunday",
)
_SHORT_DAYS: tuple[str, ...] = (
    "Mon",
    "Tue",
    "Wed",
    "Thu",
    "Fri",
    "Sat",
    "Sun",
)
_QUARTER_SHORT: tuple[str, ...] = ("Q1", "Q2", "Q3", "Q4")
_QUARTER_LONG: tuple[str, ...] = ("Quarter 1", "Quarter 2", "Quarter 3", "Quarter 4")
_QUARTER_MID_SP: tuple[str, ...] = ("Qtr 1", "Qtr 2", "Qtr 3", "Qtr 4")
_QUARTER_MID: tuple[str, ...] = ("Qtr1", "Qtr2", "Qtr3", "Qtr4")

# Order specific/longer lists first so "May" resolves cleanly when combined, or unambiguous sets.
_CUSTOM_LISTS: tuple[tuple[str, ...], ...] = (
    _FULL_MONTHS,
    _SHORT_MONTHS,
    _FULL_DAYS,
    _SHORT_DAYS,
    _QUARTER_SHORT,
    _QUARTER_LONG,
    _QUARTER_MID_SP,
    _QUARTER_MID,
)


def format_fill_number(value: float) -> str:
    """Format an auto-filled numeric progression value cleanly without float noise."""
    if value == 0.0:
        return "0"
    if abs(value - round(value)) <= 1e-11 and abs(value) < 1e15:
        return str(int(round(value)))
    return f"{value:.12g}"


def _detect_case_style(sample: str) -> str:
    if sample.isupper():
        return "upper"
    if sample.islower():
        return "lower"
    return "title"


def _apply_case_style(template: str, style: str) -> str:
    if style == "upper":
        return template.upper()
    if style == "lower":
        return template.lower()
    return template


def _parse_iso_date(text: str) -> date | None:
    m = _ISO_DATE_RE.match(text.strip())
    if m is None:
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _match_custom_list(texts: list[str]) -> tuple[tuple[str, ...], int, int, str] | None:
    if not texts:
        return None
    case_style = _detect_case_style(texts[0])
    lows = [t.strip().lower() for t in texts]
    for clist in _CUSTOM_LISTS:
        low_map = {item.lower(): idx for idx, item in enumerate(clist)}
        if not all(t in low_map for t in lows):
            continue
        indices = [low_map[t] for t in lows]
        period = len(clist)
        if len(indices) == 1:
            return clist, indices[0], 1, case_style
        step = (indices[1] - indices[0]) % period
        if step == 0:
            # Repeated identical item -> let copy behavior handle or check constant mod period
            diffs_zero = all(indices[i] == indices[0] for i in range(len(indices)))
            if diffs_zero:
                return None
        if all((indices[i] - indices[i - 1]) % period == step for i in range(1, len(indices))):
            return clist, indices[0], step, case_style
    return None


def _match_text_number(texts: list[str]) -> tuple[str, int, int, int, bool, str] | None:
    if not texts:
        return None
    parsed: list[tuple[str, int, int, bool, str]] = []
    for t in texts:
        m = _TEXT_NUM_RE.match(t)
        if m is None:
            return None
        prefix, num_str, suffix = m.group(1), m.group(2), m.group(3)
        zero_padded = len(num_str) > 1 and num_str.startswith("0")
        if not prefix and not suffix and not zero_padded:
            return None
        pad_w = len(num_str) if zero_padded else 0
        signed_ws = (
            not zero_padded
            and (prefix == "-" or (len(prefix) >= 2 and prefix[-1] == "-" and prefix[-2].isspace()))
        )
        if signed_ws:
            prefix = prefix[:-1]
            val = -int(num_str)
            signed_allowed = True
        else:
            val = int(num_str)
            signed_allowed = (not zero_padded) and (prefix == "" or prefix[-1].isspace())
        parsed.append((prefix, val, pad_w, signed_allowed, suffix))
    pref0, n0, _pad0, _sa0, suf0 = parsed[0]
    if not all(p == pref0 and s == suf0 for p, _n, _pw, _sa, s in parsed):
        return None
    pad = max(pw for _p, _n, pw, _sa, _s in parsed)
    allow_neg = all(sa for _p, _n, _pw, sa, _s in parsed) and pad == 0 and not pref0.endswith("-")
    if len(parsed) == 1:
        return pref0, n0, 1, pad, allow_neg, suf0
    step = parsed[1][1] - parsed[0][1]
    if all(parsed[i][1] - parsed[i - 1][1] == step for i in range(1, len(parsed))):
        return pref0, n0, step, pad, allow_neg, suf0
    return None


def resolve_series_fill_values(
    src_items: list[tuple[str, Any, str]],
    dst_offsets: list[int],
    *,
    invert_copy_series: bool = False,
    is_date: bool = False,
) -> list[str] | None:
    """Resolve auto-fill values for ``dst_offsets`` (0-based relative to ``src_items[0]``).

    Returns a list aligned with ``dst_offsets`` or ``None`` when cyclic formula/copy should apply.
    """
    if not src_items or not dst_offsets:
        return None

    # Never override formulas: formulas always copy + shift relative references.
    if any(raw.startswith("=") for _disp, _val, raw in src_items):
        return None

    n = len(src_items)

    # 1. Numeric values (non-bool finite)
    nums: list[float] = []
    all_numeric = True
    for _disp, val, _raw in src_items:
        if isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(float(val)):
            nums.append(float(val))
        else:
            all_numeric = False
            break
    if all_numeric:
        if n >= 2:
            if invert_copy_series:
                return None
            step = (nums[-1] - nums[0]) / (n - 1)
            if all(abs((nums[i] - nums[i - 1]) - step) <= 1e-9 for i in range(1, n)):
                return [format_fill_number(nums[0] + step * off) for off in dst_offsets]
            return None
        # A single number repeats by default and a date goes on day by day; Ctrl+Drag does the other
        if invert_copy_series != is_date:
            return [format_fill_number(nums[0] + float(off)) for off in dst_offsets]
        return None

    raws = [raw for _disp, _val, raw in src_items]

    # 2. ISO Dates (YYYY-MM-DD)
    dates = [_parse_iso_date(raw) for raw in raws]
    if all(d is not None for d in dates):
        d_list = [d for d in dates if d is not None]
        if invert_copy_series:
            return None
        try:
            if n == 1:
                return [(d_list[0] + timedelta(days=off)).isoformat() for off in dst_offsets]
            step_days = (d_list[1] - d_list[0]).days
            if all((d_list[i] - d_list[i - 1]).days == step_days for i in range(1, n)):
                return [(d_list[0] + timedelta(days=step_days * off)).isoformat() for off in dst_offsets]
        except OverflowError:
            return None
        return None

    # 3. Custom Lists (Months / Weekdays / Quarters)
    clist_match = _match_custom_list(raws)
    if clist_match is not None:
        if invert_copy_series:
            return None
        clist, idx0, step, case_style = clist_match
        period = len(clist)
        return [
            _apply_case_style(clist[(idx0 + step * off) % period], case_style)
            for off in dst_offsets
        ]

    # 4. Text + Integer suffix pattern (e.g. "Item 1", "Row-01", "Week 2", "Prefix -5")
    tn_match = _match_text_number(raws)
    if tn_match is not None:
        if invert_copy_series:
            return None
        pref, val0, step, pad, allow_neg, suf = tn_match
        out: list[str] = []
        for off in dst_offsets:
            v = val0 + step * off
            if v < 0 and not allow_neg:
                return None
            num_txt = f"{v:0{pad}d}" if pad > 0 else str(v)
            out.append(f"{pref}{num_txt}{suf}")
        return out

    return None
