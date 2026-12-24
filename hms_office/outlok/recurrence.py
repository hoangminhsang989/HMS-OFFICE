"""Dates on which an event with an iCalendar ``RRULE`` takes place."""

from __future__ import annotations

import calendar
from collections.abc import Callable, Iterator
import datetime as _dt
import re

_WEEKDAYS = {"MO": 0, "TU": 1, "WE": 2, "TH": 3, "FR": 4, "SA": 5, "SU": 6}


def add_months(day: _dt.date, months: int) -> _dt.date:
    """Return ``day`` moved by ``months``, using the last day of shorter months."""
    year, month = divmod(day.year * 12 + day.month - 1 + months, 12)
    return day.replace(year=year, month=month + 1, day=min(day.day, calendar.monthrange(year, month + 1)[1]))


def occurrence_dates(
    rule: str,
    start: _dt.datetime,
    last: _dt.date,
    until_to_local: Callable[[str], str],
) -> Iterator[_dt.date]:
    """Yield the dates of an event starting at ``start`` and repeating by ``rule``, up to ``last``.

    The first date is always that of ``start``. Rules without ``COUNT`` or ``UNTIL`` do not end.
    ``until_to_local`` turns an ``UNTIL`` value into a local ISO date or time.
    """
    parts = dict(seg.split("=", 1) for seg in rule.upper().replace(" ", "").split(";") if "=" in seg)
    count = _positive(parts.get("COUNT"))
    until = until_to_local(parts.get("UNTIL", ""))
    first = start.date()
    if first > last:
        return
    yield first
    done = 1
    for day in _candidates(parts, first, last):
        if day <= first:
            continue
        if day > last or (count is not None and done >= count):
            return
        moment = _dt.datetime.combine(day, start.time()).isoformat() if "T" in until else day.isoformat()
        if until and moment > until:
            return
        yield day
        done += 1


def _positive(value: str | None) -> int | None:
    return int(value) if value and value.isdigit() and int(value) > 0 else None


def _candidates(parts: dict[str, str], first: _dt.date, last: _dt.date) -> Iterator[_dt.date]:
    """Yield matching dates in order, starting with the period that contains ``first``."""
    freq = parts.get("FREQ", "")
    step = _positive(parts.get("INTERVAL")) or 1
    by_day = [(int(n or 0), _WEEKDAYS[d]) for n, d in re.findall(r"([+-]?\d+)?(MO|TU|WE|TH|FR|SA|SU)", parts.get("BYDAY", ""))]
    month_days = _numbers(parts.get("BYMONTHDAY"))
    months = _numbers(parts.get("BYMONTH"))
    positions = _numbers(parts.get("BYSETPOS"))
    weekdays = {wd for _, wd in by_day}

    period = 0
    while True:
        if freq == "DAILY":
            begin = first + _dt.timedelta(days=period)
            days = [begin]
        elif freq == "WEEKLY":
            week_start = _WEEKDAYS.get(parts.get("WKST", "MO"), 0)
            begin = first - _dt.timedelta(days=(first.weekday() - week_start) % 7) + _dt.timedelta(weeks=period)
            wanted = weekdays or {first.weekday()}
            days = [d for d in (begin + _dt.timedelta(days=i) for i in range(7)) if d.weekday() in wanted]
        elif freq == "MONTHLY":
            begin = add_months(first.replace(day=1), period)
            days = _in_month(begin, by_day, month_days, first.day)
        elif freq == "YEARLY":
            begin = _dt.date(first.year + period, 1, 1)
            if by_day and not months and not month_days:
                year = [begin + _dt.timedelta(days=i) for i in range(365 + calendar.isleap(begin.year))]
                days = _on_weekdays(year, by_day)
            else:
                days = [
                    d
                    for m in sorted(months) or ([first.month] if not month_days else range(1, 13))
                    for d in _in_month(begin.replace(month=m), by_day, month_days, first.day)
                ]
        else:
            return
        if begin > last:
            return
        if months:
            days = [d for d in days if d.month in months]
        if freq == "DAILY":
            days = [d for d in days if not weekdays or d.weekday() in weekdays]
            days = [d for d in days if not month_days or d in _in_month(d.replace(day=1), [], month_days, 1)]
        if positions:
            days = [d for i, d in enumerate(days) if i + 1 in positions or i - len(days) in positions]
        yield from days
        period += step


def _numbers(value: str | None) -> set[int]:
    return {int(n) for n in re.findall(r"[+-]?\d+", value or "") if int(n)}


def _in_month(
    month: _dt.date, by_day: list[tuple[int, int]], month_days: set[int], default_day: int
) -> list[_dt.date]:
    size = calendar.monthrange(month.year, month.month)[1]
    days = [month.replace(day=d) for d in range(1, size + 1)]
    if not by_day and not month_days:
        return [days[min(default_day, size) - 1]]
    if by_day:
        wanted = _on_weekdays(days, by_day)
        return [d for d in wanted if not month_days or d.day in month_days or d.day - size - 1 in month_days]
    return [d for d in days if d.day in month_days or d.day - size - 1 in month_days]


def _on_weekdays(days: list[_dt.date], by_day: list[tuple[int, int]]) -> list[_dt.date]:
    """Pick weekdays from ``days``; ``(2, 0)`` is the second Monday, ``(-1, 4)`` the last Friday."""
    found: set[_dt.date] = set()
    for nth, weekday in by_day:
        same = [d for d in days if d.weekday() == weekday]
        if nth == 0:
            found.update(same)
        elif abs(nth) <= len(same):
            found.add(same[nth - 1 if nth > 0 else nth])
    return sorted(found)
