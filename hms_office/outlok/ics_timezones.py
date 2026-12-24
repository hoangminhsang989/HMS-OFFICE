"""Read iCalendar text the same way in every importer: time zones and changed occurrences."""

from __future__ import annotations

import datetime as _dt
import re
import uuid
from collections.abc import Callable

from PySide6.QtCore import QDate, QDateTime, QTime, QTimeZone

_ToUtc = Callable[[_dt.datetime], _dt.datetime]
_WEEKDAYS = ("MO", "TU", "WE", "TH", "FR", "SA", "SU")
_ZONED_TIME = re.compile(
    r'^(DTSTART|DTEND)((?:;[^:;"\n]+=(?:"[^"\n]*"|[^:;\n]*))+):(\d{8}T\d{4}(?:\d{2})?)[ \t]*$',
    re.IGNORECASE | re.MULTILINE,
)
_EVENT = re.compile(r"^BEGIN:VEVENT\n.*?^END:VEVENT", re.DOTALL | re.IGNORECASE | re.MULTILINE)
_START = re.compile(r"^DTSTART(?:;[^\n]*)?:(\d{8}T\d{4}(?:\d{2})?)(Z?)[ \t]*$", re.IGNORECASE | re.MULTILINE)
_TZID = re.compile(r';TZID=(?:"([^"\n]*)"|([^:;\n]*))', re.IGNORECASE)


def read_calendar(text: str) -> tuple[str, dict[str, set[str]]]:
    """Return ``times_to_utc(text)`` prepared for import, and the dates each series skips.

    The skipped dates, by ``UID``, are local ISO dates from ``EXDATE`` and from occurrences that
    were moved or cancelled on their own. A moved occurrence becomes an event of its own with the
    ``UID`` given by :func:`occurrence_uid`. A cancelled one is left out.
    """
    text = _unfold(text)
    zone_of = _zone_reader(text)
    originals = _EVENT.findall(text)
    # Repeats are listed at the local time of the first one, so skipped dates move by the same amount
    shifts: dict[str, tuple[str, _dt.timedelta]] = {}
    for event in originals:
        if not _values(event, "RECURRENCE-ID"):
            for params, value in _values(event, "DTSTART"):
                zone, name = zone_of(params), _zone_name(params)
                if zone is not None:
                    try:
                        wall = _parse(value)
                        shifts[_uid(event)] = (name, _to_local(zone(wall)) - wall)
                    except (ValueError, OverflowError, OSError):
                        pass

    skipped: dict[str, set[str]] = {}

    def local_date(uid: str, params: str, value: str) -> str:
        if re.fullmatch(r"\d{8}", value):
            return _dt.datetime.strptime(value, "%Y%m%d").date().isoformat()
        wall = _parse(value.rstrip("Zz"))
        if value[-1] in "Zz":
            return _to_local(wall).date().isoformat()
        name, shift = shifts.get(uid, ("", _dt.timedelta()))
        if name and name == _zone_name(params):
            return (wall + shift).date().isoformat()
        zone = zone_of(params)
        return (_to_local(zone(wall)) if zone else wall).date().isoformat()

    remaining = iter(originals)

    def prepare(match: re.Match[str]) -> str:
        original, event = next(remaining), match[0]
        uid = _uid(original)
        if not uid:
            uid = uuid.uuid4().hex
            event = re.sub(r"^UID[^:\n]*:.*\n", "", event, flags=re.I | re.M)
            event = event.replace("\n", f"\nUID:{uid}\n", 1)
        moved = ""
        for key in ("EXDATE", "RECURRENCE-ID"):
            for params, values in _values(original, key):
                for value in filter(None, (v.strip() for v in values.split(","))):
                    try:
                        day = local_date(uid, params, value)
                    except (ValueError, OverflowError, OSError):
                        continue
                    skipped.setdefault(uid, set()).add(day)
                    if key == "RECURRENCE-ID":
                        moved = day
        if not moved:
            return event
        if any(value.upper() == "CANCELLED" for _, value in _values(original, "STATUS")):
            return ""
        return re.sub(r"^UID[^:\n]*:.*$", lambda _: f"UID:{occurrence_uid(uid, moved)}", event, count=1, flags=re.I | re.M)

    return _EVENT.sub(prepare, times_to_utc(text)), skipped


def occurrence_uid(uid: str, day: str) -> str:
    """Return the ``UID`` under which the occurrence of series ``uid`` on ``day`` is stored on its own."""
    return f"{uid}::{day}"


def times_to_utc(text: str) -> str:
    """Return unfolded iCalendar ``text`` with ``DTSTART``/``DTEND`` in known zones written in UTC.

    Zones may be IANA names, Windows names as Outlook writes them, or defined by a ``VTIMEZONE``
    in the file. Times in a zone that cannot be resolved are left as they are. Weekdays in ``RRULE``
    are moved along when the event falls on another date in local time.
    """
    text = _unfold(text)
    zone_of = _zone_reader(text)

    def convert(match: re.Match[str]) -> str:
        to_utc = zone_of(match[2])
        if to_utc is None:
            return match[0]
        try:
            utc = to_utc(_parse(match[3]))
        except (ValueError, OverflowError):
            return match[0]
        return f"{match[1]}:{utc:%Y%m%dT%H%M%S}Z"

    originals = iter(_EVENT.findall(text))
    return _EVENT.sub(lambda m: _shift_weekdays(next(originals), m[0]), _ZONED_TIME.sub(convert, text))


def _unfold(text: str) -> str:
    return re.sub(r"\n[ \t]", "", text.replace("\r\n", "\n"))


def _zone_name(params: str) -> str:
    tzid = _TZID.search(params)
    return (tzid[1] or tzid[2] or "").strip() if tzid else ""


def _zone_reader(text: str) -> Callable[[str], _ToUtc | None]:
    """Return a function that finds the zone named in a property's parameters."""
    zones: dict[str, _ToUtc | None] = {"": None}

    def zone_of(params: str) -> _ToUtc | None:
        name = _zone_name(params)
        if name not in zones:
            zones[name] = _named_zone(name) or _embedded_zone(text, name)
        return zones[name]

    return zone_of


def _values(event: str, key: str) -> list[tuple[str, str]]:
    """Return the parameters and value of each ``key`` line of the event itself, not its alarms."""
    event = re.sub(r"^BEGIN:VALARM\n.*?^END:VALARM", "", event, flags=re.S | re.M | re.I)
    pattern = rf'^{key}((?:;[^:;"\n]+=(?:"[^"\n]*"|[^:;\n]*))*):(.*)$'
    return [(params, value.strip()) for params, value in re.findall(pattern, event, re.M | re.I)]


def _uid(event: str) -> str:
    return next((value for _, value in _values(event, "UID")), "")


def _to_local(utc: _dt.datetime) -> _dt.datetime:
    return utc.replace(tzinfo=_dt.timezone.utc).astimezone().replace(tzinfo=None)


def _shift_weekdays(original: str, event: str) -> str:
    before, after = _START.search(original), _START.search(event)
    if before is None or after is None or not after[2]:
        return event
    try:
        local = _to_local(_parse(after[1]))
        days = (local.date() - _parse(before[1]).date()).days
    except (ValueError, OverflowError, OSError):
        return event

    def shift(rule: re.Match[str]) -> str:
        names = [_WEEKDAYS[(_WEEKDAYS.index(d) + days) % 7] for d in rule[2].upper().split(",")]
        return rule[1] + ",".join(names)

    # Only plain weekdays: "first Monday" has no equivalent one day later
    return re.sub(r"^(RRULE:.*?BYDAY=)((?:MO|TU|WE|TH|FR|SA|SU)(?:,(?:MO|TU|WE|TH|FR|SA|SU))*)(?=;|$)", shift, event, flags=re.M | re.I)


def _parse(value: str) -> _dt.datetime:
    return _dt.datetime.strptime(value.ljust(15, "0"), "%Y%m%dT%H%M%S")


def _named_zone(name: str) -> _ToUtc | None:
    # Some programs add a prefix, as in "/mozilla.org/20050126_1/Europe/Berlin"
    candidates = [name, "/".join(name.split("/")[-2:])] if name.startswith("/") else [name]
    for candidate in candidates:
        raw = candidate.encode("utf-8")
        for zone_id in (raw, bytes(QTimeZone.windowsIdToDefaultIanaId(raw))):
            zone = QTimeZone(zone_id) if zone_id else QTimeZone()
            if zone.isValid():
                return lambda when, zone=zone: _qt_to_utc(when, zone)
    return None


def _qt_to_utc(when: _dt.datetime, zone: QTimeZone) -> _dt.datetime:
    local = QDateTime(QDate(when.year, when.month, when.day), QTime(when.hour, when.minute, when.second), zone)
    if not local.isValid():
        raise ValueError(f"No such time in zone: {when}")
    return _dt.datetime(1970, 1, 1) + _dt.timedelta(seconds=local.toSecsSinceEpoch())


def _embedded_zone(text: str, name: str) -> _ToUtc | None:
    """Build a converter from the ``VTIMEZONE`` called ``name``."""
    for block in re.findall(r"^BEGIN:VTIMEZONE\n(.*?)^END:VTIMEZONE", text, re.S | re.M | re.I):
        tzid = re.search(r"^TZID[^:\n]*:(.*)$", block, re.M | re.I)
        if tzid is None or tzid[1].strip() != name:
            continue
        rules = []
        for part in re.findall(r"^BEGIN:(?:STANDARD|DAYLIGHT)\n(.*?)^END:", block, re.S | re.M | re.I):
            start = re.search(r"^DTSTART[^:\n]*:(\d{8}T\d{6})", part, re.M | re.I)
            offset = re.search(r"^TZOFFSETTO:([+-])(\d{2})(\d{2})", part, re.M | re.I)
            if start is None or offset is None:
                return None
            minutes = int(offset[2]) * 60 + int(offset[3])
            rule = re.search(r"^RRULE:(.*)$", part, re.M | re.I)
            delta = _dt.timedelta(minutes=-minutes if offset[1] == "-" else minutes)
            rules.append((_parse(start[1]), rule[1].upper() if rule else "", delta))
        if rules:
            return lambda when, rules=rules: when - _offset_at(when, rules)
    return None


def _offset_at(when: _dt.datetime, rules: list[tuple[_dt.datetime, str, _dt.timedelta]]) -> _dt.timedelta:
    """Return the offset of the latest change at or before ``when``."""
    changes = []
    for start, rule, offset in rules:
        years = (when.year - 1, when.year) if "FREQ=YEARLY" in rule else (start.year,)
        changes += [(change, offset) for y in years if (change := _change_in_year(start, rule, y)) >= start]
    past = [c for c in changes if c[0] <= when]
    return max(past)[1] if past else min(rules)[2]


def _change_in_year(start: _dt.datetime, rule: str, year: int) -> _dt.datetime:
    month = re.search(r"BYMONTH=(\d+)", rule)
    day = re.search(r"BYDAY=([+-]?\d)(MO|TU|WE|TH|FR|SA|SU)", rule)
    first = start.replace(year=year, month=int(month[1]) if month else start.month, day=1)
    if day is None:
        return first.replace(day=start.day)
    nth, weekday = int(day[1]), _WEEKDAYS.index(day[2])
    if nth > 0:
        return first + _dt.timedelta(days=(weekday - first.weekday()) % 7 + 7 * (nth - 1))
    last = (first + _dt.timedelta(days=31)).replace(day=1) - _dt.timedelta(days=1)
    return last - _dt.timedelta(days=(last.weekday() - weekday) % 7 + 7 * (-nth - 1))
