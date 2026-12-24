"""Occurrences of a repeating event that were cancelled or moved on their own."""

from __future__ import annotations

from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import pytest

from hms_office.outlok.ics_timezones import read_calendar
from hms_office.outlok.store import OutlokStore

IMPORTERS = ["import_ics_file", "import_calendar_ics", "import_calendar_ics_bundle"]
EXPORTERS = ["export_ics_file", "export_calendar_ics", "export_calendar_ics_feed", "export_calendar_events_to_ics_bundle"]

SERIES = """BEGIN:VEVENT
UID:team@example.com
DTSTART:20261207T090000
DTEND:20261207T100000
RRULE:FREQ=WEEKLY
SUMMARY:Team
DESCRIPTION:Agenda
BEGIN:VALARM
TRIGGER:-PT10M
DESCRIPTION:This is an event reminder
END:VALARM
END:VEVENT
"""
MOVED = """BEGIN:VEVENT
UID:team@example.com
RECURRENCE-ID:20261214T090000
DTSTART:20261215T140000
DTEND:20261215T150000
SUMMARY:Team (moved)
END:VEVENT
"""
CANCELLED = """BEGIN:VEVENT
UID:team@example.com
RECURRENCE-ID:20261221T090000
DTSTART:20261221T090000
DTEND:20261221T100000
STATUS:CANCELLED
SUMMARY:Team
END:VEVENT
"""
EXDATE = SERIES.replace("SUMMARY", "EXDATE:20261228T090000,20270104T090000\nSUMMARY", 1)


@pytest.fixture
def make_store(tmp_path: Path):
    stores = []

    def make() -> OutlokStore:
        st = OutlokStore(tmp_path / f"cal{len(stores)}.db")
        st.conn.execute("DELETE FROM events")
        st.conn.commit()
        stores.append(st)
        return st

    yield make
    for st in stores:
        st.conn.close()


def _load(store: OutlokStore, importer: str, tmp_path: Path, *events: str) -> None:
    ics = tmp_path / "in.ics"
    ics.write_text("BEGIN:VCALENDAR\nVERSION:2.0\n" + "".join(events) + "END:VCALENDAR\n", encoding="utf-8")
    getattr(store, importer)(ics)


def _starts(store: OutlokStore, last: str = "2027-01-11") -> list[str]:
    return [e["dtstart"][:16] for e in store.expand_recurring_events("2026-12-01", last)]


WANT = ["2026-12-07T09:00", "2026-12-15T14:00", "2027-01-11T09:00"]


@pytest.mark.parametrize("importer", IMPORTERS)
@pytest.mark.parametrize("order", [(EXDATE, MOVED, CANCELLED), (CANCELLED, MOVED, EXDATE)])
def test_changed_occurrences_keep_the_series(make_store, tmp_path, importer, order) -> None:
    st = make_store()
    _load(st, importer, tmp_path, *order)
    _load(st, importer, tmp_path, *order)
    assert _starts(st) == WANT
    assert len(st.list_events()) == 2
    assert st.find_event_conflicts("2026-12-14T09:00", "2026-12-14T10:00") == []
    series = next(e for e in st.list_events() if e["rrule"])
    assert (series["summary"], series["description"]) == ("Team", "Agenda")


@pytest.mark.parametrize("importer", IMPORTERS)
def test_later_file_with_only_the_change(make_store, tmp_path, importer) -> None:
    st = make_store()
    _load(st, importer, tmp_path, SERIES)
    _load(st, importer, tmp_path, MOVED)
    assert _starts(st, "2026-12-21") == ["2026-12-07T09:00", "2026-12-15T14:00", "2026-12-21T09:00"]
    _load(st, importer, tmp_path, MOVED.replace("SUMMARY", "STATUS:CANCELLED\nSUMMARY"))
    assert _starts(st, "2026-12-21") == ["2026-12-07T09:00", "2026-12-21T09:00"]


def test_change_imported_before_its_series(make_store, tmp_path) -> None:
    st = make_store()
    _load(st, "import_ics_file", tmp_path, MOVED)
    _load(st, "import_ics_file", tmp_path, SERIES)
    assert _starts(st, "2026-12-21") == ["2026-12-07T09:00", "2026-12-15T14:00", "2026-12-21T09:00"]


@pytest.mark.parametrize("exporter", EXPORTERS)
@pytest.mark.parametrize("importer", IMPORTERS)
def test_export_and_import_again(make_store, tmp_path, exporter, importer) -> None:
    st, other = make_store(), make_store()
    _load(st, "import_ics_file", tmp_path, EXDATE, MOVED, CANCELLED)
    out = tmp_path / "out.ics"
    getattr(st, exporter)(out)
    getattr(other, importer)(out)
    assert _starts(other) == WANT


@pytest.mark.parametrize("exporter", EXPORTERS)
@pytest.mark.parametrize("importer", IMPORTERS)
def test_cancelled_event_stays_cancelled(make_store, tmp_path, exporter, importer) -> None:
    st, other = make_store(), make_store()
    st.add_event("Off", "2026-12-07T09:00:00", "2026-12-07T10:00:00", status="CANCELLED")
    out = tmp_path / "out.ics"
    getattr(st, exporter)(out)
    getattr(other, importer)(out)
    assert [e["status"] for e in other.list_events()] == ["CANCELLED"]


def test_all_day_series(make_store, tmp_path) -> None:
    st = make_store()
    _load(st, "import_ics_file", tmp_path, "BEGIN:VEVENT\nUID:a\nDTSTART;VALUE=DATE:20261207\nRRULE:FREQ=DAILY;COUNT=4\nEXDATE;VALUE=DATE:20261208\nEND:VEVENT\n")
    # COUNT includes the skipped day
    assert _starts(st) == ["2026-12-07", "2026-12-09", "2026-12-10"]
    out = tmp_path / "out.ics"
    st.export_ics_file(out)
    assert b"\r\nEXDATE;VALUE=DATE:20261208\r\n" in out.read_bytes()


def test_other_attendees_calendar(make_store, tmp_path) -> None:
    ics = tmp_path / "other.ics"
    ics.write_text("BEGIN:VCALENDAR\n" + EXDATE + MOVED + CANCELLED + "END:VCALENDAR\n", encoding="utf-8")
    busy = {
        day: make_store().find_meeting_free_busy_slots_ics(day, external_ics_paths=[ics])["busy_blocks"]
        for day in ("2026-12-07", "2026-12-14", "2026-12-15", "2026-12-21", "2026-12-28")
    }
    assert busy == {
        "2026-12-07": [{"start": "09:00", "end": "10:00"}],
        "2026-12-14": [],
        "2026-12-15": [{"start": "14:00", "end": "15:00"}],
        "2026-12-21": [],
        "2026-12-28": [],
    }


def test_deleting_the_series_removes_moved_occurrences(make_store, tmp_path) -> None:
    st = make_store()
    st.add_event("Other", "2026-12-08T09:00:00", uid="team@example.com2")
    _load(st, "import_ics_file", tmp_path, SERIES, MOVED)
    st.delete_event(next(e["id"] for e in st.list_events() if e["rrule"]))
    assert [e["summary"] for e in st.list_events()] == ["Other"]


@pytest.mark.parametrize("hour", range(0, 24, 3))
def test_skipped_date_follows_series_through_summer_time(make_store, tmp_path, hour) -> None:
    # Repeats keep the local time of the first one, though New York changes its clocks
    st = make_store()
    _load(
        st, "import_ics_file", tmp_path,
        f"BEGIN:VEVENT\nUID:ny\nSUMMARY:NY\nDTSTART;TZID=America/New_York:20260105T{hour:02}0000\nRRULE:FREQ=WEEKLY\n"
        f"EXDATE;TZID=America/New_York:20260706T{hour:02}0000\nEND:VEVENT\n",
    )
    first = datetime(2026, 1, 5, hour, tzinfo=timezone(timedelta(hours=-5))).astimezone().date()
    days = [date.fromisoformat(e["occurrence_date"]) for e in st.expand_recurring_events("2026-01-01", "2026-12-31")]
    gaps = [a for a, b in zip(days, days[1:]) if (b - a).days == 14]
    assert gaps == [first + timedelta(weeks=25)]


def test_utc_and_broken_values(make_store) -> None:
    local = datetime(2026, 12, 14, 9).astimezone(timezone.utc)
    text, skipped = read_calendar(
        f"BEGIN:VEVENT\r\nUID:u\r\nDTSTART:20261207T090000\r\nRRULE:FREQ=WEEKLY\r\nEXDATE:{local:%Y%m%dT%H%M%SZ},bad,\r\nEXDATE:2026\r\n 1221T090000\r\nEND:VEVENT\r\n"
        "BEGIN:VEVENT\r\nDTSTART:20261207T090000\r\nEND:VEVENT\r\n"
    )
    assert skipped == {"u": {"2026-12-14", "2026-12-21"}}
    assert text.count("UID:") == 2
