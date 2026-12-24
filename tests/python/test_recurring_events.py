"""Repeating calendar events: dates, times and every view that lists them."""

from __future__ import annotations

from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import pytest
from PySide6.QtCore import QDate
from PySide6.QtWidgets import QDialog, QLineEdit, QMessageBox

from hms_office.outlok.app import OutlokMainWindow
from hms_office.outlok.ics_timezones import times_to_utc
from hms_office.outlok.recurrence import occurrence_dates
from hms_office.outlok.store import OutlokStore


@pytest.fixture
def store(tmp_path: Path):
    st = OutlokStore(tmp_path / "cal.db")
    st.conn.execute("DELETE FROM events")
    st.conn.commit()
    yield st
    st.conn.close()


def _dates(rule: str, start: str, last: str) -> list[str]:
    days = occurrence_dates(rule, datetime.fromisoformat(start), date.fromisoformat(last), str)
    return [d.isoformat() for d in days]


@pytest.mark.parametrize(
    ("rule", "start", "last", "expected"),
    [
        # 2026-12-07 is a Monday
        ("FREQ=WEEKLY;BYDAY=MO,WE,FR", "2026-12-07", "2026-12-16", ["2026-12-07", "2026-12-09", "2026-12-11", "2026-12-14", "2026-12-16"]),
        ("FREQ=WEEKLY;INTERVAL=2;BYDAY=TU,TH;COUNT=4", "2026-12-08", "2027-12-31", ["2026-12-08", "2026-12-10", "2026-12-22", "2026-12-24"]),
        ("FREQ=WEEKLY;BYDAY=MO;UNTIL=2026-12-14", "2026-12-07", "2027-12-31", ["2026-12-07", "2026-12-14"]),
        ("FREQ=DAILY;UNTIL=2026-12-09T08:59:59", "2026-12-07T09:00", "2027-12-31", ["2026-12-07", "2026-12-08"]),
        ("FREQ=DAILY;BYDAY=MO,TU,WE,TH,FR", "2026-12-11", "2026-12-15", ["2026-12-11", "2026-12-14", "2026-12-15"]),
        ("FREQ=MONTHLY", "2026-12-31", "2027-04-30", ["2026-12-31", "2027-01-31", "2027-02-28", "2027-03-31", "2027-04-30"]),
        ("FREQ=MONTHLY;BYMONTHDAY=31", "2026-12-31", "2027-04-30", ["2026-12-31", "2027-01-31", "2027-03-31"]),
        ("FREQ=MONTHLY;BYDAY=2TU", "2026-12-08", "2027-02-28", ["2026-12-08", "2027-01-12", "2027-02-09"]),
        ("FREQ=MONTHLY;BYDAY=-1FR", "2026-12-25", "2027-02-28", ["2026-12-25", "2027-01-29", "2027-02-26"]),
        ("FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1", "2026-12-31", "2027-02-28", ["2026-12-31", "2027-01-29", "2027-02-26"]),
        ("FREQ=YEARLY", "2024-02-29", "2027-12-31", ["2024-02-29", "2025-02-28", "2026-02-28", "2027-02-28"]),
        ("FREQ=YEARLY;BYMONTH=11;BYDAY=4TH", "2026-11-26", "2028-12-31", ["2026-11-26", "2027-11-25", "2028-11-23"]),
        ("", "2026-12-07", "2027-12-31", ["2026-12-07"]),
        ("FREQ=WEEKLY;INTERVAL=x;COUNT=x", "2026-12-07", "2026-12-14", ["2026-12-07", "2026-12-14"]),
        ("FREQ=MONTHLY;BYMONTH=2;BYMONTHDAY=30", "2026-12-07", "2030-12-31", ["2026-12-07"]),
    ],
)
def test_occurrence_dates(rule: str, start: str, last: str, expected: list[str]) -> None:
    assert _dates(rule, start, last) == expected


def test_daily_event_without_end_is_still_there_years_later(store: OutlokStore) -> None:
    store.add_event("Standup", "2024-01-01T09:00:00", "2024-01-01T09:15:00", rrule="FREQ=DAILY")
    (ev,) = store.expand_recurring_events("2027-01-04", "2027-01-04")
    assert (ev["dtstart"], ev["dtend"]) == ("2027-01-04T09:00:00", "2027-01-04T09:15:00")


def test_occurrence_past_midnight_ends_on_next_day(store: OutlokStore) -> None:
    store.add_event("Night shift", "2026-12-07T22:00:00", "2026-12-08T06:00:00", rrule="FREQ=WEEKLY")
    (ev,) = store.expand_recurring_events("2026-12-14", "2026-12-14")
    assert ev["dtend"] == "2026-12-15T06:00:00"


def test_repeating_event_blocks_later_days(store: OutlokStore, tmp_path: Path) -> None:
    eid = store.add_event("Sync", "20261207T100000", "20261207T110000", rrule="FREQ=WEEKLY;BYDAY=MO,WE")
    day = "2026-12-16"
    assert [e["id"] for e in store.find_event_conflicts(f"{day}T10:30", f"{day}T10:45")] == [eid]
    assert store.find_event_conflicts("2026-12-17T10:30", "2026-12-17T10:45") == []
    free = store.find_available_meeting_slots(start_date=day, end_date=day, work_start_hour=9, work_end_hour=12)
    assert [(s["start"][11:], s["end"][11:]) for s in free] == [("09:00", "10:00"), ("11:00", "12:00")]
    ics = tmp_path / "other.ics"
    ics.write_text(
        "BEGIN:VCALENDAR\nBEGIN:VEVENT\nDTSTART:20261202T140000\nDTEND:20261202T150000\n"
        "RRULE:FREQ=WEEKLY\nEND:VEVENT\nEND:VCALENDAR\n",
        encoding="utf-8",
    )
    busy = store.find_meeting_free_busy_slots_ics(day, external_ics_paths=[ics])["busy_blocks"]
    assert busy == [{"start": "10:00", "end": "11:00"}, {"start": "14:00", "end": "15:00"}]


def test_cancelled_event_does_not_block_time(store: OutlokStore) -> None:
    store.add_event("Off", "2026-12-07T10:00:00", "2026-12-07T11:00:00", status="CANCELLED")
    assert store.find_event_conflicts("2026-12-07T10:00", "2026-12-07T11:00") == []
    assert store.find_meeting_free_busy_slots_ics("2026-12-07")["busy_blocks"] == []


def test_reminders_skip_past_events_and_show_next_occurrence(store: OutlokStore) -> None:
    now = datetime.now()
    past, soon = now - timedelta(days=30), now + timedelta(days=2)
    for i in range(4):
        store.add_event(f"Old {i}", past.isoformat(timespec="seconds"), reminder_min=15)
    store.add_event("Soon", soon.isoformat(timespec="seconds"), reminder_min=15)
    store.add_event("Yearly", (now - timedelta(days=364)).isoformat(timespec="seconds"), reminder_min=5, rrule="FREQ=DAILY;INTERVAL=365")
    assert [e["summary"] for e in store.upcoming_reminder_events(3)] == ["Yearly", "Soon"]


@pytest.mark.parametrize(
    ("exporter", "importer"),
    [
        ("export_calendar_ics_feed", "import_calendar_ics"),
        ("export_calendar_events_to_ics_bundle", "import_calendar_ics_bundle"),
        ("export_calendar_ics", "import_calendar_ics"),
        ("export_ics_file", "import_ics_file"),
    ],
)
def test_repetition_survives_export_and_import(store: OutlokStore, tmp_path: Path, exporter: str, importer: str) -> None:
    # 06:00 on Monday is still Sunday in UTC for zones east of +06:00
    store.add_event("Gym", "2026-12-07T06:00:00", "2026-12-07T07:00:00", rrule="FREQ=WEEKLY;BYDAY=MO,WE")
    ics = tmp_path / "out.ics"
    getattr(store, exporter)(ics)
    other = OutlokStore(tmp_path / "other.db")
    other.conn.execute("DELETE FROM events")
    getattr(other, importer)(ics)
    got = [e["dtstart"] for e in other.expand_recurring_events("2026-12-07", "2026-12-14")]
    other.conn.close()
    assert got == ["2026-12-07T06:00:00", "2026-12-09T06:00:00", "2026-12-14T06:00:00"]


def test_weekday_follows_event_across_time_zones() -> None:
    text = (
        "BEGIN:VEVENT\nDTSTART;TZID={zone}:20261207T{time}\nRRULE:FREQ=WEEKLY;BYDAY=MO,SU;COUNT=9\nEND:VEVENT\n"
    )
    offset = datetime(2026, 12, 7, 12, tzinfo=timezone.utc).astimezone().utcoffset()
    assert offset is not None
    for zone, hours, time in (("Pacific/Kiritimati", 14, "003000"), ("Pacific/Pago_Pago", -11, "233000")):
        wall = datetime.strptime(f"20261207T{time}", "%Y%m%dT%H%M%S")
        shift = ((wall - timedelta(hours=hours) + offset).date() - wall.date()).days
        names = {-1: "SU,SA", 0: "MO,SU", 1: "TU,MO"}[shift]
        assert f"BYDAY={names};COUNT=9" in times_to_utc(text.format(zone=zone, time=time))


def test_monthly_series_on_day_31_keeps_its_day(store: OutlokStore) -> None:
    want = ["2027-01-31", "2027-02-28", "2027-03-31"]
    a = store.create_recurring_calendar_series("A", "2027-01-31T09:00:00", freq="MONTHLY", count=3)
    b = store.create_recurring_calendar_event_rrule("B", "2027-01-31T09:00:00", freq="MONTHLY", count=3)
    c = store.schedule_recurring_calendar_event_series_with_ics("C", "2027-01-31T09:00:00", freq="MONTHLY", count=3)
    assert [o["dtstart"][:10] for o in a["occurrences"]] == want
    assert [o["dtstart"][:10] for o in b["occurrences"]] == want
    assert [store.get_event(i)["dtstart"][:10] for i in c["event_ids"]] == want


def test_old_compact_dates_are_converted_when_opened(tmp_path: Path) -> None:
    path = tmp_path / "old.db"
    st = OutlokStore(path)
    eid = st.add_event("X", "2026-12-07T09:00:00")
    st.conn.execute("UPDATE events SET dtstart='20261207T090000', dtend='20261207T100000' WHERE id=?", (eid,))
    st.conn.commit()
    st.conn.close()
    st = OutlokStore(path)
    ev = st.get_event(eid)
    st.conn.close()
    assert (ev["dtstart"], ev["dtend"]) == ("2026-12-07T09:00:00", "2026-12-07T10:00:00")


@pytest.fixture
def window(qtbot, tmp_path: Path):
    win = OutlokMainWindow(db_path=tmp_path / "win.db")
    qtbot.addWidget(win)
    win.store.conn.execute("DELETE FROM events")
    win.store.add_event(
        "Weekly", "2026-12-07T09:00:00", "2026-12-07T10:00:00", "Room", "Agenda", rrule="FREQ=WEEKLY", reminder_min=15
    )
    win._cal_filter_chk.setChecked(True)
    win.cal_widget.setSelectedDate(QDate(2026, 12, 21))
    win._refresh_calendar()
    yield win
    win.set_dirty(False)
    win.close()


def test_day_view_shows_occurrence_and_edit_keeps_the_series(window, monkeypatch) -> None:
    assert window.events_table.rowCount() == 1
    assert window.events_table.item(0, 1).text() == "2026-12-21T09:00:00"

    def rename(dlg: QDialog) -> int:
        title = dlg.findChildren(QLineEdit)[0]
        assert title.text() == "Weekly"
        title.setText("Renamed")
        return QDialog.DialogCode.Accepted

    monkeypatch.setattr(QDialog, "exec", rename)
    window._edit_event_dialog(0)
    (ev,) = window.store.list_events()
    assert (ev["summary"], ev["dtstart"], ev["rrule"], ev["reminder_min"], ev["description"]) == (
        "Renamed", "2026-12-07T09:00:00", "FREQ=WEEKLY", 15, "Agenda",
    )


def test_deleting_a_repeating_event_asks_first(window, monkeypatch) -> None:
    window.events_table.setCurrentCell(0, 0)
    answer = [QMessageBox.StandardButton.No]
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: answer[0])
    window._delete_selected_event()
    assert len(window.store.list_events()) == 1
    answer[0] = QMessageBox.StandardButton.Yes
    window._delete_selected_event()
    assert window.store.list_events() == []
