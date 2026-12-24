"""Regressions for crashes on rarely used commands and calendar/contact file interchange."""

from __future__ import annotations

import base64
from datetime import datetime, timezone
from pathlib import Path

import pytest
from PySide6.QtCore import QBuffer, QPoint, QRectF
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QColorDialog, QDialog, QLineEdit, QMenu

from hms_office.outlok.store import OutlokStore

TEXT = "A, B; C:\\new\nD"


def _utc(*parts: int) -> str:
    return datetime(*parts).astimezone(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


@pytest.fixture
def make_store(tmp_path: Path):
    stores: list[OutlokStore] = []

    def make(name: str) -> OutlokStore:
        store = OutlokStore(tmp_path / f"{name}.db")
        store.conn.execute("DELETE FROM events")
        store.conn.execute("DELETE FROM contacts")
        store.conn.commit()
        stores.append(store)
        return store

    yield make
    for store in stores:
        store.conn.close()


def _add_meeting(store: OutlokStore) -> None:
    store.add_event(TEXT, "2026-12-07T09:00:00", "2026-12-07T10:00:00", TEXT, TEXT, uid="m-1")


@pytest.mark.parametrize("kind", ["file", "calendar", "bundle"])
def test_calendar_round_trip_keeps_text_time_and_uid(make_store, tmp_path: Path, kind: str) -> None:
    src, dst = make_store("src"), make_store("dst")
    _add_meeting(src)
    ics = tmp_path / "cal.ics"
    exporter = {
        "file": src.export_ics_file,
        "calendar": src.export_calendar_ics,
        "bundle": src.export_calendar_events_to_ics_bundle,
    }[kind]
    importer = {
        "file": dst.import_ics_file,
        "calendar": dst.import_calendar_ics,
        "bundle": dst.import_calendar_ics_bundle,
    }[kind]
    exporter(ics)
    raw = ics.read_bytes()
    assert b"\r\r\n" not in raw and raw.count(b"\n") == raw.count(b"\r\n")
    assert b"DTSTAMP:" in raw
    assert b"DTSTART:20261207T090000\r\n" in raw or f"DTSTART:{_utc(2026, 12, 7, 9)}\r\n".encode() in raw

    importer(ics)
    importer(ics)  # The same file must not create duplicates
    events = dst.list_events()
    assert len(events) == 1
    ev = events[0]
    assert (ev["summary"], ev["location"], ev["description"]) == (TEXT, TEXT, TEXT)
    assert (ev["dtstart"], ev["dtend"]) == ("2026-12-07T09:00:00", "2026-12-07T10:00:00")


def test_invite_and_feed_write_real_utc_times(make_store, tmp_path: Path) -> None:
    store = make_store("utc")
    invite, feed = tmp_path / "invite.ics", tmp_path / "feed.ics"
    store.generate_ics_calendar_invite(
        invite,
        summary="Họp",
        dtstart="2026-12-07T09:00:00",
        dtend="2026-12-07T10:00:00",
        organizer_email="a@hms.vn",
        attendee_emails=["b@hms.vn"],
    )
    store.export_calendar_ics_feed(feed)
    for path in (invite, feed):
        raw = path.read_bytes().decode("utf-8")
        assert "\r\r\n" not in raw
        assert f"DTSTART:{_utc(2026, 12, 7, 9)}\r\n" in raw
        assert f"DTEND:{_utc(2026, 12, 7, 10)}\r\n" in raw


def test_utc_import_is_shown_in_local_time(make_store, tmp_path: Path) -> None:
    ics = tmp_path / "utc.ics"
    ics.write_text(
        "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:u\r\nSUMMARY:S\r\n"
        f"DTSTART:{_utc(2026, 12, 7, 9)}\r\nDTEND:{_utc(2026, 12, 7, 10)}\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n",
        encoding="utf-8",
        newline="",
    )
    for importer in ("import_ics_file", "import_calendar_ics", "import_calendar_ics_bundle"):
        store = make_store(importer)
        getattr(store, importer)(ics)
        assert store.list_events()[0]["dtstart"] == "2026-12-07T09:00:00", importer


VTIMEZONE = """BEGIN:VTIMEZONE
TZID:Customized Time Zone
BEGIN:STANDARD
DTSTART:16010101T030000
TZOFFSETFROM:+0200
TZOFFSETTO:+0100
RRULE:FREQ=YEARLY;BYDAY=-1SU;BYMONTH=10
END:STANDARD
BEGIN:DAYLIGHT
DTSTART:16010101T020000
TZOFFSETFROM:+0100
TZOFFSETTO:+0200
RRULE:FREQ=YEARLY;BYDAY=-1SU;BYMONTH=3
END:DAYLIGHT
END:VTIMEZONE
"""


@pytest.mark.parametrize(
    ("line", "expected"),
    [
        ("DTSTART;TZID=America/New_York:20260115T090000", "DTSTART:20260115T140000Z"),
        ("DTSTART;TZID=America/New_York:20260715T090000", "DTSTART:20260715T130000Z"),
        ("DTEND;TZID=Eastern Standard Time:20260715T090000", "DTEND:20260715T130000Z"),
        ('DTSTART;VALUE=DATE-TIME;TZID="SE Asia Standard Time":20260715T0900', "DTSTART:20260715T020000Z"),
        ("DTSTART;TZID=/mozilla.org/20050126_1/Europe/Berlin:20260115T090000", "DTSTART:20260115T080000Z"),
        # Defined only by the VTIMEZONE; summer time runs from 29 March to 25 October 2026
        ("DTSTART;TZID=Customized Time Zone:20260115T090000", "DTSTART:20260115T080000Z"),
        ("DTSTART;TZID=Customized Time Zone:20260328T090000", "DTSTART:20260328T080000Z"),
        ("DTSTART;TZID=Customized Time Zone:20260329T090000", "DTSTART:20260329T070000Z"),
        ("DTSTART;TZID=Customized Time Zone:20261024T090000", "DTSTART:20261024T070000Z"),
        ("DTSTART;TZID=Customized Time Zone:20261025T090000", "DTSTART:20261025T080000Z"),
        # Left alone: unknown zone, no zone, whole day
        ("DTSTART;TZID=No Such Zone:20260715T090000", "DTSTART;TZID=No Such Zone:20260715T090000"),
        ("DTSTART:20260715T090000", "DTSTART:20260715T090000"),
        ("DTSTART;VALUE=DATE:20260715", "DTSTART;VALUE=DATE:20260715"),
    ],
)
def test_zoned_times_become_utc(line: str, expected: str) -> None:
    from hms_office.outlok.ics_timezones import times_to_utc

    text = f"BEGIN:VCALENDAR\n{VTIMEZONE}BEGIN:VEVENT\n{line}\nEND:VEVENT\nEND:VCALENDAR\n"
    out = times_to_utc(text.replace("\n", "\r\n"))
    assert out.split("BEGIN:VEVENT\n")[1].split("\n")[0] == expected


def test_every_importer_honours_event_time_zone(make_store, tmp_path: Path) -> None:
    ics = tmp_path / "zoned.ics"
    ics.write_text(
        "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:z\r\nSUMMARY:S\r\n"
        "DTSTART;TZID=Korea Standard\r\n  Time:20261207T090000\r\n"
        "DTEND;TZID=Asia/Seoul:20261207T100000\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n",
        encoding="utf-8",
        newline="",
    )
    start, end = (
        datetime(2026, 12, 7, hour, tzinfo=timezone.utc).astimezone().replace(tzinfo=None) for hour in (0, 1)
    )
    for importer in ("import_ics_file", "import_calendar_ics", "import_calendar_ics_bundle"):
        store = make_store(importer)
        getattr(store, importer)(ics)
        ev = store.list_events()[0]
        assert (ev["dtstart"], ev["dtend"]) == (start.isoformat(), end.isoformat()), importer
    busy = make_store("busy").find_meeting_free_busy_slots_ics(
        start.date().isoformat(), work_start_hour=0, work_end_hour=23, external_ics_paths=[ics]
    )
    assert busy["busy_blocks"] == [{"start": f"{start:%H:%M}", "end": f"{end:%H:%M}"}]


def test_digest_lists_events_stored_with_compact_dates(make_store) -> None:
    store = make_store("digest")
    store.add_event("Compact", "20261207T090000")
    digest = store.build_inbox_digest_report(reference_date="2026-12-05")
    assert [e["summary"] for e in digest["upcoming_7d_events"]] == ["Compact"]


def test_contact_files_round_trip_special_characters(make_store, tmp_path: Path) -> None:
    src = make_store("contacts")
    src.add_contact("Lê; An", "an@hms.vn", "0900", "HMS, Ltd", "R; D", notes=TEXT)
    direct, bundle = tmp_path / "direct.vcf", tmp_path / "bundle.vcf"
    src.export_vcf_file(direct)
    src.export_contacts_vcard_bundle(bundle)
    for path, importer in ((direct, "import_vcf_file"), (bundle, "import_contacts_vcard_bundle")):
        raw = path.read_bytes()
        assert b"\r\r\n" not in raw and b"\r\nN:" in raw
        dst = make_store(path.stem)
        getattr(dst, importer)(path)
        card = dst.list_contacts()[0]
        assert (card["full_name"], card["org"], card["title"], card["notes"]) == ("Lê; An", "HMS, Ltd", "R; D", TEXT)


def test_note_find_replace_dialog_opens(qtbot, monkeypatch: pytest.MonkeyPatch) -> None:
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow()
    qtbot.addWidget(win)
    calls: list[tuple[str, str]] = []

    def accept(dlg: QDialog):
        find, replace = dlg.findChildren(QLineEdit)
        find.setText("old")
        replace.setText("new")
        return QDialog.DialogCode.Accepted

    monkeypatch.setattr(QDialog, "exec", accept)
    monkeypatch.setattr(win, "find_replace_in_page", lambda f, r, **_kw: calls.append((f, r)))
    win._find_replace_page_dialog()
    assert calls == [("old", "new")]


def test_slide_transition_duration_defaults_to_current_slide(qtbot) -> None:
    from hms_office.ppoint.app import PPointMainWindow

    win = PPointMainWindow()
    qtbot.addWidget(win)
    res = win.set_slide_transition_duration_ms(750)
    assert res["slide_idx"] == win._cur_idx
    assert win._deck["slides"][win._cur_idx]["transition_duration_ms"] == 750


def test_slide_picture_bullet_is_painted(qapp) -> None:
    from hms_office.ppoint.canvas import paint_slide

    red = QImage(16, 16, QImage.Format.Format_RGB32)
    red.fill(QColor("#FF0000"))
    buf = QBuffer()
    buf.open(QBuffer.OpenModeFlag.WriteOnly)
    red.save(buf, "PNG")
    media = {"bullet.png": base64.b64encode(bytes(buf.data())).decode("ascii")}
    slide = {
        "bg_color": "#FFFFFF",
        "elements": [
            {
                "kind": "text",
                "x": 40,
                "y": 40,
                "w": 600,
                "h": 200,
                "text": "Item",
                "font_size": 32,
                "list_kind": "bullet",
                "bullet_image_name": "bullet.png",
            }
        ],
    }
    img = QImage(960, 540, QImage.Format.Format_RGB32)
    painter = QPainter(img)
    try:
        paint_slide(painter, QRectF(img.rect()), slide, 960, 540, media)
    finally:
        painter.end()
    reds = sum(
        QColor(img.pixel(x, y)).red() > 240 and QColor(img.pixel(x, y)).green() < 20
        for x in range(0, 960, 2)
        for y in range(0, 540, 2)
    )
    assert reds > 10


@pytest.mark.parametrize("label", ["Banded Rows", "Table Border Color"])
def test_document_table_menu_commands(qtbot, monkeypatch: pytest.MonkeyPatch, label: str) -> None:
    from hms_office.werd import app as werd_app

    win = werd_app.WerdMainWindow()
    qtbot.addWidget(win)
    win.apply_language("en", persist=False)
    win.editor.textCursor().insertTable(2, 2)
    cur = win.editor.textCursor()
    cur.movePosition(cur.MoveOperation.PreviousCharacter)
    win.editor.setTextCursor(cur)
    assert cur.currentTable() is not None
    calls: list[tuple] = []

    class PickingMenu(QMenu):
        def exec(self, *_args):
            actions = [a for m in [self, *self.findChildren(QMenu)] for a in m.actions()]
            return next(a for a in actions if label in a.text())

    monkeypatch.setattr(werd_app, "QMenu", PickingMenu)
    monkeypatch.setattr(QColorDialog, "getColor", lambda *_a, **_k: QColor("#112233"))
    monkeypatch.setattr(win, "set_table_banding", lambda *a, **k: calls.append((a, k)))
    win._show_editor_context_menu(QPoint(1, 1))
    assert len(calls) == 1
