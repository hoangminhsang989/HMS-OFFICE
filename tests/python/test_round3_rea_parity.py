"""Regression tests for Round 3 REA-driven Office 16 parity across HMS-ESUITE."""

from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QPoint, QPointF, Qt
from PySide6.QtGui import QKeyEvent, QMouseEvent, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import QApplication, QToolButton

from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n as _i18n
from hms_office.onote.app import ONoteMainWindow, _NoteContainerBox
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import SlideShowWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


@pytest.fixture(autouse=True)
def _restore_suite_language():
    prev = _i18n._ACTIVE_LANGUAGE
    try:
        yield
    finally:
        _i18n._ACTIVE_LANGUAGE = prev


def _app() -> QApplication:
    return QApplication.instance() or QApplication([])


def test_tell_me_search_and_execute_across_languages() -> None:
    app = _app()
    win = WerdMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    app.processEvents()

    for lang, query, expected_cmd in (
        ("vi", "hình mờ", "werd.watermark"),
        ("en", "watermark", "werd.watermark"),
        ("ko", "워터마크", "werd.watermark"),
    ):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"Werd {lang} width={win.ribbon.max_tab_content_width()}"
        hits = win.ribbon.search_commands(query)
        assert any(cid == expected_cmd for cid, _ in hits), (lang, hits)
        # Icon-only tooltip commands (e.g., Bold) must also be indexed
        bold_hits = win.ribbon.search_commands("Ctrl+B")
        assert any(cid == "werd.bold" for cid, _ in bold_hits), bold_hits

    win.apply_language("vi", persist=False)
    fired = win.ribbon.execute_tell_me_query("hình mờ")
    assert fired == "werd.watermark"
    assert win.paper_frame.watermark_text != ""

    # Tell Me QLineEdit must not alter tab_bar QToolButton invariant
    tool_btns = [b for b in win.ribbon.tab_bar.findChildren(QToolButton) if b.parent() is win.ribbon.tab_bar]
    assert len(tool_btns) == 1 + len(win.ribbon._tab_buttons) + 1
    win.close()


def test_edoc_round3_find_replace_formatting_and_watermark() -> None:
    app = _app()
    w = WerdMainWindow()
    w.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    w.resize(1366, 860)
    w.show()

    w.editor.setPlainText("Alpha beta alpha gamma")
    w._open_find_bar(show_replace=True)
    assert w.find_bar.isVisible()
    w.find_in.setText("alpha")
    app.processEvents()
    assert w.find_count_lbl.text() == "1/2"
    w.find_case_chk.setChecked(True)
    app.processEvents()
    assert w.find_count_lbl.text() == "1/1"
    w.find_case_chk.setChecked(False)
    w.replace_in.setText("OMEGA")
    w._do_replace_all()
    assert w.editor.toPlainText() == "OMEGA beta OMEGA gamma"
    w._on_escape_key()
    assert not w.find_bar.isVisible()

    # Subscript / Superscript / Change Case / Clear Formatting / Format Painter
    cur = w.editor.textCursor()
    cur.setPosition(0)
    cur.setPosition(5, QTextCursor.MoveMode.KeepAnchor)
    w.editor.setTextCursor(cur)
    w._on_toggled("werd.sup", True)
    assert w.editor.textCursor().charFormat().verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignSuperScript
    w._cycle_selection_case()
    assert w.editor.toPlainText().startswith("OMEGA") or w.editor.toPlainText().startswith("omega")
    w._clear_selection_formatting()
    assert w.editor.textCursor().charFormat().verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignNormal

    w._on_command("werd.page_number")
    assert w.footer_edit.text() != ""
    w._on_command("werd.watermark")
    assert w.paper_frame.watermark_text != ""
    w.close()


def test_eshow_round3_undo_redo_slideshow_curtains_and_zoom() -> None:
    app = _app()
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"PPoint {lang}={win.ribbon.max_tab_content_width()}"

    assert len(win._deck["slides"]) == 1
    win._on_command("ppt.new_slide")
    assert len(win._deck["slides"]) == 2
    win._on_command("ppt.undo")
    assert len(win._deck["slides"]) == 1
    win._on_command("ppt.redo")
    assert len(win._deck["slides"]) == 2

    # Duplicate element & zoom factor
    el = win._cur_slide()["elements"][0]
    win._on_el_selected(el)
    before_n = len(win._cur_slide()["elements"])
    win._on_command("ppt.dup_el")
    assert len(win._cur_slide()["elements"]) == before_n + 1
    win.on_zoom_changed(150)
    assert abs(win.canvas._zoom_factor - 1.5) < 0.01

    # SlideShow B/W/E/Home/End/N/P keys + transition
    win._deck["slides"][1]["transition"] = "fade"
    ss = SlideShowWindow(win._deck, 0)
    ss.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    ss.resize(800, 450)
    ss.show()
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_N, Qt.KeyboardModifier.NoModifier))
    assert ss._idx == 1
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_B, Qt.KeyboardModifier.NoModifier))
    assert ss._curtain == "black"
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_W, Qt.KeyboardModifier.NoModifier))
    assert ss._curtain == "white"
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_P, Qt.KeyboardModifier.NoModifier))
    assert ss._idx == 0 and ss._curtain == ""
    ss._pen_strokes.append([QPointF(10, 10), QPointF(20, 20)])
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_E, Qt.KeyboardModifier.NoModifier))
    assert ss._pen_strokes == []
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_End, Qt.KeyboardModifier.NoModifier))
    assert ss._idx == 1
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_Home, Qt.KeyboardModifier.NoModifier))
    assert ss._idx == 0
    ss.close()
    win.close()


def test_email_round3_unread_badges_shortcuts_and_deletes(tmp_path) -> None:
    app = _app()
    win = OutlokMainWindow(db_path=tmp_path / "mail_r3.db")
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"Outlok {lang}={win.ribbon.max_tab_content_width()}"

    # Seeded welcome email is unread -> Inbox folder badge shows (1)
    assert "(1)" in win.folder_list.item(0).text()
    win._on_msg_selected(0)
    assert "(1)" not in win.folder_list.item(0).text()
    win._on_command("ol.mark_unread")
    assert "(1)" in win.folder_list.item(0).text()

    # Events, Contacts, Tasks add & delete
    win.store.add_event("Hop R3", "20261204T090000", "20261204T100000", "Phong A")
    win._refresh_calendar()
    assert win.events_table.rowCount() == 1
    win.events_table.selectRow(0)
    win._delete_selected_event()
    assert win.events_table.rowCount() == 0

    win.store.add_contact("Nguyen Van A", "a@hms.local", "0909")
    win._refresh_contacts()
    assert win.contacts_table.rowCount() == 1
    win.contacts_table.selectRow(0)
    win._delete_selected_contact()
    assert win.contacts_table.rowCount() == 0

    win.task_input.setText("Viec R3")
    win._add_task_inline()
    assert win.tasks_list.count() == 1
    win.tasks_list.setCurrentRow(0)
    win._delete_selected_task()
    assert win.tasks_list.count() == 0
    win.close()


def test_edata_round3_inline_edit_filter_form_crud_and_drop(tmp_path) -> None:
    app = _app()
    win = AxessMainWindow(db_path=tmp_path / "edata_r3.hdb")
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"Axess {lang}={win.ribbon.max_tab_content_width()}"

    win._cur_table = "KhachHang"
    win._load_table_datasheet("KhachHang")
    assert win.ds_table.rowCount() == 2

    # Quick-filter ("clientb" matches only row 2, while both rows share @hms.local)
    win.ds_filter_in.setText("clientb")
    app.processEvents()
    assert win.ds_table.rowCount() == 1
    win.ds_filter_in.clear()
    app.processEvents()
    assert win.ds_table.rowCount() == 2

    # Inline cell edit persists to SQLite
    win.ds_table.item(0, 1).setText("Cong ty HMS Pro")
    app.processEvents()
    _cols, rows = win.db.execute_sql("SELECT TenKH FROM KhachHang WHERE MaKH = 1")
    assert rows[0][0] == "Cong ty HMS Pro"

    # Editable Form View save & delete
    win._on_command("ax.form")
    assert win.work_stack.currentIndex() == 2
    assert not win._form_inputs["TenKH"].isReadOnly()
    win._form_inputs["TenKH"].setText("HMS Edited Form")
    win._save_current_form_record()
    _cols, rows = win.db.execute_sql("SELECT TenKH FROM KhachHang WHERE MaKH = 1")
    assert rows[0][0] == "HMS Edited Form"

    # Create & drop custom table
    win.db.create_table("TempR3", [("ID", "INTEGER PRIMARY KEY AUTOINCREMENT"), ("Name", "TEXT")])
    assert "TempR3" in win.db.list_tables()
    win.db.drop_table("TempR3")
    assert "TempR3" not in win.db.list_tables()
    win.close()


def test_eprint_round3_undo_redo_shapes_nudge_and_zoom() -> None:
    app = _app()
    win = PubliMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"Publi {lang}={win.ribbon.max_tab_content_width()}"

    win._on_command("pub.add_ellipse")
    win._on_command("pub.add_line")
    assert [f["kind"] for f in win._cur_page()["frames"]] == ["ellipse", "line"]
    win._on_command("pub.undo")
    assert [f["kind"] for f in win._cur_page()["frames"]] == ["ellipse"]
    win._on_command("pub.redo")
    assert len(win._cur_page()["frames"]) == 2

    win._on_frame_selected(win._cur_page()["frames"][-1])
    win._on_command("pub.dup_frame")
    assert len(win._cur_page()["frames"]) == 3
    fr = win._selected_frame
    assert fr is not None
    x0 = float(fr["x_mm"])
    win._nudge_selected(1.0, 2.0)
    assert fr["x_mm"] == round(x0 + 1.0, 1)
    win.frame_italic.setChecked(True)
    assert fr["italic"] is True
    win.on_zoom_changed(150)
    assert abs(win.canvas._zoom_factor - 1.5) < 0.01

    win._duplicate_current_page()
    assert len(win._pub_doc["pages"]) == 2
    win._delete_current_page()
    assert len(win._pub_doc["pages"]) == 1
    win.close()


def test_enote_round3_drag_container_fullpage_and_subpage() -> None:
    app = _app()
    win = ONoteMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"ONote {lang}={win.ribbon.max_tab_content_width()}"

    # Drag first note container via its header
    box = win.canvas._containers[0]
    assert isinstance(box, _NoteContainerBox)
    old_x, old_y = box._blk["x"], box._blk["y"]
    p0 = QPointF(20, 10)
    p1 = QPointF(85, 50)
    box.mousePressEvent(QMouseEvent(QMouseEvent.Type.MouseButtonPress, p0, p0, Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier))
    box.mouseMoveEvent(QMouseEvent(QMouseEvent.Type.MouseMove, p1, p1, Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier))
    box.mouseReleaseEvent(QMouseEvent(QMouseEvent.Type.MouseButtonRelease, p1, p1, Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton, Qt.KeyboardModifier.NoModifier))
    assert box._blk["x"] > old_x and box._blk["y"] > old_y

    # Full Page View (F11) & Escape exit
    win._toggle_full_page_view()
    assert win._full_page_mode is True and not win._nav_pane.isVisible() and win.ribbon._collapsed
    win._on_escape_key()
    assert win._full_page_mode is False and win._nav_pane.isVisible() and not win.ribbon._collapsed

    # Subpage creation
    win._on_command("note.add_subpage")
    assert win._cur_page()["level"] == 1
    win.close()


def test_all_svg_icons_vector_only_and_no_bom() -> None:
    root = Path(__file__).resolve().parents[2] / "resources" / "icons" / "commands"
    svgs = list(root.glob("*.svg"))
    assert len(svgs) >= 40
    for svg in svgs:
        raw = svg.read_bytes()
        assert not raw.startswith(b"\xef\xbb\xbf"), f"BOM found in {svg.name}"
        txt = raw.decode("utf-8")
        assert "<text" not in txt.lower(), f"<text> tag found in {svg.name}"
