"""Regression tests for Round 4 REA-driven Office 16 parity across HMS-ESUITE."""

from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
from PySide6.QtGui import QDropEvent, QKeyEvent, QMouseEvent, QPageLayout, QTextCursor, QTextOption
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtWidgets import QApplication, QMessageBox

from hms_office.axess.app import AxessMainWindow
from hms_office.common import i18n as _i18n
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.onote.app import ONoteMainWindow, _NoteContainerBox
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import SlideShowWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow
from hms_office.werd.doc_bridge import model_to_qtextdocument, qtextdocument_to_model


@pytest.fixture(autouse=True)
def _restore_suite_language():
    prev = _i18n._ACTIVE_LANGUAGE
    try:
        yield
    finally:
        _i18n._ACTIVE_LANGUAGE = prev


def _app() -> QApplication:
    return QApplication.instance() or QApplication([])


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    root = tmp_path / "suite_root"
    data_dir = root / app_key
    data_dir.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=Path(__file__).resolve().parents[2],
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=data_dir,
        portable=True,
    )


def test_shared_core_persistence_backstage_print_zoom_dnd_and_close_guard(tmp_path: Path, monkeypatch) -> None:
    app = _app()
    paths = _isolated_paths(tmp_path, "edoc")
    w = WerdMainWindow(runtime_paths=paths)
    w.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    w.resize(1366, 860)
    w.show()
    app.processEvents()

    # Theme & AutoRecover persistence across window reloads (isolated in tmp_path)
    w.set_office_theme("dark", persist=True)
    w.set_autorecover_minutes(3, persist=True)
    assert w._theme_name == "dark"
    assert w._autorecover_minutes == 3
    w.close()

    w2 = WerdMainWindow(runtime_paths=paths)
    w2.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    w2.resize(1366, 860)
    w2.show()
    app.processEvents()
    assert w2._theme_name == "dark"
    assert w2._autorecover_minutes == 3
    assert w2.backstage.theme_combo.currentData() == "dark"
    assert w2.backstage.autorecover_spin.value() == 3

    # AutoRecover snapshot writes a real recovery file when dirty
    w2.editor.setPlainText("AutoRecover content test")
    snap = w2.perform_autorecover_snapshot()
    assert snap is not None and snap.is_file() and snap.stat().st_size > 100

    # Backstage Print Settings apply to QPrinter (copies, paper, orientation, margins)
    w2.backstage.print_copies_spin.setValue(3)
    w2.backstage.print_paper_combo.setCurrentIndex(w2.backstage.print_paper_combo.findData("letter"))
    w2.backstage.print_orient_combo.setCurrentIndex(w2.backstage.print_orient_combo.findData("landscape"))
    w2.backstage.print_margins_combo.setCurrentIndex(w2.backstage.print_margins_combo.findData("narrow"))
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    cfg = w2.apply_backstage_print_settings(printer)
    assert cfg | {"copies": 3, "paper": "letter", "orientation": "landscape", "margins": "narrow"} == cfg
    assert printer.copyCount() == 3
    assert printer.pageLayout().orientation() == QPageLayout.Orientation.Landscape

    # Status bar zoom +/- step buttons and clickable zoom_label
    assert w2.zoom_label.text() == "100%"
    w2.zoom_in_btn.click()
    assert w2.zoom_slider.value() == 110 and w2.zoom_label.text() == "110%"
    w2.zoom_out_btn.click()
    assert w2.zoom_slider.value() == 100 and w2.zoom_label.text() == "100%"

    # Multi-format Save As filters include .docx, .rtf, .html, .txt
    flt = w2._build_save_filters()
    for ext in (".docx", ".rtf", ".html", ".txt"):
        assert f"*{ext}" in flt

    # Drag-and-drop opens a dropped .txt document cleanly
    drop_doc = tmp_path / "dropped_note.txt"
    drop_doc.write_text("Noi dung keo tha", encoding="utf-8")
    mime = QMimeData()
    mime.setUrls([QUrl.fromLocalFile(str(drop_doc))])
    ev = QDropEvent(QPointF(50, 50), Qt.DropAction.CopyAction, mime, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
    w2.dropEvent(ev)
    assert ev.isAccepted()
    assert "Noi dung keo tha" in w2.editor.toPlainText()

    # Unsaved-Changes Close Guard returns False on Cancel and True on Don't Save
    w2.set_dirty(True)
    monkeypatch.setattr(QMessageBox, "exec", lambda self: 0)
    monkeypatch.setattr(
        QMessageBox,
        "clickedButton",
        lambda self: next(b for b in self.buttons() if self.buttonRole(b) == QMessageBox.ButtonRole.RejectRole),
    )
    assert w2.confirm_close_if_dirty(force_prompt=True) is False
    monkeypatch.setattr(
        QMessageBox,
        "clickedButton",
        lambda self: next(b for b in self.buttons() if self.buttonRole(b) == QMessageBox.ButtonRole.DestructiveRole),
    )
    assert w2.confirm_close_if_dirty(force_prompt=True) is True
    w2.close()


def test_edoc_round4_read_mode_pilcrow_goto_sort_highlight_and_table_ops() -> None:
    app = _app()
    w = WerdMainWindow()
    w.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    w.resize(1366, 860)
    w.show()
    for lang in ("vi", "en", "ko"):
        w.apply_language(lang, persist=False)
        app.processEvents()
        assert w.ribbon.max_tab_content_width() <= 1200, f"Werd R4 {lang}={w.ribbon.max_tab_content_width()}"

    # Accent-insensitive Tell Me search works in Vietnamese
    w.apply_language("vi", persist=False)
    hits = w.ribbon.search_commands("che do doc")
    assert any(cid == "werd.read_mode" for cid, _ in hits), hits

    # Read Mode hides ribbon & rulers; Esc exits cleanly
    w._set_read_mode(True)
    assert w._read_mode is True and not w.ribbon.isVisible() and w.read_mode_bar.isVisible()
    w._on_escape_key()
    assert w._read_mode is False and w.ribbon.isVisible() and not w.read_mode_bar.isVisible()

    # Show/Hide Formatting Marks (¶)
    w._on_toggled("werd.show_marks", True)
    flags = w.editor.document().defaultTextOption().flags()
    assert bool(flags & QTextOption.Flag.ShowTabsAndSpaces)
    assert bool(flags & QTextOption.Flag.ShowLineAndParagraphSeparators)
    w._on_toggled("werd.show_marks", False)

    # Sort paragraphs A->Z
    w.editor.setPlainText("Cam\nAn\nBinh")
    n_sorted = w.sort_selected_paragraphs(descending=False)
    assert n_sorted == 3
    assert w.editor.toPlainText().splitlines() == ["An", "Binh", "Cam"]

    # Go To Page
    w.editor.setPlainText("\n".join(f"Dong {i}" for i in range(80)))
    assert w.go_to_page(2) == 2
    assert "2/2" in w.status_metrics.text()

    # Multi-color highlight round-trip through doc_bridge
    w.editor.setPlainText("HighlightGreen")
    cur = w.editor.textCursor()
    cur.select(QTextCursor.SelectionType.Document)
    w.editor.setTextCursor(cur)
    w.apply_highlight_color("#BBF7D0")
    model = qtextdocument_to_model(w.editor.document())
    assert model["blocks"][0]["runs"][0]["highlight"] == "green"
    model_to_qtextdocument(model, w.editor.document())
    c2 = w.editor.textCursor()
    c2.setPosition(2)
    assert c2.charFormat().background().color().name().lower() == "#bbf7d0"

    # Heading 3 & Quote styles
    w._on_command("werd.style_h3")
    assert w.editor.textCursor().blockFormat().property(0x100000 + 1) == "Heading3"
    w._on_command("werd.style_quote")
    assert w.editor.textCursor().blockFormat().property(0x100000 + 1) == "Quote"

    # Table editing operations
    w.editor.clear()
    tbl = w.editor.textCursor().insertTable(2, 2)
    w.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
    assert tbl.rows() == 2 and tbl.columns() == 2
    assert w._table_edit_action("insert_row_below") is True and tbl.rows() == 3
    assert w._table_edit_action("insert_col_right") is True and tbl.columns() == 3
    assert w._table_edit_action("shade_cell", "#D9E1F2") is True
    assert w._table_edit_action("delete_row") is True and tbl.rows() == 2
    assert w._table_edit_action("delete_col") is True and tbl.columns() == 2
    w.close()


def test_eshow_round4_handles_grid_align_notes_and_presenter_hud() -> None:
    app = _app()
    win = PPointMainWindow()
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.resize(1366, 860)
    win.show()
    for lang in ("vi", "en", "ko"):
        win.apply_language(lang, persist=False)
        app.processEvents()
        assert win.ribbon.max_tab_content_width() <= 1200, f"PPoint R4 {lang}={win.ribbon.max_tab_content_width()}"

    # Grid toggle + 8-handle hit testing
    win._on_toggled("ppt.toggle_grid", True)
    assert win.canvas.show_grid is True
    el = win._cur_slide()["elements"][0]
    win._on_el_selected(el)
    assert win.canvas._hit_handle(QPointF(el["x_pt"], el["y_pt"]), el) == "tl"
    assert win.canvas._hit_handle(QPointF(el["x_pt"] + el["w_pt"], el["y_pt"] + el["h_pt"] * 0.5), el) == "r"
    assert win.canvas._hit_handle(QPointF(el["x_pt"], el["y_pt"] + el["h_pt"]), el) == "bl"

    # Element alignment on slide
    win._on_command("ppt.el_align_hcenter")
    expected_x = round((win._deck["slide_width_pt"] - el["w_pt"]) * 0.5, 1)
    assert el["x_pt"] == expected_x
    win._on_command("ppt.el_align_top")
    assert el["y_pt"] == 24.0

    # Direct layout switcher & status bar Notes toggle
    win.apply_slide_layout("two_col")
    assert len(win._cur_slide()["elements"]) == 4  # those of the layout and the box of the user
    win.status_notes_btn.click()
    assert not win.notes_wrap.isVisible()
    win.status_notes_btn.click()
    assert win.notes_wrap.isVisible()

    # SlideShow HUD: S (Speaker Notes) & L (Laser Pointer)
    win._cur_slide()["notes"] = "Ghi chu dien gia R4"
    ss = SlideShowWindow(win._deck, 0, win)
    ss.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    ss.resize(800, 450)
    ss.show()
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_S, Qt.KeyboardModifier.NoModifier))
    assert ss._show_notes_hud is True
    ss.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_L, Qt.KeyboardModifier.NoModifier))
    assert ss._laser_mode is True
    ss.repaint()
    ss.close()
    win.close()


def test_email_edata_eprint_enote_round4_parity(tmp_path: Path) -> None:
    app = _app()

    # 1. HMS-EMAIL: CC/BCC/Importance/Attachments, Archive, Reading Pane layout, Mark All Read, Empty Trash, Edit Event/Contact
    ol = OutlokMainWindow(db_path=tmp_path / "r4_mail.db")
    ol.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    ol.resize(1366, 860)
    ol.show()
    for lang in ("vi", "en", "ko"):
        ol.apply_language(lang, persist=False)
        app.processEvents()
        assert ol.ribbon.max_tab_content_width() <= 1200, f"Outlok R4 {lang}={ol.ribbon.max_tab_content_width()}"
    mid = ol.store.add_message(
        folder="Inbox",
        subject="Bao cao Quy 4",
        sender="boss@hms.local",
        recipients="team@hms.local",
        cc="cfo@hms.local",
        importance="High",
        body="Noi dung kem tep",
        is_read=0,
        attachments=["baocao.pdf", "bangtinh.xlsx"],
    )
    ol._refresh_mail()
    ol.msg_list.setCurrentRow(0)
    assert "cfo@hms.local" in ol.msg_hdr.text()
    assert ol.msg_att_lbl.isVisible() and "baocao.pdf" in ol.msg_att_lbl.text()
    assert ol.set_reading_pane_mode("bottom") == "bottom"
    assert ol._mail_body_split.orientation() == Qt.Orientation.Vertical
    assert ol.set_reading_pane_mode("off") == "off" and not ol._reading_pane.isVisible()
    assert ol.set_reading_pane_mode("right") == "right" and ol._reading_pane.isVisible()
    ol._cur_msg_id = mid
    ol._on_command("ol.archive")
    assert any(m["id"] == mid for m in ol.store.list_messages("Archive"))
    ol.store.add_message(folder="Trash", subject="Rac", sender="a@b", recipients="c@d", body="x")
    assert ol.store.empty_trash() >= 1
    eid = ol.store.add_event("Hop cu", "20261204T090000")
    ol.store.update_event(eid, "Hop moi R4", "20261204T100000", "20261204T110000", "Phong A")
    assert any(e["summary"] == "Hop moi R4" for e in ol.store.list_events())
    cid = ol.store.add_contact("An", "an@hms.local")
    ol.store.update_contact(cid, "An Nguyen", "an@hms.local", "0909", "HMS", "CTO")
    assert any(c["full_name"] == "An Nguyen" for c in ol.store.list_contacts())
    ol.close()

    # 2. HMS-EDATA: Totals row, Export XLSX, Compact & Repair, Rename Table, Form Quick Search
    ax = AxessMainWindow(db_path=tmp_path / "r4_db.hdb")
    ax.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    ax.resize(1366, 860)
    ax.show()
    for lang in ("vi", "en", "ko"):
        ax.apply_language(lang, persist=False)
        app.processEvents()
        assert ax.ribbon.max_tab_content_width() <= 1200, f"Axess R4 {lang}={ax.ribbon.max_tab_content_width()}"
    ax._cur_table = "DonHang"
    ax._load_table_datasheet("DonHang")
    base_rows = ax.ds_table.rowCount()
    ax._on_toggled("ax.totals", True)
    assert ax.ds_table.rowCount() == base_rows + 1
    assert "Σ" in ax.ds_table.item(base_rows, 0).text()
    assert "16,000,000" in ax.ds_table.item(base_rows, 3).text()
    xlsx_out = tmp_path / "donhang.xlsx"
    assert ax.db.export_table_xlsx("DonHang", xlsx_out) == 2
    assert xlsx_out.is_file() and xlsx_out.stat().st_size > 1000
    assert ax.db.compact_and_repair().lower() == "ok"
    ax.db.create_table("TamThoi", [("ID", "INTEGER PRIMARY KEY"), ("Ten", "TEXT")])
    ax.db.rename_table("TamThoi", "BangDaDoi")
    assert "BangDaDoi" in ax.db.list_tables() and "TamThoi" not in ax.db.list_tables()
    ax._cur_table = "KhachHang"
    ax._open_form_view()
    ax._on_form_search("Khách hàng B")
    assert ax._form_idx == 1
    ax.close()

    # 3. HMS-EPRINT: 8 handles, Rotation, Font/Align, Center H/V, Master Page Edit Mode
    pub = PubliMainWindow()
    pub.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    pub.resize(1366, 860)
    pub.show()
    for lang in ("vi", "en", "ko"):
        pub.apply_language(lang, persist=False)
        app.processEvents()
        assert pub.ribbon.max_tab_content_width() <= 1200, f"Publi R4 {lang}={pub.ribbon.max_tab_content_width()}"
    pub._on_command("pub.add_text")
    fr = pub._cur_page()["frames"][0]
    pub._on_frame_selected(fr)
    assert pub.canvas._hit_handle(QPointF(fr["x_mm"], fr["y_mm"]), fr) == "tl"
    pub.frame_rot.setValue(15)
    assert fr["rotation_deg"] == 15.0
    pub._apply_frame_align("center")
    assert fr["align"] == "center"
    pub._on_command("pub.center_h")
    assert fr["x_mm"] == round((pub._pub_doc["width_mm"] - fr["w_mm"]) * 0.5, 1)
    pub._on_command("pub.master_pin")
    assert len(pub._pub_doc["master_frames"]) == 1
    pub._on_toggled("pub.edit_master", True)
    assert pub.canvas.edit_master_mode is True
    mfr = pub._pub_doc["master_frames"][0]
    pub._selected_frame = mfr
    pub._on_command("pub.del_frame")
    assert len(pub._pub_doc["master_frames"]) == 0
    pub.close()

    # 4. HMS-ENOTE: Container width resize, Tag Cycle, Creation Timestamp, Find Tags Pane, Export HTML
    no = ONoteMainWindow()
    no.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    no.resize(1366, 860)
    no.show()
    for lang in ("vi", "en", "ko"):
        no.apply_language(lang, persist=False)
        app.processEvents()
        assert no.ribbon.max_tab_content_width() <= 1200, f"ONote R4 {lang}={no.ribbon.max_tab_content_width()}"
    assert no.page_created_lbl.text().strip() != ""
    boxes = [w for w in no.canvas._containers if isinstance(w, _NoteContainerBox)]
    assert len(boxes) == 1
    box = boxes[0]
    old_w = box.width()
    g0 = box.mapToGlobal(QPoint(old_w - 3, 40))
    box.mousePressEvent(QMouseEvent(QMouseEvent.Type.MouseButtonPress, QPointF(old_w - 3, 40), QPointF(g0), Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier))
    g1 = QPoint(g0.x() + 60, g0.y())
    box.mouseMoveEvent(QMouseEvent(QMouseEvent.Type.MouseMove, QPointF(old_w + 57, 40), QPointF(g1), Qt.MouseButton.NoButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier))
    box.mouseReleaseEvent(QMouseEvent(QMouseEvent.Type.MouseButtonRelease, QPointF(old_w + 57, 40), QPointF(g1), Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton, Qt.KeyboardModifier.NoModifier))
    assert box.width() >= old_w + 50 and no._cur_page()["blocks"][0]["w"] >= old_w + 50
    no._on_toggled("note.find_tags", True)
    assert no.tags_pane.isVisible() and no.tags_list.count() >= 1
    no.canvas._cycle_block_tag(no._cur_page()["blocks"][0])
    assert no._cur_page()["blocks"][0]["tag"] == "important"
    html_out = tmp_path / "note_page.html"
    no.export_page_html(html_out)
    assert html_out.is_file() and "Trang chào mừng" in html_out.read_text(encoding="utf-8")
    no.close()


def test_all_command_svgs_have_zero_text_and_zero_bom() -> None:
    cmd_dir = Path(__file__).resolve().parents[2] / "resources" / "icons" / "commands"
    svgs = list(cmd_dir.glob("*.svg"))
    assert len(svgs) >= 65
    for p in svgs:
        raw = p.read_bytes()
        assert not raw.startswith(b"\xef\xbb\xbf"), f"BOM found in {p.name}"
        txt = raw.decode("utf-8")
        assert "<text" not in txt.lower(), f"<text> tag found in {p.name}"
