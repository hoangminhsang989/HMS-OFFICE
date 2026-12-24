from __future__ import annotations

import os
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QEvent, QPointF, QSize, Qt, qInstallMessageHandler
from PySide6.QtGui import QImage, QKeyEvent, QMouseEvent
from PySide6.QtPdf import QPdfDocument
from PySide6.QtWidgets import QApplication, QMessageBox

import hms_excel_core as core
from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import (
    AllowEditRangesDialog,
    EncryptWorkbookDialog,
    EvaluateFormulaDialog,
    FindReplaceDialog,
    FormatCellsDialog,
    PageSetupDialog,
    PasswordPromptDialog,
    PrintPreviewDialog,
    ProtectSheetDialog,
    ProtectWorkbookDialog,
)
from hms_excel.ui.dialogs.page_setup_dialog import parse_hf_three_sections
from hms_excel.ui.print_engine import export_workbook_pdf, render_print_page_image


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, _ctx, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if "This plugin does not support propagateSizeHints()" in msg:
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def _count_non_white_pixels(img: QImage) -> int:
    rgba = img.convertToFormat(QImage.Format.Format_RGBA8888)
    raw = bytes(rgba.constBits())
    non_white = 0
    for i in range(0, len(raw), 4):
        if raw[i] < 250 or raw[i + 1] < 250 or raw[i + 2] < 250:
            non_white += 1
    return non_white


def test_print_engine_multipage_vector_pdf_and_headers_charts_sparklines(
    qapp, tmp_path: Path, qt_warnings
) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "Quarter")
    bridge.set_cell_input(0, 1, "Sales")
    bridge.set_cell_input(0, 2, "Trend")
    edits: list[tuple[int, int, str]] = []
    for r in range(1, 75):
        edits.append((r, 0, f"Row {r}"))
        edits.append((r, 1, str(r * 10)))
    bridge.set_range_inputs(edits)
    bridge.set_cell_input(74, 1, "=SUM(B2:B75)")
    bridge.create_sparkline_group("Sheet1!B2:B10", "C2", spark_type="line")
    bridge.create_chart_from_selection(0, 0, 5, 1, x=220.0, y=10.0)
    bridge.set_print_titles(row_range=(0, 0))
    bridge.set_page_setup(
        {
            "orientation": "landscape",
            "paper_size": "a4",
            "options": {"gridlines": True, "headings": True},
            "header_footer": {
                "odd_header": "&LReport &A&CPage &P of &N&R&F",
                "odd_footer": "&LPrepared by HMS&R&D",
            },
        }
    )

    pdf_path = tmp_path / "report_out.pdf"
    page_count = export_workbook_pdf(bridge, pdf_path)
    assert page_count >= 2
    assert pdf_path.is_file() and pdf_path.stat().st_size > 2048
    assert pdf_path.read_bytes()[:5] == b"%PDF-"

    doc = QPdfDocument()
    assert doc.load(str(pdf_path)) == QPdfDocument.Error.None_
    assert doc.pageCount() == page_count
    sz0 = doc.pagePointSize(0)
    assert sz0.width() > sz0.height()  # Landscape A4
    img0 = doc.render(0, QSize(600, 420))
    img1 = doc.render(1, QSize(600, 420))
    assert _count_non_white_pixels(img0) > 100
    assert _count_non_white_pixels(img1) > 100
    doc.close()
    assert qt_warnings == []


def test_page_setup_and_print_preview_dialogs(qapp, tmp_path: Path, qt_warnings) -> None:
    bridge = WorkbookBridge()
    for r in range(45):
        bridge.set_cell_input(r, 0, f"Item {r}")
        bridge.set_cell_input(r, 1, str((r + 1) * 5))

    dlg = PageSetupDialog(bridge)
    idx_land = dlg.orientation_combo.findData("landscape")
    assert idx_land >= 0
    dlg.orientation_combo.setCurrentIndex(idx_land)
    idx_a4 = dlg.paper_size_combo.findData("a4")
    assert idx_a4 >= 0
    dlg.paper_size_combo.setCurrentIndex(idx_a4)
    dlg.fit_to_radio.setChecked(True)
    dlg.fit_width_spin.setValue(1)
    dlg.fit_height_spin.setValue(2)
    dlg.margin_top_spin.setValue(1.0)
    dlg.odd_header_center_edit.setText("Page &P of &N")
    dlg.print_area_edit.setText("A1:B45")
    dlg.print_rows_edit.setText("$1:$1")
    dlg.print_gridlines_chk.setChecked(True)
    dlg.accept()

    ps = bridge.get_page_setup()
    assert ps["orientation"] == "landscape"
    assert ps["paper_size"] == "a4"
    assert ps["fit_to_page"] is True
    assert ps["fit_to_width"] == 1
    assert ps["fit_to_height"] == 2
    assert abs(ps["margins"]["top"] - 1.0) < 1e-6
    assert ps["options"]["gridlines"] is True
    assert "&P" in ps["header_footer"]["odd_header"]
    assert bridge.get_print_area() == [(0, 0, 44, 1)]
    assert bridge.get_print_titles()["row_range"] == (0, 0)

    preview = PrintPreviewDialog(bridge)
    assert preview.total_pages() >= 1
    assert preview.current_page() == 1
    preview.set_zoom_percent(125)
    assert preview.zoom_percent() == 125
    pdf_out = tmp_path / "preview_export.pdf"
    exported_pages = preview.export_pdf(pdf_out)
    assert exported_pages >= 1
    assert pdf_out.is_file() and pdf_out.read_bytes()[:5] == b"%PDF-"
    preview.close()
    assert qt_warnings == []


def test_protect_dialogs_and_format_cells_protection_tab(qapp, tmp_path: Path, qt_warnings) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "=10+20")
    bridge.set_cell_input(0, 1, "Editable")
    bridge.apply_style_range(0, 0, 0, 0, {"font": {"bold": True}})

    fc = FormatCellsDialog(bridge, row=0, col=0, ranges=[(0, 0, 0, 0)])
    tab_names = [fc.tabs.tabText(i) for i in range(fc.tabs.count())]
    assert "Protection" in tab_names
    fc.locked_chk.setChecked(False)
    fc.hidden_chk.setChecked(True)
    assert fc.apply_to_bridge() is True
    assert bridge.get_cell_protection(0, 0) == {"locked": False, "hidden": True}
    assert bridge.get_cell_style(0, 0)["font"]["bold"] is True

    # Define Allow Edit Ranges and cell lock flags before protecting the sheet
    aer_dlg = AllowEditRangesDialog(bridge)
    aer_dlg.set_ranges([{"title": "UnlockedInput", "sqref": [(2, 0, 3, 1)]}])
    aer_dlg.accept()
    assert len(bridge.get_protected_ranges()) == 1

    # Re-lock A1 and protect sheet via ProtectSheetDialog
    bridge.set_cell_protection(0, 0, 0, 0, locked=True, hidden=True)
    bridge.set_cell_protection(0, 1, 0, 1, locked=False, hidden=False)
    ps_dlg = ProtectSheetDialog(bridge)
    ps_dlg.password_edit.setText("pw123")
    ps_dlg.confirm_edit.setText("pw123")
    ps_dlg.permission_checks["allow_sort"].setChecked(True)
    ps_dlg.accept()
    status = bridge.get_protection_status()
    assert status["sheet_protected"] is True
    assert status["sheet_protection"]["allow_sort"] is True
    assert bridge.is_cell_editable(0, 0) is False
    assert bridge.is_cell_editable(0, 1) is True
    assert bridge.is_cell_editable(2, 0) is True
    assert bridge.is_cell_formula_hidden(0, 0) is True

    pw_dlg = ProtectWorkbookDialog(bridge)
    pw_dlg.lock_structure_chk.setChecked(True)
    pw_dlg.password_edit.setText("wb123")
    pw_dlg.confirm_edit.setText("wb123")
    pw_dlg.accept()
    assert bridge.get_protection_status()["workbook_protection"]["lock_structure"] is True

    enc_dlg = EncryptWorkbookDialog(bridge)
    enc_dlg.password_edit.setText("enc99")
    enc_dlg.confirm_edit.setText("enc99")
    enc_dlg.accept()
    assert bridge.has_encryption_password is True
    enc_path = tmp_path / "encrypted_ui.xlsx"
    bridge.save_file(enc_path)
    assert core.is_offcrypto_ole2(enc_path.read_bytes()) is True

    prompt = PasswordPromptDialog("Enter Password")
    prompt.password_edit.setText("enc99")
    assert prompt.password() == "enc99"
    assert qt_warnings == []


def test_status_bar_view_modes_page_break_preview_and_protection_ui(qapp, qt_warnings) -> None:
    win = ExcelMainWindow()
    win.resize(1100, 760)
    win.show()
    for r in range(60):
        win.bridge.set_cell_input(r, 0, f"Data {r}")
    win.bridge.set_cell_input(0, 1, "=123*2")
    win.bridge.set_cell_protection(0, 1, 0, 1, locked=True, hidden=True)
    win.bridge.set_cell_protection(1, 1, 1, 1, locked=False, hidden=False)
    qapp.processEvents()

    # StatusBar View Mode buttons bidirectional sync
    win.status_bar.view_buttons["page_break_preview"].click()
    qapp.processEvents()
    assert win.bridge.get_view_mode() == "page_break_preview"
    win.bridge.set_manual_page_break("row", 12, enabled=True)
    win.bridge.set_manual_page_break("col", 2, enabled=True)
    qapp.processEvents()

    img = QImage(win.grid_canvas.size(), QImage.Format.Format_ARGB32_Premultiplied)
    win.grid_canvas.render(img)
    assert _count_non_white_pixels(img) > 100

    # Drag manual horizontal page break cleanly from row 12 to row 15
    y12 = win.grid_canvas._row_y_for_break_drag(12)
    y15 = win.grid_canvas._row_y_for_break_drag(15)
    assert y12 is not None and y15 is not None
    x_probe = win.grid_canvas._row_header_width() + 40
    from PySide6.QtTest import QTest

    QTest.mousePress(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        QPointF(x_probe, y12).toPoint(),
    )
    QTest.mouseMove(win.grid_canvas, QPointF(x_probe, y15).toPoint())
    QTest.mouseRelease(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        QPointF(x_probe, y15).toPoint(),
    )
    qapp.processEvents()
    breaks = win.bridge.get_page_breaks()
    assert 15 in breaks["manual_rows"]
    assert 12 not in breaks["manual_rows"]

    # Page Layout view mode renders cleanly
    win.status_bar.view_buttons["page_layout"].click()
    qapp.processEvents()
    assert win.bridge.get_view_mode() == "page_layout"
    win.grid_canvas.render(img)

    # Protected sheet: locked cell hides formula bar formula & blocks edit cleanly
    win.bridge.protect_sheet(password="lock1")
    win.grid_canvas.jump_to_a1("B1")
    qapp.processEvents()
    assert win.formula_bar.fx_input.toPlainText() == ""
    win.grid_canvas.start_inline_edit()
    assert win.grid_canvas._editing_active is False
    assert "protected" in win.status_bar.notice_text().lower()

    # Unlocked B2 remains editable
    win.grid_canvas.jump_to_a1("B2")
    qapp.processEvents()
    win.grid_canvas.commit_edit("UnlockedOK")
    assert win.bridge.get_cell_display(1, 1) == "UnlockedOK"
    win.close()
    assert qt_warnings == []


def test_ribbon_page_layout_protect_and_backstage_open_print(
    qapp, tmp_path: Path, qt_warnings
) -> None:
    win = ExcelMainWindow()
    win.resize(1100, 760)
    win.show()
    qapp.processEvents()

    # Ensure Page Layout & Protect ribbon commands exist and are wired (no silent notice)
    for cid in (
        "layout.margins",
        "layout.orientation",
        "layout.size",
        "layout.print_area",
        "layout.breaks",
        "layout.print_titles",
        "layout.gridlines_print",
        "layout.headings_print",
        "review.protect_sheet",
        "review.protect_workbook",
        "review.allow_edit_ranges",
    ):
        assert cid in win.ribbon._command_buttons, f"Missing ribbon button {cid}"

    win.ribbon.trigger_command("layout.orientation")
    assert win.bridge.get_page_setup()["orientation"] == "landscape"
    win.ribbon.trigger_command("layout.gridlines_print")
    assert win.bridge.get_page_setup()["options"]["gridlines"] is True

    # Open encrypted workbook via Backstage/MainWindow password prompt hook
    enc_src = WorkbookBridge()
    enc_src.set_cell_input(0, 0, "SecretCell")
    enc_path = tmp_path / "open_enc.xlsx"
    enc_src.save_file(enc_path, password="p7pw")

    win.set_password_prompt_handler(lambda _title, _msg: "p7pw")
    win.open_file(enc_path)
    assert win.bridge.get_cell_display(0, 0) == "SecretCell"

    # Backstage Print page has live preview + PDF export
    win.open_backstage("Print")
    qapp.processEvents()
    assert hasattr(win.backstage, "print_preview_widget")
    out_pdf = tmp_path / "backstage_out.pdf"
    pages = win.backstage.export_print_pdf(out_pdf)
    assert pages >= 1
    assert out_pdf.read_bytes()[:5] == b"%PDF-"
    win.close()
    assert qt_warnings == []


def test_phase7_sparkline_drawings_comments_and_hf_sequence_rendering(qapp, tmp_path, qt_warnings):
    # 1) Sparkline inside horizontally + vertically centered sheet renders inside centered D1 cell
    wb_sp = WorkbookBridge()
    wb_sp.set_cell_input(0, 0, "10")
    wb_sp.set_cell_input(0, 1, "35")
    wb_sp.set_cell_input(0, 2, "20")
    wb_sp.create_sparkline_group("A1:C1", "D1")
    wb_sp.set_print_area("A1:D1")
    wb_sp.set_page_setup({"options": {"horizontal_centered": True, "vertical_centered": True}})
    img_sp = render_print_page_image(wb_sp, "Sheet1", 1, width_px=500)
    assert _count_non_white_pixels(img_sp) >= 10
    # Top-left margin corner (before centering) must stay white; middle region has the centered sparkline
    top_left_nonwhite = sum(
        1
        for y in range(60, 120)
        for x in range(40, 120)
        if (img_sp.pixelColor(x, y).rgb() & 0x00FFFFFF) != 0x00FFFFFF
    )
    mid_nonwhite = sum(
        1
        for y in range(260, 390)
        for x in range(180, 380)
        if (img_sp.pixelColor(x, y).rgb() & 0x00FFFFFF) != 0x00FFFFFF
    )
    assert top_left_nonwhite == 0
    assert mid_nonwhite >= 10

    # 2) Repeat rows + multi-page drawing anchored below repeat header + red font_rgb shape on Page 2
    wb_dr = WorkbookBridge()
    wb_dr.set_cell_input(0, 0, "Hdr")
    wb_dr.set_cell_input(0, 2, "ColC")
    for r in range(1, 55):
        wb_dr.set_cell_input(r, 0, f"Row{r}")
    wb_dr.set_print_titles(row_range=(0, 0))
    wb_dr.set_page_setup({
        "scale": 100,
        "header_footer": {
            "different_first": True,
            "different_odd_even": True,
            "first_header": "&CFIRST_&P",
            "odd_header": "&CODD_&P",
            "even_header": "&CEVEN_&P",
            "first_page_number": 2,
        },
        "print_comments": "at_end",
    })
    wb_dr.set_comment(1, 0, "Check variance note", author="Auditor")
    pag = wb_dr.compute_print_pages()
    p2_start = pag["pages"][1]["row_range"][0]
    _ox, p2_y = wb_dr.sheet_scroll_offset(0, p2_start)
    wb_dr.add_shape(
        "rect",
        "PAGE2_SHAPE",
        x=20.0,
        y=p2_y + 24.0,
        width=160.0,
        height=70.0,
        style={"stroke_rgb": 0x00CC0000, "font_rgb": 0x00CC0000},
    )

    # Render Page 2 via PDF document as well (renders both vector stroke & font_rgb text glyphs)
    pdf_end = tmp_path / "comments_end.pdf"
    total_end_pages = export_workbook_pdf(wb_dr, pdf_end)
    assert total_end_pages == len(pag["pages"]) + 1
    doc = QPdfDocument(None)
    assert doc.load(str(pdf_end)) == QPdfDocument.Error.None_
    assert doc.pageCount() == total_end_pages
    img_p2 = doc.render(1, QSize(500, 650))
    doc.close()
    red_pixels = sum(
        1
        for y in range(0, img_p2.height())
        for x in range(0, img_p2.width())
        if (img_p2.pixelColor(x, y).red() > 160 and img_p2.pixelColor(x, y).green() < 90 and img_p2.pixelColor(x, y).blue() < 90)
    )
    assert red_pixels > 40

    # HF first/even sequence check (seq=1 uses first_header even though first_page_number=2; seq=2 uses even_header even though page=3)
    hf1 = wb_dr.format_header_footer(2, len(pag["pages"]), page_sequence=1)
    hf2 = wb_dr.format_header_footer(3, len(pag["pages"]), page_sequence=2)
    assert hf1["header"]["center"] == "FIRST_2"
    assert hf2["header"]["center"] == "EVEN_3"

    # in_place comments draw marker/box without changing grid page count
    wb_dr.set_page_setup({"print_comments": "in_place"})
    pdf_in_place = tmp_path / "comments_inplace.pdf"
    assert export_workbook_pdf(wb_dr, pdf_in_place) == len(pag["pages"])
    assert qt_warnings == []


def test_phase7_page_setup_parsing_and_allow_edit_password_preservation(qapp, monkeypatch, qt_warnings):
    monkeypatch.setattr(
        QMessageBox,
        "warning",
        lambda *_a: QMessageBox.StandardButton.Ok,
    )

    assert parse_hf_three_sections("Title&RRight") == ("", "Title", "Right")

    wb = WorkbookBridge()
    dlg = PageSetupDialog(wb)
    dlg.first_page_edit.setText("notanumber")
    assert dlg.apply_to_bridge() is False
    dlg.first_page_edit.setText("-3")
    assert dlg.apply_to_bridge() is False

    dlg.first_page_edit.setText("")
    dlg.print_rows_edit.setText("0")
    assert dlg.apply_to_bridge() is False
    dlg.close()

    # AllowEditRanges preserves password when title/sqref modified with blank password input
    wb.set_protected_ranges([{"title": "Budget", "sqref": "A1:B2", "password": "pw1"}])
    aer = AllowEditRangesDialog(wb)
    aer._items[0]["title"] = "BudgetUpdated"
    aer.accept()
    wb.protect_sheet()
    with pytest.raises(ValueError):
        wb.unlock_protected_range("BudgetUpdated", "wrong")
    wb.unlock_protected_range("BudgetUpdated", "pw1")
    wb.set_cell_input(0, 0, "UnlockedByPreservedPw")
    assert wb.get_cell_display(0, 0) == "UnlockedByPreservedPw"

    # ProtectSheetDialog protect_contents=False + objects=True -> sheet_protection_active=True, sheet_protected=False
    wb2 = WorkbookBridge()
    pd = ProtectSheetDialog(wb2)
    pd.protect_contents_chk.setChecked(False)
    pd.protect_objects_chk.setChecked(True)
    pd.accept()
    st2 = wb2.get_protection_status()
    assert st2["sheet_protected"] is False
    assert st2["sheet_protection_active"] is True
    assert qt_warnings == []


def test_phase7_protection_ui_formula_hiding_selection_and_safe_slots(qapp, monkeypatch, qt_warnings):
    monkeypatch.setattr(
        QMessageBox,
        "warning",
        lambda *_a: QMessageBox.StandardButton.Ok,
    )
    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 0, "UnlockedCell")
    win.bridge.apply_style_range(0, 0, 0, 0, {"protection": {"locked": False}})
    win.bridge.set_cell_input(0, 1, "=10+5")
    win.bridge.apply_style_range(0, 1, 0, 1, {"protection": {"locked": True, "hidden": True}})

    # EvaluateFormulaDialog masks hidden formula on protected sheet
    win.bridge.protect_sheet(objects=True, scenarios=True, allow_select_locked_cells=True)
    assert win.bridge.is_cell_formula_hidden(0, 1) is True
    ev_dlg = EvaluateFormulaDialog(win.bridge, sheet="Sheet1", row=0, col=1)
    assert "hidden" in ev_dlg.status_label.text().lower()
    assert ev_dlg.evaluate_btn.isEnabled() is False
    assert ev_dlg.current_formula() == ""
    ev_dlg.close()

    # Show formulas + paint does not error and masks B1
    win.grid_canvas.set_show_formulas(True)
    win.grid_canvas.repaint()
    qapp.processEvents()

    # Re-protect via MainWindow toggle (unprotect first, then protect with objects=True, contents=False)
    win.open_protect_sheet_dialog()
    assert win.bridge.get_protection_status()["sheet_protected"] is False
    win.bridge.protect_sheet(protect_contents=False, objects=True)
    win.open_protect_sheet_dialog()
    assert win.bridge.get_protection_status()["sheet_protection_active"] is False

    # Now protect with allow_select_locked_cells=False
    win.bridge.set_selection((0, 0), [(0, 0, 0, 0)])
    win.bridge.protect_sheet(allow_select_locked_cells=False, allow_select_unlocked_cells=True)
    win.bridge.set_selection((0, 1), [(0, 1, 0, 1)])
    assert win.bridge.active_cell() == (0, 0)
    # Mouse click on locked cell B1 (0, 1) must be blocked by GridCanvas too
    bx = float(win.grid_canvas._row_header_width()) + float(win.bridge.get_col_width(0)) + 10.0
    by = float(win.grid_canvas._col_header_height()) + 6.0
    notices: list[str] = []
    win.grid_canvas.status_notice.connect(notices.append)
    ev = QMouseEvent(
        QEvent.Type.MouseButtonPress,
        QPointF(bx, by),
        QPointF(bx, by),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    win.grid_canvas.mousePressEvent(ev)
    assert win.bridge.active_cell() == (0, 0)
    assert any("restricted" in m.lower() for m in notices)
    # Arrow right from unlocked (0,0) must not move into locked (0,1)
    win.grid_canvas._move_cursor(0, 1, extend=False, ctrl=False)
    assert win.bridge.active_cell() == (0, 0)

    # Now protect structure & sheet and verify no UI slot throws unhandled ValueError
    win.bridge.unprotect_sheet()
    win.bridge.protect_workbook(lock_structure=True)
    win.bridge.protect_sheet()
    assert win.sheet_tabs.add_sheet("BlockedSheet") == ""
    win.grid_canvas._on_editor_commit("BlockedEdit", 1, 0)
    win.grid_canvas._clear_selection_cells()
    for cid in (
        "layout.orientation",
        "layout.margins",
        "layout.size",
        "layout.print_area",
        "layout.breaks",
        "layout.gridlines_print",
        "layout.headings_print",
    ):
        win.ribbon.trigger_command(cid)
    win._cmd_merge_and_center()
    win._cmd_autofit_col()
    win._cmd_freeze_panes()
    win._cmd_autosum()
    fr = FindReplaceDialog(win.bridge)
    fr.find_input.setText("UnlockedCell")
    fr.replace_input.setText("NewVal")
    assert fr.replace_one() is False
    assert fr.replace_all() == 0
    fr.close()

    win.close()
    assert qt_warnings == []


def test_phase7_fix_round2_undo_hotkey_selection_find_hidden_and_preview_comments(
    qapp, monkeypatch, qt_warnings
):
    monkeypatch.setattr(QMessageBox, "warning", lambda *_a: QMessageBox.StandardButton.Ok)

    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    # 1) Ctrl+Z / Ctrl+Y / toolbar undo/redo handle ValueError cleanly without crashing or corrupting cursor
    win.bridge.set_cell_input(0, 0, "123")
    win.bridge.apply_style_range(0, 0, 0, 0, {"protection": {"locked": False}})
    win.bridge.set_cell_input(0, 1, "=10+32")
    win.bridge.apply_style_range(0, 1, 0, 1, {"protection": {"locked": True, "hidden": True}})
    win.bridge.set_cell_input(0, 2, "Keep")
    win.bridge.protect_sheet(allow_select_locked_cells=False, allow_select_unlocked_cells=True)

    notices: list[str] = []
    win.grid_canvas.status_notice.connect(notices.append)
    # Test real InvalidUndoGroup ValueError handling on Ctrl+Z / _cmd_undo / _cmd_redo
    saved_cursor = win.bridge._undo_cursor
    win.bridge._wb.begin_undo_group("active")
    win._cmd_undo()
    win._cmd_redo()
    win.grid_canvas.keyPressEvent(
        QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    )
    win.grid_canvas.keyPressEvent(
        QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_Y, Qt.KeyboardModifier.ControlModifier)
    )
    win.bridge._wb.cancel_undo_group()
    assert win.bridge._undo_cursor == saved_cursor
    assert win.bridge.get_cell_display(0, 2) == "Keep"
    assert len(notices) >= 2, "Protected/invalid undo/redo via Ctrl+Z/Ctrl+Y should emit status notice"

    # 2) Tall range selection & allow_select_unlocked_cells=False enforcement
    win.bridge.set_selection((0, 0), [(0, 0, 0, 0)])
    # A1 is unlocked, A1000 is locked -> tall range (0..1000) must be rejected cleanly
    win.bridge.set_selection((0, 0), [(0, 0, 1000, 0)])
    assert win.bridge.selection_range() == (0, 0, 0, 0)
    # Invert policy: only locked cells selectable
    win.bridge.unprotect_sheet()
    win.bridge.protect_sheet(allow_select_locked_cells=True, allow_select_unlocked_cells=False)
    win.bridge.set_selection((0, 1), [(0, 1, 0, 1)])
    win.bridge.set_selection((0, 1), [(0, 0, 1000, 1)])  # includes unlocked A1!
    assert win.bridge.selection_range() == (0, 1, 0, 1)
    win.bridge.set_selection((0, 1), [(0, 1, 1000, 1)])  # all locked -> allowed!
    assert win.bridge.selection_range() == (0, 1, 1000, 1)

    # 3) FindReplaceDialog redacts hidden formula in results table and blocks Formulas search
    fr = FindReplaceDialog(win.bridge)
    fr.look_in_combo.setCurrentIndex(fr.look_in_combo.findData("values"))
    fr.find_input.setText("42")
    fr.find_all()
    assert fr.results_table.rowCount() == 1
    assert fr.results_table.item(0, 2).text() == "42"
    assert fr.results_table.item(0, 3).text() == ""
    fr.look_in_combo.setCurrentIndex(fr.look_in_combo.findData("formulas"))
    fr.find_input.setText("32")
    fr.find_all()
    assert fr.results_table.rowCount() == 0
    fr.close()

    # 4) PrintPreviewDialog includes print_comments="at_end" page in page count & rendering
    win.bridge.unprotect_sheet()
    win.bridge.set_comment(0, 0, "Preview note check", author="QA")
    win.bridge.set_page_setup({"print_comments": "at_end"})
    grid_count = len(win.bridge.compute_print_pages()["pages"])
    preview = PrintPreviewDialog(win.bridge)
    assert preview.preview_widget._total_pages == grid_count + 1
    preview.preview_widget.set_current_page(preview.preview_widget._total_pages)
    assert f"of {grid_count + 1}" in preview.preview_widget.page_status_label.text()
    img_last = render_print_page_image(win.bridge, "Sheet1", preview.preview_widget._total_pages, width_px=400)
    assert img_last.width() == 400
    preview.close()

    win.close()
    assert qt_warnings == []
