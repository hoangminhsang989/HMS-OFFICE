"""Phase 9C interactive command, structural insert/delete, z-order, and comment-search parity tests."""

from __future__ import annotations

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QImage, QKeyEvent
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.spec_loader import SpecLoader
from hms_excel.ui.dialogs import FindReplaceDialog
from hms_excel.ui.theme import EXCEL_GREEN


def test_every_ribbon_and_qat_command_has_live_handler(qapp) -> None:
    """All 140 Ribbon buttons across 12 tabs + QAT actions must map cleanly in _command_handlers."""
    spec = SpecLoader.load()
    win = ExcelMainWindow(spec=spec)
    handlers = win._command_handlers
    missing_tabs = [
        (tab.id, cmd.id, cmd.label, cmd.action)
        for tab in (*spec.ribbon_tabs, *spec.contextual_tabs)
        for grp in tab.groups
        for cmd in grp.commands
        if cmd.action not in handlers
    ]
    missing_qat = [
        (cmd.id, cmd.action)
        for cmd in spec.qat_commands
        if cmd.action not in handlers
    ]
    assert missing_tabs == []
    assert missing_qat == []
    win.close()


def test_insert_function_dialog_fx_button_and_cell_styles_presets(qapp) -> None:
    """fx button / formulas.insert_dialog builds formulas, and Cell Styles presets apply + undo."""
    win = ExcelMainWindow()
    win.bridge.set_cell_input(0, 0, "10")
    win.bridge.set_cell_input(1, 0, "20")
    win.bridge.set_selection((2, 0))

    # Clicking FormulaBar fx button emits insert_function_requested -> opens InsertFunctionDialog
    win.formula_bar.fx_btn.click()
    qapp.processEvents()
    dlg = win._insert_fn_dialog
    assert dlg is not None and dlg.isVisible()

    dlg.search_edit.setText("SUM")
    qapp.processEvents()
    dlg._select_function_by_name("SUM")
    qapp.processEvents()
    assert dlg.signature_label.y() >= dlg.function_list.y() + dlg.function_list.height()
    assert len(dlg._arg_edits) >= 1
    assert all(e.height() >= 20 for e in dlg._arg_edits)
    dlg._arg_edits[0].setText("A1:A2")
    assert dlg.built_formula() == "=SUM(A1:A2)"
    dlg.ok_btn.click()
    qapp.processEvents()

    assert win.bridge.get_cell_raw(2, 0) == "=SUM(A1:A2)"
    assert win.bridge.get_cell_display(2, 0) == "30"

    # Cell Styles menu & preset application
    win.execute_command("style.cell_styles")
    assert win._cell_styles_menu is not None
    assert any(a.text() == "Good" for a in win._cell_styles_menu.actions())
    win.apply_cell_style_preset("Good")
    st = win.bridge.get_cell_style(2, 0)
    assert st["fill"]["fg_rgb"] == 0xC6EFCE
    assert st["font"]["color_rgb"] == 0x006100

    assert win.bridge.undo() is True
    assert win.bridge.get_cell_style(2, 0)["fill"]["fg_rgb"] is None
    win._cell_styles_menu.close()
    win.close()


def test_structural_insert_delete_rows_cols_and_cells_menus(qapp) -> None:
    """Home -> Cells -> Insert/Delete + row/col shifts update formulas, comments & Undo cleanly."""
    win = ExcelMainWindow()
    b = win.bridge
    b.set_cell_input(0, 0, "10")
    b.set_cell_input(2, 0, "20")
    b.set_cell_input(3, 0, "30")
    b.set_cell_input(0, 2, "=SUM(A3:A4)")
    b.set_comment(2, 0, "Row 3 note")

    # Home -> Cells -> Insert / Delete popup menus stay non-blocking and populated
    win.execute_command("cells.insert")
    assert win._cells_insert_menu is not None
    assert [a.text() for a in win._cells_insert_menu.actions() if a.text()] == [
        "Chèn ô…",
        "Chèn hàng trang tính",
        "Chèn cột trang tính",
        "Chèn trang tính",
    ]
    win._cells_insert_menu.close()

    win.execute_command("cells.delete")
    assert win._cells_delete_menu is not None
    assert [a.text() for a in win._cells_delete_menu.actions() if a.text()] == [
        "Xóa ô…",
        "Xóa hàng trang tính",
        "Xóa cột trang tính",
        "Xóa trang tính",
    ]
    win._cells_delete_menu.close()

    # Insert 1 row at row index 2 -> shifts A3:A4 to A4:A5 and updates C1 formula above
    b.set_selection((2, 0))
    win.execute_command("cells.insert_rows")
    assert b.get_cell_raw(0, 2) == "=SUM(A4:A5)"
    assert b.get_cell_display(0, 2) == "50"
    assert b.get_cell_comment(3, 0) == "Row 3 note"

    # Undo restores exact coordinates & formula
    assert b.undo() is True
    assert b.get_cell_raw(0, 2) == "=SUM(A3:A4)"
    assert b.get_cell_comment(2, 0) == "Row 3 note"

    # Insert column at col C (index 2) shifts C1 formula -> D1 and formula refs >= C
    b.set_cell_input(1, 0, "=C1+A3")
    b.set_selection((0, 2))
    win.execute_command("cells.insert_cols")
    assert b.get_cell_raw(1, 0) == "=D1+A3"
    assert b.get_cell_display(1, 0) == "70"

    # Delete column C shifts D1 back to C1 cleanly
    b.set_selection((0, 2))
    win.execute_command("cells.delete_cols")
    assert b.get_cell_raw(1, 0) == "=C1+A3"
    assert b.get_cell_display(1, 0) == "70"
    win.close()


def test_grid_context_menus_escape_deselect_contextual_tab_and_pbr_zorder(qapp) -> None:
    """Grid context menus, Escape on float selection, contextual tab select_tab, and Page Break z-order."""
    win = ExcelMainWindow()
    win.resize(1100, 720)
    b = win.bridge
    b.set_cell_input(0, 0, "Category")
    b.set_cell_input(0, 1, "Val")
    b.set_cell_input(1, 0, "A")
    b.set_cell_input(1, 1, "10")
    b.set_cell_input(2, 0, "B")
    b.set_cell_input(2, 1, "20")
    b.set_comment(1, 0, "Findable note here")

    # 1. Right-click cell & row/col header context menus
    cell_menu = win.grid_canvas.build_context_menu_for_hit("cell", 1, 0)
    assert cell_menu is not None
    cell_labels = [a.text() for a in cell_menu.actions() if a.text()]
    assert {"Cut", "Copy", "Paste", "Edit Comment...", "Format Cells..."} <= set(cell_labels)

    row_menu = win.grid_canvas.build_context_menu_for_hit("row_header", 2, 0)
    assert row_menu is not None
    row_labels = [a.text() for a in row_menu.actions() if a.text()]
    assert {"Insert Row(s)", "Delete Row(s)", "Row Height...", "Hide", "Unhide"} <= set(row_labels)
    # Triggering "Insert Row(s)" from the row header context menu shifts row 2 -> 3
    next(a for a in row_menu.actions() if a.text() == "Insert Row(s)").trigger()
    assert b.get_cell_display(3, 0) == "B"
    assert b.undo() is True
    assert b.get_cell_display(2, 0) == "B"

    col_menu = win.grid_canvas.build_context_menu_for_hit("col_header", 0, 1)
    assert col_menu is not None
    col_labels = [a.text() for a in col_menu.actions() if a.text()]
    assert {"Insert Column(s)", "Delete Column(s)", "Column Width...", "Hide", "Unhide"} <= set(col_labels)

    # 2. Select contextual tab cleanly when visible + Escape clears selected floating chart
    ch = b.create_chart_from_selection(
        0, 0, 2, 1, chart_type="column_clustered", x=80.0, y=40.0, width=320.0, height=220.0
    )
    did = int(ch.get("drawing_id") or b.list_drawings()[0]["id"])
    win.grid_canvas.select_drawing(did)
    assert win.ribbon.is_contextual_tab_visible("TabChartDesign")
    win.ribbon.select_tab("Chart Design")
    assert win.ribbon.current_tab() == "Thiết kế Biểu đồ"

    esc_ev = QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_Escape, Qt.KeyboardModifier.NoModifier)
    QApplication.sendEvent(win.grid_canvas, esc_ev)
    assert win.grid_canvas.selected_drawing_id() is None

    # 3. Find in Comments returns real comment matches instead of stale "not yet supported"
    fr = FindReplaceDialog(b, grid_canvas=win.grid_canvas, initial_tab="find")
    cidx = fr.look_in_combo.findData("comments")
    fr.look_in_combo.setCurrentIndex(cidx)
    fr.find_input.setText("*note*")
    matches = fr.find_all()
    assert len(matches) == 1
    assert matches[0][1] == 1 and matches[0][2] == 0

    # 4. Page Break Preview watermark renders UNDER opaque chart card background (white #FFFFFF)
    b.set_view_mode("page_break_preview")
    win.grid_canvas.resize(900, 600)
    img = QImage(win.grid_canvas.size(), QImage.Format.Format_ARGB32)
    win.grid_canvas.render(img)
    # Sample interior top-left margin inside chart card at (100, 50) — chart bg must remain pure white
    cx = win.grid_canvas._row_header_width() + 92
    cy = win.grid_canvas._col_header_height() + 48
    px = img.pixelColor(cx, cy)
    assert (px.red(), px.green(), px.blue()) == (255, 255, 255)
    win.close()


def test_phase9c_review_fixes_units_dialogs_menus_and_structural_parity(qapp) -> None:
    """Verify #1,#2,#7,#8,#9,#13,#14: unit conversions, target pinning, menus, nested args & comments."""
    win = ExcelMainWindow()
    win.resize(1100, 720)
    b = win.bridge

    # #7: Row Height (pt <-> px) & Col Width (chars <-> px) conversions + AutoFit > 255px precision
    b.set_row_height(0, 40.0)  # 40 px == 30.00 pt
    dlg_rh = win._cmd_row_height_dialog()
    assert abs(dlg_rh.doubleValue() - 30.0) < 0.05
    dlg_rh.setDoubleValue(24.0)
    dlg_rh.accept()
    qapp.processEvents()
    assert abs(b.get_row_height(0) - 32.0) < 0.1

    b.set_col_width(0, 400.0)  # wide AutoFit px == 56.43 chars (< 255 chars!)
    dlg_cw = win._cmd_col_width_dialog()
    assert abs(dlg_cw.doubleValue() - ((400.0 - 5.0) / 7.0)) < 0.05
    dlg_cw.setDoubleValue(20.0)
    dlg_cw.accept()
    qapp.processEvents()
    assert abs(b.get_col_width(0) - 145.0) < 0.1

    # #7: Multi-range selection applies bottom-up/multi-span uniformly (insert rows & hide cols)
    b.set_cell_input(1, 0, "R2")
    b.set_cell_input(5, 0, "R6")
    b.set_selection((1, 0), [(1, 0, 1, 0), (5, 0, 5, 0)])
    win.execute_command("cells.insert_rows")
    assert b.get_cell_display(2, 0) == "R2"
    assert b.get_cell_display(7, 0) == "R6"
    assert b.undo() is True
    assert b.get_cell_display(5, 0) == "R6"

    # #8: InsertFunctionDialog captures launch target cell & sheet + doesn't commit cancelled inline text
    b.set_selection((3, 1))
    win.grid_canvas.start_inline_edit("draft", mode="enter")
    fn_dlg = win.open_insert_function_dialog()
    assert not win.grid_canvas.is_editing()
    assert b.get_cell_raw(3, 1) == ""
    # Move active cell & sheet AFTER opening non-modal dialog
    b.add_sheet("Second")
    b.set_selection((0, 0))
    fn_dlg._select_function_by_name("SUM")
    qapp.processEvents()
    fn_dlg._arg_edits[0].setText("10")
    fn_dlg.ok_btn.click()
    qapp.processEvents()
    assert b.get_cell_raw(3, 1, sheet="Sheet1") == "=SUM(10)"
    assert b.get_cell_raw(0, 0, sheet="Second") == ""
    b.set_active_sheet("Sheet1")

    # #13: Quote/paren-aware arg splitting & >6 args support
    nest_dlg = win.open_insert_function_dialog()
    nest_dlg._preselect_from_formula('=IF(SUM(A1,B1)>10, "a,b", MIN(C1,D1))')
    assert len(nest_dlg._arg_edits) >= 3
    assert [e.text() for e in nest_dlg._arg_edits[:3]] == [
        "SUM(A1,B1)>10",
        '"a,b"',
        "MIN(C1,D1)",
    ]
    nest_dlg.reject()
    qapp.processEvents()
    # Dynamic growth / full param list past 6 args
    sum_dlg = win.open_insert_function_dialog()
    sum_dlg._preselect_from_formula("=SUM(1, 2, 3, 4, 5, 6, 7, 8)")
    assert len(sum_dlg._arg_edits) >= 8
    assert sum_dlg._arg_edits[7].text() == "8"
    assert sum_dlg.built_formula() == "=SUM(1, 2, 3, 4, 5, 6, 7, 8)"
    sum_dlg.reject()
    qapp.processEvents()

    # #9: Right-click cell inside multi-cell selection updates active cell & checks clicked cell comment,
    # and _show_context_menu uses WA_DeleteOnClose without blocking
    b.set_comment(2, 1, "B3 note")
    b.set_selection((2, 0), [(2, 0, 2, 2)])
    menu_b3 = win.grid_canvas.build_context_menu_for_hit("cell", 2, 1)
    assert menu_b3 is not None
    assert win.grid_canvas.active_cell() == (2, 1)
    assert "Edit Comment..." in [a.text() for a in menu_b3.actions() if a.text()]
    assert len(b.selection_ranges()) == 1 and b.selection_ranges()[0] == (2, 0, 2, 2)
    win.grid_canvas._show_context_menu(menu_b3, win.mapToGlobal(win.rect().center()))
    assert menu_b3.testAttribute(Qt.WidgetAttribute.WA_DeleteOnClose)
    menu_b3.close()
    qapp.processEvents()

    # #14b: Find & Replace switching to Replace with Comments updates status label + populates empty cell comment text
    b.set_comment(4, 3, "Only comment here")
    fr = FindReplaceDialog(b, grid_canvas=win.grid_canvas, initial_tab="find")
    fr.look_in_combo.setCurrentIndex(fr.look_in_combo.findData("comments"))
    fr._mark_look_in_touched(0)
    fr.find_input.setText("Only comment")
    matches = fr.find_all()
    assert any(m[1] == 4 and m[2] == 3 for m in matches)
    row_idx = next(i for i, m in enumerate(fr.results()) if m[1] == 4 and m[2] == 3)
    assert "[Comment] Only comment here" in fr.results_table.item(row_idx, 2).text()
    fr.set_mode("replace")
    assert "not supported" in fr.status_label.text().lower()

    # #14a: Page break drag line renders in badge overlay pass ABOVE opaque floating chart layer
    b.set_cell_input(0, 0, "A")
    b.set_cell_input(0, 1, "1")
    b.set_cell_input(1, 0, "B")
    b.set_cell_input(1, 1, "2")
    ch = b.create_chart_from_selection(
        0, 0, 1, 1, chart_type="column_clustered", x=80.0, y=20.0, width=320.0, height=220.0
    )
    assert ch is not None
    b.set_view_mode("page_break_preview")
    win.grid_canvas.resize(900, 600)
    win.grid_canvas._drag_mode = "drag_row_break"
    win.grid_canvas._drag_break_new_idx = 3
    yb = win.grid_canvas._row_y_for_break_drag(3)
    assert yb is not None
    img = QImage(win.grid_canvas.size(), QImage.Format.Format_ARGB32)
    win.grid_canvas.render(img)
    rh_w = win.grid_canvas._row_header_width()
    green_hits = [
        (img.pixelColor(x, y).red(), img.pixelColor(x, y).green(), img.pixelColor(x, y).blue())
        for x in range(rh_w + 140, rh_w + 170)
        for y in range(max(0, round(yb) - 1), min(img.height(), round(yb) + 2))
    ]
    assert QColor(EXCEL_GREEN).getRgb()[:3] in green_hits
    win.close()
