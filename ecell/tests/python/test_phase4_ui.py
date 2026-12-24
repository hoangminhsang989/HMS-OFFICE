from __future__ import annotations

import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt, qInstallMessageHandler
from PySide6.QtGui import QColor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.formula_bar import FormulaBar
from hms_excel_core import PyWorkbook


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, context, msg):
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


def test_pyworkbook_auditing_and_task3_guards():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "10")
    wb.set_cell_input("Sheet1", 1, 0, "20")
    wb.set_cell_input("Sheet1", 0, 1, "=SUM(A1:A2)*2")
    assert wb.trace_precedents("Sheet1", 0, 1) == [("Sheet1", 0, 0, 1, 0, False)]
    assert wb.trace_dependents("Sheet1", 0, 0) == [("Sheet1", 0, 1, 0, 1, False)]

    steps = wb.evaluate_formula_steps("Sheet1", 0, 1)
    assert len(steps) >= 3
    assert steps[-1][0] == "60"

    wb.set_cell_input("Sheet1", 2, 0, "=WORKDAY(1, 1e12)")
    wb.set_cell_input("Sheet1", 2, 1, "=MDETERM(MUNIT(257))")
    wb.set_cell_input("Sheet1", 2, 2, "=MINVERSE(MUNIT(257))")
    assert wb.get_cell_value("Sheet1", 2, 0) == "#NUM!"
    assert wb.get_cell_value("Sheet1", 2, 1) == "#NUM!"
    assert wb.get_cell_value("Sheet1", 2, 2) == "#NUM!"


def test_ribbon_formulas_tab_and_autocomplete_catalog(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # TabFormulas must expose Name Manager + Formula Auditing commands
    win.ribbon.select_tab("Formulas")
    for cmd_id in (
        "formulas.name_manager",
        "formulas.trace_precedents",
        "formulas.trace_dependents",
        "formulas.remove_arrows",
        "formulas.show_formulas",
        "formulas.evaluate_formula",
    ):
        btn = win.ribbon.command_button(cmd_id)
        assert btn is not None, f"Missing ribbon button {cmd_id}"
        assert not btn.icon().isNull()

    # FormulaBar autocomplete must include all 456 + 34 modern dynamic/lambda/text/ref functions
    modern = [
        "XLOOKUP", "XMATCH", "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE",
        "RANDARRAY", "LET", "LAMBDA", "ISOMITTED", "MAP", "REDUCE", "SCAN",
        "BYROW", "BYCOL", "MAKEARRAY", "CHOOSECOLS", "CHOOSEROWS", "TAKE",
        "DROP", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "VSTACK", "HSTACK",
        "EXPAND", "TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER", "INDIRECT", "OFFSET",
        "ADDRESS",
    ]
    for fn in modern:
        assert fn in win.formula_bar.autocomplete_suggestions(f"={fn[:3]}")

    default_bar = FormulaBar()
    for fn in modern:
        assert fn in default_bar.autocomplete_suggestions(f"={fn[:3]}")
    assert len(set(default_bar._function_names)) >= 482

    win.close()
    assert qt_warnings == []


def test_name_manager_ctrl_f3_live_recalc_validation_and_undo(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 0, "=100*TaxRate")

    # Ctrl+F3 must be ignored while Backstage is open
    win.ribbon.file_button.click()
    qapp.processEvents()
    QTest.keyClick(win.backstage, Qt.Key.Key_F3, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.name_manager_dialog() is None
    win.close_backstage()
    qapp.processEvents()

    # Open Name Manager via Ctrl+F3
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F3, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    dlg = win.name_manager_dialog()
    assert dlg is not None and dlg.isVisible()

    # Inline validation error (non-blocking) for invalid name
    dlg.new_btn.click()
    dlg.name_edit.setText("Bad Name")
    dlg.refers_to_edit.setText("=0.2")
    dlg.save_btn.click()
    qapp.processEvents()
    assert dlg.status_label.text() != ""
    assert win.bridge.list_defined_names() == []

    # Create TaxRate = =0.2 -> A1 recalculates to 20
    dlg.name_edit.setText("TaxRate")
    dlg.refers_to_edit.setText("=0.2")
    dlg.comment_edit.setText("Standard tax")
    dlg.save_btn.click()
    qapp.processEvents()

    assert ("TaxRate", None, "=0.2", "Standard tax") in win.bridge.list_defined_names()
    assert win.bridge.get_cell_value(0, 0) == 20.0
    assert dlg.names_table.rowCount() == 1

    # Edit TaxRate to =0.35 -> A1 recalculates to 35
    dlg.names_table.selectRow(0)
    dlg.edit_btn.click()
    dlg.refers_to_edit.setText("=0.35")
    dlg.save_btn.click()
    qapp.processEvents()
    assert win.bridge.get_cell_value(0, 0) == 35.0

    # Delete TaxRate -> A1 turns #NAME?
    dlg.names_table.selectRow(0)
    dlg.delete_btn.click()
    qapp.processEvents()
    assert win.bridge.list_defined_names() == []
    assert win.bridge.get_cell_value(0, 0) == "#NAME?"
    dlg.close()

    # Ctrl+Z undoes deletion -> TaxRate restored and A1 back to 35
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_value(0, 0) == 35.0

    win.close()
    assert qt_warnings == []


def test_evaluate_formula_dialog_steps_underline_and_step_in_out(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.set_range_inputs(
        [
            (0, 0, "=5*2"),       # A1 = 10
            (0, 1, "4"),          # B1 = 4
            (0, 2, "=A1+B1*3"),   # C1 = 22
        ]
    )
    win.grid_canvas.jump_to_a1("C1")
    win.ribbon.select_tab("Formulas")
    win.ribbon.command_button("formulas.evaluate_formula").click()
    qapp.processEvents()

    dlg = win.evaluate_formula_dialog()
    assert dlg is not None and dlg.isVisible()
    assert "<u>" in dlg.current_html()
    assert dlg.current_underlined_text() == "A1"

    # Step In into A1 (=5*2)
    assert dlg.step_in_btn.isEnabled()
    dlg.step_in_btn.click()
    qapp.processEvents()
    assert dlg.current_underlined_text() == "5*2"
    assert dlg.step_out_btn.isEnabled()
    dlg.step_out_btn.click()
    qapp.processEvents()
    assert dlg.current_underlined_text() == "A1"

    # Step through full C1 evaluation to final 22
    while dlg.evaluate_btn.isEnabled():
        dlg.evaluate_btn.click()
        qapp.processEvents()
    assert dlg.current_formula() == "22"
    assert not dlg.evaluate_btn.isEnabled()

    # Restart resets back to initial underlined A1
    dlg.restart_btn.click()
    qapp.processEvents()
    assert dlg.current_underlined_text() == "A1"
    assert dlg.evaluate_btn.isEnabled()

    dlg.close_btn.click()
    qapp.processEvents()
    assert not dlg.isVisible()

    win.close()
    assert qt_warnings == []


def test_show_formulas_ctrl_tilde_spill_border_and_auditing_arrows(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # 1. Spill border + Show Formulas + Auditing Arrows
    win.bridge.add_sheet("Other", switch=False)
    win.bridge.set_cell_input("Other", 0, 0, "5")
    win.bridge.set_cell_input(0, 0, "10")
    win.bridge.set_cell_input(0, 1, "0")
    win.bridge.set_cell_input(0, 2, "=A1*2+Other!A1")  # C1 = 25
    win.bridge.set_cell_input(1, 2, "=1/B1")            # C2 = #DIV/0!
    win.bridge.set_cell_input(2, 2, "=C2+1")            # C3 = #DIV/0! (depends on error cell C2)
    win.bridge.apply_style_range(0, 2, 0, 2, {"num_format": "$#,##0.00"})
    assert win.bridge.get_cell_display(0, 2) == "$25.00"

    # Toggle Show Formulas via Ctrl+` (Key_QuoteLeft) and Ctrl+~ (Key_AsciiTilde)
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_QuoteLeft, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.show_formulas is True
    assert win.grid_canvas.show_formulas() is True
    show_btn = win.ribbon.command_button("formulas.show_formulas")
    assert show_btn is not None and show_btn.isChecked() is True
    img_formulas = win.grid_canvas.grab().toImage()
    assert not img_formulas.isNull()

    # Verify C1 renders left-aligned raw formula pixels (text hits left quarter of C1)
    c1_rect = win.grid_canvas._cell_rect(0, 2)
    assert c1_rect is not None
    dpr_f = img_formulas.devicePixelRatio()
    left_dark = False
    for py in range(int(round((c1_rect.y() + 2) * dpr_f)), int(round((c1_rect.y() + c1_rect.height() - 2) * dpr_f))):
        for px in range(int(round((c1_rect.x() + 2) * dpr_f)), int(round((c1_rect.x() + 18) * dpr_f))):
            col = img_formulas.pixelColor(px, py)
            if col.red() < 120 and col.green() < 120 and col.blue() < 120:
                left_dark = True
                break
        if left_dark:
            break
    assert left_dark, "Expected left-aligned formula text in C1 during Show Formulas mode"

    # Toggle off via Ctrl+AsciiTilde and verify Ctrl+Shift+~ also toggles cleanly
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_AsciiTilde, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.show_formulas is False
    assert show_btn.isChecked() is False

    QTest.keyClick(
        win.grid_canvas,
        Qt.Key.Key_AsciiTilde,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier,
    )
    qapp.processEvents()
    assert win.bridge.show_formulas is True
    show_btn.click()
    qapp.processEvents()
    assert win.bridge.show_formulas is False

    # Backstage blocks Ctrl+~
    win.ribbon.file_button.click()
    qapp.processEvents()
    QTest.keyClick(win.backstage, Qt.Key.Key_QuoteLeft, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.show_formulas is False
    win.close_backstage()
    qapp.processEvents()

    # 2. Spill border around A5:A7 when ghost cell A6 is active
    win.bridge.set_cell_input(4, 0, "=SEQUENCE(3)")  # A5:A7
    win.grid_canvas.jump_to_a1("A6")
    qapp.processEvents()
    spill_img = win.grid_canvas.grab().toImage()
    dpr = spill_img.devicePixelRatio()
    a7_rect = win.grid_canvas._cell_rect(6, 0)
    assert a7_rect is not None
    # Scan bottom edge of A7 for non-gridline/non-white spill border blue pixels
    found_spill_blue = False
    y_edge = int(round((a7_rect.y() + a7_rect.height() - 1) * dpr))
    for px in range(int(round((a7_rect.x() + 2) * dpr)), int(round((a7_rect.x() + a7_rect.width() - 2) * dpr))):
        col = spill_img.pixelColor(px, y_edge)
        if col.blue() > col.red() + 40:
            found_spill_blue = True
            break
    assert found_spill_blue, "Expected dashed blue spill outline on A5:A7 when A6 is selected"

    # 3. Trace Precedents & Dependents (valid blue, error red, cross-sheet dashed, frozen quadrants)
    win.ribbon.select_tab("Formulas")
    win.grid_canvas.jump_to_a1("C1")
    win.ribbon.command_button("formulas.trace_precedents").click()
    win.grid_canvas.jump_to_a1("C3")
    win.ribbon.command_button("formulas.trace_precedents").click()
    win.grid_canvas.jump_to_a1("A1")
    win.ribbon.command_button("formulas.trace_dependents").click()
    qapp.processEvents()

    assert len(win.bridge.precedent_arrows()) >= 2
    assert len(win.bridge.dependent_arrows()) >= 1
    assert win.grid_canvas.auditing_arrow_count() >= 3

    # Verify both blue valid arrow pixels and red error arrow pixels paint on viewport
    arrow_img = win.grid_canvas.grab().toImage()
    dpr_a = arrow_img.devicePixelRatio()
    found_blue_arrow = False
    found_red_arrow = False
    c2_rect = win.grid_canvas._cell_rect(1, 2)
    c3_rect = win.grid_canvas._cell_rect(2, 2)
    a1_rect = win.grid_canvas._cell_rect(0, 0)
    assert c2_rect is not None and c3_rect is not None and a1_rect is not None
    for py in range(int(round(a1_rect.y() * dpr_a)), int(round((c3_rect.y() + c3_rect.height()) * dpr_a))):
        for px in range(int(round(a1_rect.x() * dpr_a)), int(round((c3_rect.x() + c3_rect.width()) * dpr_a))):
            col = arrow_img.pixelColor(px, py)
            if col.blue() > 160 and col.red() < 60:
                found_blue_arrow = True
            if col.red() > 160 and col.blue() < 60 and col.green() < 80:
                found_red_arrow = True
    assert found_blue_arrow, "Expected blue auditing arrow pixels"
    assert found_red_arrow, "Expected red error auditing arrow pixels for C2->C3"

    # Paint across frozen + scrolled quadrants
    win.bridge.set_freeze_panes(1, 1)
    win.grid_canvas.scroll_to(1, 1)
    qapp.processEvents()
    frozen_arrow_pix = win.grid_canvas.grab()
    assert not frozen_arrow_pix.isNull()

    # Remove Arrows clears all auditing arrows
    win.ribbon.command_button("formulas.remove_arrows").click()
    qapp.processEvents()
    assert win.grid_canvas.auditing_arrow_count() == 0

    win.close()
    assert qt_warnings == []


def test_name_manager_rename_rollback_duplicate_and_row0_reedit(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.set_defined_name("Alpha", "=10")
    win.bridge.set_defined_name("Beta", "=20")

    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F3, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    dlg = win.name_manager_dialog()
    assert dlg is not None
    assert dlg.names_table.rowCount() == 2

    # 1. Renaming Alpha -> Beta (duplicate in same scope) must reject cleanly without overwriting Beta or deleting Alpha
    dlg.names_table.selectRow(0)
    dlg.edit_btn.click()
    dlg.name_edit.setText("Beta")
    dlg.refers_to_edit.setText("=99")
    assert dlg.save_btn.isEnabled()
    saved = dlg.save_editor()
    qapp.processEvents()
    assert saved is False
    assert "exists" in dlg.status_label.text().lower()
    names = {(n, sc): f for n, sc, f, _ in win.bridge.list_defined_names()}
    assert names[("Alpha", None)] == "=10"
    assert names[("Beta", None)] == "=20"
    assert dlg.names_table.rowCount() == 2

    # 2. Failed rename (delete succeeded, set raised ValueError) rolls back and keeps Alpha in names_table!
    dlg.names_table.selectRow(0)
    dlg.edit_btn.click()
    dlg.name_edit.setText("Bad Name!")
    assert dlg.save_editor() is False
    qapp.processEvents()
    assert dlg.status_label.text() != ""
    names = {(n, sc): f for n, sc, f, _ in win.bridge.list_defined_names()}
    assert ("Alpha", None) in names
    assert dlg.names_table.rowCount() == 2
    assert dlg.names_table.item(0, 0).text() == "Alpha"

    # 3. Re-editing row 0 twice without changing currentRow (and without clicking Edit...) preserves rename target
    dlg.name_edit.setText("AlphaOne")
    dlg.refers_to_edit.setText("=15")
    assert dlg.save_editor() is True
    qapp.processEvents()
    assert dlg.names_table.currentRow() == 0

    # Edit row 0 again directly without clicking Edit...
    dlg.name_edit.setText("AlphaTwo")
    assert dlg.save_editor() is True
    qapp.processEvents()
    names = {(n, sc): f for n, sc, f, _ in win.bridge.list_defined_names()}
    assert ("AlphaOne", None) not in names
    assert names[("AlphaTwo", None)] == "=15"

    dlg.close()
    win.close()
    assert qt_warnings == []


def test_auditing_arrows_full_column_fast_and_frozen_clamp(qapp, qt_warnings):
    import time

    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # Large range & full-column arrow painting stays O(visible) and fast
    win.bridge.set_cell_input(0, 0, "10")
    win.bridge.set_cell_input(1, 0, "20")
    win.bridge.set_cell_input(0, 1, "=SUM(A:A)")
    win.bridge.set_cell_input(1, 1, "=SUM(A1:A1048575)")
    win.grid_canvas.jump_to_a1("B1")
    win.ribbon.select_tab("Formulas")
    win.ribbon.command_button("formulas.trace_precedents").click()
    win.grid_canvas.jump_to_a1("B2")
    win.ribbon.command_button("formulas.trace_precedents").click()
    qapp.processEvents()

    t0 = time.perf_counter()
    pix = win.grid_canvas.grab()
    elapsed = time.perf_counter() - t0
    assert not pix.isNull()
    assert elapsed < 1.5, f"Painting large-range auditing arrows took too long: {elapsed:.3f}s"

    # Frozen pane clamping: offscreen row 1 (C2=50) above first_sr=10 must clamp near freeze divider, not inside frozen C1
    win.ribbon.command_button("formulas.remove_arrows").click()
    win.bridge.set_cell_input(1, 2, "50")        # C2 = 50 (scrollable row 1, blank frozen C1 above)
    win.bridge.set_cell_input(12, 3, "=C2*2")    # D13 = 100
    win.bridge.set_freeze_panes(1, 0)
    win.grid_canvas.jump_to_a1("D13")
    win.grid_canvas.scroll_to(10, 0)
    win.ribbon.command_button("formulas.trace_precedents").click()
    qapp.processEvents()

    frozen_img = win.grid_canvas.grab().toImage()
    dpr = frozen_img.devicePixelRatio()
    c1_rect = win.grid_canvas._cell_rect(0, 2)
    assert c1_rect is not None
    # Sample interior of frozen C1 (excluding bottom 4px near freeze line) -> must have ZERO blue arrow pixels
    leaked_frozen_blue = False
    for py in range(int(round((c1_rect.y() + 2) * dpr)), int(round((c1_rect.y() + c1_rect.height() - 5) * dpr))):
        for px in range(int(round((c1_rect.x() + 2) * dpr)), int(round((c1_rect.x() + c1_rect.width() - 2) * dpr))):
            col = frozen_img.pixelColor(px, py)
            if col.blue() > 160 and col.red() < 60:
                leaked_frozen_blue = True
                break
        if leaked_frozen_blue:
            break
    assert not leaked_frozen_blue, "Offscreen arrow anchor leaked into frozen header cell C1"

    win.close()
    assert qt_warnings == []


def test_evaluate_formula_step_in_apostrophe_sheet(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.add_sheet("O'Brien", switch=False)
    win.bridge.set_cell_input("O'Brien", 0, 0, "=2+3")
    win.bridge.set_cell_input("Sheet1", 0, 0, "='O''Brien'!A1*10")

    win.grid_canvas.jump_to_a1("A1")
    win.ribbon.select_tab("Formulas")
    win.ribbon.command_button("formulas.evaluate_formula").click()
    qapp.processEvents()

    dlg = win.evaluate_formula_dialog()
    assert dlg is not None
    assert dlg.current_underlined_text() == "'O''Brien'!A1"
    assert dlg.step_in_btn.isEnabled(), "Step In must handle apostrophe-escaped sheet names like 'O''Brien'!A1"

    dlg.step_in_btn.click()
    qapp.processEvents()
    assert "O'Brien!A1" in dlg.reference_label.text()
    assert dlg.current_underlined_text() == "2+3"
    dlg.step_out_btn.click()
    qapp.processEvents()

    while dlg.evaluate_btn.isEnabled():
        dlg.evaluate_btn.click()
        qapp.processEvents()
    assert dlg.current_formula() == "50"

    dlg.close()
    win.close()
    assert qt_warnings == []


def test_name_manager_external_mutations_sync_dirty_and_empty_state(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.set_defined_name("ALocal", "=10", scope="Sheet1", comment="orig")
    win.bridge.set_defined_name("Global", "=20", comment="global note")

    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F3, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    dlg = win.name_manager_dialog()
    assert dlg is not None

    # 1. Select ALocal (row 0, Sheet1-scoped); external rename_sheet Sheet1 -> Sales must resync scope & _editing_original
    alocal_row = next(i for i, e in enumerate(dlg._entries) if e[0] == "ALocal")
    assert alocal_row == 0
    dlg.names_table.selectRow(alocal_row)
    qapp.processEvents()
    assert dlg._mode == "edit"
    assert dlg._editing_original == ("ALocal", "Sheet1")
    assert dlg.scope_combo.currentData() == "Sheet1"

    win.bridge.rename_sheet("Sheet1", "Sales")
    qapp.processEvents()
    assert dlg._mode == "edit"
    assert dlg._editing_original == ("ALocal", "Sales")
    assert dlg.scope_combo.currentData() == "Sales"
    dlg.refers_to_edit.setText("=15")
    assert dlg.save_editor() is True
    qapp.processEvents()
    entries = {(n, sc): f for n, sc, f, _ in win.bridge.list_defined_names()}
    assert entries[("ALocal", "Sales")] == "=15"
    assert ("ALocal", "Sheet1") not in entries

    # 2. Untouched editor refreshes on external undo(); dirty editor is preserved when unrelated name changes
    global_row = next(i for i, e in enumerate(dlg._entries) if e[0] == "Global")
    dlg.names_table.selectRow(global_row)
    qapp.processEvents()
    win.bridge.set_defined_name("Global", "=30", comment="updated")
    qapp.processEvents()
    assert dlg.refers_to_edit.text() == "=30"
    assert dlg.comment_edit.text() == "updated"

    win.bridge.undo()
    qapp.processEvents()
    assert dlg.refers_to_edit.text() == "=20"
    assert dlg.comment_edit.text() == "global note"

    # Simulate user typing dirty draft -> unrelated bridge mutation must not clobber draft
    dlg.refers_to_edit.setText("=999")
    win.bridge.set_defined_name("Zeta", "=50")
    qapp.processEvents()
    assert dlg.refers_to_edit.text() == "=999"

    # 3. External deletion of selected entry (even with dirty draft) re-syncs to fallback row 0; deleting all -> idle
    win.bridge.delete_defined_name("Global")
    qapp.processEvents()
    assert dlg._mode == "edit"
    assert dlg._editing_original == ("ALocal", "Sales")
    assert dlg.name_edit.text() == "ALocal"
    assert dlg.refers_to_edit.text() == "=15"
    assert dlg.scope_combo.currentData() == "Sales"

    for n, sc, _ref, _c in list(win.bridge.list_defined_names()):
        win.bridge.delete_defined_name(n, scope=sc)
    qapp.processEvents()
    assert dlg._mode == "idle"
    assert dlg._editing_original is None
    assert dlg.name_edit.text() == ""
    assert dlg.refers_to_edit.text() == ""

    # 4. User-initiated "new" mode survives external name additions, but workbook_reset resets to idle
    dlg.new_btn.click()
    dlg.name_edit.setText("DraftName")
    win.bridge.set_defined_name("ExternalName", "=77")
    qapp.processEvents()
    assert dlg._mode == "new"
    assert dlg.name_edit.text() == "DraftName"

    win.bridge.new_workbook()
    qapp.processEvents()
    assert dlg._mode == "idle"
    assert dlg._editing_original is None

    dlg.close()
    win.close()
    assert qt_warnings == []


def test_show_formulas_blanks_spill_ghosts_and_unicode_step_in(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # 1. Under Show Formulas, spill origin A1 shows "=SEQUENCE(3)" while spill ghosts A2, A3 stay blank
    win.bridge.set_cell_input(0, 0, "=SEQUENCE(3)")
    assert win.bridge.get_cell_value(1, 0) == 2.0
    assert win.bridge.get_cell_value(2, 0) == 3.0

    win.bridge.set_show_formulas(True)
    qapp.processEvents()
    img = win.grid_canvas.grab().toImage()
    dpr = img.devicePixelRatio()

    for ghost_row in (1, 2):
        rect = win.grid_canvas._cell_rect(ghost_row, 0)
        assert rect is not None
        has_dark_text = False
        for py in range(int(round((rect.y() + 3) * dpr)), int(round((rect.y() + rect.height() - 3) * dpr))):
            for px in range(int(round((rect.x() + 3) * dpr)), int(round((rect.x() + rect.width() - 3) * dpr))):
                col = img.pixelColor(px, py)
                if col.red() < 200 and col.green() < 200 and col.blue() < 200:
                    has_dark_text = True
                    break
            if has_dark_text:
                break
        assert not has_dark_text, f"Spill ghost row {ghost_row} rendered text under Show Formulas"

    win.bridge.set_show_formulas(False)

    # 2. Step In on unquoted Unicode plain sheet name (e.g. Bảng1!A1)
    win.bridge.add_sheet("Bảng1", switch=False)
    win.bridge.set_cell_input("Bảng1", 0, 0, "=4+5")
    win.bridge.set_cell_input("Sheet1", 0, 1, "=Bảng1!A1*2")
    win.grid_canvas.jump_to_a1("B1")
    win.ribbon.select_tab("Formulas")
    win.ribbon.command_button("formulas.evaluate_formula").click()
    qapp.processEvents()

    dlg = win.evaluate_formula_dialog()
    assert dlg is not None
    assert dlg.current_underlined_text() == "Bảng1!A1"
    assert dlg.step_in_btn.isEnabled(), "Step In must handle unquoted Unicode sheet names like Bảng1!A1"
    dlg.step_in_btn.click()
    qapp.processEvents()
    assert "Bảng1!A1" in dlg.reference_label.text()
    assert dlg.current_underlined_text() == "4+5"

    dlg.close()
    win.close()
    assert qt_warnings == []
