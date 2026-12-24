from __future__ import annotations

import json
import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtWidgets import QApplication

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import FindReplaceDialog, GoToSpecialDialog
from hms_excel.ui.grid_canvas import GridCanvas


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


def test_wildcard_find_formulas_vs_values_and_sparse_replace_all(qapp, qt_warnings):
    wb = PyWorkbook()
    wb.apply_style_range("Sheet1", 0, 0, 0, 0, json.dumps({"font": {"bold": True}}))
    a1_style = json.loads(wb.get_cell_style_json("Sheet1", 0, 0))

    wb.set_cell_input("Sheet1", 0, 0, "apple")
    wb.set_cell_input("Sheet1", 1, 0, "=UPPER(A1)")
    wb.set_cell_input("Sheet1", MAX_ROWS - 1, MAX_COLS - 1, "apple pie")
    assert wb.allocated_chunk_count("Sheet1") == 2

    # Find in Values (-4163) vs Formulas (-4123)
    val_matches = wb.find_cells("Sheet1", "*APPLE*", look_in=-4163)
    assert len(val_matches) == 3
    assert [(m[1], m[2]) for m in val_matches] == [(0, 0), (1, 0), (MAX_ROWS - 1, MAX_COLS - 1)]

    fml_matches = wb.find_cells("Sheet1", "*APPLE*", look_in=-4123)
    assert len(fml_matches) == 2
    assert [(m[1], m[2]) for m in fml_matches] == [(0, 0), (MAX_ROWS - 1, MAX_COLS - 1)]

    # Replace All via PyWorkbook undoes atomically in 1 step & preserves style
    replaced = wb.replace_all("Sheet1", "apple", "pear", look_in="values")
    assert replaced == 2
    assert wb.get_cell_display("Sheet1", 0, 0) == "pear"
    assert wb.get_cell_display("Sheet1", 1, 0) == "PEAR"
    assert wb.get_cell_display("Sheet1", MAX_ROWS - 1, MAX_COLS - 1) == "pear pie"
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 0)) == a1_style

    assert wb.undo() is True
    assert wb.get_cell_display("Sheet1", 0, 0) == "apple"
    assert wb.get_cell_display("Sheet1", 1, 0) == "APPLE"
    assert wb.get_cell_display("Sheet1", MAX_ROWS - 1, MAX_COLS - 1) == "apple pie"

    # WorkbookBridge + FindReplaceDialog offscreen integration
    bridge = WorkbookBridge(wb)
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()

    dlg = FindReplaceDialog(bridge, grid_canvas=grid, initial_tab="find")
    dlg.show()
    qapp.processEvents()

    dlg.find_input.setText("*APPLE*")
    dlg.look_in_combo.setCurrentIndex(dlg.look_in_combo.findData("values"))
    dlg.find_all_btn.click()
    qapp.processEvents()

    assert dlg.results_table.rowCount() == 3
    assert dlg.results_table.item(2, 1).text() == "XFD1048576"

    # Clicking result row jumps selection to XFD1048576
    dlg.results_table.selectRow(2)
    dlg.results_table.cellClicked.emit(2, 0)
    qapp.processEvents()
    assert bridge.active_cell() == (MAX_ROWS - 1, MAX_COLS - 1)

    # Switch to Replace tab and Replace All via dialog
    dlg.set_mode("replace")
    dlg.find_input.setText("apple")
    dlg.replace_input.setText("pear")
    dlg.replace_all_btn.click()
    qapp.processEvents()

    assert bridge.get_cell_display(0, 0) == "pear"
    assert bridge.get_cell_display(1, 0) == "PEAR"
    assert bridge.get_cell_display(MAX_ROWS - 1, MAX_COLS - 1) == "pear pie"
    assert bridge.undo() is True
    assert bridge.get_cell_display(0, 0) == "apple"

    # Test replace_one via bridge
    assert bridge.replace_one(0, 0, "apple", "plum") is True
    assert bridge.get_cell_display(0, 0) == "plum"
    assert bridge.get_cell_display(1, 0) == "PLUM"

    # Find Next cycling + By Columns + Whole Workbook Replace All + 1-step undo
    bridge.add_sheet("Sheet2", switch=False)
    bridge.set_cell_input("Sheet2", 0, 0, "apple two")
    bridge.set_selection((0, 0))
    dlg.set_mode("find")
    dlg.within_combo.setCurrentIndex(dlg.within_combo.findData(True))  # Workbook
    dlg.search_order_combo.setCurrentIndex(dlg.search_order_combo.findData(True))  # By Columns
    dlg.find_input.setText("apple")
    dlg.look_in_combo.setCurrentIndex(dlg.look_in_combo.findData("values"))

    dlg.find_next_btn.click()
    qapp.processEvents()
    assert bridge.active_sheet() == "Sheet1"
    assert bridge.active_cell() == (MAX_ROWS - 1, MAX_COLS - 1)

    dlg.find_next_btn.click()
    qapp.processEvents()
    assert bridge.active_sheet() == "Sheet2"
    assert bridge.active_cell() == (0, 0)

    dlg.set_mode("replace")
    dlg.find_input.setText("apple")
    dlg.replace_input.setText("peach")
    dlg.replace_btn.click()
    qapp.processEvents()
    assert bridge.get_cell_display(0, 0, sheet="Sheet2") == "peach two"
    assert bridge.undo() is True
    assert bridge.get_cell_display(0, 0, sheet="Sheet2") == "apple two"

    # Whole-workbook Replace All across Sheet1 (XFD1048576) and Sheet2 (A1) -> 1 undo reverts both
    dlg.set_mode("replace")
    dlg.within_combo.setCurrentIndex(dlg.within_combo.findData(True))
    dlg.find_input.setText("apple")
    dlg.replace_input.setText("grape")
    dlg.replace_all_btn.click()
    qapp.processEvents()
    assert bridge.get_cell_display(MAX_ROWS - 1, MAX_COLS - 1, sheet="Sheet1") == "grape pie"
    assert bridge.get_cell_display(0, 0, sheet="Sheet2") == "grape two"
    assert bridge.undo() is True
    assert bridge.get_cell_display(MAX_ROWS - 1, MAX_COLS - 1, sheet="Sheet1") == "apple pie"
    assert bridge.get_cell_display(0, 0, sheet="Sheet2") == "apple two"

    # Invalid FindLookIn raises ValueError
    with pytest.raises(ValueError):
        wb.find_cells("Sheet1", "apple", look_in="bad_mode")

    dlg.close()
    grid.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_go_to_special_blanks_formulas_constants_and_last_cell(qapp, qt_warnings):
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "Header")
    bridge.set_cell_input(0, 2, "=1+1")
    bridge.set_cell_input(1, 1, "100")
    bridge.set_cell_input(2, 0, "=B2*3")

    # Styled blank at (1, 0) must still be treated as blank
    bridge.workbook.apply_style_range("Sheet1", 1, 0, 1, 0, json.dumps({"fill": {"pattern": "solid", "fg_rgb": "#FFEEAA"}}))

    assert bridge.go_to_special("constants") == [(0, 0), (1, 1)]
    assert bridge.go_to_special(-4123) == [(0, 2), (2, 0)]
    assert bridge.go_to_special("blanks") == [(0, 1), (1, 0), (1, 2), (2, 1), (2, 2)]
    assert bridge.go_to_special("last_cell") == [(2, 2)]

    # Whole-column range clips safely to used_range (no OOM)
    assert bridge.go_to_special("blanks", ranges=[(0, 0, MAX_ROWS - 1, 0)]) == [(1, 0)]

    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()

    dlg = GoToSpecialDialog(bridge, grid_canvas=grid)
    dlg.show()
    qapp.processEvents()

    dlg.blanks_radio.setChecked(True)
    dlg.ok_btn.click()
    qapp.processEvents()

    selected = set()
    for r0, c0, r1, c1 in bridge.selection_ranges():
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                selected.add((r, c))
    assert selected == {(0, 1), (1, 0), (1, 2), (2, 1), (2, 2)}

    # Last cell via dialog
    bridge.set_selection((0, 0))
    dlg2 = GoToSpecialDialog(bridge, grid_canvas=grid)
    dlg2.last_cell_radio.setChecked(True)
    dlg2.ok_btn.click()
    qapp.processEvents()
    assert bridge.active_cell() == (2, 2)

    # Formulas within bounded selection A1:C1 via dialog
    bridge.set_selection((0, 0), [(0, 0, 0, 2)])
    dlg3 = GoToSpecialDialog(bridge, grid_canvas=grid)
    dlg3.formulas_radio.setChecked(True)
    dlg3.ok_btn.click()
    qapp.processEvents()
    assert bridge.selection_ranges() == [(0, 2, 0, 2)]

    # Constants via dialog
    bridge.set_selection((0, 0))
    dlg4 = GoToSpecialDialog(bridge, grid_canvas=grid)
    dlg4.constants_radio.setChecked(True)
    dlg4.ok_btn.click()
    qapp.processEvents()
    assert bridge.selection_ranges() == [(0, 0, 0, 0), (1, 1, 1, 1)]

    # Invalid XlCellType raises ValueError
    with pytest.raises(ValueError):
        bridge.go_to_special("invalid_type")

    grid.close()
    qapp.processEvents()
    assert qt_warnings == []
