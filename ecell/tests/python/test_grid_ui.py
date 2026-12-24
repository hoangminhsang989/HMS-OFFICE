from __future__ import annotations

import os
import time
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt, qInstallMessageHandler
from PySide6.QtGui import QInputMethodEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.cell_editor import CellEditor
from hms_excel.ui.formula_bar import FormulaBar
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
            # PySide6 Windows offscreen plugin emits this once when Qt/lib/fonts is absent
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def test_jump_to_xfd1048576_and_render_paint_event(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    formula_bar = FormulaBar(bridge=bridge, grid_canvas=grid)

    grid.resize(800, 500)
    grid.show()
    qapp.processEvents()

    assert grid.v_scroll.maximum() == MAX_ROWS - 1
    assert grid.h_scroll.maximum() == MAX_COLS - 1

    formula_bar.name_box.setText("XFD1048576")
    QTest.keyClick(formula_bar.name_box, Qt.Key_Return)
    qapp.processEvents()

    assert grid.active_cell() == (1_048_575, 16_383)
    assert bridge.active_cell() == (1_048_575, 16_383)
    assert formula_bar.name_box.text() == "XFD1048576"

    grid.commit_edit("BottomRight")
    pixmap = grid.grab()
    assert not pixmap.isNull()
    assert pixmap.width() == 800
    assert pixmap.height() == 500
    assert bridge.get_cell_display(1_048_575, 16_383) == "BottomRight"

    # Invalid Name Box input reverts cleanly
    formula_bar.name_box.setText("ZZZZ9999999")
    QTest.keyClick(formula_bar.name_box, Qt.Key_Return)
    qapp.processEvents()
    assert grid.active_cell() == (1_048_575, 16_383)
    assert formula_bar.name_box.text() == "XFD1048576"
    assert qt_warnings == []


def test_paste_tsv_vietnamese_utf8_and_bounds_check(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)

    grid.jump_to_a1("A1")
    grid.paste_tsv("Tiếng Việt\t100\nTổng\t=B1*2")

    assert bridge.get_cell_display(0, 0) == "Tiếng Việt"
    assert bridge.get_cell_display(0, 1) == "100"
    assert bridge.get_cell_display(1, 0) == "Tổng"
    assert bridge.get_cell_display(1, 1) == "200"

    assert grid.copy_selection_tsv() == "Tiếng Việt\t100\nTổng\t200"

    # Pasting past MAX_ROWS and MAX_COLS clips cleanly without exception
    grid.scroll_to(MAX_ROWS - 1, MAX_COLS - 1)
    grid.jump_to_a1("XFD1048576")
    grid.paste_tsv("Edge\tClipCol\nClipRow\tClipBoth")

    assert bridge.get_cell_display(MAX_ROWS - 1, MAX_COLS - 1) == "Edge"
    assert qt_warnings == []


def test_formula_bar_syncs_and_autocomplete_lists_functions(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    formula_bar = FormulaBar(bridge=bridge, grid_canvas=grid)

    grid.resize(640, 400)
    grid.jump_to_a1("C1")
    assert formula_bar.name_box.text() == "C1"

    formula_bar.fx_input.setPlainText("=SUM(1,2,3)")
    QTest.keyClick(formula_bar.fx_input, Qt.Key_Return)
    qapp.processEvents()

    assert bridge.get_cell_raw(0, 2) == "=SUM(1,2,3)"
    assert bridge.get_cell_display(0, 2) == "6"

    # Moving to another cell and back syncs FormulaBar text
    grid.jump_to_a1("A1")
    assert formula_bar.name_box.text() == "A1"
    assert formula_bar.fx_input.toPlainText() == ""

    grid.jump_to_a1("C1")
    assert formula_bar.name_box.text() == "C1"
    assert formula_bar.fx_input.toPlainText() == "=SUM(1,2,3)"

    # Typing =VLO surfaces VLOOKUP in autocomplete suggestions & QCompleter
    formula_bar.fx_input.setPlainText("=VLO")
    cursor = formula_bar.fx_input.textCursor()
    cursor.movePosition(cursor.MoveOperation.End)
    formula_bar.fx_input.setTextCursor(cursor)
    qapp.processEvents()

    suggestions = formula_bar.autocomplete_suggestions("=VLO")
    assert "VLOOKUP" in suggestions
    assert "VLOOKUP" in formula_bar.autocomplete_suggestions()
    assert "VLOOKUP" in formula_bar.autocomplete_suggestions("=SUM(VL")
    assert formula_bar.completer.completionCount() >= 1

    # Multiline expand toggle
    single_h = formula_bar.fx_input.height()
    formula_bar.toggle_expanded()
    assert formula_bar.is_expanded() is True
    assert formula_bar.fx_input.height() > single_h
    formula_bar.toggle_expanded()
    assert formula_bar.is_expanded() is False
    assert qt_warnings == []


def test_keyboard_navigation_inline_editor_undo_redo_and_fill_down(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    grid.setFocus()
    qapp.processEvents()

    # Inline edit via F2
    bridge.set_cell_input(0, 0, "10")
    grid.jump_to_a1("A1")
    QTest.keyClick(grid, Qt.Key_F2)
    qapp.processEvents()

    editor = grid.findChild(CellEditor)
    assert editor is not None
    assert editor.isVisible()
    assert editor.text() == "10"

    editor.setText("25")
    QTest.keyClick(editor, Qt.Key_Return)
    qapp.processEvents()
    assert bridge.get_cell_display(0, 0) == "25"
    assert grid.active_cell() == (1, 0)

    # Tab and Shift+Tab inside GridCanvas stay inside grid and navigate horizontally
    QTest.keyClick(grid, Qt.Key_Tab)
    assert grid.active_cell() == (1, 1)
    QTest.keyClick(grid, Qt.Key_Tab, Qt.ShiftModifier)
    assert grid.active_cell() == (1, 0)

    # Esc cancels edit without modifying cell
    QTest.keyClick(grid, Qt.Key_F2)
    qapp.processEvents()
    editor.setText("SHOULD_NOT_SAVE")
    QTest.keyClick(editor, Qt.Key_Escape)
    qapp.processEvents()
    assert bridge.get_cell_display(1, 0) == ""

    # Direct typing / IME commit opens inline editor
    ime_event = QInputMethodEvent()
    ime_event.setCommitString("Xin chào")
    QApplication.sendEvent(grid, ime_event)
    assert editor.isVisible()
    assert editor.text() == "Xin chào"
    QTest.keyClick(editor, Qt.Key_Escape)
    assert bridge.get_cell_display(1, 0) == ""

    # Ctrl+Z / Ctrl+Y undo and redo
    QTest.keyClick(grid, Qt.Key_Z, Qt.ControlModifier)
    assert bridge.get_cell_display(0, 0) == "10"
    QTest.keyClick(grid, Qt.Key_Y, Qt.ControlModifier)
    assert bridge.get_cell_display(0, 0) == "25"

    # Ctrl+Arrow jump on sparse sheet
    bridge.set_cell_input(0, 0, "10")
    bridge.set_cell_input(1, 0, "20")
    grid.jump_to_a1("A1")
    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    assert grid.active_cell() == (1, 0)
    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    assert grid.active_cell() == (MAX_ROWS - 1, 0)

    # Shift+Arrow selection & Delete key
    grid.jump_to_a1("A1")
    QTest.keyClick(grid, Qt.Key_Down, Qt.ShiftModifier)
    assert grid.selection_range() == (0, 0, 1, 0)

    # Fill-down with numeric increment (10, 20 -> 30, 40) and formula shifting (=A1*2 -> =A2*2..=A4*2)
    grid.fill_down_drag(3, 0)
    assert bridge.get_cell_display(2, 0) == "30"
    assert bridge.get_cell_display(3, 0) == "40"

    bridge.set_cell_input(0, 1, "=A1*2")
    grid.jump_to_a1("B1")
    grid.fill_down_drag(3, 1)
    assert bridge.get_cell_raw(1, 1) == "=A2*2"
    assert bridge.get_cell_display(1, 1) == "40"
    assert bridge.get_cell_raw(3, 1) == "=A4*2"
    assert bridge.get_cell_display(3, 1) == "80"

    # Delete clears selection
    grid.jump_to_a1("B4")
    QTest.keyClick(grid, Qt.Key_Delete)
    assert bridge.get_cell_raw(3, 1) == ""
    assert qt_warnings == []


def test_bridge_numeric_stats_mouse_selection_sheets_and_zoom(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    formula_bar = FormulaBar(bridge=bridge, grid_canvas=grid)
    grid.resize(640, 400)
    grid.show()
    qapp.processEvents()

    bridge.set_cell_input(0, 0, "10")
    bridge.set_cell_input(1, 0, "20")
    bridge.set_cell_input(2, 0, "=A1+A2")
    bridge.set_cell_input(3, 0, "Text")
    bridge.set_cell_input(4, 0, "TRUE")
    bridge.set_cell_input(5, 0, "#DIV/0!")

    avg, count, total = bridge.selection_numeric_stats([(0, 0, 5, 0)])
    assert count == 3
    assert total == pytest.approx(60.0)
    assert avg == pytest.approx(20.0)

    # Overlapping disjoint ranges deduplicate cells cleanly
    avg_d, count_d, sum_d = bridge.selection_numeric_stats([(0, 0, 1, 0), (1, 0, 2, 0)])
    assert count_d == 3
    assert sum_d == pytest.approx(60.0)
    assert avg_d == pytest.approx(20.0)

    # Whole-sheet stats must complete fast and ignore booleans/text/errors
    avg_all, count_all, sum_all = bridge.selection_numeric_stats([(0, 0, MAX_ROWS - 1, MAX_COLS - 1)])
    assert count_all == 3
    assert sum_all == pytest.approx(60.0)
    assert avg_all == pytest.approx(20.0)

    # Ctrl-click disjoint cell selection via mouse
    rect_a1 = grid._cell_rect(0, 0)
    rect_b2 = grid._cell_rect(1, 1)
    assert rect_a1 is not None and rect_b2 is not None
    QTest.mouseClick(grid, Qt.LeftButton, Qt.NoModifier, rect_a1.center())
    QTest.mouseClick(grid, Qt.LeftButton, Qt.ControlModifier, rect_b2.center())
    assert len(grid.selection_ranges()) == 2
    assert grid.selection_ranges() == [(0, 0, 0, 0), (1, 1, 1, 1)]

    # Sheet management syncs FormulaBar & GridCanvas
    bridge.add_sheet("Data")
    assert bridge.active_sheet() == "Data"
    assert formula_bar.name_box.text() == "A1"
    bridge.set_cell_input(0, 0, "99")
    bridge.set_active_sheet("Sheet1")
    assert bridge.get_cell_display(0, 0) == "10"
    bridge.rename_sheet("Data", "Metrics")
    assert "Metrics" in bridge.sheet_names()
    bridge.delete_sheet("Metrics")
    assert bridge.sheet_names() == ["Sheet1"]

    # Zoom clamping and axis dimensions with undo
    grid.set_zoom(1.5)
    assert grid.zoom() == pytest.approx(1.5)
    grid.set_zoom(10.0)
    assert grid.zoom() == pytest.approx(4.0)
    grid.set_zoom(0.01)
    assert grid.zoom() == pytest.approx(0.1)

    default_w = bridge.get_col_width(2)
    bridge.set_col_width(2, 125.0)
    assert bridge.get_col_width(2) == pytest.approx(125.0)
    assert bridge.undo() is True
    assert bridge.get_col_width(2) == pytest.approx(default_w)

    # Mouse column-header border drag resizes column in a single undoable command
    rect_c1 = grid._cell_rect(0, 2)
    assert rect_c1 is not None
    edge_pos = QPoint(rect_c1.x() + rect_c1.width(), 10)
    QTest.mousePress(grid, Qt.LeftButton, Qt.NoModifier, edge_pos)
    QTest.mouseMove(grid, QPoint(edge_pos.x() + 30, 10))
    QTest.mouseRelease(grid, Qt.LeftButton, Qt.NoModifier, QPoint(edge_pos.x() + 30, 10))
    assert bridge.get_col_width(2) > default_w
    assert bridge.undo() is True
    assert bridge.get_col_width(2) == pytest.approx(default_w)

    pix = grid.grab()
    assert not pix.isNull()
    assert qt_warnings == []


def test_sparse_outlier_ctrl_a_copy_stats_and_atomic_delete(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    grid.setFocus()
    qapp.processEvents()

    bridge.set_cell_input(0, 0, "10")
    bridge.set_cell_input(MAX_ROWS - 1, MAX_COLS - 1, "20")

    QTest.keyClick(grid, Qt.Key_A, Qt.ControlModifier)
    assert grid.selection_range() == (0, 0, MAX_ROWS - 1, MAX_COLS - 1)

    # Ctrl+A + copy_selection_tsv must fail fast without hang/OOM
    assert grid.copy_selection_tsv() == ""

    # selection_numeric_stats across extreme sparse outliers returns exact stats
    avg, count, total = bridge.selection_numeric_stats(grid.selection_ranges())
    assert count == 2
    assert total == pytest.approx(30.0)
    assert avg == pytest.approx(15.0)

    # Delete clears both A1 and XFD1048576 atomically, and one undo restores both
    QTest.keyClick(grid, Qt.Key_Delete)
    assert bridge.used_range() is None
    assert bridge.get_cell_display(0, 0) == ""
    assert bridge.get_cell_display(MAX_ROWS - 1, MAX_COLS - 1) == ""

    assert bridge.undo() is True
    assert bridge.get_cell_display(0, 0) == "10"
    assert bridge.get_cell_display(MAX_ROWS - 1, MAX_COLS - 1) == "20"
    assert qt_warnings == []


def test_sheet_rename_background_ops_and_multi_selection_navigation(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    qapp.processEvents()

    # Scroll and select A1:C3
    grid.scroll_to(12, 4)
    grid.jump_to_a1("E13")
    QTest.keyClick(grid, Qt.Key_Right, Qt.ShiftModifier)
    QTest.keyClick(grid, Qt.Key_Down, Qt.ShiftModifier)
    assert grid.selection_range() == (12, 4, 13, 5)
    saved_top, saved_left = grid.top_row(), grid.left_col()
    saved_lead = grid._lead

    # Renaming the active sheet preserves scroll position, selection, and _lead
    bridge.rename_sheet("Sheet1", "MainData")
    assert bridge.active_sheet() == "MainData"
    assert (grid.top_row(), grid.left_col()) == (saved_top, saved_left)
    assert grid.selection_range() == (12, 4, 13, 5)
    assert grid._lead == saved_lead

    # Background add/delete on inactive sheet does not clobber active selection or _lead
    bridge.add_sheet("HiddenBg", switch=False)
    assert bridge.active_sheet() == "MainData"
    assert grid.selection_range() == (12, 4, 13, 5)
    assert grid._lead == saved_lead

    bridge.delete_sheet("HiddenBg")
    assert bridge.active_sheet() == "MainData"
    assert grid.selection_range() == (12, 4, 13, 5)
    assert grid._lead == saved_lead

    # Tab inside multi-cell selection advances active_cell without shrinking _lead
    QTest.keyClick(grid, Qt.Key_Tab)
    assert grid.active_cell() == (12, 5)
    assert grid.selection_range() == (12, 4, 13, 5)
    assert grid._lead == saved_lead

    # Clicking header divider without drag must not push a no-op resize undo entry
    bridge.set_cell_input(0, 0, "marker")
    rect_b1 = grid._cell_rect(12, 5)
    assert rect_b1 is not None
    edge_pos = QPoint(rect_b1.x() + rect_b1.width(), 10)
    QTest.mousePress(grid, Qt.LeftButton, Qt.NoModifier, edge_pos)
    QTest.mouseRelease(grid, Qt.LeftButton, Qt.NoModifier, edge_pos)
    assert bridge.undo() is True
    assert bridge.get_cell_display(0, 0) == ""  # undone "marker", not a no-op resize
    assert qt_warnings == []


def test_alt_meta_keys_ignored_and_standalone_formula_bar_range(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    grid.setFocus()
    qapp.processEvents()

    editor = grid.findChild(CellEditor)
    assert editor is not None

    # Alt+A and Meta+A must not trigger inline cell editing
    QTest.keyClick(grid, Qt.Key_A, Qt.AltModifier)
    assert not editor.isVisible()
    QTest.keyClick(grid, Qt.Key_A, Qt.MetaModifier)
    assert not editor.isVisible()

    # Standalone FormulaBar (without GridCanvas) parses range strings like "A1:B3"
    standalone_bridge = WorkbookBridge(PyWorkbook())
    standalone_bar = FormulaBar(bridge=standalone_bridge)
    standalone_bar.name_box.setText("A1:B3")
    QTest.keyClick(standalone_bar.name_box, Qt.Key_Return)
    qapp.processEvents()

    assert standalone_bridge.active_cell() == (0, 0)
    assert standalone_bridge.selection_range() == (0, 0, 2, 1)
    assert qt_warnings == []


def test_ctrl_arrow_sparse_corner_jump_is_fast_and_accurate(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    grid.setFocus()
    qapp.processEvents()

    bridge.set_cell_input(0, 0, "10")
    bridge.set_cell_input(MAX_ROWS - 1, MAX_COLS - 1, "20")

    grid.jump_to_a1("A1")
    t0 = time.perf_counter()
    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    dt_down = time.perf_counter() - t0
    assert grid.active_cell() == (MAX_ROWS - 1, 0)
    assert dt_down < 0.1

    grid.jump_to_a1("A1")
    t1 = time.perf_counter()
    QTest.keyClick(grid, Qt.Key_Right, Qt.ControlModifier)
    dt_right = time.perf_counter() - t1
    assert grid.active_cell() == (0, MAX_COLS - 1)
    assert dt_right < 0.1

    # Huge sparse gap jump onto A500000 and back up
    bridge.set_cell_input(499_999, 0, "500k")
    grid.jump_to_a1("A1")
    t2 = time.perf_counter()
    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    dt_mid = time.perf_counter() - t2
    assert grid.active_cell() == (499_999, 0)
    assert dt_mid < 0.1

    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    assert grid.active_cell() == (MAX_ROWS - 1, 0)
    QTest.keyClick(grid, Qt.Key_Up, Qt.ControlModifier)
    assert grid.active_cell() == (499_999, 0)
    QTest.keyClick(grid, Qt.Key_Up, Qt.ControlModifier)
    assert grid.active_cell() == (0, 0)

    # Contiguous block + gap on vertical and horizontal rays
    bridge.set_range_inputs(
        [
            (0, 1, "b1"),
            (1, 1, "b2"),
            (2, 1, "b3"),
            (4, 1, "b5"),
            (0, 3, "d1"),
            (0, 4, "e1"),
            (0, 5, "f1"),
        ]
    )
    grid.jump_to_a1("B1")
    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    assert grid.active_cell() == (2, 1)
    QTest.keyClick(grid, Qt.Key_Down, Qt.ControlModifier)
    assert grid.active_cell() == (4, 1)
    QTest.keyClick(grid, Qt.Key_Up, Qt.ControlModifier)
    assert grid.active_cell() == (2, 1)
    QTest.keyClick(grid, Qt.Key_Up, Qt.ControlModifier)
    assert grid.active_cell() == (0, 1)

    grid.jump_to_a1("A1")
    QTest.keyClick(grid, Qt.Key_Right, Qt.ControlModifier)
    assert grid.active_cell() == (0, 1)
    QTest.keyClick(grid, Qt.Key_Right, Qt.ControlModifier)
    assert grid.active_cell() == (0, 3)
    QTest.keyClick(grid, Qt.Key_Right, Qt.ControlModifier)
    assert grid.active_cell() == (0, 5)
    QTest.keyClick(grid, Qt.Key_Right, Qt.ControlModifier)
    assert grid.active_cell() == (0, MAX_COLS - 1)
    QTest.keyClick(grid, Qt.Key_Left, Qt.ControlModifier)
    assert grid.active_cell() == (0, 5)
    QTest.keyClick(grid, Qt.Key_Left, Qt.ControlModifier)
    assert grid.active_cell() == (0, 3)
    QTest.keyClick(grid, Qt.Key_Left, Qt.ControlModifier)
    assert grid.active_cell() == (0, 1)
    QTest.keyClick(grid, Qt.Key_Left, Qt.ControlModifier)
    assert grid.active_cell() == (0, 0)
    assert qt_warnings == []


def test_offscreen_scroll_preserves_inline_edit_and_commits_cleanly(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    grid.setFocus()
    qapp.processEvents()

    grid.jump_to_a1("A1")
    QTest.keyClick(grid, Qt.Key_F2)
    qapp.processEvents()
    assert grid.editor.isVisible() is True
    QTest.keyClicks(grid.editor, "Edited")
    assert grid.editor.text() == "Edited"

    # Scroll A1 off-screen: editor hides visually, edit session stays active
    grid.scroll_to(500, 0)
    qapp.processEvents()
    assert grid.editor.isVisible() is False
    assert grid.is_editing() is True

    # Scroll back into view: editor reappears with preserved text
    grid.scroll_to(0, 0)
    qapp.processEvents()
    assert grid.editor.isVisible() is True
    assert grid.editor.text() == "Edited"

    # Scroll off-screen again and click B505: A1 commits "Edited" cleanly
    grid.scroll_to(500, 0)
    qapp.processEvents()
    assert grid.editor.isVisible() is False

    rect_b505 = grid._cell_rect(504, 1)
    assert rect_b505 is not None
    QTest.mouseClick(grid, Qt.LeftButton, Qt.NoModifier, rect_b505.center())
    qapp.processEvents()

    assert bridge.get_cell_display(0, 0) == "Edited"
    assert grid.active_cell() == (504, 1)
    assert grid.editor.isVisible() is False
    assert grid.is_editing() is False
    assert qt_warnings == []


def test_paint_cells_single_pass_renders_mixed_types(qapp, qt_warnings):
    bridge = WorkbookBridge(PyWorkbook())
    grid = GridCanvas(bridge)
    grid.resize(640, 400)
    grid.show()
    qapp.processEvents()

    bridge.set_range_inputs(
        [
            (0, 0, "123.45"),
            (1, 0, "TRUE"),
            (2, 0, "FALSE"),
            (3, 0, "#DIV/0!"),
            (4, 0, "Tiếng Việt"),
            (5, 0, '=""'),
            (500_000, 500, "far"),
        ]
    )
    pix = grid.grab()
    assert not pix.isNull()
    assert qt_warnings == []
