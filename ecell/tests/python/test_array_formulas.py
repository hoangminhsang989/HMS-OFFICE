"""Array formulas entered with Ctrl+Shift+Enter; the values were read from Excel."""

from __future__ import annotations

import zipfile

import pytest
from PySide6.QtCore import Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge


@pytest.fixture(scope="module")
def qapp():
    return QApplication.instance() or QApplication([])


@pytest.fixture()
def bridge(qapp):
    b = WorkbookBridge()
    for r in range(4):
        b.set_cell_input(r, 0, str(r + 1))
    return b


def shown(b, r0, c0, r1, c1):
    return [[b.get_cell_display(r, c) for c in range(c0, c1 + 1)] for r in range(r0, r1 + 1)]


def column(b, c, n, first=0):
    return [row[0] for row in shown(b, first, c, first + n - 1, c)]


def fill(b):
    b.set_array_formula(0, 2, 2, 2, "=SUM(A1:A4)")
    b.set_array_formula(0, 3, 2, 3, "=A1:A4*2")
    b.set_array_formula(0, 4, 5, 4, "=A1:A4*2")
    b.set_array_formula(0, 7, 0, 7, "=A1:A4*2")
    b.set_array_formula(0, 8, 1, 9, "={7,8}")


def check(b):
    assert column(b, 2, 4) == ["10", "10", "10", ""]
    assert column(b, 3, 4) == ["2", "4", "6", ""]
    assert column(b, 4, 7) == ["2", "4", "6", "8", "#N/A", "#N/A", ""]
    assert column(b, 7, 2) == ["2", ""]
    assert shown(b, 0, 8, 1, 9) == [["7", "8"], ["7", "8"]]
    assert b.array_block(2, 2) == (0, 2, 2, 2) and b.array_block(3, 2) is None


def test_the_result_fits_the_cells(bridge, tmp_path):
    fill(bridge)
    check(bridge)
    bridge.set_cell_input(0, 0, "11")
    assert column(bridge, 2, 3) == ["20", "20", "20"]
    bridge.undo()
    check(bridge)
    path = tmp_path / "a.xlsx"
    bridge.set_cell_input(0, 11, "=A1:A4*3")
    bridge.save_file_atomic(str(path))
    xml = zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml").decode()
    assert 'r="C1" cm=' not in xml and '<f t="array" ref="C1:C3">SUM(A1:A4)</f>' in xml
    other = WorkbookBridge()
    other.open_file(str(path))
    check(other)
    assert other.array_block(0, 11) is None and column(other, 11, 4) == ["3", "6", "9", "12"]
    other.set_cell_input(0, 0, "11")
    assert column(other, 2, 3) == ["20", "20", "20"]


@pytest.mark.parametrize("ext", ["xls", "xlsb"])
def test_older_files_keep_the_block(bridge, tmp_path, ext):
    fill(bridge)
    path = tmp_path / f"a.{ext}"
    bridge.save_file_atomic(str(path))
    other = WorkbookBridge()
    other.open_file(str(path))
    check(other)
    other.set_cell_input(0, 0, "11")
    assert column(other, 2, 3) == ["20", "20", "20"]


def test_only_the_whole_array_can_change(bridge):
    fill(bridge)
    part = "part of an array"
    for change in (
        lambda: bridge.set_cell_input(1, 3, "5"),
        lambda: bridge.set_cell_input(0, 3, "5"),
        lambda: bridge.clear_ranges("contents", [(0, 3, 1, 3)]),
        lambda: bridge.delete_rows(1),
        lambda: bridge.insert_rows(1),
        lambda: bridge.shift_cells(1, 3, 1, 3, insert=True, down=True),
        lambda: bridge.merge_cells(1, 3, 3, 3),
        lambda: bridge.sort_range(0, 0, 3, 3, [{"col_offset": 0, "order": "descending"}], has_header=False),
    ):
        with pytest.raises(ValueError, match=part):
            change()
        check(bridge)
    bridge.apply_style_range(1, 3, 1, 3, {"font": {"bold": True}})
    bridge.insert_rows(0)
    assert bridge.array_block(3, 2) == (1, 2, 3, 2) and column(bridge, 2, 3, 1) == ["10"] * 3
    bridge.undo()
    check(bridge)
    with pytest.raises(ValueError, match=part):
        bridge.shift_cells(0, 3, 0, 3, insert=True, down=False)
    bridge.clear_ranges("contents", [(0, 3, 2, 3)])
    assert column(bridge, 3, 3) == ["", "", ""] and bridge.array_block(0, 3) is None
    bridge.undo()
    check(bridge)
    bridge.redo()
    bridge.set_cell_input(1, 3, "5")


def test_keys_and_formula_bar(qapp):
    win = ExcelMainWindow()
    win.show()
    b = win.bridge
    b.set_range_inputs([(r, 0, str(r + 1)) for r in range(3)])
    b.set_selection((0, 1), [(0, 1, 2, 1)])
    canvas = win.grid_canvas
    canvas.start_inline_edit("=A1:A3*2", mode="enter")
    both = Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier
    QTest.keyClick(canvas.editor, Qt.Key.Key_Return, both)
    assert column(b, 1, 3) == ["2", "4", "6"]
    b.set_selection((2, 1), [(2, 1, 2, 1)])
    assert win.formula_bar.fx_input.toPlainText() == "{=A1:A3*2}"
    canvas.start_inline_edit()
    assert canvas.editor.text() == "=A1:A3*2"
    canvas.editor.setText("=A1:A3*3")
    QTest.keyClick(canvas.editor, Qt.Key.Key_Return, both)
    assert column(b, 1, 3) == ["3", "6", "9"] and b.array_block(2, 1) == (0, 1, 2, 1)
    win.formula_bar.fx_input.setPlainText("{=A1:A3*4}")
    win.formula_bar._on_array_commit()
    assert column(b, 1, 3) == ["4", "8", "12"]
    win.close()
