"""Inserting and deleting cells so that their neighbours move; the numbers were read from Excel."""

from __future__ import annotations

import pytest
from PySide6.QtWidgets import QApplication

from hms_excel.bridge import WorkbookBridge


@pytest.fixture(scope="module")
def qapp():
    return QApplication.instance() or QApplication([])


@pytest.fixture()
def bridge(qapp):
    return WorkbookBridge()


def formulas(b, col, n, first=0):
    return [b.get_cell_raw(first + i, col) for i in range(n)]


def put(b, col, texts, first=0):
    for i, text in enumerate(texts):
        b.set_cell_input(first + i, col, text)


def test_insert_down_shifts_only_references_in_the_columns(bridge):
    source = ["=B5", "=$B$5", "=SUM(B1:B9)", "=SUM(A1:C9)", "=SUM(B5:C5)", "=SUM(B:B)", "=SUM(5:5)",
              "=B4", "=C5", "=SUM(B6:B9)", "=SUM(B4:B5)"]
    put(bridge, 7, source)
    bridge.shift_cells(3, 1, 4, 1, insert=True, down=True)
    assert formulas(bridge, 7, 11) == [
        "=B7", "=$B$7", "=SUM(B1:B11)", "=SUM(A1:C9)", "=SUM(B5:C5)", "=SUM(B:B)", "=SUM(5:5)",
        "=B6", "=C5", "=SUM(B8:B11)", "=SUM(B6:B7)"]
    bridge.undo()
    assert formulas(bridge, 7, 11) == source
    bridge.redo()
    assert bridge.get_cell_raw(0, 7) == "=B7"


def test_delete_up(bridge):
    put(bridge, 7, ["=B5", "=B6", "=SUM(B1:B9)", "=SUM(A1:C9)", "=SUM(B4:B5)", "=SUM(B5:B9)",
                    "=SUM(B1:B4)", "=SUM(B6:C6)", "=SUM(4:5)"])
    bridge.shift_cells(3, 1, 4, 1, insert=False, down=True)
    assert formulas(bridge, 7, 9) == [
        "=#REF!", "=B4", "=SUM(B1:B7)", "=SUM(A1:C9)", "=SUM(#REF!)", "=SUM(B4:B7)",
        "=SUM(B1:B3)", "=SUM(B6:C6)", "=SUM(4:5)"]


def test_insert_right(bridge):
    put(bridge, 7, ["=C2", "=D2", "=SUM(A2:F2)", "=SUM(A2:F3)", "=SUM(D2:D3)", "=SUM(2:2)"], 9)
    bridge.shift_cells(1, 2, 1, 2, insert=True, down=False)
    assert formulas(bridge, 7, 6, 9) == [
        "=D2", "=E2", "=SUM(A2:G2)", "=SUM(A2:F3)", "=SUM(D2:D3)", "=SUM(2:2)"]


def test_values_styles_comments_and_the_neighbours(bridge):
    for r in range(5):
        for c in range(3):
            bridge.set_cell_input(r, c, f"{r}{c}")
    bridge.apply_style_range(1, 1, 1, 1, {"font": {"bold": True}})
    bridge.set_comment(2, 1, "note")
    before = [[bridge.get_cell_raw(r, c) for c in range(3)] for r in range(6)]
    bridge.shift_cells(2, 1, 2, 1, insert=True, down=True)
    assert [bridge.get_cell_raw(r, 1) for r in range(6)] == ["1", "11", "", "21", "31", "41"]
    assert [bridge.get_cell_raw(r, 0) for r in range(5)] == ["0", "10", "20", "30", "40"]
    assert bridge.get_cell_style(2, 1)["font"]["bold"], "new cells look like the ones above"
    assert bridge.get_cell_comment(3, 1) and not bridge.get_cell_comment(2, 1)
    bridge.undo()
    assert [[bridge.get_cell_raw(r, c) for c in range(3)] for r in range(6)] == before
    assert bridge.get_cell_comment(2, 1) and not bridge.get_cell_style(2, 1)["font"].get("bold")
    bridge.shift_cells(0, 0, 1, 0, insert=False, down=False)
    assert [bridge.get_cell_raw(0, c) for c in range(3)] == ["1", "2", ""]
    assert [bridge.get_cell_raw(2, c) for c in range(3)] == ["20", "21", "22"]


def test_merged_cells(bridge):
    bridge.merge_cells(4, 1, 4, 2)
    bridge.merge_cells(1, 4, 5, 4)
    bridge.shift_cells(3, 4, 3, 4, insert=True, down=True)
    assert tuple(bridge.merge_containing(1, 4)[:4]) == (1, 4, 6, 4)
    bridge.shift_cells(1, 1, 1, 2, insert=True, down=True)
    assert tuple(bridge.merge_containing(5, 1)[:4]) == (5, 1, 5, 2)
    bridge.shift_cells(1, 1, 1, 1, insert=True, down=True)
    assert bridge.merge_containing(5, 1) is None and bridge.merge_containing(6, 1) is None


def test_a_table_moves_whole_or_not_at_all(bridge):
    for c in range(3):
        put(bridge, c, [f"h{c}", "1", "2", "3"], 2)
    bridge.create_table(2, 0, 5, 2)
    for args in ((0, 1, 0, 1), (3, 1, 3, 1)):
        with pytest.raises(ValueError, match="in a table"):
            bridge.shift_cells(*args, insert=True, down=True)
    with pytest.raises(ValueError, match="in a table"):
        bridge.shift_cells(4, 0, 4, 0, insert=True, down=False)
    bridge.shift_cells(0, 0, 0, 2, insert=True, down=True)
    assert bridge.get_table_at(6, 0) and bridge.get_table_at(3, 0) and not bridge.get_table_at(2, 0)
    bridge.shift_cells(5, 0, 5, 2, insert=True, down=True)
    assert bridge.get_table_at(7, 0)
    bridge.shift_cells(9, 1, 9, 1, insert=True, down=True)
    bridge.shift_cells(3, 4, 3, 4, insert=True, down=True)


def test_dialog_and_shortcut(qapp, monkeypatch):
    from hms_excel.app import ExcelMainWindow
    from hms_excel.ui.dialogs.shift_cells_dialog import SIDEWAYS, UP_DOWN, ShiftCellsDialog

    win = ExcelMainWindow()
    b = win.bridge
    b.set_cell_input(0, 0, "a")
    b.set_cell_input(0, 1, "b")
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    asked = []

    def answer(dialog):
        asked.append(dialog.choice())
        dialog.choices[SIDEWAYS].setChecked(True)
        return dialog.DialogCode.Accepted

    monkeypatch.setattr(ShiftCellsDialog, "exec", answer)
    win._cmd_insert_shortcut()
    assert asked == [UP_DOWN]
    assert [b.get_cell_raw(0, c) for c in range(3)] == ["", "a", "b"]
    b.set_selection((0, 0), [(0, 0, 2, 0)])
    win._cmd_delete_shortcut()
    assert asked[-1] == SIDEWAYS
    assert [b.get_cell_raw(0, c) for c in range(3)] == ["a", "b", ""]
    win.close()
