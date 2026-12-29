"""Formats of single characters in a cell follow the text wherever it goes."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.rich_text import adapt_runs


def _look(bridge: WorkbookBridge, row: int, col: int, sheet: str | None = None) -> list[tuple[str, str]]:
    runs = bridge.rich_text_runs(row, col, row, col, sheet=sheet).get((row, col), [])
    return [
        (r["text"], "".join(k[0] for k in ("bold", "italic", "underline") if r[k])) for r in runs
    ]


MIXED = [("Gia ", ""), ("đậm", "b")]


@pytest.fixture
def bridge(qapp) -> WorkbookBridge:
    b = WorkbookBridge()
    b.set_cell_input(1, 0, "Gia đậm")
    b.set_rich_texts([(1, 0, [{"text": "Gia "}, {"text": "đậm", "bold": True}])])
    assert _look(b, 1, 0) == MIXED
    return b


def test_formats_follow_inserted_and_deleted_rows_and_columns(bridge):
    bridge.insert_rows(0, 2)
    assert _look(bridge, 3, 0) == MIXED and _look(bridge, 1, 0) == []
    bridge.insert_cols(0, 1)
    assert _look(bridge, 3, 1) == MIXED
    bridge.delete_rows(0, 1)
    assert _look(bridge, 2, 1) == MIXED
    for _ in range(3):
        bridge.undo()
    assert _look(bridge, 1, 0) == MIXED


def test_formats_follow_a_sort_a_copy_and_a_cut(bridge):
    bridge.set_cell_input(0, 0, "Z")
    bridge.sort_range(0, 0, 1, 0, [{"col_offset": 0, "order": "ascending"}], has_header=False)
    assert _look(bridge, 0, 0) == MIXED
    bridge.undo()
    bridge.apply_rich_paste(bridge.copy_rich_snapshot((1, 0, 1, 0)), 5, 3)
    assert _look(bridge, 5, 3) == MIXED and _look(bridge, 1, 0) == MIXED
    bridge.apply_rich_paste(bridge.copy_rich_snapshot((1, 0, 1, 0), cut=True), 7, 0)
    assert _look(bridge, 7, 0) == MIXED and _look(bridge, 1, 0) == []
    bridge.undo()
    assert _look(bridge, 1, 0) == MIXED
    bridge.apply_rich_paste(bridge.copy_rich_snapshot((1, 0, 1, 0)), 9, 0, paste_mode="values")
    assert _look(bridge, 9, 0) == []


def test_new_text_has_no_old_formats(bridge):
    bridge.set_cell_input(1, 0, "")
    bridge.set_cell_input(1, 0, "Gia đậm")
    assert _look(bridge, 1, 0) == []
    bridge.set_cell_input(4, 4, "Gia đậm")
    assert _look(bridge, 4, 4) == []


def test_font_of_the_whole_cell_reaches_its_characters(bridge):
    bridge.apply_style_range(1, 0, 1, 0, {"font": {"italic": True}})
    assert _look(bridge, 1, 0) == [("Gia ", ""), ("đậm", "bi")]
    assert bridge.get_cell_style(1, 0)["font"]["italic"]
    bridge.undo()
    assert _look(bridge, 1, 0) == MIXED
    bridge.apply_style_range(1, 0, 1, 0, {"fill": {"pattern": "solid", "fg_rgb": 255}})
    assert _look(bridge, 1, 0) == MIXED


def test_file_with_formats_written_in_the_cells(qapp, tmp_path: Path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = CellRichText("Giá ", TextBlock(InlineFont(b=True, color="FFFF0000"), "đậm\nxuống"), " <hết>")
    ws["B1"] = "thường"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    bridge = WorkbookBridge()
    bridge.open_file(str(src))
    assert _look(bridge, 0, 0) == [("Giá ", ""), ("đậm\nxuống", "b"), (" <hết>", "")]
    assert bridge.get_cell_raw(0, 1) == "thường"
    bridge.insert_rows(0, 1)
    bridge.save_file(str(out))
    got = load_workbook(out, rich_text=True).active["A2"].value
    assert [str(part) for part in got] == ["Giá ", "đậm\nxuống", " <hết>"]
    assert got[1].font.b and got[1].font.color.rgb == "FFFF0000"


def test_adapt_runs_keeps_what_was_not_retyped():
    runs = [{"text": "Gia "}, {"text": "dam", "bold": True}, {"text": " het"}]
    assert adapt_runs(runs, "Gia dam het")== runs
    assert [r["text"] for r in adapt_runs(runs, "Gia dam lam het")] == ["Gia ", "dam", " lam het"]
    assert [r["text"] for r in adapt_runs(runs, "Gia damm het")] == ["Gia ", "damm", " het"]
    assert [r["text"] for r in adapt_runs(runs, "Gia het")] == ["Gia ", "het"]
    assert [r["text"] for r in adapt_runs(runs, "Moi Gia dam het")] == ["Moi Gia ", "dam", " het"]
    assert adapt_runs(runs, "khac") == []


@pytest.fixture
def window(qapp):
    w = ExcelMainWindow()
    w.show()
    yield w
    w.close()


def _select(editor, start: int, end: int) -> None:
    cur = editor.textCursor()
    cur.setPosition(start)
    cur.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
    editor.setTextCursor(cur)


def test_buttons_change_only_the_selected_characters(window):
    grid, bridge = window.grid_canvas, window.bridge
    grid.start_inline_edit("xin chào bạn", mode="enter")
    _select(grid.editor, 4, 8)
    window._cmd_toggle_bold()
    window._on_ribbon_font_size(20.0)
    assert grid.is_editing()
    grid.editor.commit_requested.emit(grid.editor.text(), 1, 0)
    assert _look(bridge, 0, 0) == [("xin ", ""), ("chào", "b"), (" bạn", "")]
    assert bridge.rich_text_runs(0, 0, 0, 0)[(0, 0)][1]["font_size"] == 20.0
    assert not bridge.get_cell_style(0, 0)["font"]["bold"]

    # Opening the cell again and leaving it changes nothing.
    bridge.set_selection((0, 0), [(0, 0, 0, 0)])
    grid.start_inline_edit()
    assert grid.editor.current_font()["bold"] is False
    _select(grid.editor, 4, 8)
    assert grid.editor.current_font()["bold"] is True
    window._cmd_toggle_bold()
    window._cmd_toggle_italic()
    grid.editor.commit_requested.emit(grid.editor.text(), 1, 0)
    assert _look(bridge, 0, 0) == [("xin ", ""), ("chào", "i"), (" bạn", "")]
    bridge.undo()
    assert _look(bridge, 0, 0) == [("xin ", ""), ("chào", "b"), (" bạn", "")]
    bridge.undo()
    assert bridge.get_cell_raw(0, 0) == ""


def test_next_characters_take_the_chosen_format(window, qtbot):
    grid = window.grid_canvas
    grid.start_inline_edit("ab", mode="enter")
    window._cmd_toggle_bold()
    qtbot.keyClicks(grid.editor, "cd")
    qtbot.keyClick(grid.editor, Qt.Key.Key_Return)
    assert _look(window.bridge, 0, 0) == [("ab", ""), ("cd", "b")]


def test_screen_shows_the_formats(window, qapp):
    grid, bridge = window.grid_canvas, window.bridge
    bridge.set_cell_input(2, 1, "MMMM")
    bridge.set_selection((9, 9), [(9, 9, 9, 9)])
    qapp.processEvents()

    def red() -> int:
        img = grid.grab().toImage()
        return sum(
            1
            for y in range(img.height())
            for x in range(img.width())
            if (c := img.pixelColor(x, y)).red() > 200 and c.green() < 60 and c.blue() < 60
        )

    before = red()
    bridge.set_rich_texts([(2, 1, [{"text": "MM"}, {"text": "MM", "bold": True, "color": "FF0000"}])])
    grid.update()
    assert red() > before + 20


def test_filling_down_copies_all_formats(qapp):
    from hms_excel.app import ExcelMainWindow

    win = ExcelMainWindow()
    b = win.bridge
    b.set_cell_input(0, 0, "Gia dam")
    b.apply_style_range(0, 0, 0, 0, {"fill": {"fg_color": 0xFFFF00, "pattern": "solid"}})
    b.set_rich_texts([(0, 0, [{"text": "Gia "}, {"text": "dam", "bold": True}])])
    b.set_selection((0, 0), [(0, 0, 2, 0)])
    assert win.grid_canvas.fill_down_selection()
    for r in (1, 2):
        assert b.rich_text_runs(r, 0, r, 0)[(r, 0)][1]["bold"]
        assert b.get_cell_style(r, 0)["fill"] == b.get_cell_style(0, 0)["fill"]
    b.undo()
    assert b.get_cell_raw(1, 0) == ""
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    win.grid_canvas.fill_down_drag(3, 0)
    assert b.rich_text_runs(3, 0, 3, 0)[(3, 0)][1]["bold"]
    b.apply_style_range(0, 3, 0, 3, {"num_format": "@"})
    b.enter_user_texts([(0, 3, "007")])
    b.set_selection((0, 3), [(0, 3, 1, 3)])
    assert win.grid_canvas.fill_down_selection()
    assert b.get_cell_display(1, 3) == "007"
    win.close()
