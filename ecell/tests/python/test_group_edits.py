"""Several sheets chosen on their tabs are edited together, as in Excel."""

from __future__ import annotations

import pytest
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow


@pytest.fixture(scope="module")
def qapp():
    return QApplication.instance() or QApplication([])


@pytest.fixture()
def win(qapp):
    window = ExcelMainWindow()
    while len(window.bridge.sheet_names()) < 3:
        window.bridge.add_sheet()
    window.bridge.set_active_sheet(window.bridge.sheet_names()[0])
    yield window
    window.close()


def test_typing_formats_and_undo(win):
    b = win.bridge
    one, two, three = b.sheet_names()[:3]
    b.select_sheets([one, two])
    assert "[Nhóm]" in win.windowTitle()
    win.grid_canvas._commit_cell_text(0, 0, "12/5/2026")
    raws = [b.get_cell_raw(0, 0, sheet=s) for s in (one, two, three)]
    assert raws[0] == raws[1] != "" and raws[2] == ""
    b.set_selection((0, 0), [(0, 0, 1, 1)])
    win._apply_patch({"font": {"bold": True}})
    assert [bool(b.get_cell_style(1, 1, sheet=s)["font"].get("bold")) for s in (one, two, three)] == [
        True, True, False]
    b.undo()
    assert not b.get_cell_style(1, 1, sheet=two)["font"].get("bold")
    b.undo()
    assert [b.get_cell_raw(0, 0, sheet=s) for s in (one, two)] == ["", ""]


def test_rows_widths_clear_and_paste(win):
    b = win.bridge
    one, two, three = b.sheet_names()[:3]
    for s in (one, two, three):
        b.set_cell_input(0, 0, f"in {s}", sheet=s)
    b.select_sheets([one, two])
    b.insert_rows(0)
    assert [b.get_cell_raw(1, 0, sheet=s) != "" for s in (one, two, three)] == [True, True, False]
    b.set_cell_input(0, 0, "x")
    b.set_selection((0, 0), [(0, 0, 0, 0)])
    win.grid_canvas.copy_selection()
    b.set_selection((4, 2), [(4, 2, 4, 2)])
    win.grid_canvas.paste_from_clipboard()
    assert [b.get_cell_raw(4, 2, sheet=s) for s in (one, two, three)] == ["x", "x", ""]
    b.set_page_setup({**b.get_page_setup(), "orientation": "landscape"})
    assert [b.get_page_setup(sheet=s)["orientation"] for s in (one, two, three)] == [
        "landscape", "landscape", "portrait"]
    b.select_sheets([])
    assert "[Nhóm]" not in win.windowTitle()
    b.set_cell_input(0, 0, "only here")
    assert b.get_cell_raw(0, 0, sheet=two) == "x"


def test_a_protected_sheet_stops_the_whole_edit(win):
    b = win.bridge
    one, two = b.sheet_names()[:2]
    b.protect_sheet(sheet=two)
    b.select_sheets([one, two])
    with pytest.raises(ValueError):
        b.set_cell_input(0, 0, "no")
    assert b.get_cell_raw(0, 0) == ""
