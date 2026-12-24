"""Phase 9J parity tests: inline column text AutoComplete, Alt+; visible cells, Ctrl+Shift+8 Current Region, Shift+F8 Add mode & multi-range wrapping, scrollbar drag tooltips, Escape drag cancel, and Shift+F9/Ctrl+Alt+F9."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QEvent, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QApplication, QMenu

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs.goto_special import GoToSpecialDialog
from hms_excel.ui.dialogs.help_dialog import HelpDialog


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, _context, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if QApplication.platformName() == "offscreen" and (
                "This plugin does not support" in msg
                or "Point size <= 0 (-0.750000)" in msg
            ):
                return
            if (
                "OleSetClipboard:" in msg
                or "Retrying to obtain clipboard." in msg
                or "Unable to obtain clipboard." in msg
            ):
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def _send_key(
    widget,
    key: Qt.Key,
    mods: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
    text: str = "",
) -> None:
    ev = QKeyEvent(QEvent.Type.KeyPress, key, mods, text)
    widget.keyPressEvent(ev)


def _mouse_event(
    widget,
    etype: QEvent.Type,
    pos: QPointF,
    mods: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
) -> None:
    btn = (
        Qt.MouseButton.NoButton
        if etype == QEvent.Type.MouseMove
        else Qt.MouseButton.LeftButton
    )
    buttons = (
        Qt.MouseButton.NoButton
        if etype == QEvent.Type.MouseButtonRelease
        else Qt.MouseButton.LeftButton
    )
    pos = QPointF(pos)
    ev = QMouseEvent(
        etype,
        pos,
        pos,
        widget.mapToGlobal(pos.toPoint()).toPointF(),
        btn,
        buttons,
        mods,
    )
    if etype == QEvent.Type.MouseButtonPress:
        widget.mousePressEvent(ev)
    elif etype == QEvent.Type.MouseMove:
        widget.mouseMoveEvent(ev)
    elif etype == QEvent.Type.MouseButtonRelease:
        widget.mouseReleaseEvent(ev)


def test_cell_editor_inline_column_text_autocomplete(qapp, qt_warnings) -> None:
    """Verify contiguous column AutoComplete in CellEditor without touching QCompleter startup."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    grid = win.grid_canvas
    ed = grid.editor
    assert ed._completer is None

    b.set_cell_input(0, 0, "Apple")
    b.set_cell_input(1, 0, "Apricot")
    b.set_cell_input(2, 0, "Banana")
    qapp.processEvents()

    # Single initial printable character 'b' on GridCanvas completes to Banana with 'anana' selected
    grid._select_cell_or_extend(3, 0, extend=False)
    _send_key(grid, Qt.Key.Key_B, text="b")
    qapp.processEvents()
    assert grid.is_editing()
    assert ed._completer is None
    assert ed.text() == "Banana"
    assert ed.textCursor().selectedText() == "anana"

    # Pressing Return accepts full suggested entry
    _send_key(ed, Qt.Key.Key_Return)
    qapp.processEvents()
    assert b.get_cell_display(3, 0) == "Banana"

    # Ambiguous prefix ('Ap') does not autocomplete until disambiguated ('App' -> Apple)
    grid._select_cell_or_extend(4, 0, extend=False)
    grid.start_inline_edit("", mode="enter")
    ed.setFocus()
    _send_key(ed, Qt.Key.Key_A, text="A")
    _send_key(ed, Qt.Key.Key_P, text="p")
    qapp.processEvents()
    assert ed.text() == "Ap"
    assert ed.textCursor().selectedText() == ""

    _send_key(ed, Qt.Key.Key_P, text="p")
    qapp.processEvents()
    assert ed.text() == "Apple"
    assert ed.textCursor().selectedText() == "le"

    # Backspace deletes selected suffix without re-completing
    _send_key(ed, Qt.Key.Key_Backspace)
    qapp.processEvents()
    assert ed.text() == "App"
    assert ed.textCursor().selectedText() == ""
    grid.cancel_edit()

    # Formula entry never triggers plain-text AutoComplete
    grid._select_cell_or_extend(5, 0, extend=False)
    grid.start_inline_edit("=", mode="enter")
    assert ed.autocomplete_text_suggestion("=Ap") is None
    grid.cancel_edit()

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_visible_cells_current_region_add_mode_and_multi_range_wrap(qapp, qt_warnings) -> None:
    """Verify Alt+; visible cells, Ctrl+Shift+8 Current Region + GoToSpecial, Shift+F8 Add mode & multi-range Tab/Enter wrap."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    grid = win.grid_canvas

    # Block 1: A1:B2, blank separator col C / row 3, Block 2: D4:E5
    for r in (0, 1):
        for c in (0, 1):
            b.set_cell_input(r, c, f"B1_{r}_{c}")
    b.set_cell_input(3, 3, "B2_top")
    b.set_cell_input(4, 4, "B2_bot")
    b.set_cell_input(3, 0, "A4")
    b.set_cell_input(4, 0, "A5")
    qapp.processEvents()

    # Ctrl+Shift+8 (Ctrl+*) selects Current Region for A2 -> A1:B2
    grid._select_cell_or_extend(1, 0, extend=False)
    _send_key(
        grid,
        Qt.Key.Key_Asterisk,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier,
    )
    qapp.processEvents()
    assert grid.selection_range() == (0, 0, 1, 1)

    # Diagonal blank gap connects D4 and E5 cleanly in Current Region + GoToSpecial radio (anchors on active_cell even with multi-cell selection)
    grid._select_cell_or_extend(1, 1, extend=False)
    b.set_selection((3, 3), [(1, 1, 3, 3)])
    dlg = GoToSpecialDialog(b, grid_canvas=grid)
    dlg.set_cell_type("current_region")
    assert dlg.current_region_radio.isChecked()
    dlg.ok_btn.click()
    qapp.processEvents()
    assert grid.selection_range() == (3, 3, 4, 4)

    # Empty merge (B2:C2) never bridges separate blocks or expands empty neighbor cells
    b.set_cell_input(0, 0, "X")
    b.set_cell_input(0, 1, "")
    b.set_cell_input(1, 0, "")
    b.set_cell_input(1, 1, "")
    b.set_cell_input(2, 3, "Y")
    b.merge_cells(1, 1, 1, 2)
    assert b.current_region_range(0, 0) == (0, 0, 0, 0)
    assert b.current_region_range(0, 3) == (0, 3, 0, 3)
    # Empty merge seed touching unmerged non-empty C4 expands to cover C4
    b.unmerge_cells(1, 1, 1, 2)
    b.set_cell_input(0, 0, "")
    b.set_cell_input(2, 3, "")
    b.merge_cells(12, 0, 14, 2)  # Empty A13:C15
    b.set_cell_input(15, 2, "Z")  # Unmerged C16 touching bottom of empty merge
    assert b.current_region_range(12, 0) == (12, 0, 15, 2)
    b.unmerge_cells(12, 0, 14, 2)
    b.set_cell_input(15, 2, "")
    for r in (0, 1):
        for c in (0, 1):
            b.set_cell_input(r, c, f"B1_{r}_{c}")

    # Protected sheet refusal prevents GoToSpecial Current Region from claiming success
    grid._select_cell_or_extend(3, 3, extend=False)
    b.protect_sheet(allow_select_locked_cells=False, allow_select_unlocked_cells=False)
    assert b.go_to_special("current_region", select=True) == []
    b.unprotect_sheet()

    # Isolated blank cell selects only itself
    grid._select_cell_or_extend(10, 8, extend=False)
    assert grid.select_current_region() == (10, 8, 10, 8)

    # Alt+; Visible Cells Only across A1:A5 when rows 2 and 3 are hidden
    b.set_row_hidden(1, True)
    b.set_row_hidden(2, True)
    grid._select_cell_or_extend(0, 0, extend=False)
    grid._select_cell_or_extend(4, 0, extend=True)
    _send_key(grid, Qt.Key.Key_Semicolon, Qt.KeyboardModifier.AltModifier)
    qapp.processEvents()
    assert b.selection_ranges() == [(0, 0, 0, 0), (3, 0, 3, 0), (4, 0, 4, 0)]
    b.set_row_hidden(1, False)
    b.set_row_hidden(2, False)

    # Shift+F8 Add or Remove Selection mode updates StatusBar and keeps disjoint ranges across clicks
    assert grid.current_mode_text() == "Ready"
    _send_key(grid, Qt.Key.Key_F8, Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    assert grid.add_mode() is True
    assert grid.current_mode_text() == "Add or Remove Selection"
    assert win.status_bar.mode_label.text() == "Thêm/Bớt chọn"

    grid._select_cell_or_extend(0, 0, extend=False)
    c2_rect = grid._cell_rect(0, 2)
    assert c2_rect is not None
    _mouse_event(grid, QEvent.Type.MouseButtonPress, c2_rect.center())
    _mouse_event(grid, QEvent.Type.MouseButtonRelease, c2_rect.center())
    qapp.processEvents()
    assert b.selection_ranges() == [(0, 0, 0, 0), (0, 2, 0, 2)]

    # Re-clicking existing cell in Add mode deduplicates rather than appending duplicates,
    # and Shift+Down preserves prior disjoint ranges via _move_cursor
    _mouse_event(grid, QEvent.Type.MouseButtonPress, c2_rect.center())
    _mouse_event(grid, QEvent.Type.MouseButtonRelease, c2_rect.center())
    assert b.selection_ranges() == [(0, 0, 0, 0), (0, 2, 0, 2)]
    _send_key(grid, Qt.Key.Key_Down, Qt.KeyboardModifier.ShiftModifier)
    assert b.selection_ranges() == [(0, 0, 0, 0), (0, 2, 1, 2)]

    # Merged sub-cell inside single range & multi-range selection advances past merge without trapping
    b.merge_cells(6, 0, 6, 2)  # Merged header A7:C7 inside A7:C9
    grid._bridge.set_selection((6, 0), [(6, 0, 8, 2)])
    qapp.processEvents()
    _send_key(grid, Qt.Key.Key_Tab)
    assert grid.active_cell() == (7, 0)
    _send_key(grid, Qt.Key.Key_Tab, Qt.KeyboardModifier.ShiftModifier)
    assert grid.active_cell() == (6, 0)
    b.unmerge_cells(6, 0, 6, 2)

    b.merge_cells(6, 0, 7, 1)  # A7:B8 merged inside larger [(6, 0, 8, 1), (6, 3, 7, 3)]
    grid._bridge.set_selection((6, 0), [(6, 0, 8, 1), (6, 3, 7, 3)])
    qapp.processEvents()
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (8, 0)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (8, 1)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (6, 3)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (7, 3)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (6, 0)
    _send_key(grid, Qt.Key.Key_Return, Qt.KeyboardModifier.ShiftModifier)
    assert grid.active_cell() == (7, 3)
    _send_key(grid, Qt.Key.Key_Return, Qt.KeyboardModifier.ShiftModifier)
    assert grid.active_cell() == (6, 3)
    _send_key(grid, Qt.Key.Key_Return, Qt.KeyboardModifier.ShiftModifier)
    assert grid.active_cell() == (8, 1)
    b.unmerge_cells(6, 0, 7, 1)

    grid._bridge.set_selection((0, 0), [(0, 0, 1, 0), (0, 2, 1, 2)])
    qapp.processEvents()
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (1, 0)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (0, 2)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (1, 2)
    _send_key(grid, Qt.Key.Key_Return)
    assert grid.active_cell() == (0, 0)

    # F8 and Shift+F8 switch cleanly between Extend Selection and Add or Remove Selection
    _send_key(grid, Qt.Key.Key_F8)
    assert grid.extend_mode() is True and grid.add_mode() is False
    assert grid.current_mode_text() == "Extend Selection"
    _send_key(grid, Qt.Key.Key_F8, Qt.KeyboardModifier.ShiftModifier)
    assert grid.add_mode() is True and grid.extend_mode() is False
    assert grid.current_mode_text() == "Add or Remove Selection"
    _send_key(grid, Qt.Key.Key_F8, Qt.KeyboardModifier.ShiftModifier)
    assert grid.add_mode() is False and win.status_bar.mode_label.text() == "Sẵn sàng"

    # Ctrl+Shift+8 / Alt+; / Shift+F8 do not change selection/mode while inline editor is open
    grid._select_cell_or_extend(0, 0, extend=False)
    grid.start_inline_edit("=", mode="enter")
    _send_key(grid, Qt.Key.Key_Asterisk, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    _send_key(grid, Qt.Key.Key_Semicolon, Qt.KeyboardModifier.AltModifier)
    _send_key(grid, Qt.Key.Key_F8, Qt.KeyboardModifier.ShiftModifier)
    assert grid.is_editing() and grid.add_mode() is False
    assert grid.selection_range() == (0, 0, 0, 0)
    grid.cancel_edit()

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_scrollbar_drag_tooltips_and_escape_drag_cancel(qapp, qt_warnings) -> None:
    """Verify live Row/Column scrollbar drag ScreenTips and Escape cancellation during active mouse drags."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    grid = win.grid_canvas

    # Scrollbar drag ScreenTips
    grid.v_scroll.sliderMoved.emit(124)
    assert grid._active_scroll_tooltip == "Row: 125"
    grid.v_scroll.sliderReleased.emit()
    assert grid._active_scroll_tooltip == ""

    grid.h_scroll.sliderMoved.emit(26)
    assert grid._active_scroll_tooltip == "Column: AA"
    grid.h_scroll.sliderReleased.emit()
    assert grid._active_scroll_tooltip == ""

    # Escape cancels active fill-handle drag without filling target cells
    b.set_cell_input(0, 0, "10")
    b.set_cell_input(1, 0, "20")
    grid._select_cell_or_extend(0, 0, extend=False)
    grid._select_cell_or_extend(1, 0, extend=True)
    qapp.processEvents()
    r1 = grid._cell_rect(1, 0)
    r3 = grid._cell_rect(3, 0)
    assert r1 is not None and r3 is not None
    handle_pos = QPointF(float(r1.right()), float(r1.bottom()))
    _mouse_event(grid, QEvent.Type.MouseButtonPress, handle_pos)
    _mouse_event(grid, QEvent.Type.MouseMove, r3.center())
    assert grid._drag_mode == "fill_handle"
    assert grid._fill_drag_target == (3, 0)

    _send_key(grid, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert grid._drag_mode is None
    assert grid._fill_drag_target is None
    assert b.get_cell_display(2, 0) == ""
    assert b.get_cell_display(3, 0) == ""

    # Escape cancels active cell selection drag and restores previous selection
    a1_rect = grid._cell_rect(0, 0)
    c4_rect = grid._cell_rect(3, 2)
    assert a1_rect is not None and c4_rect is not None
    _mouse_event(grid, QEvent.Type.MouseButtonPress, a1_rect.center())
    _mouse_event(grid, QEvent.Type.MouseMove, c4_rect.center())
    assert grid._drag_mode == "cells"
    assert grid.selection_range() == (0, 0, 3, 2)
    _send_key(grid, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert grid._drag_mode is None

    # Escape cancels active column resize drag without modifying column width
    orig_w = b.get_col_width(0)
    col0_edge = QPointF(float(a1_rect.right()), 10.0)
    _mouse_event(grid, QEvent.Type.MouseButtonPress, col0_edge)
    _mouse_event(grid, QEvent.Type.MouseMove, QPointF(col0_edge.x() + 60.0, 10.0))
    assert grid._drag_mode == "resize_col"
    _send_key(grid, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert grid._drag_mode is None
    assert b.get_col_width(0) == pytest.approx(orig_w)

    # Escape during active formula_point drag cancels both editor and _drag_mode cleanly
    grid._select_cell_or_extend(0, 3, extend=False)
    grid.start_inline_edit("=", mode="enter")
    b1_rect = grid._cell_rect(0, 1)
    assert b1_rect is not None
    _mouse_event(grid, QEvent.Type.MouseButtonPress, b1_rect.center())
    assert grid._drag_mode == "formula_point"
    _send_key(grid.editor, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert grid.is_editing() is False
    assert grid._drag_mode is None

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_recalc_shortcuts_calc_menu_and_help_dialog(qapp, qt_warnings) -> None:
    """Verify Shift+F9, Ctrl+Alt+F9, calc menu actions, DirectWrite Home width, and HelpDialog."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    b.set_calc_mode("manual")
    b.set_cell_input(0, 0, "5")
    b.set_cell_input(0, 1, "=A1*3")
    win._cmd_recalculate()
    assert b.get_cell_display(0, 1) == "15"

    # Manual edit leaves B1 stale until Shift+F9 or Ctrl+Alt+F9
    b.set_cell_input(0, 0, "10")
    assert b.get_cell_display(0, 1) == "15"
    _send_key(win, Qt.Key.Key_F9, Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    assert b.get_cell_display(0, 1) == "30"
    assert "recalculated" in win.status_bar.notice_label.text().lower()

    b.set_cell_input(0, 0, "12")
    assert b.get_cell_display(0, 1) == "30"
    _send_key(
        win,
        Qt.Key.Key_F9,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier,
    )
    qapp.processEvents()
    assert b.get_cell_display(0, 1) == "36"

    # Calc options menu lists Calculate Now, Calculate Sheet, Calculate All
    menu = QMenu(win)
    win._build_calc_options_menu(menu)
    labels = [act.text() for act in menu.actions() if act.text()]
    assert "Tính toán ngay (F9)" in labels
    assert "Tính trang hiện tại (Shift+F9)" in labels
    assert "Tính toàn bộ (Ctrl+Alt+F9)" in labels
    menu.close()

    # HelpDialog preserves Hyperlink == 1 invariant and lists Phase 9J shortcuts
    dlg = HelpDialog("shortcuts")
    dlg.filter_edit.setText("Hyperlink")
    assert (
        sum(
            1
            for r in range(dlg.shortcut_table.rowCount())
            if not dlg.shortcut_table.isRowHidden(r)
        )
        == 1
    )
    for key_needle in ("Shift+F8", "Alt+;", "Shift+F9"):
        dlg.filter_edit.setText(key_needle)
        assert (
            sum(
                1
                for r in range(dlg.shortcut_table.rowCount())
                if not dlg.shortcut_table.isRowHidden(r)
            )
            >= 1
        )
    dlg.close()

    if qapp.platformName() != "offscreen":
        win.ribbon.select_tab("Home")
        qapp.processEvents()
        assert win.ribbon.minimumSizeHint().width() <= 1200

    win.close()
    qapp.processEvents()
    assert qt_warnings == []
