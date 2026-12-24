"""Phase 9H parity tests: Formula ScreenTip, SheetTabBar nav & drag reorder, QAT customize & Ctrl+F1, edge auto-scroll, Ctrl+Backspace, and Alt+Down dropdowns."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QEvent, QPoint, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QFontMetrics, QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QApplication, QListWidget, QToolButton

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs.help_dialog import HelpDialog
from hms_excel.ui.formula_editing import (
    active_formula_call,
    format_function_screentip,
    function_signature_map,
)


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


def _send_key(widget, key: Qt.Key, mods: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier, text: str = "") -> None:
    ev = QKeyEvent(QEvent.Type.KeyPress, key, mods, text)
    widget.keyPressEvent(ev)


def test_formula_screentip_parser_and_live_widgets(qapp, qt_warnings) -> None:
    """Verify nested/quoted/array-aware call parsing and FormulaScreenTip on both FormulaBar and CellEditor."""
    # Pure parser edge cases
    assert active_formula_call("=1+2", 4) is None
    assert active_formula_call('=IF(A1="a,b", "ok", "no")', len('=IF(A1="a,b", ')) == ("IF", 1, 3)
    assert active_formula_call('=IF(A1="a""b", SUM(1, 2), {1,2,3})', len('=IF(A1="a""b", SUM(1, ')) == ("SUM", 1, 18)
    assert active_formula_call('=IF(A1="a,b", {1,2,3}, ', len('=IF(A1="a,b", {1,2,3}, ')) == ("IF", 2, 3)
    assert active_formula_call("='My ''Q1''!Sheet'!A1+SUM(A1, ", len("='My ''Q1''!Sheet'!A1+SUM(A1, ")) == ("SUM", 1, 25)
    assert active_formula_call("=_xlfn.XLOOKUP(A1, B:B, C:C", 27) == ("XLOOKUP", 2, 14)

    sigs = function_signature_map()
    plain, rich = format_function_screentip("VLOOKUP", 2, sigs) or ("", "")
    assert plain == "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])"
    assert "<b style='color:#000000;'>col_index_num</b>" in rich

    plain_sum, rich_sum = format_function_screentip("SUM", 5, sigs) or ("", "")
    assert plain_sum == "SUM(number1, [number2], ...)"
    assert "<b style='color:#000000;'>[number2]</b>" in rich_sum
    assert format_function_screentip("TODAY", 0, sigs)[0] == "TODAY()"
    assert "ACCRINT" in sigs

    # Live FormulaBar ScreenTip updates on typing & cursor moves without stealing focus
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    fx = win.formula_bar.fx_input
    fx.setFocus()
    fx.setPlainText("=VLOOKUP(A1, B2:D10, ")
    cur = fx.textCursor()
    cur.setPosition(len("=VLOOKUP(A1, B2:D10, "))
    fx.setTextCursor(cur)
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is True
    assert win.formula_bar.screen_tip.current_function() == "VLOOKUP"
    assert win.formula_bar.screen_tip.current_arg_index() == 2
    assert fx.hasFocus() is True

    # Moving cursor back into arg 0 updates bold argument
    cur.setPosition(len("=VLOOKUP(A1"))
    fx.setTextCursor(cur)
    qapp.processEvents()
    assert win.formula_bar.screen_tip.current_arg_index() == 0

    _send_key(fx, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is False

    # Inline CellEditor ScreenTip works identically and dismisses on commit
    win.grid_canvas.jump_to_a1("B2")
    win.grid_canvas.start_inline_edit("=IF(A1>0, ", mode="edit")
    qapp.processEvents()
    ed = win.grid_canvas.editor
    assert ed.screen_tip.isVisible() is True
    assert ed.screen_tip.current_function() == "IF"
    assert ed.screen_tip.current_arg_index() == 1
    assert ed.hasFocus() is True

    _send_key(ed, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert ed.screen_tip.isVisible() is False

    win.close()
    assert qt_warnings == []


def test_sheet_tab_navigation_drag_reorder_and_ctrl_page(qapp, qt_warnings) -> None:
    """Verify SheetTabBar scroll arrows, Activate Sheet menu, mouse drag reorder, protection guard, and Ctrl+PageUp/Down."""
    win = ExcelMainWindow()
    win.resize(900, 700)
    win.show()
    qapp.processEvents()

    for i in range(2, 16):
        win.sheet_tabs.add_sheet(f"Budget_{i:02d}")
    qapp.processEvents()

    assert win.sheet_tabs.scroll_prev_btn is not None
    assert win.sheet_tabs.scroll_next_btn is not None

    # Scroll left/right across overflowing strip
    win.sheet_tabs.scroll_tabs(0, edge="first")
    qapp.processEvents()
    x0 = win.sheet_tabs._scroll.horizontalScrollBar().value()
    win.sheet_tabs.scroll_tabs(1)
    qapp.processEvents()
    x1 = win.sheet_tabs._scroll.horizontalScrollBar().value()
    assert x1 >= x0
    win.sheet_tabs.scroll_tabs(0, edge="last")
    qapp.processEvents()
    x_end = win.sheet_tabs._scroll.horizontalScrollBar().value()
    assert x_end >= x1

    # Activate Sheet popup lists visible sheets and switches active sheet
    win.sheet_tabs.select_sheet("Sheet1")
    act_menu = win.sheet_tabs.open_activate_sheet_menu()
    qapp.processEvents()
    b05_act = next(a for a in act_menu.actions() if a.text() == "Budget_05")
    b05_act.trigger()
    act_menu.close()
    qapp.processEvents()
    assert win.bridge.active_sheet() == "Budget_05"

    # Mouse drag-to-reorder Sheet1 after Budget_03 (respecting hidden sheets)
    win.bridge.set_sheet_visibility("hidden", sheet="Budget_02")
    qapp.processEvents()
    s1_btn = win.sheet_tabs.tab_button("Sheet1")
    b04_btn = win.sheet_tabs.tab_button("Budget_04")
    assert s1_btn is not None and b04_btn is not None
    start_local = QPointF(s1_btn.width() * 0.5, s1_btn.height() * 0.5)
    start_global = QPointF(s1_btn.mapToGlobal(start_local.toPoint()))
    drop_global = QPointF(b04_btn.mapToGlobal(QPoint(b04_btn.width() - 2, 10)))

    s1_btn.mousePressEvent(
        QMouseEvent(
            QEvent.Type.MouseButtonPress,
            start_local,
            start_global,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    move_local = QPointF(s1_btn.mapFromGlobal(drop_global.toPoint()))
    s1_btn.mouseMoveEvent(
        QMouseEvent(
            QEvent.Type.MouseMove,
            move_local,
            drop_global,
            Qt.MouseButton.NoButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    assert win.sheet_tabs._drag_insert_x is not None
    s1_btn.mouseReleaseEvent(
        QMouseEvent(
            QEvent.Type.MouseButtonRelease,
            move_local,
            drop_global,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    qapp.processEvents()
    assert win.sheet_tabs._drag_insert_x is None
    vis = win.bridge.visible_sheet_names()
    assert vis.index("Sheet1") > vis.index("Budget_03")

    # Protected workbook structure blocks reorder with notice
    win.bridge.protect_workbook(lock_structure=True)
    assert win.sheet_tabs.move_sheet_to_visible_slot("Sheet1", 0) is False
    assert "protect" in win.status_bar.notice_text().lower() or "move sheet" in win.status_bar.notice_text().lower()
    win.bridge.unprotect_workbook()

    # Ctrl+PageDown / Ctrl+PageUp cycles visible sheets without wrapping past ends and skips hidden tabs
    win.sheet_tabs.select_sheet(vis[0])
    win.grid_canvas.setFocus()
    _send_key(win.grid_canvas, Qt.Key.Key_PageUp, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.active_sheet() == vis[0]
    _send_key(win.grid_canvas, Qt.Key.Key_PageDown, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.active_sheet() == vis[1]
    assert win.bridge.active_sheet() != "Budget_02"
    _send_key(win.grid_canvas, Qt.Key.Key_PageUp, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.active_sheet() == vis[0]

    win.close()
    assert qt_warnings == []


def test_qat_customize_menu_ctrl_f1_collapse_and_help(qapp, qt_warnings) -> None:
    """Verify QAT customize dropdown toggles optional QAT actions, Ctrl+F1 toggles Ribbon collapse, and Home stays <= 1200px."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    assert win.ribbon.qat_command_visible("qat.save") is True
    assert win.ribbon.qat_command_visible("qat.undo") is True
    assert win.ribbon.qat_command_visible("qat.redo") is True
    assert win.ribbon.qat_command_visible("qat.new") is False
    assert win.ribbon.qat_command_visible("qat.sort_asc") is False

    qat_menu = win.ribbon.qat_customize_btn.menu()
    assert qat_menu is not None
    qat_menu.aboutToShow.emit()
    qapp.processEvents()

    # Enable New, Quick Print, and Sort A to Z from QAT customize menu
    for label, cmd_id in (("Mới", "qat.new"), ("In nhanh", "qat.quick_print"), ("Sắp xếp A-Z", "qat.sort_asc")):
        act = next(a for a in qat_menu.actions() if a.text() == label)
        act.trigger()
        assert win.ribbon.qat_command_visible(cmd_id) is True

    # Clicking optional QAT Sort A to Z sorts selection cleanly (preserving header row)
    win.bridge.set_range_inputs([(0, 0, "Item"), (1, 0, "Charlie"), (2, 0, "Alice"), (3, 0, "Bob")])
    win.grid_canvas.jump_to_a1("A1:A4")
    win.ribbon.qat_button("qat.sort_asc").click()
    qapp.processEvents()
    assert [win.bridge.get_cell_display(r, 0) for r in range(4)] == ["Item", "Alice", "Bob", "Charlie"]

    # Clicking Quick Print opens Backstage Print view
    win.ribbon.qat_button("qat.quick_print").click()
    qapp.processEvents()
    assert win.is_backstage_open() is True
    win.close_backstage()
    qapp.processEvents()

    # Ctrl+F1 collapses and expands the Ribbon
    assert win.ribbon.is_collapsed() is False
    _send_key(win, Qt.Key.Key_F1, Qt.KeyboardModifier.ControlModifier)
    assert win.ribbon.is_collapsed() is True
    _send_key(win, Qt.Key.Key_F1, Qt.KeyboardModifier.ControlModifier)
    assert win.ribbon.is_collapsed() is False

    # HelpDialog preserves 1 match for Hyperlink and lists Phase 9H shortcuts
    dlg = HelpDialog("shortcuts")
    dlg.filter_edit.setText("Hyperlink")
    assert sum(1 for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)) == 1
    for needle in ("Ctrl+Backspace", "Ctrl+PageUp", "Ctrl+F1", "Alt+Down"):
        dlg.filter_edit.setText(needle)
        assert sum(1 for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)) >= 1
    dlg.close()

    # DirectWrite Home tab width <= 1200 and zero clipping across all tabs
    win.ribbon.select_tab("Home")
    qapp.processEvents()
    if qapp.platformName() != "offscreen":
        assert win.ribbon.minimumSizeHint().width() <= 1200
        assert win.width() <= 1200
    for lbl in win.ribbon.tab_labels():
        win.ribbon.select_tab(lbl)
        qapp.processEvents()
    for _cid, btn in win.ribbon._command_buttons.items():
        txt = btn.text()
        if not txt:
            continue
        fm = QFontMetrics(btn.font())
        ico = btn.iconSize().width() if btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextBesideIcon else 0
        assert max(fm.horizontalAdvance(p) for p in txt.split("\n")) <= btn.width() - ico - 6

    win.close()
    assert qt_warnings == []


def test_edge_auto_scroll_ctrl_backspace_and_alt_down_dropdowns(qapp, qt_warnings) -> None:
    """Verify edge auto-scroll timer during drag, Ctrl+Backspace return-to-active, and Alt+Down DV/Filter/PickFromList."""
    win = ExcelMainWindow()
    win.resize(900, 620)
    win.show()
    qapp.processEvents()

    gc = win.grid_canvas
    gc.jump_to_a1("B2")
    assert gc._top_row == 0

    # Edge auto-scroll during cell drag beyond bottom-right viewport
    b2_rect = gc._cell_rect(1, 1)
    assert b2_rect is not None
    gc.mousePressEvent(
        QMouseEvent(
            QEvent.Type.MouseButtonPress,
            QPointF(b2_rect.center()),
            QPointF(gc.mapToGlobal(b2_rect.center())),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    outside = QPointF(gc.width() + 45.0, gc.height() + 45.0)
    gc.mouseMoveEvent(
        QMouseEvent(
            QEvent.Type.MouseMove,
            outside,
            QPointF(gc.mapToGlobal(outside.toPoint())),
            Qt.MouseButton.NoButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    assert gc._auto_scroll_timer.isActive() is True
    for _ in range(3):
        gc._on_auto_scroll_tick()
    assert gc._top_row >= 3
    assert gc._left_col >= 3
    r0, c0, r1, c1 = gc.selection_range()
    assert (r0, c0) == (1, 1)
    assert r1 > 5 and c1 > 5

    gc.mouseReleaseEvent(
        QMouseEvent(
            QEvent.Type.MouseButtonRelease,
            outside,
            QPointF(gc.mapToGlobal(outside.toPoint())),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    assert gc._auto_scroll_timer.isActive() is False

    # Ctrl+Backspace scrolls back to active cell WITHOUT clearing contents or opening editor
    win.bridge.set_cell_input(1, 1, "AnchorVal")
    gc.jump_to_a1("B2")
    gc.scroll_to(120, 40)
    qapp.processEvents()
    assert gc._top_row == 120 and gc._left_col == 40
    _send_key(gc, Qt.Key.Key_Backspace, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert gc._top_row <= 1 and gc._left_col <= 1
    assert gc.is_editing() is False
    assert win.bridge.get_cell_display(1, 1) == "AnchorVal"

    # Alt+Down: Pick From Drop-down List on contiguous text column (ignores numeric cells)
    win.bridge.set_range_inputs(
        [
            (0, 0, "Header"),
            (1, 0, "Banana"),
            (2, 0, "Apple"),
            (3, 0, "999"),
            (4, 0, "banana"),
        ]
    )
    gc.jump_to_a1("A6")
    _send_key(gc, Qt.Key.Key_Down, Qt.KeyboardModifier.AltModifier)
    qapp.processEvents()
    popup = gc._dv_dropdown_menu
    assert popup is not None and popup.isVisible()
    lst = popup.findChild(QListWidget)
    assert lst is not None
    items = [lst.item(i).text() for i in range(lst.count())]
    assert items == ["Apple", "Banana", "Header"]
    lst.itemActivated.emit(lst.item(0))
    qapp.processEvents()
    assert win.bridge.get_cell_display(5, 0) == "Apple"

    # Alt+Down on Data Validation List opens DV dropdown
    win.bridge.set_validation(
        "A8",
        {"dv_type": "list", "formula1": '"North,South,East"', "show_dropdown": True},
    )
    gc.jump_to_a1("A8")
    _send_key(gc, Qt.Key.Key_Down, Qt.KeyboardModifier.AltModifier)
    qapp.processEvents()
    dv_popup = gc._dv_dropdown_menu
    assert dv_popup is not None
    dv_lst = dv_popup.findChild(QListWidget)
    assert dv_lst is not None
    assert [dv_lst.item(i).text() for i in range(dv_lst.count())] == ["North", "South", "East"]
    dv_popup.close()

    # Alt+Down on AutoFilter header opens AutoFilter popup
    win.bridge.toggle_auto_filter(0, 0, 4, 0, enable=True)
    gc.jump_to_a1("A1")
    _send_key(gc, Qt.Key.Key_Down, Qt.KeyboardModifier.AltModifier)
    qapp.processEvents()
    assert gc._active_filter_popup is not None and gc._active_filter_popup.isVisible()
    gc._active_filter_popup.close()

    win.close()
    assert qt_warnings == []


def test_phase9h_review_regressions(qapp, qt_warnings) -> None:
    """Verify all 4 Phase 9H review fixes: custom loader isolation, editor geometry sync, focusOut/sheet dismiss, and reparent lifetime."""
    # 1. Custom loader passed to function_signature_map must not raise UnboundLocalError or pollute global cache
    class _StubFunc:
        def __init__(self, name: str, params: tuple[str, ...]) -> None:
            self.name = name
            self.com_name = name
            self.params = params
            self.min_args = 1
            self.max_args = 2

    class _CustomLoader:
        worksheet_functions = (_StubFunc("MYCUSTOMFN", ("alpha", "beta")),)

    custom_sigs = function_signature_map(_CustomLoader())  # type: ignore[arg-type]
    assert "MYCUSTOMFN" in custom_sigs
    assert "MYCUSTOMFN" not in function_signature_map()

    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    # 2. Inline CellEditor.screen_tip aligns directly below D8's moved geometry (not stale (0, 0))
    win.grid_canvas.jump_to_a1("D8")
    win.grid_canvas.start_inline_edit("=IF(A1>0, ", mode="edit")
    qapp.processEvents()
    ed = win.grid_canvas.editor
    assert ed.screen_tip.isVisible() is True
    expected_xy = ed.mapToGlobal(QPoint(0, ed.height() + 2))
    actual_xy = (
        win.mapToGlobal(ed.screen_tip.pos())
        if ed.screen_tip.parentWidget() is win
        else ed.screen_tip.pos()
    )
    assert abs(actual_xy.x() - expected_xy.x()) <= 2
    assert abs(actual_xy.y() - expected_xy.y()) <= 2

    # Focusing away from CellEditor to NameBox dismisses CellEditor.screen_tip cleanly
    win.formula_bar.name_box.setFocus()
    qapp.processEvents()
    assert ed.screen_tip.isVisible() is False
    win.grid_canvas.cancel_edit()
    qapp.processEvents()

    # 3. FormulaBar.screen_tip dismisses on focus loss to NameBox, Ctrl+PageDown, and non-pointable canvas click
    win.sheet_tabs.add_sheet("Second")
    win.sheet_tabs.select_sheet("Sheet1")
    fx = win.formula_bar.fx_input
    fx.setFocus()
    fx.setPlainText("=VLOOKUP(A1, ")
    cur = fx.textCursor()
    cur.setPosition(len("=VLOOKUP(A1, "))
    fx.setTextCursor(cur)
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is True

    win.formula_bar.name_box.setFocus()
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is False

    fx.setFocus()
    fx.setPlainText("=VLOOKUP(A1, ")
    cur = fx.textCursor()
    cur.setPosition(len("=VLOOKUP(A1, "))
    fx.setTextCursor(cur)
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is True
    _send_key(win, Qt.Key.Key_PageDown, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is False

    # Non-pointable cursor (=SUM(A1 without comma) clicking already-selected A1 clears tip cleanly
    win.sheet_tabs.select_sheet("Sheet1")
    win.grid_canvas.jump_to_a1("A1")
    fx.setFocus()
    fx.setPlainText("=SUM(A1")
    cur = fx.textCursor()
    cur.setPosition(len("=SUM(A1"))
    fx.setTextCursor(cur)
    qapp.processEvents()
    a1_rect = win.grid_canvas._cell_rect(0, 0)
    assert a1_rect is not None
    win.grid_canvas.mousePressEvent(
        QMouseEvent(
            QEvent.Type.MouseButtonPress,
            QPointF(a1_rect.center()),
            QPointF(win.grid_canvas.mapToGlobal(a1_rect.center())),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    qapp.processEvents()
    assert win.formula_bar.screen_tip.isVisible() is False

    # 4. Reparented FormulaScreenTip survives both owner-first and host-first teardown without RuntimeError
    from PySide6.QtWidgets import QWidget
    from hms_excel.ui.formula_bar import FormulaBar

    host1 = QWidget()
    host1.resize(600, 300)
    fb1 = FormulaBar(host1)
    fb1.resize(500, 32)
    host1.show()
    fb1.fx_input.setFocus()
    fb1.fx_input.setPlainText("=SUM(1, ")
    cur = fb1.fx_input.textCursor()
    cur.setPosition(len("=SUM(1, "))
    fb1.fx_input.setTextCursor(cur)
    qapp.processEvents()
    tip_ref = fb1.screen_tip
    fb1.deleteLater()
    qapp.processEvents()
    assert tip_ref.dismiss() is None
    host1.close()
    host1.deleteLater()
    qapp.processEvents()

    host2 = QWidget()
    host2.resize(600, 300)
    fb2 = FormulaBar()
    fb2.setParent(host2)
    fb2.resize(500, 32)
    host2.show()
    fb2.fx_input.setFocus()
    fb2.fx_input.setPlainText("=SUM(1, ")
    cur = fb2.fx_input.textCursor()
    cur.setPosition(len("=SUM(1, "))
    fb2.fx_input.setTextCursor(cur)
    qapp.processEvents()
    fb2.setParent(None)
    host2.close()
    host2.deleteLater()
    qapp.processEvents()
    fb2.hide()
    fb2.deleteLater()
    qapp.processEvents()

    win.close()
    assert qt_warnings == []
