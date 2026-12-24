"""Phase 9G parity tests: smart AutoFill series & Ctrl+drag, Ctrl+Enter batch entry, End/F8/Alt+Page nav, Ctrl+Shift+U FormulaBar, StatusBar customization, and remaining Ribbon split menus."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QFontMetrics, QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QApplication, QToolButton

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs import HelpDialog
from hms_excel.ui.fill_series import resolve_series_fill_values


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
    target,
    key: int,
    modifiers: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
    text: str = "",
) -> None:
    ev = QKeyEvent(QKeyEvent.Type.KeyPress, key, modifiers, text)
    QApplication.sendEvent(target, ev)


def _trigger_menu_action(menu, text_prefix: str) -> None:
    menu.aboutToShow.emit()
    for act in menu.actions():
        if act.text() == text_prefix or act.text().startswith(text_prefix):
            act.trigger()
            return
    raise AssertionError(f"Action {text_prefix!r} not in {[a.text() for a in menu.actions()]}")


def test_smart_autofill_series_unit_and_canvas_ctrl_drag(qapp, qt_warnings) -> None:
    """Verify AutoFill series for months, weekdays, quarters, dates, text+int patterns, and Ctrl+drag toggle."""
    # Direct resolver unit coverage (forward + reverse + case preservation)
    assert resolve_series_fill_values([("January", "January", "January")], [1, 2, 3]) == [
        "February",
        "March",
        "April",
    ]
    assert resolve_series_fill_values([("MARCH", "MARCH", "MARCH")], [-1, -2, -3]) == [
        "FEBRUARY",
        "JANUARY",
        "DECEMBER",
    ]
    assert resolve_series_fill_values([("mon", "mon", "mon")], [1, 2, 6, 7]) == [
        "tue",
        "wed",
        "sun",
        "mon",
    ]
    assert resolve_series_fill_values([("Q1", "Q1", "Q1")], [1, 2, 3, 4]) == [
        "Q2",
        "Q3",
        "Q4",
        "Q1",
    ]
    assert resolve_series_fill_values([("2026-01-30", "2026-01-30", "2026-01-30")], [1, 2]) == [
        "2026-01-31",
        "2026-02-01",
    ]
    assert resolve_series_fill_values(
        [("2026-01-01", "2026-01-01", "2026-01-01"), ("2026-01-08", "2026-01-08", "2026-01-08")],
        [2, 3],
    ) == ["2026-01-15", "2026-01-22"]
    assert resolve_series_fill_values([("Row-08", "Row-08", "Row-08")], [1, 2, 3]) == [
        "Row-09",
        "Row-10",
        "Row-11",
    ]
    assert resolve_series_fill_values(
        [("Week 1", "Week 1", "Week 1"), ("Week 3", "Week 3", "Week 3")],
        [2, 3],
    ) == ["Week 5", "Week 7"]

    # End-to-end GridCanvas fill drag + Ctrl+drag copy/series toggle
    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 0, "Jan")
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.fill_down_drag(3, 0)
    assert [win.bridge.get_cell_value(r, 0) for r in range(4)] == ["Jan", "Feb", "Mar", "Apr"]

    win.bridge.set_cell_input(0, 1, "Item 1")
    win.grid_canvas.jump_to_a1("B1")
    win.grid_canvas.fill_down_drag(0, 3)  # Horizontal fill right
    assert [win.bridge.get_cell_value(0, c) for c in range(1, 4)] == ["Item 1", "Item 2", "Item 3"]

    # Single number repeats by default, Ctrl+drag increments +1
    win.bridge.set_cell_input(2, 2, "5")
    win.grid_canvas.jump_to_a1("C3")
    win.grid_canvas.fill_down_drag(4, 2)
    assert [win.bridge.get_cell_value(r, 2) for r in (2, 3, 4)] == [5, 5, 5]

    win.grid_canvas.jump_to_a1("C3")
    win.grid_canvas.fill_down_drag(4, 2, invert_copy_series=True)
    assert [win.bridge.get_cell_value(r, 2) for r in (2, 3, 4)] == [5, 6, 7]

    # Arithmetic pair increments by default, Ctrl+drag repeats pattern
    win.bridge.set_range_inputs([(2, 3, "10"), (3, 3, "20")])
    win.grid_canvas.jump_to_a1("D3:D4")
    win.grid_canvas.fill_down_drag(5, 3, invert_copy_series=True)
    assert [win.bridge.get_cell_value(r, 3) for r in (2, 3, 4, 5)] == [10, 20, 10, 20]

    # Mouse fill_handle drag holding Ctrl increments single number
    win.bridge.set_cell_input(6, 0, "100")
    win.grid_canvas.jump_to_a1("A7")
    qapp.processEvents()
    a7_rect = win.grid_canvas._cell_rect(6, 0)
    a9_rect = win.grid_canvas._cell_rect(8, 0)
    assert a7_rect is not None and a9_rect is not None
    p_start = QPointF(float(a7_rect.x() + a7_rect.width()), float(a7_rect.y() + a7_rect.height()))
    p_end = QPointF(a9_rect.center())
    ctrl = Qt.KeyboardModifier.ControlModifier
    win.grid_canvas.mousePressEvent(QMouseEvent(QMouseEvent.Type.MouseButtonPress, p_start, p_start, Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, ctrl))
    win.grid_canvas.mouseMoveEvent(QMouseEvent(QMouseEvent.Type.MouseMove, p_end, p_end, Qt.MouseButton.NoButton, Qt.MouseButton.LeftButton, ctrl))
    win.grid_canvas.mouseReleaseEvent(QMouseEvent(QMouseEvent.Type.MouseButtonRelease, p_end, p_end, Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton, ctrl))
    assert [win.bridge.get_cell_value(r, 0) for r in (6, 7, 8)] == [100, 101, 102]

    win.close()
    assert qt_warnings == []


def test_ctrl_enter_batch_entry_editor_formula_bar_and_guards(qapp, qt_warnings) -> None:
    """Ctrl+Enter in CellEditor or FormulaBar fills all selected cells (shifting formulas) without moving cursor."""
    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    for r in range(4):
        win.bridge.set_cell_input(r, 0, str((r + 1) * 10))

    # Inline CellEditor Ctrl+Enter across B1:C3 shifts =A1*2 relative to anchor B1
    win.grid_canvas.jump_to_a1("B1:C3")
    win.grid_canvas.start_inline_edit("=A1*2", mode="enter")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    assert win.grid_canvas.is_editing() is False
    assert win.bridge.selection_range() == (0, 1, 2, 2)
    assert win.bridge.active_cell() == (0, 1)
    assert win.bridge.get_cell_raw(0, 1) == "=A1*2"
    assert win.bridge.get_cell_raw(1, 1) == "=A2*2"
    assert win.bridge.get_cell_raw(2, 2) == "=B3*2"
    assert win.bridge.get_cell_value(0, 1) == 20
    assert win.bridge.get_cell_value(2, 2) == 120  # =B3*2 -> B3 (=A3*2=60) * 2 = 120

    # Disjoint selection + Ctrl+Z atomic undo
    win.bridge.set_selection((5, 0), [(5, 0, 5, 1), (7, 0, 7, 0)])
    win.grid_canvas.start_inline_edit("Tag\nTwo", mode="edit")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_value(5, 0) == "Tag\nTwo"
    assert win.bridge.get_cell_value(5, 1) == "Tag\nTwo"
    assert win.bridge.get_cell_value(7, 0) == "Tag\nTwo"
    assert win.bridge.get_cell_style(5, 0)["alignment"]["wrap_text"] is True
    _send_key(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(5, 0) == ""
    assert win.bridge.get_cell_raw(7, 0) == ""

    # FormulaBar Ctrl+Enter batch commit
    win.grid_canvas.jump_to_a1("E1:F2")
    win.formula_bar.fx_input.setPlainText("BatchVal")
    _send_key(win.formula_bar.fx_input, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_value(0, 4) == "BatchVal"
    assert win.bridge.get_cell_value(1, 5) == "BatchVal"
    assert win.bridge.selection_range() == (0, 4, 1, 5)

    # Partial merge & protected sheet guards reject without partial corruption
    win.bridge.merge_cells(9, 0, 9, 1)
    win.bridge.set_selection((8, 0), [(8, 0, 9, 0)])  # partial overlap with A10:B10
    win.grid_canvas.commit_batch_edit("Blocked")
    assert win.bridge.get_cell_raw(8, 0) == ""

    win.bridge.protect_sheet()
    win.grid_canvas.jump_to_a1("D9:D10")
    win.grid_canvas.commit_batch_edit("ProtectedBlocked")
    assert win.bridge.get_cell_raw(8, 3) == ""
    win.bridge.unprotect_sheet()

    win.close()
    assert qt_warnings == []


def test_end_mode_f8_extend_alt_page_nav_and_ctrl_shift_u(qapp, qt_warnings) -> None:
    """Verify End Mode indicator & jump, F8 Extend Selection mode, Alt+PageDown/Up, and Ctrl+Shift+U."""
    win = ExcelMainWindow()
    win.resize(900, 600)
    win.show()
    qapp.processEvents()

    for c in range(4):
        win.bridge.set_cell_input(0, c, f"H{c}")
    win.bridge.set_cell_input(3, 2, "BottomRight")

    # End Mode: End -> Right jumps to D1 and resets to Ready
    win.grid_canvas.jump_to_a1("A1")
    _send_key(win.grid_canvas, Qt.Key.Key_End)
    assert win.status_bar.mode_text() == "Chế độ End"
    _send_key(win.grid_canvas, Qt.Key.Key_Right)
    assert win.bridge.active_cell() == (0, 3)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # End -> Home jumps to last used cell (3, 3)
    win.grid_canvas.jump_to_a1("A1")
    _send_key(win.grid_canvas, Qt.Key.Key_End)
    assert win.status_bar.mode_text() == "Chế độ End"
    _send_key(win.grid_canvas, Qt.Key.Key_Home)
    assert win.bridge.active_cell() == (3, 3)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # F8 Extend Selection mode expands selection on Arrow keys without Shift and clears on Escape
    win.grid_canvas.jump_to_a1("B2")
    _send_key(win.grid_canvas, Qt.Key.Key_F8)
    assert win.status_bar.mode_text() == "Mở rộng chọn"
    _send_key(win.grid_canvas, Qt.Key.Key_Right)
    _send_key(win.grid_canvas, Qt.Key.Key_Down)
    assert win.bridge.selection_range() == (1, 1, 2, 2)
    _send_key(win.grid_canvas, Qt.Key.Key_Escape)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # Alt+PageDown / Alt+PageUp horizontal viewport page movement
    win.grid_canvas.jump_to_a1("A1")
    _send_key(win.grid_canvas, Qt.Key.Key_PageDown, Qt.KeyboardModifier.AltModifier)
    right_col = win.bridge.active_cell()[1]
    assert right_col >= 5
    _send_key(win.grid_canvas, Qt.Key.Key_PageUp, Qt.KeyboardModifier.AltModifier)
    assert win.bridge.active_cell()[1] == 0

    # Ctrl+Shift+U expands and collapses FormulaBar
    assert win.formula_bar.is_expanded() is False
    _send_key(win, Qt.Key.Key_U, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert win.formula_bar.is_expanded() is True
    _send_key(win, Qt.Key.Key_U, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert win.formula_bar.is_expanded() is False

    win.close()
    assert qt_warnings == []


def test_status_bar_stats_customize_ribbon_menus_and_help(qapp, qt_warnings) -> None:
    """Verify StatusBar Count/Min/Max/Numerical Count + customize menu, Ribbon CF/Calc/Zoom split menus, and Help rows."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # Non-numeric selection shows Count: 2; single text cell hides aggregates
    win.bridge.set_range_inputs([(0, 0, "Alpha"), (1, 0, "Beta"), (2, 0, "10"), (3, 0, "30")])
    win.grid_canvas.jump_to_a1("A1")
    assert win.status_bar.aggregate_text() == ""
    win.grid_canvas.jump_to_a1("A1:A2")
    assert win.status_bar.aggregate_text() == "Số lượng: 2"

    # Mixed selection + enabling Numerical Count, Min, Max via customize menu
    win.grid_canvas.jump_to_a1("A1:A4")
    agg_default = win.status_bar.aggregate_text()
    assert "Trung bình: 20" in agg_default
    assert "Số lượng: 4" in agg_default
    assert "Tổng: 40" in agg_default

    cust_menu = win.status_bar.build_customize_menu()
    for lbl in ("Đếm số", "Nhỏ nhất", "Lớn nhất"):
        _trigger_menu_action(cust_menu, lbl)
    agg_full = win.status_bar.aggregate_text()
    assert "Đếm số: 2" in agg_full
    assert "TN: 10" in agg_full
    assert "LN: 30" in agg_full
    cust_menu.deleteLater()

    # Ribbon home.cond_format split menu quick rules + clear
    cf_btn = win.ribbon.command_button("home.cond_format")
    assert cf_btn is not None
    assert cf_btn.popupMode() == QToolButton.ToolButtonPopupMode.MenuButtonPopup
    cf_menu = cf_btn.menu()
    assert cf_menu is not None
    cf_menu.aboutToShow.emit()
    win.grid_canvas.jump_to_a1("A3:A4")
    # Submenu Data Bars -> Blue Data Bar
    bars_act = next(a for a in cf_menu.actions() if a.text() == "Thanh dữ liệu")
    _trigger_menu_action(bars_act.menu(), "Thanh dữ liệu Xanh dương")
    rules = win.bridge.list_cf_rules()
    assert len(rules) == 1 and rules[0]["kind"] == "data_bar"
    _trigger_menu_action(cf_menu, "Thang màu")
    assert any(r["kind"] == "color_scale" for r in win.bridge.list_cf_rules())
    _trigger_menu_action(cf_menu, "Bộ biểu tượng")
    assert any(r["kind"] == "icon_set" for r in win.bridge.list_cf_rules())
    clr_act = next(a for a in cf_menu.actions() if a.text() == "Xóa quy tắc")
    _trigger_menu_action(clr_act.menu(), "Xóa quy tắc khỏi toàn bộ trang tính")
    assert win.bridge.list_cf_rules() == []

    # Formulas Calculation Options menu
    calc_btn = win.ribbon.command_button("formulas.calc_options")
    assert calc_btn is not None and calc_btn.menu() is not None
    _trigger_menu_action(calc_btn.menu(), "Thủ công")
    assert win.bridge.get_calc_mode() == "manual"
    _trigger_menu_action(calc_btn.menu(), "Tự động")
    assert win.bridge.get_calc_mode() == "auto"

    # View Zoom 100% split menu
    zoom_btn = win.ribbon.command_button("view.zoom_100")
    assert zoom_btn is not None and zoom_btn.menu() is not None
    win.status_bar.set_zoom_percent(150)
    _trigger_menu_action(zoom_btn.menu(), "Phóng to 100%")
    assert win.status_bar.zoom_percent() == 100

    # HelpDialog filter regression ("Hyperlink" == 1 row) + Phase 9G rows
    dlg = HelpDialog("shortcuts")
    dlg.filter_edit.setText("Hyperlink")
    assert sum(1 for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)) == 1
    for needle in ("Ctrl+Enter", "Ctrl+Shift+U", "End, Arrow", "Alt+PageUp"):
        dlg.filter_edit.setText(needle)
        assert sum(1 for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)) >= 1
    dlg.close()

    # Verify Home tab fits <= 1200px without label clipping on Windows DirectWrite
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


def test_phase9g_review_regressions(qapp, qt_warnings) -> None:
    """Verify all 5 Phase 9G review fixes across menu cleanup, fill patterns, nav modes, batch guards, and StatusBar."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # 1. Repeated aboutToShow on home.cond_format must not leak child QMenu instances
    cf_menu = win.ribbon.command_button("home.cond_format").menu()
    cf_menu.aboutToShow.emit()
    qapp.processEvents()
    baseline_submenus = len(cf_menu.findChildren(type(cf_menu)))
    for _ in range(5):
        cf_menu.aboutToShow.emit()
        qapp.processEvents()
    assert len(cf_menu.findChildren(type(cf_menu))) == baseline_submenus

    # 2. Smart AutoFill edge cases: double-minus avoidance, negative-crossing signed whitespace, May short/full, 001 pad, overflow
    assert resolve_series_fill_values([("Row-08", "Row-08", "Row-08")], [-9]) is None
    assert resolve_series_fill_values([("Prefix -5", "Prefix -5", "Prefix -5"), ("Prefix -4", "Prefix -4", "Prefix -4")], [2, 5, 6]) == [
        "Prefix -3",
        "Prefix 0",
        "Prefix 1",
    ]
    assert resolve_series_fill_values([("Item 0", "Item 0", "Item 0"), ("Item -1", "Item -1", "Item -1")], [2, 3]) == [
        "Item -2",
        "Item -3",
    ]
    assert resolve_series_fill_values([("May", "May", "May"), ("Jun", "Jun", "Jun")], [2]) == ["Jul"]
    assert resolve_series_fill_values([("May", "May", "May"), ("June", "June", "June")], [2]) == ["July"]
    assert resolve_series_fill_values([("001", "001", "001")], [1, 2]) == ["002", "003"]
    assert resolve_series_fill_values([("9999-12-31", "9999-12-31", "9999-12-31")], [1]) is None
    assert resolve_series_fill_values([("=A1", 10, "=A1")], [1, 2]) is None

    # 3 & 4. Merge anchor on End->Home / Ctrl+End, Extend Selection F8 + click/Home, End reset on Tab/click/edit
    win.bridge.set_cell_input(0, 0, "TopLeft")
    win.bridge.set_cell_input(5, 0, "Row6")
    win.bridge.set_cell_input(3, 4, "ColE")
    win.bridge.set_cell_input(4, 3, "EndCorner")
    win.bridge.merge_cells(4, 3, 5, 4)  # D5:E6; used_range()[1] == (5, 4) inside merge
    win.grid_canvas.jump_to_a1("A1")
    _send_key(win.grid_canvas, Qt.Key.Key_End)
    _send_key(win.grid_canvas, Qt.Key.Key_Home)
    assert win.bridge.active_cell() == (4, 3)
    assert win.bridge.selection_range() == (4, 3, 5, 4)

    # End Mode resets cleanly on Tab, mouse click, and typing
    _send_key(win.grid_canvas, Qt.Key.Key_End)
    assert win.status_bar.mode_text() == "Chế độ End"
    _send_key(win.grid_canvas, Qt.Key.Key_Tab)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    _send_key(win.grid_canvas, Qt.Key.Key_End)
    c2_rect = win.grid_canvas._cell_rect(1, 2)
    assert c2_rect is not None
    win.grid_canvas.mousePressEvent(
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(c2_rect.center()),
            QPointF(c2_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    assert win.status_bar.mode_text() == "Sẵn sàng"

    _send_key(win.grid_canvas, Qt.Key.Key_End)
    win.grid_canvas.start_inline_edit("Hi", mode="enter")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # F8 + click extends selection from anchor; Ctrl+End under locked-cell protection stays in sync
    win.grid_canvas.jump_to_a1("A1")
    _send_key(win.grid_canvas, Qt.Key.Key_F8)
    b2_rect = win.grid_canvas._cell_rect(1, 1)
    assert b2_rect is not None
    win.grid_canvas.mousePressEvent(
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(b2_rect.center()),
            QPointF(b2_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
    )
    assert win.bridge.selection_range() == (0, 0, 1, 1)
    _send_key(win.grid_canvas, Qt.Key.Key_Escape)

    win.bridge.set_cell_protection(0, 0, 0, 0, locked=False, hidden=False)
    win.bridge.set_cell_protection(10, 0, 10, 0, locked=False, hidden=False)
    win.bridge.protect_sheet(allow_select_locked_cells=False)
    win.grid_canvas.jump_to_a1("A1")
    _send_key(win.grid_canvas, Qt.Key.Key_End, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.selection_range() == win.grid_canvas.selection_range()
    win.bridge.unprotect_sheet()

    # Ctrl+Enter with non-top-left active cell (C3 inside B2:C3), full-col guard, and protected unlocked multiline
    win.bridge.set_cell_input(0, 0, "5")
    win.bridge.set_cell_input(0, 1, "7")
    win.bridge.set_selection((2, 2), [(1, 1, 2, 2)])  # active C3 inside B2:C3
    win.grid_canvas.start_inline_edit("=D3*10", mode="enter")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(2, 2) == "=D3*10"
    assert win.bridge.get_cell_raw(1, 1) == "=C2*10"
    assert win.bridge.active_cell() == (2, 2)
    assert win.bridge.selection_range() == (1, 1, 2, 2)

    win.bridge.set_selection((0, 0), [(0, 0, 1_048_575, 0)])
    win.grid_canvas.commit_batch_edit("TooBig")
    assert "too large" in win.status_bar.notice_text().lower()

    win.bridge.protect_sheet(allow_format_cells=False, allow_format_rows=False)
    win.bridge.set_selection((10, 0), [(10, 0, 10, 0)])
    win.grid_canvas.commit_batch_edit("LineA\nLineB")
    assert win.bridge.get_cell_raw(10, 0) == "LineA\nLineB"
    win.bridge.unprotect_sheet()

    # Ctrl+Shift+U works even when fx_input is focused; selection_numeric_stats stays a 3-tuple
    win.formula_bar.fx_input.setFocus()
    qapp.processEvents()
    _send_key(win, Qt.Key.Key_U, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert win.formula_bar.is_expanded() is True
    avg, cnt, tot = win.bridge.selection_numeric_stats([(0, 0, 0, 1)])
    assert (avg, cnt, tot) == (6.0, 2, 12.0)

    win.close()
    assert qt_warnings == []
