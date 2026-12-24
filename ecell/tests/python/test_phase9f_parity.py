"""Phase 9F parity tests: Ribbon split galleries & color palettes, double-click fill handle, border drag move/Ctrl+copy, inline Alt+Enter multiline editor, and Ctrl+Y / Ctrl+' / Ctrl+\" / Shift+F10 / Shift+F11."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QFontMetrics, QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QApplication, QToolButton

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs import HelpDialog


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


def _mouse_event(
    etype: QMouseEvent.Type,
    pos: QPointF,
    btn: Qt.MouseButton = Qt.MouseButton.LeftButton,
    buttons: Qt.MouseButton = Qt.MouseButton.LeftButton,
    mods: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
) -> QMouseEvent:
    return QMouseEvent(etype, pos, pos, btn, buttons, mods)


def _trigger_menu_action(menu, text_prefix: str) -> None:
    menu.aboutToShow.emit()
    for act in menu.actions():
        if act.text() == text_prefix or act.text().startswith(text_prefix):
            act.trigger()
            return
    raise AssertionError(f"Action starting with {text_prefix!r} not found in {[a.text() for a in menu.actions()]}")


def test_ribbon_split_menus_lazy_palettes_and_clipping(qapp, qt_warnings) -> None:
    """Verify Ribbon split menus stay lazy at startup, execute palettes/actions, and never clip."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    assert win.ribbon._built_tabs == {0}

    split_cmds = (
        "home.paste",
        "home.borders",
        "home.fill_color",
        "home.font_color",
        "home.merge_center",
        "home.clear",
        "home.autosum",
        "formulas.autosum",
        "view.freeze_panes",
        "layout.margins",
        "layout.orientation",
        "layout.size",
        "layout.print_area",
        "layout.breaks",
    )
    for cid in split_cmds:
        assert cid in win.ribbon._menu_builders

    for cid in (
        "home.paste",
        "home.borders",
        "home.fill_color",
        "home.font_color",
        "home.merge_center",
        "home.clear",
        "home.autosum",
    ):
        btn = win.ribbon.command_button(cid)
        assert btn is not None
        assert btn.popupMode() == QToolButton.ToolButtonPopupMode.MenuButtonPopup
        assert btn.menu() is not None

    # Color palettes: Fill Color swatch + No Fill; Font Color swatch + Automatic
    win.grid_canvas.jump_to_a1("A1")
    fill_menu = win.ribbon.command_button("home.fill_color").menu()
    fill_menu.aboutToShow.emit()
    swatches = fill_menu.findChildren(QToolButton)
    assert len(swatches) >= 70
    blue_btn = next(b for b in swatches if "#4472C4" in b.toolTip())
    blue_btn.click()
    assert win.bridge.get_cell_style(0, 0)["fill"]["fg_rgb"] == 0x4472C4
    assert win._active_fill_rgb == 0x4472C4
    _trigger_menu_action(fill_menu, "Không màu nền")
    assert win.bridge.get_cell_style(0, 0)["fill"]["pattern"] == "none"

    font_menu = win.ribbon.command_button("home.font_color").menu()
    font_menu.aboutToShow.emit()
    font_swatches = font_menu.findChildren(QToolButton)
    red_btn = next(b for b in font_swatches if "#C00000" in b.toolTip())
    red_btn.click()
    assert win.bridge.get_cell_style(0, 0)["font"]["color_rgb"] == 0xC00000
    _trigger_menu_action(font_menu, "Tự động")
    assert win.bridge.get_cell_style(0, 0)["font"]["color_rgb"] is None

    # Borders menu presets
    win.grid_canvas.jump_to_a1("B2:C3")
    borders_menu = win.ribbon.command_button("home.borders").menu()
    _trigger_menu_action(borders_menu, "Viền ngoài")
    assert win.bridge.get_cell_style(1, 1)["borders"]["top"]["line_style"] == "continuous"
    assert win.bridge.get_cell_style(1, 1)["borders"]["bottom"]["line_style"] == "none"
    _trigger_menu_action(borders_menu, "Không viền")
    assert win.bridge.get_cell_style(1, 1)["borders"]["top"]["line_style"] == "none"

    # Merge Across / Unmerge
    win.grid_canvas.jump_to_a1("D2:E3")
    merge_menu = win.ribbon.command_button("home.merge_center").menu()
    _trigger_menu_action(merge_menu, "Gộp theo hàng ngang")
    merges = sorted(win.bridge.merged_ranges())
    assert (1, 3, 1, 4) in merges and (2, 3, 2, 4) in merges
    _trigger_menu_action(merge_menu, "Bỏ gộp ô")
    assert win.bridge.merged_ranges() == []

    # AutoSum / Average / Max
    win.bridge.set_cell_input(0, 5, "10")
    win.bridge.set_cell_input(1, 5, "30")
    win.grid_canvas.jump_to_a1("F3")
    sum_menu = win.ribbon.command_button("home.autosum").menu()
    _trigger_menu_action(sum_menu, "Trung bình (Average)")
    assert win.bridge.get_cell_raw(2, 5) == "=AVERAGE(F1:F2)"
    assert win.bridge.get_cell_value(2, 5) == pytest.approx(20.0)

    # Clear dropdown modes (Formats, Contents, Comments, Hyperlinks, All)
    win.bridge.set_cell_input(4, 0, "KeepOrClear")
    win.bridge.apply_style_range(4, 0, 4, 0, {"font": {"bold": True}})
    win.bridge.set_comment(4, 0, "Note 1")
    win.bridge.set_cell_hyperlink(4, 0, "https://example.com")
    win.grid_canvas.jump_to_a1("A5")
    clear_menu = win.ribbon.command_button("home.clear").menu()
    _trigger_menu_action(clear_menu, "Xóa định dạng")
    assert win.bridge.get_cell_style(4, 0)["font"]["bold"] is False
    assert win.bridge.get_cell_raw(4, 0) == "KeepOrClear"
    _trigger_menu_action(clear_menu, "Xóa bình luận & ghi chú")
    assert win.bridge.get_cell_comment(4, 0) is None
    _trigger_menu_action(clear_menu, "Xóa siêu liên kết")
    assert win.bridge.get_cell_hyperlink_info(4, 0) is None
    _trigger_menu_action(clear_menu, "Xóa tất cả")
    assert win.bridge.get_cell_raw(4, 0) == ""

    # View Freeze Panes dropdown
    win.grid_canvas.jump_to_a1("C4")
    freeze_menu = win.ribbon.command_button("view.freeze_panes").menu()
    _trigger_menu_action(freeze_menu, "Cố định hàng đầu")
    assert win.bridge.get_freeze_panes() == (1, 0)
    _trigger_menu_action(freeze_menu, "Cố định cột đầu")
    assert win.bridge.get_freeze_panes() == (0, 1)
    _trigger_menu_action(freeze_menu, "Bỏ cố định khung")
    assert win.bridge.get_freeze_panes() == (0, 0)

    # Page Layout dropdowns
    orient_menu = win.ribbon.command_button("layout.orientation").menu()
    _trigger_menu_action(orient_menu, "Ngang")
    assert win.bridge.get_page_setup()["orientation"] == "landscape"
    size_menu = win.ribbon.command_button("layout.size").menu()
    _trigger_menu_action(size_menu, "A4")
    assert win.bridge.get_page_setup()["paper_size"] == "a4"
    margins_menu = win.ribbon.command_button("layout.margins").menu()
    _trigger_menu_action(margins_menu, "Hẹp")
    assert win.bridge.get_page_setup()["margins"]["left"] == pytest.approx(0.25)
    win.grid_canvas.jump_to_a1("A1:C5")
    pa_menu = win.ribbon.command_button("layout.print_area").menu()
    _trigger_menu_action(pa_menu, "Đặt vùng in")
    assert win.bridge.get_print_area() == [(0, 0, 4, 2)]
    _trigger_menu_action(pa_menu, "Xóa vùng in")
    assert win.bridge.get_print_area() == []
    win.grid_canvas.jump_to_a1("B2")
    breaks_menu = win.ribbon.command_button("layout.breaks").menu()
    _trigger_menu_action(breaks_menu, "Chèn ngắt trang")
    assert 1 in win.bridge.get_page_breaks()["manual_rows"]
    _trigger_menu_action(breaks_menu, "Đặt lại tất cả ngắt trang")
    b_res = win.bridge.get_page_breaks()
    assert b_res["manual_rows"] == [] and b_res["manual_cols"] == []

    # Table Style Gallery dropdown
    win.bridge.set_range_inputs([(0, 8, "Col1"), (0, 9, "Col2"), (1, 8, "1"), (1, 9, "2")])
    win.grid_canvas.jump_to_a1("I1:J2")
    win.bridge.create_table(0, 8, 1, 9, name="SalesTbl", style_name="TableStyleMedium2")
    win.grid_canvas.jump_to_a1("I2")
    win.ribbon.sync_active_cell_state()
    qapp.processEvents()
    assert win.ribbon.is_contextual_tab_visible("TabTableDesign") is True
    ts_menu = win.ribbon.command_button("table.style_gallery").menu()
    _trigger_menu_action(ts_menu, "Dark 2")
    assert win.bridge.get_table_at(1, 8)["style_name"] == "TableStyleDark2"

    # Non-clipping check across all Ribbon tabs at 1200x760 and 1366x860
    for width, height in ((1200, 760), (1366, 860)):
        win.resize(width, height)
        for lbl in win.ribbon.tab_labels():
            win.ribbon.select_tab(lbl)
            qapp.processEvents()
        for _cmd_id, btn in win.ribbon._command_buttons.items():
            txt = btn.text()
            if not txt:
                continue
            fm = QFontMetrics(btn.font())
            ico = btn.iconSize().width() if btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextBesideIcon else 0
            max_line = max(fm.horizontalAdvance(part) for part in txt.split("\n"))
            assert max_line <= btn.width() - ico - 6

    win.close()
    assert qt_warnings == []


def test_double_click_fill_handle_guides_styles_table_and_undo(qapp, qt_warnings) -> None:
    """Double-clicking fill handle auto-fills down to adjacent data gap, copies styles, stops before Totals, and undoes in one step."""
    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    # Left guide A1:A5, gap at A6, isolated value at A7
    for r in range(5):
        win.bridge.set_cell_input(r, 0, f"Row{r + 1}")
    win.bridge.set_cell_input(6, 0, "AfterGap")
    win.bridge.set_range_inputs([(0, 1, "10"), (1, 1, "20")])
    win.bridge.apply_style_range(0, 1, 0, 1, {"fill": {"pattern": "solid", "fg_rgb": 0xDDEBF7}})
    win.bridge.apply_style_range(1, 1, 1, 1, {"fill": {"pattern": "solid", "fg_rgb": 0xFFF2CC}})

    win.grid_canvas.jump_to_a1("B1:B2")
    qapp.processEvents()
    b2_rect = win.grid_canvas._cell_rect(1, 1)
    assert b2_rect is not None
    hx, hy = float(b2_rect.x() + b2_rect.width()), float(b2_rect.y() + b2_rect.height())
    assert win.grid_canvas._hit_test(QPointF(hx, hy)) == ("fill_handle", 1, 1)

    dbl = _mouse_event(QMouseEvent.Type.MouseButtonDblClick, QPointF(hx, hy))
    win.grid_canvas.mouseDoubleClickEvent(dbl)
    qapp.processEvents()

    assert [win.bridge.get_cell_value(r, 1) for r in range(5)] == [10, 20, 30, 40, 50]
    assert win.bridge.get_cell_value(5, 1) is None
    assert win.bridge.get_cell_value(6, 1) is None
    # Cyclic pattern styles preserved
    assert win.bridge.get_cell_style(2, 1)["fill"]["fg_rgb"] == 0xDDEBF7
    assert win.bridge.get_cell_style(3, 1)["fill"]["fg_rgb"] == 0xFFF2CC

    # Single Ctrl+Z reverts values and styles together
    _send_key(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_value(2, 1) is None
    assert win.bridge.get_cell_style(2, 1)["fill"]["pattern"] == "none"

    # Excel Table with Totals row: double-click formula in header+data stops before Totals row
    win.bridge.set_range_inputs(
        [
            (0, 4, "Val"),
            (0, 5, "Double"),
            (1, 4, "5"),
            (2, 4, "6"),
            (3, 4, "7"),
            (1, 5, "=E2*2"),
        ]
    )
    win.bridge.create_table(0, 4, 3, 5, name="FillTbl")
    win.bridge.update_table("FillTbl", show_totals=True)
    tbl = win.bridge.get_table_at(1, 4)
    assert tbl is not None
    win.grid_canvas.jump_to_a1("F2")
    qapp.processEvents()
    f2_rect = win.grid_canvas._cell_rect(1, 5)
    assert f2_rect is not None
    win.grid_canvas.mouseDoubleClickEvent(
        _mouse_event(
            QMouseEvent.Type.MouseButtonDblClick,
            QPointF(float(f2_rect.x() + f2_rect.width()), float(f2_rect.y() + f2_rect.height())),
        )
    )
    assert win.bridge.get_cell_raw(2, 5) == "=E3*2"
    assert win.bridge.get_cell_raw(3, 5) == "=E4*2"
    assert win.bridge.get_cell_raw(4, 5) == ""

    win.close()
    assert qt_warnings == []


def test_border_drag_move_ctrl_copy_and_overlap(qapp, qt_warnings) -> None:
    """Dragging selection border moves cells/formats/formulas (preserving formula text); Ctrl+drag copies and shifts formulas."""
    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 0, "25")
    win.bridge.set_cell_input(1, 1, "=A1*2")
    win.bridge.apply_style_range(1, 1, 1, 1, {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xFFE699}})

    win.grid_canvas.jump_to_a1("B2")
    qapp.processEvents()
    b2_rect = win.grid_canvas._cell_rect(1, 1)
    d2_rect = win.grid_canvas._cell_rect(1, 3)
    assert b2_rect is not None and d2_rect is not None

    # Hover top border (away from fill handle) -> move_border & SizeAllCursor
    start_pt = QPointF(b2_rect.center().x(), float(b2_rect.y()) + 1.0)
    end_pt = QPointF(d2_rect.center().x(), float(d2_rect.y()) + 1.0)
    assert win.grid_canvas._hit_test(start_pt)[0] == "move_border"

    win.grid_canvas.mouseMoveEvent(_mouse_event(QMouseEvent.Type.MouseMove, start_pt, Qt.MouseButton.NoButton, Qt.MouseButton.NoButton))
    assert win.grid_canvas.cursor().shape() == Qt.CursorShape.SizeAllCursor

    win.grid_canvas.mousePressEvent(_mouse_event(QMouseEvent.Type.MouseButtonPress, start_pt))
    win.grid_canvas.mouseMoveEvent(_mouse_event(QMouseEvent.Type.MouseMove, end_pt))
    assert win.grid_canvas._move_dest_range == (1, 3, 1, 3)
    win.grid_canvas.mouseReleaseEvent(
        _mouse_event(QMouseEvent.Type.MouseButtonRelease, end_pt, Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton)
    )
    qapp.processEvents()

    assert win.bridge.get_cell_raw(1, 1) == ""
    assert win.bridge.get_cell_style(1, 1)["font"]["bold"] is False
    assert win.bridge.get_cell_raw(1, 3) == "=A1*2"
    assert win.bridge.get_cell_value(1, 3) == 50
    assert win.bridge.get_cell_style(1, 3)["font"]["bold"] is True
    assert win.bridge.get_cell_style(1, 3)["fill"]["fg_rgb"] == 0xFFE699

    # Ctrl+Drag copy D2 -> D4 shifts relative formula to =A3*2 and retains D2
    win.bridge.set_cell_input(2, 0, "40")
    d2_top = QPointF(d2_rect.center().x(), float(d2_rect.y()) + 1.0)
    d4_rect = win.grid_canvas._cell_rect(3, 3)
    assert d4_rect is not None
    d4_top = QPointF(d4_rect.center().x(), float(d4_rect.y()) + 1.0)
    ctrl_mod = Qt.KeyboardModifier.ControlModifier
    win.grid_canvas.mousePressEvent(_mouse_event(QMouseEvent.Type.MouseButtonPress, d2_top, mods=ctrl_mod))
    win.grid_canvas.mouseMoveEvent(_mouse_event(QMouseEvent.Type.MouseMove, d4_top, mods=ctrl_mod))
    assert win.grid_canvas.cursor().shape() == Qt.CursorShape.DragCopyCursor
    win.grid_canvas.mouseReleaseEvent(
        _mouse_event(QMouseEvent.Type.MouseButtonRelease, d4_top, Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton, mods=ctrl_mod)
    )
    assert win.bridge.get_cell_raw(1, 3) == "=A1*2"
    assert win.bridge.get_cell_raw(3, 3) == "=A3*2"
    assert win.bridge.get_cell_value(3, 3) == 80
    assert win.bridge.get_cell_style(3, 3)["fill"]["fg_rgb"] == 0xFFE699

    # Overlapping drag-move B5:B7 -> B6:B8 preserves values accurately
    win.bridge.set_range_inputs([(4, 1, "1"), (5, 1, "2"), (6, 1, "3")])
    win.grid_canvas.jump_to_a1("B5:B7")
    qapp.processEvents()
    b5_rect = win.grid_canvas._cell_rect(4, 1)
    b6_rect = win.grid_canvas._cell_rect(5, 1)
    assert b5_rect is not None and b6_rect is not None
    src_pt = QPointF(b5_rect.center().x(), float(b5_rect.y()) + 1.0)
    dst_pt = QPointF(b6_rect.center().x(), float(b6_rect.y()) + 1.0)
    win.grid_canvas.mousePressEvent(_mouse_event(QMouseEvent.Type.MouseButtonPress, src_pt))
    win.grid_canvas.mouseMoveEvent(_mouse_event(QMouseEvent.Type.MouseMove, dst_pt))
    win.grid_canvas.mouseReleaseEvent(
        _mouse_event(QMouseEvent.Type.MouseButtonRelease, dst_pt, Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton)
    )
    assert [win.bridge.get_cell_value(r, 1) for r in (4, 5, 6, 7)] == [None, 1, 2, 3]

    win.close()
    assert qt_warnings == []


def test_inline_multiline_alt_enter_editor_wrap_and_autofit(qapp, qt_warnings) -> None:
    """Alt+Enter inserts newline inside CellEditor, expands editor height, enables wrap_text, and autofits row on commit."""
    win = ExcelMainWindow()
    win.resize(1000, 600)
    win.show()
    qapp.processEvents()

    win.grid_canvas.jump_to_a1("A1")
    a1_rect = win.grid_canvas._cell_rect(0, 0)
    assert a1_rect is not None
    base_h = a1_rect.height()

    win.grid_canvas.start_inline_edit("Line1", mode="edit")
    qapp.processEvents()
    assert win.grid_canvas.editor.geometry().height() == base_h

    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return, Qt.KeyboardModifier.AltModifier)
    _send_key(win.grid_canvas.editor, Qt.Key.Key_L, Qt.KeyboardModifier.NoModifier, "L")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_2, Qt.KeyboardModifier.NoModifier, "2")
    qapp.processEvents()

    assert win.grid_canvas.is_editing() is True
    assert win.grid_canvas.editor.text() == "Line1\nL2"
    assert win.grid_canvas.editor.geometry().height() > base_h

    # Up arrow in edit mode navigates line inside multiline editor without committing
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Up)
    assert win.grid_canvas.is_editing() is True

    # Enter commits and enables wrap_text + AutoFit row height
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return)
    qapp.processEvents()
    assert win.grid_canvas.is_editing() is False
    assert win.bridge.get_cell_raw(0, 0) == "Line1\nL2"
    assert win.bridge.get_cell_style(0, 0)["alignment"]["wrap_text"] is True
    assert win.bridge.get_row_height(0) > 28.0

    # Ctrl+Z reverts text, wrap_text, and row height together
    _send_key(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(0, 0) == ""
    assert win.bridge.get_cell_style(0, 0)["alignment"]["wrap_text"] is False

    win.close()
    assert qt_warnings == []


def test_standard_shortcuts_ctrl_y_ditto_shift_f10_f11_and_help(qapp, qt_warnings) -> None:
    """Verify Ctrl+Y redo, Ctrl+' ditto formula, Ctrl+Shift+\" ditto value, Shift+F10 context menu, Shift+F11 new sheet, and HelpDialog filter."""
    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    win.bridge.set_cell_input(0, 0, "10")
    win.bridge.set_cell_input(0, 1, "=A1+5")
    assert win.bridge.get_cell_value(0, 1) == 15

    # Undo then Ctrl+Y redo
    _send_key(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(0, 1) == ""
    _send_key(win, Qt.Key.Key_Y, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(0, 1) == "=A1+5"

    # Ctrl+' copies exact formula from above (not shifted)
    win.grid_canvas.jump_to_a1("B2")
    _send_key(win, Qt.Key.Key_Apostrophe, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(1, 1) == "=A1+5"

    # Ctrl+Shift+" copies evaluated value from cell above
    win.grid_canvas.jump_to_a1("B3")
    _send_key(
        win,
        Qt.Key.Key_Apostrophe,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier,
    )
    assert win.bridge.get_cell_raw(2, 1) == "15"

    # Shift+F10 opens context menu at active cell
    _send_key(win.grid_canvas, Qt.Key.Key_F10, Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    assert win.grid_canvas._active_context_menu is not None
    assert any("Copy" in a.text() for a in win.grid_canvas._active_context_menu.actions())
    win.grid_canvas._active_context_menu.close()

    # Shift+F11 adds a new sheet
    before_sheets = len(win.bridge.sheet_names())
    _send_key(win, Qt.Key.Key_F11, Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    assert len(win.bridge.sheet_names()) == before_sheets + 1

    # HelpDialog shortcut search regression + new rows
    dlg = HelpDialog("shortcuts")
    dlg.filter_edit.setText("Hyperlink")
    visible = [r for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)]
    assert len(visible) == 1

    for needle in ("Alt+Enter", "Ctrl+Y", "Shift+F10", "Shift+F11"):
        dlg.filter_edit.setText(needle)
        vis = [r for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)]
        assert len(vis) >= 1, f"Missing shortcut row for {needle}"

    dlg.close()
    win.close()
    assert qt_warnings == []


def test_phase9f_review_regressions(qapp, qt_warnings) -> None:
    """Verify all 6 code-review edge-case fixes across protection, merges, fill boundaries, ditto, and focus."""
    win = ExcelMainWindow()
    win.resize(1100, 700)
    win.show()
    qapp.processEvents()

    # 1. Multiline Alt+Enter commit to unlocked cell on protected sheet preserves input without rolling back
    win.bridge.set_cell_protection(0, 0, 0, 0, locked=False, hidden=False)
    win.bridge.set_cell_input(0, 2, "=10+20")
    win.bridge.set_cell_protection(0, 2, 0, 2, locked=True, hidden=True)
    win.bridge.set_cell_protection(1, 2, 1, 2, locked=False, hidden=False)
    win.bridge.protect_sheet(allow_format_cells=False, allow_format_rows=False)

    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.start_inline_edit("UnlockedLine1", mode="edit")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return, Qt.KeyboardModifier.AltModifier)
    _send_key(win.grid_canvas.editor, Qt.Key.Key_2, Qt.KeyboardModifier.NoModifier, "2")
    _send_key(win.grid_canvas.editor, Qt.Key.Key_Return)
    assert win.bridge.get_cell_raw(0, 0) == "UnlockedLine1\n2"

    # 4a. Ctrl+' must not leak hidden formula from protected cell C1 into unlocked C2
    win.grid_canvas.jump_to_a1("C2")
    _send_key(win, Qt.Key.Key_Apostrophe, Qt.KeyboardModifier.ControlModifier)
    assert win.bridge.get_cell_raw(1, 2) == ""
    win.bridge.unprotect_sheet()

    # 4b. Ctrl+Shift+" on string starting with '=' preserves literal text via leading apostrophe
    win.bridge.set_cell_input(0, 3, '="=1+1"')
    win.grid_canvas.jump_to_a1("D2")
    _send_key(
        win,
        Qt.Key.Key_Apostrophe,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier,
    )
    assert win.bridge.get_cell_raw(1, 3) == "'=1+1"
    assert win.bridge.get_cell_value(1, 3) == "'=1+1"

    # 2 & 5b. Unmerge on non-merged cells is a no-op; Merge & Center unmerge keeps rectangle selection;
    # Merge Across rejects full-column selection cleanly without OOM
    from hms_excel.bridge import WorkbookBridge

    clean_b = WorkbookBridge()
    clean_b.set_selection((0, 4), [(0, 4, 1, 5)])
    assert clean_b.merge_ranges_mode("unmerge") == ""
    assert clean_b.is_dirty is False
    assert clean_b.can_undo() is False

    win.bridge.merge_cells(0, 4, 1, 5)
    win.grid_canvas.jump_to_a1("E1:F2")
    win._apply_merge_mode("center")
    assert win.bridge.merged_ranges() == []
    assert win.bridge.selection_range() == (0, 4, 1, 5)

    win.bridge.set_selection((0, 0), [(0, 0, 1_048_575, 1)])
    with pytest.raises(ValueError):
        win.bridge.merge_ranges_mode("across")

    # 3. contiguous_fill_end_row stops on Table Totals row and fill_down_drag preserves selection on failure
    win.bridge.set_range_inputs(
        [
            (0, 6, "Guide"),
            (1, 6, "g1"),
            (2, 6, "g2"),
            (3, 6, "g3"),
            (4, 6, "g4"),
            (0, 7, "H"),
            (1, 7, "1"),
            (2, 7, "2"),
            (4, 7, "Outside"),
        ]
    )
    win.bridge.create_table(0, 7, 2, 7, name="BoundsTbl")
    win.bridge.update_table("BoundsTbl", show_totals=True)  # range (0,7,3,7), Totals at row 3
    assert win.bridge.contiguous_fill_end_row(1, 7, 1, 7) == 2
    assert win.bridge.contiguous_fill_end_row(3, 7, 3, 7) is None

    win.bridge.merge_cells(6, 0, 6, 1)  # A7:B7 merge
    win.grid_canvas.jump_to_a1("A6")
    win.grid_canvas.fill_down_drag(6, 0)  # hits partial merge A7:B7 -> fails without expanding selection
    assert win.bridge.selection_range() == (5, 0, 5, 0)
    win.bridge.unmerge_cells(6, 0, 6, 1)
    win.bridge.protect_sheet()
    win.grid_canvas.fill_down_drag(6, 0)  # hits protected sheet -> fails without expanding selection
    assert win.bridge.selection_range() == (5, 0, 5, 0)
    win.bridge.unprotect_sheet()

    # 5a. Border drag-move & Ctrl+drag copy move merged cell spans atomically (including overlap)
    win.bridge.set_cell_input(9, 1, "MergedVal")
    win.bridge.apply_style_range(9, 1, 10, 2, {"fill": {"pattern": "solid", "fg_rgb": 0xDDEBF7}})
    win.bridge.merge_cells(9, 1, 10, 2)  # B10:C11
    win.grid_canvas.jump_to_a1("B10:C11")
    win.grid_canvas._execute_border_move((9, 2, 10, 3), copy=False)  # overlap -> C10:D11
    assert (9, 1, 10, 2) not in win.bridge.merged_ranges()
    assert (9, 2, 10, 3) in win.bridge.merged_ranges()
    assert win.bridge.get_cell_value(9, 2) == "MergedVal"
    assert win.bridge.get_cell_style(9, 2)["fill"]["fg_rgb"] == 0xDDEBF7

    win.grid_canvas._execute_border_move((9, 5, 10, 6), copy=True)  # copy -> F10:G11
    assert (9, 2, 10, 3) in win.bridge.merged_ranges()
    assert (9, 5, 10, 6) in win.bridge.merged_ranges()
    assert win.bridge.get_cell_value(9, 5) == "MergedVal"

    # 6. Shortcut context isolation: FormulaBar focus must not fire grid Ctrl+Y / Shift+F11
    win.bridge.set_cell_input(12, 0, "KeepState")
    sheets_before = len(win.bridge.sheet_names())
    win.formula_bar.fx_input.setFocus(Qt.FocusReason.OtherFocusReason)
    qapp.processEvents()
    _send_key(win, Qt.Key.Key_F11, Qt.KeyboardModifier.ShiftModifier)
    assert len(win.bridge.sheet_names()) == sheets_before

    win.close()
    assert qt_warnings == []

