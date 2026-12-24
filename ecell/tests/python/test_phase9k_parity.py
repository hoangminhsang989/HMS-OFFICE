"""Phase 9K parity tests: NameBox parity, right-drag border menu & extended Paste modes, Ribbon Alt/F10 KeyTips, Group dialog launchers, Ctrl+Shift+F/P, SheetTabBar Ctrl+Drag duplicate & wheel scroll, and HelpDialog."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QEvent, QPoint, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QContextMenuEvent, QKeyEvent, QMouseEvent, QWheelEvent
from PySide6.QtWidgets import QApplication, QMenu

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs.format_cells import FormatCellsDialog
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
    target,
    etype: QEvent.Type,
    key: Qt.Key,
    mods: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
    text: str = "",
) -> None:
    ev = QKeyEvent(etype, key, mods, text)
    QApplication.sendEvent(target, ev)


def _mouse_event(
    widget,
    etype: QEvent.Type,
    pos: QPointF,
    button: Qt.MouseButton = Qt.MouseButton.LeftButton,
    buttons: Qt.MouseButton | None = None,
    mods: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier,
) -> None:
    pos = QPointF(pos)
    if buttons is None:
        if etype == QEvent.Type.MouseButtonRelease:
            buttons = Qt.MouseButton.NoButton
        else:
            buttons = button
    ev = QMouseEvent(
        etype,
        pos,
        pos,
        widget.mapToGlobal(pos.toPoint()).toPointF(),
        Qt.MouseButton.NoButton if etype == QEvent.Type.MouseMove else button,
        buttons,
        mods,
    )
    if etype == QEvent.Type.MouseButtonPress:
        widget.mousePressEvent(ev)
    elif etype == QEvent.Type.MouseMove:
        widget.mouseMoveEvent(ev)
    elif etype == QEvent.Type.MouseButtonRelease:
        widget.mouseReleaseEvent(ev)


def test_name_box_dropdown_active_names_live_dims_and_define_name(qapp, qt_warnings) -> None:
    """Verify NameBox dropdown, DefinedName/Table display, live 3R x 2C drag dims, and safe identifier define."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    gc = win.grid_canvas
    fb = win.formula_bar

    b.set_range_inputs(
        [
            (0, 0, "10"),
            (0, 1, "20"),
            (0, 3, "Item"),
            (0, 4, "Amt"),
            (1, 3, "Pen"),
            (1, 4, "5"),
            (2, 3, "Book"),
            (2, 4, "12"),
        ]
    )
    b.set_defined_name("TaxRate", "=Sheet1!$A$1:$B$1")
    b.create_table(0, 3, 2, 4, name="SalesTbl", has_headers=True)
    qapp.processEvents()

    # 1. Selection matching a DefinedName / Table displays the name cleanly
    gc.jump_to_a1("A1:B1")
    qapp.processEvents()
    assert fb.name_box.text() == "TaxRate"

    gc.jump_to_a1("D1:E3")
    qapp.processEvents()
    assert fb.name_box.text() == "SalesTbl"

    gc.jump_to_a1("C5")
    qapp.processEvents()
    assert fb.name_box.text() == "C5"

    # 2. Dropdown lists DefinedNames & Tables and navigates + focuses grid cleanly
    menu = fb.open_name_box_dropdown()
    qapp.processEvents()
    assert isinstance(menu, QMenu)
    act_labels = [a.text() for a in menu.actions()]
    assert any(lbl.startswith("TaxRate") for lbl in act_labels)
    assert any(lbl.startswith("SalesTbl") for lbl in act_labels)
    tax_act = next(a for a in menu.actions() if a.text().startswith("TaxRate"))
    tax_act.trigger()
    qapp.processEvents()
    assert b.selection_range() == (0, 0, 0, 1)
    assert fb.name_box.text() == "TaxRate"

    # 3. Defining a new name directly from NameBox
    gc.jump_to_a1("F1:G3")
    qapp.processEvents()
    fb.name_box.setText("RevenueZone")
    fb.name_box.returnPressed.emit()
    qapp.processEvents()
    dn_names = {dn["name"]: dn["formula_or_ref"] for dn in b.list_defined_names_detailed()}
    assert dn_names.get("RevenueZone") == "=Sheet1!$F$1:$G$3"
    assert fb.name_box.text() == "RevenueZone"

    # 4. A1-like out-of-bounds ("ZZZZ9999999") and invalid/reserved tokens must NOT create names
    gc.jump_to_a1("XFD1048576")
    qapp.processEvents()
    assert fb.name_box.text() == "XFD1048576"
    for bad_token in ("ZZZZ9999999", "TRUE", "C", "R1C1", "123Bad"):
        fb.name_box.setText(bad_token)
        fb.name_box.returnPressed.emit()
        qapp.processEvents()
        assert fb.name_box.text() == "XFD1048576"
    assert "ZZZZ9999999" not in {dn["name"] for dn in b.list_defined_names_detailed()}

    # 5. Live 3R x 2C drag readout during cell drag & Escape/release restore
    gc.jump_to_a1("A1")
    qapp.processEvents()
    r_a1 = gc._cell_rect(0, 0)
    r_b3 = gc._cell_rect(2, 1)
    assert r_a1 is not None and r_b3 is not None
    _mouse_event(gc, QEvent.Type.MouseButtonPress, QPointF(r_a1.center()))
    _mouse_event(
        gc,
        QEvent.Type.MouseMove,
        QPointF(r_b3.center()),
        buttons=Qt.MouseButton.LeftButton,
    )
    qapp.processEvents()
    assert fb.name_box.text() == "3R x 2C"

    # Escape during drag cancels drag and restores NameBox address
    assert gc._cancel_active_drag() is True
    qapp.processEvents()
    assert fb.name_box.text() == "A1"

    # Re-drag and release cleanly
    _mouse_event(gc, QEvent.Type.MouseButtonPress, QPointF(r_a1.center()))
    _mouse_event(
        gc,
        QEvent.Type.MouseMove,
        QPointF(r_b3.center()),
        buttons=Qt.MouseButton.LeftButton,
    )
    assert fb.name_box.text() == "3R x 2C"
    _mouse_event(gc, QEvent.Type.MouseButtonRelease, QPointF(r_b3.center()))
    qapp.processEvents()
    assert fb.name_box.text() == "A1"

    # 6. Empty dropdown placeholder safety
    win._bypass_unsaved_prompt = True
    win.new_workbook()
    qapp.processEvents()
    empty_menu = fb.open_name_box_dropdown()
    assert isinstance(empty_menu, QMenu)
    assert len(empty_menu.actions()) == 1 and not empty_menu.actions()[0].isEnabled()
    empty_menu.close()

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_right_drag_border_context_menu_and_extended_paste(qapp, qt_warnings) -> None:
    """Verify right-drag border context menu actions and home.paste Values&NumFmt / Comments / Link modes."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    gc = win.grid_canvas

    b.set_cell_input(0, 0, "=10+5")
    b.apply_style_ranges(
        [(0, 0, 0, 0)],
        {"num_format": "$#,##0.00", "font": {"bold": True, "color_rgb": 0xFF0000}},
    )
    b.set_comment(0, 0, "Source note", author="Tester")

    # Pre-style destinations with distinct font italic & fill so partial pastes prove style preservation
    for tr, tc in ((0, 3), (0, 4), (0, 5), (0, 6)):
        b.apply_style_ranges(
            [(tr, tc, tr, tc)],
            {"num_format": "0%", "font": {"italic": True}},
        )

    def _right_drag_range_to(
        target_row: int, target_col: int, *, src_ref: str = "A1", src_top_row: int = 0, src_col: int = 0
    ) -> QMenu:
        gc.jump_to_a1(src_ref)
        qapp.processEvents()
        src_r = gc._cell_rect(src_top_row, src_col)
        dst_r = gc._cell_rect(target_row, target_col)
        assert src_r is not None and dst_r is not None
        border_pt = QPointF(float(src_r.center().x()), float(src_r.top() + 1))
        shift_pt = border_pt - QPointF(src_r.center())
        release_pt = QPointF(dst_r.center()) + shift_pt
        _mouse_event(
            gc,
            QEvent.Type.MouseButtonPress,
            border_pt,
            button=Qt.MouseButton.RightButton,
            buttons=Qt.MouseButton.RightButton,
        )
        _mouse_event(
            gc,
            QEvent.Type.MouseMove,
            release_pt,
            button=Qt.MouseButton.RightButton,
            buttons=Qt.MouseButton.RightButton,
        )
        _mouse_event(
            gc,
            QEvent.Type.MouseButtonRelease,
            release_pt,
            button=Qt.MouseButton.RightButton,
            buttons=Qt.MouseButton.NoButton,
        )
        qapp.processEvents()
        menu = gc._border_drag_menu
        assert isinstance(menu, QMenu) and menu.isVisible()
        return menu

    def _right_drag_a1_to(target_row: int, target_col: int) -> QMenu:
        return _right_drag_range_to(target_row, target_col, src_ref="A1", src_top_row=0, src_col=0)

    # 1. Copy Here as Values & Number Formatting -> keeps dst italic, copies 15 + $#,##0.00
    menu = _right_drag_a1_to(0, 3)  # D1
    labels = [a.text() for a in menu.actions() if not a.isSeparator()]
    assert labels == [
        "Move Here",
        "Copy Here",
        "Copy Here as Values Only",
        "Copy Here as Formats Only",
        "Copy Here as Values && Number Formatting",
        "Link Here",
        "Cancel",
    ]
    next(a for a in menu.actions() if "Values && Number Formatting" in a.text()).trigger()
    qapp.processEvents()
    assert b.get_cell_raw(0, 3) == "15"
    d1_style = b.get_cell_style(0, 3)
    assert d1_style["num_format"] == "$#,##0.00"
    assert d1_style["font"]["italic"] is True
    assert d1_style["font"]["bold"] is False

    # 2. Copy Here as Values Only -> keeps dst 0% num_format
    menu = _right_drag_a1_to(0, 4)  # E1
    next(a for a in menu.actions() if a.text() == "Copy Here as Values Only").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(0, 4) == "15"
    assert b.get_cell_style(0, 4)["num_format"] == "0%"

    # 3. Copy Here as Formats Only -> copies bold/red/numfmt without overwriting value
    b.set_cell_input(0, 5, "99")
    menu = _right_drag_a1_to(0, 5)  # F1
    next(a for a in menu.actions() if a.text() == "Copy Here as Formats Only").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(0, 5) == "99"
    assert b.get_cell_style(0, 5)["num_format"] == "$#,##0.00"
    assert b.get_cell_style(0, 5)["font"]["bold"] is True

    # 4. Link Here -> writes formula link =$A$1 and evaluates dynamically
    menu = _right_drag_a1_to(0, 6)  # G1
    next(a for a in menu.actions() if a.text() == "Link Here").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(0, 6) == "=$A$1"
    assert b.get_cell_value(0, 6) == 15

    # 5. Move Here / Copy Here + destination merged-cell unmerge + post-drag normal right-click
    b.set_cell_input(1, 0, "row2")
    b.merge_cells(2, 5, 3, 5)  # Merge F3:F4 at destination
    menu = _right_drag_range_to(2, 5, src_ref="A1:A2", src_top_row=0, src_col=0)  # A1:A2 -> F3:F4
    next(a for a in menu.actions() if a.text() == "Copy Here").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(2, 5) == "=10+5"
    assert b.get_cell_raw(3, 5) == "row2"
    assert (2, 5, 3, 5) not in b.merged_ranges()
    assert b.undo() is True
    assert (2, 5, 3, 5) in b.merged_ranges()

    b.set_cell_input(4, 0, "toMove")
    b.apply_style_ranges([(4, 0, 4, 0)], {"font": {"bold": True}})
    gc.jump_to_a1("A5")
    qapp.processEvents()
    src_r5 = gc._cell_rect(4, 0)
    dst_r5 = gc._cell_rect(4, 2)
    assert src_r5 is not None and dst_r5 is not None
    bpt5 = QPointF(float(src_r5.center().x()), float(src_r5.bottom()))
    sh5 = bpt5 - QPointF(src_r5.center())
    rel5 = QPointF(dst_r5.center()) + sh5
    _mouse_event(gc, QEvent.Type.MouseButtonPress, bpt5, button=Qt.MouseButton.RightButton, buttons=Qt.MouseButton.RightButton)
    _mouse_event(gc, QEvent.Type.MouseMove, rel5, button=Qt.MouseButton.RightButton, buttons=Qt.MouseButton.RightButton)
    _mouse_event(gc, QEvent.Type.MouseButtonRelease, rel5, button=Qt.MouseButton.RightButton, buttons=Qt.MouseButton.NoButton)
    qapp.processEvents()
    assert gc._border_drag_menu is not None
    next(a for a in gc._border_drag_menu.actions() if a.text() == "Move Here").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(4, 0) == ""
    assert b.get_cell_raw(4, 2) == "toMove"

    # Even if synthetic release was not followed by contextMenuEvent, Keyboard contextMenuEvent still works
    assert gc._suppress_next_context_menu is True
    kbd_ctx = QContextMenuEvent(
        QContextMenuEvent.Reason.Keyboard,
        dst_r5.center(),
        gc.mapToGlobal(dst_r5.center()),
    )
    gc.contextMenuEvent(kbd_ctx)
    assert gc._active_context_menu is not None
    gc._active_context_menu.close()

    # 6. Cancel leaves target untouched
    b.set_cell_input(1, 3, "stay")
    menu = _right_drag_a1_to(1, 3)  # D2
    next(a for a in menu.actions() if a.text() == "Cancel").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(1, 3) == "stay"

    # 7. home.paste split menu exposes Paste Values & Number Formatting, Paste Comments, Paste Link
    paste_menu = QMenu(win)
    win._build_paste_menu(paste_menu)
    paste_texts = [a.text() for a in paste_menu.actions() if not a.isSeparator()]
    assert "Dán giá trị && định dạng số" in paste_texts
    assert "Dán ghi chú" in paste_texts
    assert "Dán liên kết" in paste_texts

    gc.jump_to_a1("A1")
    gc.copy_selection()
    gc.jump_to_a1("C3")
    next(a for a in paste_menu.actions() if a.text() == "Dán ghi chú").trigger()
    qapp.processEvents()
    assert b.get_cell_comment(2, 2) == "Source note"
    assert b.get_cell_raw(2, 2) == ""

    b.add_sheet("Other Sheet", switch=True)
    gc.jump_to_a1("B2")
    next(a for a in paste_menu.actions() if a.text() == "Dán liên kết").trigger()
    qapp.processEvents()
    assert b.get_cell_raw(1, 1) == "=Sheet1!$A$1"
    assert b.get_cell_value(1, 1) == 15

    # External TSV clipboard rejects Paste Link cleanly instead of bogus local refs
    gc._clipboard_snapshot = None
    QApplication.clipboard().setText("ext_a\text_b")
    gc._external_clipboard_dirty = True
    gc.jump_to_a1("C5")
    assert gc.apply_paste_special(paste_mode="link") is False
    assert b.get_cell_raw(4, 2) == ""

    paste_menu.close()
    QApplication.clipboard().clear()
    win._bypass_unsaved_prompt = True
    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_ribbon_keytips_dialog_launchers_and_font_shortcuts(qapp, qt_warnings) -> None:
    """Verify Alt tap & F10 KeyTips, Alt+<key> non-interference, footer dialog launchers, Home width, Ctrl+Shift+F/P."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    rb = win.ribbon
    if qapp.platformName() != "offscreen":
        rb.select_tab("Home")
        qapp.processEvents()
        assert rb.minimumSizeHint().width() <= 1200

    # 1. Standalone Alt press + release toggles KeyTips ON
    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_Alt)
    assert not rb.keytips_visible()
    _send_key(win.grid_canvas, QEvent.Type.KeyRelease, Qt.Key.Key_Alt)
    qapp.processEvents()
    assert rb.keytips_visible() is True
    badges = rb.keytip_badges()
    for ch in ("F", "H", "N", "P", "M", "A", "R", "W", "L"):
        assert ch in badges and badges[ch].isVisible()

    # 2. Pressing KeyTip 'N' switches to Insert tab and dismisses KeyTips
    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_N, text="n")
    qapp.processEvents()
    assert rb.current_tab() == "Chèn"
    assert rb.keytips_visible() is False

    # 3. Plain F10 opens KeyTips, contextual table adds 'J', Escape dismisses
    win.bridge.set_cell_input(0, 0, "Hdr")
    win.bridge.create_table(0, 0, 1, 0, name="TblK", has_headers=True)
    win.grid_canvas.jump_to_a1("A1")
    qapp.processEvents()
    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_F10)
    qapp.processEvents()
    assert rb.keytips_visible() is True
    assert "J" in rb.keytip_badges()
    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert rb.keytips_visible() is False

    # 4. Holding Alt + another key (both direct KeyPress and QShortcut ShortcutOverride/Shortcut) must NEVER open KeyTips
    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_Alt, Qt.KeyboardModifier.AltModifier)
    _send_key(
        win.grid_canvas,
        QEvent.Type.KeyPress,
        Qt.Key.Key_Down,
        Qt.KeyboardModifier.AltModifier,
    )
    _send_key(win.grid_canvas, QEvent.Type.KeyRelease, Qt.Key.Key_Alt)
    qapp.processEvents()
    assert rb.keytips_visible() is False

    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_Alt, Qt.KeyboardModifier.AltModifier)
    _send_key(
        win.grid_canvas,
        QEvent.Type.ShortcutOverride,
        Qt.Key.Key_Equal,
        Qt.KeyboardModifier.AltModifier,
        "=",
    )
    QApplication.sendEvent(win, QEvent(QEvent.Type.Shortcut))
    _send_key(win.grid_canvas, QEvent.Type.KeyRelease, Qt.Key.Key_Alt)
    qapp.processEvents()
    assert rb.keytips_visible() is False

    # Backstage and child QDialogs isolate KeyTips cleanly
    _send_key(win.grid_canvas, QEvent.Type.KeyPress, Qt.Key.Key_F10)
    assert rb.keytips_visible() is True
    win.open_backstage("Info")
    qapp.processEvents()
    assert rb.keytips_visible() is False
    _send_key(win.backstage, QEvent.Type.KeyPress, Qt.Key.Key_Alt)
    _send_key(win.backstage, QEvent.Type.KeyRelease, Qt.Key.Key_Alt)
    assert rb.keytips_visible() is False
    win.close_backstage()
    qapp.processEvents()

    child_dlg = HelpDialog(parent=win)
    child_dlg.show()
    qapp.processEvents()
    _send_key(child_dlg.filter_edit, QEvent.Type.KeyPress, Qt.Key.Key_Alt)
    _send_key(child_dlg.filter_edit, QEvent.Type.KeyRelease, Qt.Key.Key_Alt)
    assert rb.keytips_visible() is False
    child_dlg.close()
    win.activateWindow()
    qapp.processEvents()

    # 5. GroupFont, GroupAlignment, GroupNumber footer dialog launchers open FormatCellsDialog on matching tab
    for tab_key, expected_title in (
        ("font", "Font"),
        ("alignment", "Alignment"),
        ("number", "Number"),
    ):
        btn = rb.dialog_launcher_button(tab_key)
        assert btn is not None and not btn.isHidden()
        btn.click()
        qapp.processEvents()
        dlg = win.format_cells_dialog()
        assert isinstance(dlg, FormatCellsDialog) and dlg.isVisible()
        assert dlg.tabs.tabText(dlg.tabs.currentIndex()) == expected_title
        dlg.close()
        win.activateWindow()
        qapp.processEvents()

    # 6. Ctrl+Shift+F and Ctrl+Shift+P QShortcuts focus Ribbon font & size combos
    rb.select_tab("Insert")
    sc_font = next(sc for sc in win._shortcuts if sc.key().toString() == "Ctrl+Shift+F")
    sc_size = next(sc for sc in win._shortcuts if sc.key().toString() == "Ctrl+Shift+P")
    sc_font.activated.emit()
    qapp.processEvents()
    assert rb.current_tab() == "Trang chủ"
    assert rb.font_family_combo.hasFocus()
    sc_size.activated.emit()
    qapp.processEvents()
    assert rb.font_size_combo.hasFocus()

    win._bypass_unsaved_prompt = True
    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_sheet_tab_ctrl_drag_duplicate_wheel_scroll_and_help_dialog(qapp, qt_warnings) -> None:
    """Verify Ctrl+Drag sheet duplication + protection block, mouse wheel scroll, and HelpDialog rows."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    st = win.sheet_tabs
    b.set_cell_input(0, 0, "CopiedData")
    b.add_sheet("Sheet2", switch=False)
    b.add_sheet("Sheet3", switch=False)
    qapp.processEvents()

    btn1 = st.tab_button("Sheet1")
    btn3 = st.tab_button("Sheet3")
    assert btn1 is not None and btn3 is not None

    start_pos = QPointF(btn1.rect().center())
    dest_in_btn1 = QPointF(btn1.mapFromGlobal(btn3.mapToGlobal(btn3.rect().center())) + QPoint(24, 0))
    _mouse_event(
        btn1,
        QEvent.Type.MouseButtonPress,
        start_pos,
        button=Qt.MouseButton.LeftButton,
        buttons=Qt.MouseButton.LeftButton,
    )
    _mouse_event(
        btn1,
        QEvent.Type.MouseMove,
        dest_in_btn1,
        button=Qt.MouseButton.LeftButton,
        buttons=Qt.MouseButton.LeftButton,
        mods=Qt.KeyboardModifier.ControlModifier,
    )
    assert btn1.cursor().shape() == Qt.CursorShape.DragCopyCursor
    _mouse_event(
        btn1,
        QEvent.Type.MouseButtonRelease,
        dest_in_btn1,
        button=Qt.MouseButton.LeftButton,
        buttons=Qt.MouseButton.NoButton,
        mods=Qt.KeyboardModifier.ControlModifier,
    )
    qapp.processEvents()

    names = b.sheet_names()
    assert len(names) == 4
    clone_name = next(s for s in names if s not in ("Sheet1", "Sheet2", "Sheet3"))
    assert b.get_cell_display(0, 0, sheet=clone_name) == "CopiedData"
    assert names.index(clone_name) > names.index("Sheet2")

    # Workbook protection blocks Ctrl+Drag duplication cleanly
    b.protect_workbook(password="pw")
    btn1_after = st.tab_button("Sheet1")
    assert btn1_after is not None
    _mouse_event(btn1_after, QEvent.Type.MouseButtonPress, start_pos)
    _mouse_event(
        btn1_after,
        QEvent.Type.MouseMove,
        QPointF(start_pos.x() + 40.0, start_pos.y()),
        buttons=Qt.MouseButton.LeftButton,
        mods=Qt.KeyboardModifier.ControlModifier,
    )
    _mouse_event(
        btn1_after,
        QEvent.Type.MouseButtonRelease,
        QPointF(start_pos.x() + 40.0, start_pos.y()),
        mods=Qt.KeyboardModifier.ControlModifier,
    )
    qapp.processEvents()
    assert len(b.sheet_names()) == 4
    b.unprotect_workbook("pw")

    # Wheel scroll over SheetTabBar moves horizontal scrollbar
    for i in range(4, 34):
        b.add_sheet(f"ExtraLongSheetTab_{i}", switch=False)
    qapp.processEvents()
    hbar = st._scroll.horizontalScrollBar()
    assert hbar.maximum() > 0
    before = hbar.value()
    wheel_ev = QWheelEvent(
        QPointF(st.rect().center()),
        st.mapToGlobal(st.rect().center()).toPointF(),
        QPoint(0, 0),
        QPoint(0, -120),
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
        Qt.ScrollPhase.NoScrollPhase,
        False,
    )
    st.wheelEvent(wheel_ev)
    qapp.processEvents()
    assert hbar.value() > before

    # HelpDialog preserves Hyperlink == 1 row invariant & documents new shortcuts
    dlg = HelpDialog(parent=win)
    dlg.filter_edit.setText("Hyperlink")
    hl_visible = [
        r for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)
    ]
    assert len(hl_visible) == 1
    for needle in ("Alt / F10", "Ctrl+Shift+F", "Ctrl+Drag tab", "Right-drag border"):
        dlg.filter_edit.setText(needle)
        vis_rows = [
            r for r in range(dlg.shortcut_table.rowCount()) if not dlg.shortcut_table.isRowHidden(r)
        ]
        assert len(vis_rows) >= 1, f"Missing HelpDialog shortcut row for {needle!r}"
    dlg.close()

    win._bypass_unsaved_prompt = True
    win.close()
    qapp.processEvents()
    assert qt_warnings == []
