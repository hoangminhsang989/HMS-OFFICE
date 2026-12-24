"""Phase 9I parity tests: live formula reference highlights, lazy CellEditor autocomplete, error indicators/menu, F3 Paste Name + Ctrl+[/] nav, and audit-arrow double-click jump."""

from __future__ import annotations

import pytest
from PySide6.QtCore import QEvent, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs.help_dialog import HelpDialog
from hms_excel.ui.formula_editing import FORMULA_REF_PALETTE, extract_formula_references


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


def _dbl_click(widget, pos: QPointF) -> None:
    ev = QMouseEvent(
        QEvent.Type.MouseButtonDblClick,
        pos,
        pos,
        widget.mapToGlobal(pos.toPoint()).toPointF(),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    widget.mouseDoubleClickEvent(ev)


def _left_click(widget, pos: QPointF) -> None:
    ev = QMouseEvent(
        QEvent.Type.MouseButtonPress,
        pos,
        pos,
        widget.mapToGlobal(pos.toPoint()).toPointF(),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    widget.mousePressEvent(ev)


def test_formula_reference_highlighting_and_live_editors(qapp, qt_warnings) -> None:
    """Verify active-sheet reference parsing, palette cycling, and live CellEditor + FormulaBar highlights."""
    assert extract_formula_references("SUM(A1)", "Sheet1") == []
    assert extract_formula_references('="A1"&B2', "Sheet1") == [
        ((1, 1, 1, 1), FORMULA_REF_PALETTE[0]),
    ]
    assert extract_formula_references("=SUM(Sheet1:Sheet3!A1:A5)", "Sheet1") == []
    assert extract_formula_references("=SUM(Sheet1:Sheet3!A1:A5)", "Sheet3") == []
    assert extract_formula_references("=SUM('Sheet 1':'Sheet 3'!A1:A5)", "Sheet 3") == []
    assert extract_formula_references("=SUM(Jan:Mar!A1:A5)", "Mar") == []
    assert extract_formula_references("=[Book1.xlsx]Sheet1!A1", "Sheet1") == []
    assert extract_formula_references("='[Book 1.xlsx]Sheet1'!A1", "Sheet1") == []
    refs = extract_formula_references(
        "=A1 + 'Sheet 2'!C4 + Sheet1!$B$2:$C$3 + D:E + 7:8 + A1",
        "Sheet1",
    )
    assert refs == [
        ((0, 0, 0, 0), FORMULA_REF_PALETTE[0]),
        ((1, 1, 2, 2), FORMULA_REF_PALETTE[1]),
        ((0, 3, 1_048_575, 4), FORMULA_REF_PALETTE[2]),
        ((6, 0, 7, 16_383), FORMULA_REF_PALETTE[3]),
    ]

    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    grid = win.grid_canvas
    grid._select_cell_or_extend(0, 3, extend=False)  # D1
    grid.start_inline_edit("=A1+B2:C3", mode="edit")
    qapp.processEvents()
    hl = grid.active_formula_highlights()
    assert [rng for rng, _ in hl] == [(0, 0, 0, 0), (1, 1, 2, 2)]
    assert hl[0][1] == FORMULA_REF_PALETTE[0]
    assert hl[1][1] == FORMULA_REF_PALETTE[1]

    pix = grid.grab()
    assert not pix.isNull()

    # Live textEdited updates active highlights immediately and clears B2:C3
    grid.editor.setText("=A1+")
    grid.editor.textEdited.emit("=A1+")
    qapp.processEvents()
    assert [rng for rng, _ in grid.active_formula_highlights()] == [(0, 0, 0, 0)]

    grid.cancel_edit()
    qapp.processEvents()
    assert grid.active_formula_highlights() == []

    # FormulaBar editing also drives grid highlights and clears on set_formula_text
    fx = win.formula_bar.fx_input
    fx.setFocus()
    fx.setPlainText("=Sheet1!A1+7:8")
    qapp.processEvents()
    assert [rng for rng, _ in grid.active_formula_highlights()] == [
        (0, 0, 0, 0),
        (6, 0, 7, 16_383),
    ]

    win.formula_bar.set_formula_text("")
    qapp.processEvents()
    assert grid.active_formula_highlights() == []

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_cell_editor_lazy_completer_tab_enter_escape(qapp, qt_warnings) -> None:
    """Verify CellEditor initializes QCompleter lazily and handles Tab/Enter accept + Escape dismiss."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    grid = win.grid_canvas
    ed = grid.editor
    assert ed._completer is None  # No startup regression during launch / --smoke

    grid.start_inline_edit("=", mode="enter")
    ed.setFocus()
    qapp.processEvents()
    ed.insertPlainText("VL")
    qapp.processEvents()

    assert ed._completer is not None
    sugs = ed.autocomplete_suggestions()
    assert "VLOOKUP" in sugs
    assert "XLOOKUP" in ed.autocomplete_suggestions("=XL")

    # Ensure popup is shown so Up from unselected lands on last item, Down wraps to first, and Tab completes
    ed._update_completer_prefix(show_popup=True)
    popup = ed._completer.popup()
    assert popup.isVisible()
    popup.setCurrentIndex(popup.model().index(-1, 0))
    _send_key(ed, Qt.Key.Key_Up)
    qapp.processEvents()
    assert grid.is_editing() and popup.isVisible()
    assert popup.currentIndex().row() == popup.model().rowCount() - 1
    _send_key(ed, Qt.Key.Key_Down)
    qapp.processEvents()
    assert grid.is_editing() and popup.currentIndex().row() == 0
    _send_key(ed, Qt.Key.Key_Tab)
    qapp.processEvents()
    assert ed.text().startswith("=VLOOKUP(")
    assert grid.is_editing()

    # Now type XLO to trigger popup and dismiss with Escape without closing CellEditor
    ed.insertPlainText("XLO")
    ed._update_completer_prefix(show_popup=True)
    assert ed._completer.popup().isVisible()
    _send_key(ed, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert not ed._completer.popup().isVisible()
    assert grid.is_editing()

    # Completing with Return inserts completion( and stays in editing mode
    ed.setText("=VLOOKUP(")
    ed.setCursorPosition(len("=VLOOKUP("))
    ed.insertPlainText("SUMI")
    ed._update_completer_prefix(show_popup=True)
    _send_key(ed, Qt.Key.Key_Return)
    qapp.processEvents()
    assert "=VLOOKUP(SUMIF" in ed.text() and ed.text().endswith("(")
    assert grid.is_editing()

    # Cancel edit cleanly
    _send_key(ed, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert not grid.is_editing()

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_formula_error_indicator_and_action_menu(qapp, qt_warnings) -> None:
    """Verify green corner error flag, yellow ! badge, Trace Error, Ignore Error, Edit in Formula Bar."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    grid = win.grid_canvas
    b = win.bridge
    b.set_cell_input(0, 0, "10")     # A1
    b.set_cell_input(0, 1, "0")      # B1
    b.set_cell_input(1, 2, "=A1/B1") # C2 -> #DIV/0!
    b.set_cell_input(2, 0, "#DIV/0!") # A3 plain literal, not formula
    b.set_cell_input(2, 1, '="#hello"') # B3 text formula starting with '#', not an error
    b.set_cell_input(3, 0, "=1/0")   # A4 -> error in column A (badge flips right)
    b.set_cell_input(4, 0, "=1/0")   # A5:B5 merged error cell
    b.merge_cells(4, 0, 4, 1)
    qapp.processEvents()

    assert grid.is_cell_error_flagged(1, 2) is True
    assert grid.is_cell_error_flagged(2, 0) is False
    assert grid.is_cell_error_flagged(2, 1) is False
    assert grid.is_cell_error_flagged(3, 0) is True
    assert grid.is_cell_error_flagged(4, 0) is True

    # Merged A5:B5 error badge sits to the right of column B, never overlapping col B
    grid._select_cell_or_extend(4, 0, extend=False)
    qapp.processEvents()
    b5_rect = grid._cell_rect(4, 1)
    merged_badge = grid.error_badge_rect()
    assert b5_rect is not None and merged_badge is not None
    assert merged_badge.left() >= b5_rect.right()

    # Show Formulas suppresses green triangle error indicator
    b.set_show_formulas(True)
    assert grid.is_cell_error_flagged(1, 2) is False
    b.set_show_formulas(False)
    assert grid.is_cell_error_flagged(1, 2) is True

    # Col A error badge sits to the right of A4 (never overlapping row header)
    grid._select_cell_or_extend(3, 0, extend=False)
    qapp.processEvents()
    a4_rect = grid._cell_rect(3, 0)
    a4_badge = grid.error_badge_rect()
    assert a4_rect is not None and a4_badge is not None
    assert a4_badge.left() >= a4_rect.right()

    # Select C2 -> hit test badge & click opens QMenu
    grid._select_cell_or_extend(1, 2, extend=False)
    qapp.processEvents()
    badge = grid.error_badge_rect()
    assert badge is not None
    assert grid._hit_test(badge.center()) == ("error_badge", 1, 2)
    assert not grid.grab().isNull()

    _left_click(grid, badge.center())
    qapp.processEvents()
    menu = grid._error_action_menu
    assert menu is not None
    labels = [act.text() for act in menu.actions() if act.text()]
    assert "Divide by Zero Error" in labels
    assert "Trace Error" in labels
    assert "Ignore Error" in labels
    assert "Edit in Formula Bar" in labels

    # Trace Error adds precedent arrow for C2 -> A1, B1
    trace_act = next(a for a in menu.actions() if a.text() == "Trace Error")
    trace_act.trigger()
    qapp.processEvents()
    assert len(b.trace_precedents(1, 2)) == 2
    b.remove_audit_arrows()

    # Edit in Formula Bar focuses fx_input
    menu2 = grid.open_error_action_menu()
    assert menu2 is not None
    edit_act = next(a for a in menu2.actions() if a.text() == "Edit in Formula Bar")
    edit_act.trigger()
    qapp.processEvents()
    assert win.formula_bar.fx_input.hasFocus()
    grid.setFocus()
    qapp.processEvents()

    # Ignore Error hides flag across sheet rename until cell is edited again
    menu3 = grid.open_error_action_menu()
    assert menu3 is not None
    ign_act = next(a for a in menu3.actions() if a.text() == "Ignore Error")
    ign_act.trigger()
    qapp.processEvents()
    assert grid.is_cell_error_flagged(1, 2) is False
    assert grid.error_badge_rect() is None

    b.rename_sheet("Sheet1", "DataSheet")
    qapp.processEvents()
    assert grid.is_cell_error_flagged(1, 2) is False

    b.set_cell_input(1, 2, "=A1/0")
    qapp.processEvents()
    assert grid.is_cell_error_flagged(1, 2) is True

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_paste_name_f3_direct_nav_and_help_dialog(qapp, qt_warnings) -> None:
    """Verify F3 Paste Name in CellEditor & FormulaBar, Ctrl+[/] selection, and HelpDialog rows."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    grid = win.grid_canvas
    b = win.bridge
    b.set_cell_input(0, 0, "10")
    b.set_cell_input(1, 0, "20")
    b.set_cell_input(2, 0, "=SUM(A1:A2)")
    b.set_cell_input(0, 3, "0.08")
    b.set_defined_name("TaxRate", "=Sheet1!$D$1")
    b.set_cell_input(0, 4, "Item")
    b.set_cell_input(1, 4, "Pen")
    b.create_table(0, 4, 1, 4, name="SalesTbl")
    qapp.processEvents()

    # HelpDialog preserves Hyperlink==1 invariant & documents new shortcuts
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
    dlg.filter_edit.setText("F3")
    f3_keys = [
        dlg.shortcut_table.item(r, 1).text()
        for r in range(dlg.shortcut_table.rowCount())
        if not dlg.shortcut_table.isRowHidden(r)
    ]
    assert "F3" in f3_keys
    dlg.filter_edit.setText("Ctrl+[")
    nav_keys = [
        dlg.shortcut_table.item(r, 1).text()
        for r in range(dlg.shortcut_table.rowCount())
        if not dlg.shortcut_table.isRowHidden(r)
    ]
    assert "Ctrl+[ / Ctrl+]" in nav_keys
    dlg.close()

    # CellEditor F3 Paste Name (only when leading '=')
    grid._select_cell_or_extend(4, 0, extend=False)
    grid.start_inline_edit("plain", mode="edit")
    assert grid.editor.open_paste_name_popup() is None
    grid.editor.setText("=SUM(")
    grid.editor.setCursorPosition(len("=SUM("))
    grid.editor._update_screen_tip()
    assert grid.editor.screen_tip.isVisible()
    _send_key(grid.editor, Qt.Key.Key_F3)
    qapp.processEvents()
    ed_menu = grid.editor._paste_name_menu
    assert ed_menu is not None and ed_menu.isVisible()
    assert grid.editor.screen_tip.isVisible()
    ed_texts = [a.text() for a in ed_menu.actions()]
    assert any(t.startswith("TaxRate") for t in ed_texts)
    assert any(t.startswith("SalesTbl") for t in ed_texts)
    next(a for a in ed_menu.actions() if a.text().startswith("TaxRate")).trigger()
    qapp.processEvents()
    assert grid.editor.text() == "=SUM(TaxRate"
    grid.cancel_edit()

    # FormulaBar F3 Paste Name preserves live highlights & _formula_edit_active WHILE menu is open
    fx = win.formula_bar.fx_input
    fx.setFocus()
    fx.setPlainText("=D1+2*")
    fx.moveCursor(fx.textCursor().MoveOperation.End)
    qapp.processEvents()
    assert grid.active_formula_highlights() != []
    _send_key(fx, Qt.Key.Key_F3)
    qapp.processEvents()
    fb_menu = win.formula_bar._paste_name_menu
    assert fb_menu is not None and fb_menu.isVisible()
    assert fx._formula_edit_active is True
    assert grid.active_formula_highlights() != []
    next(a for a in fb_menu.actions() if a.text().startswith("SalesTbl")).trigger()
    qapp.processEvents()
    assert fx.toPlainText() == "=D1+2*SalesTbl"
    assert grid.active_formula_highlights() != []
    win.formula_bar.set_formula_text("")
    grid.setFocus()
    qapp.processEvents()

    # Ctrl+[ selects direct precedents of A3 -> A1:A2
    grid._select_cell_or_extend(2, 0, extend=False)
    _send_key(grid, Qt.Key.Key_BracketLeft, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert grid.selection_range() == (0, 0, 1, 0)

    # Ctrl+] selects direct dependents of A1 -> A3
    grid._select_cell_or_extend(0, 0, extend=False)
    _send_key(grid, Qt.Key.Key_BracketRight, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert grid.selection_range() == (2, 0, 2, 0)

    win.close()
    qapp.processEvents()
    assert qt_warnings == []


def test_auditing_arrow_double_click_jump(qapp, qt_warnings) -> None:
    """Verify double-clicking local & cross-sheet auditing arrows jumps between source and target."""
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    b = win.bridge
    grid = win.grid_canvas
    b.add_sheet("Sheet2")
    b.set_active_sheet("Sheet2")
    b.set_cell_input(1, 1, "50")  # Sheet2!B2
    b.set_active_sheet("Sheet1")
    b.set_cell_input(0, 0, "10")  # Sheet1!A1
    b.set_cell_input(2, 2, "=A1+Sheet2!B2")  # Sheet1!C3
    b.add_trace_precedents(2, 2)
    qapp.processEvents()
    assert not grid.grab().isNull()

    # Local precedent arrow: owner C3 (local_seg[2] == (2, 2)), precedent target A1 (0, 0)
    local_seg = next(
        seg for seg in grid._rendered_audit_arrows if seg[3][0].casefold() == "sheet1"
    )
    assert local_seg[2] == (2, 2)
    assert (local_seg[3][1], local_seg[3][2]) == (0, 0)
    mid_local = QPointF(
        (local_seg[0].x() + local_seg[1].x()) * 0.5,
        (local_seg[0].y() + local_seg[1].y()) * 0.5,
    )
    # Start on C3 (owner): double-clicking local arrow jumps to precedent A1 (0, 0)
    grid._select_cell_or_extend(2, 2, extend=False)
    qapp.processEvents()
    _dbl_click(grid, mid_local)
    qapp.processEvents()
    assert grid.active_cell() == (0, 0)

    # Double-clicking again while on precedent A1 jumps back to owner C3 (2, 2)
    _dbl_click(grid, mid_local)
    qapp.processEvents()
    assert grid.active_cell() == (2, 2)

    # Viewport guard: header double-click never triggers audit arrow hit
    assert grid._hit_test_audit_arrow(QPointF(10.0, 10.0)) is None

    # Protected external sheet target refuses cleanly without switching sheet
    grid._select_cell_or_extend(0, 0, extend=False)
    b.protect_sheet(
        sheet="Sheet2",
        allow_select_locked_cells=False,
        allow_select_unlocked_cells=False,
    )
    assert grid._jump_to_audit_targets([("Sheet2", 1, 1, 1, 1, False)]) is False
    assert b.active_sheet() == "Sheet1"
    b.unprotect_sheet(sheet="Sheet2")

    # Cross-sheet dashed arrow: target Sheet2!B2 (1, 1)
    ext_seg = next(
        seg for seg in grid._rendered_audit_arrows if seg[3][0].casefold() == "sheet2"
    )
    mid_ext = QPointF(
        (ext_seg[0].x() + ext_seg[1].x()) * 0.5,
        (ext_seg[0].y() + ext_seg[1].y()) * 0.5,
    )
    _dbl_click(grid, mid_ext)
    qapp.processEvents()
    assert b.active_sheet() == "Sheet2"
    assert grid.active_cell() == (1, 1)

    win.close()
    qapp.processEvents()
    assert qt_warnings == []
