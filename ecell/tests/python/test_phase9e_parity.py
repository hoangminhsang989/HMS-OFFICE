"""Phase 9E parity tests: HYPERLINK, Ctrl+K, rich clipboard/marquee, Paste Special, F4/point editing, shortcuts & Help."""

from __future__ import annotations

from datetime import date
from pathlib import Path
import time

import openpyxl
import pytest
from PySide6.QtCore import QPoint, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QKeyEvent, QMouseEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel_core import MAX_COLS, MAX_ROWS

from hms_excel.app import ExcelMainWindow
from hms_excel.ui.dialogs import HelpDialog, HyperlinkDialog, PasteSpecialDialog
from hms_excel.ui.formula_editing import cycle_a1_reference_at_cursor


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, _context, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if "This plugin does not support propagateSizeHints()" in msg:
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


def test_hyperlink_formula_ooxml_dialog_visual_and_duplicate(qapp, qt_warnings, tmp_path: Path) -> None:
    """Verify =HYPERLINK evaluation, Ctrl+K HyperlinkDialog insert/edit/remove, visual style & Sheet duplicate."""
    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()
    b = win.bridge
    gc = win.grid_canvas

    b.add_sheet("DestSheet", switch=False)
    b.set_cell_input(0, 9, "https://z1.example.com")  # J1
    b.set_cell_input(1, 9, "42")                      # J2

    # 1. =HYPERLINK() Excel 16.0 semantics (1-arg, 2-arg, numeric, blank ref -> 0, dynamic ref, error, multi-ref)
    b.set_cell_input(0, 0, '=HYPERLINK("https://example.com", "OpenSite")')
    b.set_cell_input(1, 0, '=HYPERLINK("https://only-url.test")')
    b.set_cell_input(2, 0, '=HYPERLINK(123)')
    b.set_cell_input(3, 0, '=HYPERLINK(123, 456)')
    b.set_cell_input(4, 0, '=HYPERLINK(J1, J2)')
    b.set_cell_input(5, 0, '=HYPERLINK("https://x", Z99)')
    b.set_cell_input(6, 0, '=HYPERLINK(#N/A, "err")')
    b.set_cell_input(7, 0, '=HYPERLINK(J1:J2, "multi")')

    assert b.get_cell_display(0, 0) == "OpenSite"
    assert b.get_cell_display(1, 0) == "https://only-url.test"
    assert b.get_cell_display(2, 0) == "123"
    assert b.get_cell_display(3, 0) == "456"
    assert b.get_cell_value(3, 0) == 456.0
    assert b.get_cell_display(4, 0) == "42"
    assert b.get_cell_display(5, 0) == "0"
    assert b.get_cell_display(6, 0) == "#N/A"
    # Excel 365 Formula2 spills =HYPERLINK(J1:J2, "multi") cleanly into A8:A9
    assert b.get_cell_display(7, 0) == "multi"
    assert b.get_cell_display(8, 0) == "multi"

    assert b.get_cell_hyperlink(0, 0) == "https://example.com"
    assert b.get_cell_hyperlink(4, 0) == "https://z1.example.com"

    # 2. Ctrl+K opens HyperlinkDialog (Place in This Document + URL + ScreenTip + Remove)
    gc.jump_to_a1("C3")
    _send_key(win, Qt.Key.Key_K, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    dlg = win._hyperlink_dialog
    assert isinstance(dlg, HyperlinkDialog) and dlg.isVisible()
    dlg.doc_radio.setChecked(True)
    dlg.stack.setCurrentIndex(1)
    dlg._select_sheet_item("DestSheet")
    dlg.ref_edit.setText("D7")
    dlg.display_edit.setText("JumpD7")
    dlg.tooltip_edit.setText("Go to D7")
    dlg.accept()
    qapp.processEvents()

    assert b.get_cell_display(2, 2) == "JumpD7"
    info = b.get_cell_hyperlink_info(2, 2)
    assert info is not None
    assert info["location"] == "DestSheet!D7"
    assert info["tooltip"] == "Go to D7"
    st = b.get_cell_style(2, 2)
    assert st["font"]["color_rgb"] == 0x0563C1
    assert st["font"]["underline"] == "single"

    # Activate link -> navigates to DestSheet!D7
    seen_targets: list[str] = []
    gc.hyperlink_activated.connect(seen_targets.append)
    gc.open_hyperlink_at(2, 2)
    assert seen_targets[-1] == "DestSheet!D7"
    assert b.active_sheet() == "DestSheet"
    assert b.active_cell() == (6, 3)

    # Return to Sheet1, test duplicate_sheet clones explicit OOXML hyperlinks + undo/redo
    b.set_active_sheet("Sheet1")
    clone = b.duplicate_sheet("Sheet1")
    assert b.get_cell_hyperlink_info(2, 2, sheet=clone)["location"] == "DestSheet!D7"
    assert b.undo() is True
    assert clone not in b.sheet_names()
    assert b.redo() is True
    assert b.get_cell_hyperlink_info(2, 2, sheet=clone)["location"] == "DestSheet!D7"

    # Edit via HyperlinkDialog & remove link cleanly via Remove Link button (undoable)
    b.set_active_sheet("Sheet1")
    gc.jump_to_a1("C3")
    dlg2 = win.open_hyperlink_dialog()
    qapp.processEvents()
    assert dlg2.remove_btn.isEnabled() is True
    dlg2.remove_btn.click()
    qapp.processEvents()
    assert b.get_cell_hyperlink_info(2, 2) is None
    assert b.undo() is True
    assert b.get_cell_hyperlink_info(2, 2)["location"] == "DestSheet!D7"

    # Roundtrip XLSX saves both explicit <hyperlink> and =HYPERLINK() formula cleanly
    out_xlsx = tmp_path / "hyperlinks_roundtrip.xlsx"
    win.save_file(out_xlsx)
    wb_reopen = openpyxl.load_workbook(out_xlsx, data_only=False)
    assert wb_reopen["Sheet1"]["C3"].hyperlink is not None
    assert wb_reopen["Sheet1"]["C3"].hyperlink.location == "DestSheet!D7"
    assert wb_reopen["Sheet1"]["A1"].value == '=HYPERLINK("https://example.com", "OpenSite")'
    wb_reopen.close()

    # Hovering cell C3 activates PointingHandCursor + ScreenTip tooltip; context menu shows Edit/Remove
    c3_rect = gc._cell_rect(2, 2)
    assert c3_rect is not None
    move_ev = QMouseEvent(
        QMouseEvent.Type.MouseMove,
        QPointF(c3_rect.center()),
        QPointF(c3_rect.center()),
        Qt.MouseButton.NoButton,
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
    )
    QApplication.sendEvent(gc, move_ev)
    assert gc.cursor().shape() == Qt.CursorShape.PointingHandCursor
    assert gc.toolTip() == "Go to D7"

    menu = gc.build_context_menu_for_hit("cell", 2, 2)
    assert menu is not None
    labels = [a.text() for a in menu.actions() if a.text()]
    assert "Open Hyperlink" in labels
    assert "Edit Hyperlink..." in labels
    assert "Remove Hyperlink" in labels
    assert "Paste Special..." in labels
    menu.close()

    win.close()
    assert qt_warnings == []


def test_rich_clipboard_deferred_cut_marquee_and_paste_special(qapp, qt_warnings) -> None:
    """Verify formula shifting, style preservation, deferred Cut move, Escape cancel & Paste Special."""
    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()
    b = win.bridge
    gc = win.grid_canvas

    # Seed A1:B2 with values, formula, bold+fill style, and comment
    b.set_cell_input(0, 0, "10")
    b.set_cell_input(1, 0, "20")
    b.set_cell_input(0, 1, "=A1*2")
    b.set_cell_input(1, 1, "=SUM(A1:A2)")
    b.apply_style_range(0, 0, 1, 1, {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xD9E1F2}})
    b.set_comment(0, 0, "NoteA1")

    # 1. Rich Copy A1:B2 -> Paste to D1 shifts formulas, preserves style & comment, keeps dashed marquee until Esc
    gc.jump_to_a1("A1:B2")
    _send_key(gc, Qt.Key.Key_C, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert gc.clipboard_marquee() == ("copy", "Sheet1", (0, 0, 1, 1))

    gc.jump_to_a1("D1")
    _send_key(gc, Qt.Key.Key_V, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert b.get_cell_raw(0, 4) == "=D1*2"
    assert b.get_cell_display(0, 4) == "20"
    assert b.get_cell_raw(1, 4) == "=SUM(D1:D2)"
    assert b.get_cell_display(1, 4) == "30"
    assert b.get_cell_style(0, 4)["font"]["bold"] is True
    assert b.get_cell_style(0, 4)["fill"]["fg_rgb"] == 0xD9E1F2
    assert b.get_cell_comment(0, 3) == "NoteA1"

    _send_key(gc, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert gc.clipboard_marquee() is None

    # 2. Deferred Cut with overlapping move (D1:E2 -> D2:E3) + Enter-to-paste + single Undo restores whole move
    gc.jump_to_a1("D1:E2")
    _send_key(gc, Qt.Key.Key_X, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    # Deferred: source still intact while marquee is active
    assert b.get_cell_display(0, 3) == "10"
    assert gc.clipboard_marquee() == ("cut", "Sheet1", (0, 3, 1, 4))

    gc.jump_to_a1("D2")
    _send_key(gc, Qt.Key.Key_Return)
    qapp.processEvents()
    assert gc.clipboard_marquee() is None
    assert b.get_cell_display(0, 3) == ""
    assert b.get_cell_comment(0, 3) is None
    assert b.get_cell_style(0, 3)["fill"]["pattern"] == "none"
    assert b.get_cell_display(1, 3) == "10"
    assert b.get_cell_comment(1, 3) == "NoteA1"
    assert b.get_cell_raw(2, 4) == "=SUM(D2:D3)"  # The cells it adds moved with it, as in Excel
    assert b.get_cell_style(1, 4)["font"]["bold"] is True

    # Single Undo reverts destination AND restores D1:E1 cleanly
    assert b.undo() is True
    assert b.get_cell_display(0, 3) == "10"
    assert b.get_cell_comment(0, 3) == "NoteA1"
    assert b.get_cell_display(2, 4) == ""

    # 3. Paste Special Dialog: Values + Transpose, Arithmetic Multiply, and Skip Blanks
    gc.jump_to_a1("A1:B2")
    _send_key(gc, Qt.Key.Key_C, Qt.KeyboardModifier.ControlModifier)
    gc.jump_to_a1("A5")
    _send_key(win, Qt.Key.Key_V, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.AltModifier)
    qapp.processEvents()
    ps_dlg = win._paste_special_dialog
    assert isinstance(ps_dlg, PasteSpecialDialog) and ps_dlg.isVisible()
    ps_dlg._paste_radios["values"].setChecked(True)
    ps_dlg.transpose_cb.setChecked(True)
    ps_dlg.accept()
    qapp.processEvents()

    # A1(10), B1(20) / A2(20), B2(30) transposed to A5(10), B5(20) / A6(20), B6(30)
    assert b.get_cell_raw(4, 0) == "10"
    assert b.get_cell_raw(5, 0) == "20"  # was B1=A1*2 -> value only!
    assert b.get_cell_raw(4, 1) == "20"  # was A2
    assert b.get_cell_raw(5, 1) == "30"  # was B2 -> value only!
    assert b.get_cell_style(5, 0)["font"]["bold"] is False  # values only omits source bold style

    # Arithmetic Add operation via Paste Special
    b.set_cell_input(0, 6, "5")
    b.set_cell_input(1, 6, "3")
    b.set_cell_input(0, 7, "100")
    b.set_cell_input(1, 7, "20")
    gc.jump_to_a1("G1:G2")
    gc.copy_selection(cut=False)
    gc.jump_to_a1("H1")
    gc.apply_paste_special(paste_mode="all", operation="add")
    assert b.get_cell_display(0, 7) == "105"
    assert b.get_cell_display(1, 7) == "23"

    # Skip blanks avoids erasing existing target values
    b.set_cell_input(0, 8, "99")
    b.set_cell_input(1, 8, "")
    b.set_cell_input(0, 9, "Keep1")
    b.set_cell_input(1, 9, "Keep2")
    gc.jump_to_a1("I1:I2")
    gc.copy_selection(cut=False)
    gc.jump_to_a1("J1")
    gc.apply_paste_special(paste_mode="all", skip_blanks=True)
    assert b.get_cell_display(0, 9) == "99"
    assert b.get_cell_display(1, 9) == "Keep2"

    win.close()
    assert qt_warnings == []


def test_f4_cycle_formula_point_and_click_and_excel_shortcuts(qapp, qt_warnings) -> None:
    """Verify F4 $ cycling, formula point-and-click cell/range selection, shortcuts & HelpDialog."""
    # Unit test F4 helper across relative/absolute permutations + quoted strings
    res1 = cycle_a1_reference_at_cursor("=A1", 3)
    assert res1 is not None and res1[0] == "=$A$1"
    res2 = cycle_a1_reference_at_cursor(res1[0], res1[2])
    assert res2 is not None and res2[0] == "=A$1"
    res3 = cycle_a1_reference_at_cursor(res2[0], res2[2])
    assert res3 is not None and res3[0] == "=$A1"
    res4 = cycle_a1_reference_at_cursor(res3[0], res3[2])
    assert res4 is not None and res4[0] == "=A1"
    assert cycle_a1_reference_at_cursor('="A1"', 3) is None

    rng1 = cycle_a1_reference_at_cursor("=SUM(A1:B2)", 10)
    assert rng1 is not None and rng1[0] == "=SUM($A$1:$B$2)"

    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()
    b = win.bridge
    gc = win.grid_canvas

    b.set_cell_input(0, 0, "10")
    b.set_cell_input(0, 1, "20")
    b.set_cell_input(1, 0, "30")
    b.set_cell_input(1, 1, "40")

    # Point-and-click in CellEditor + F4 inside inline CellEditor -> commits formula
    gc.jump_to_a1("C1")
    gc.start_inline_edit("=SUM(", mode="edit")
    qapp.processEvents()
    assert gc.is_editing() is True

    a1_rect = gc._cell_rect(0, 0)
    b2_rect = gc._cell_rect(1, 1)
    assert a1_rect is not None and b2_rect is not None

    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(a1_rect.center()),
            QPointF(a1_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseMove,
            QPointF(b2_rect.center()),
            QPointF(b2_rect.center()),
            Qt.MouseButton.NoButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonRelease,
            QPointF(b2_rect.center()),
            QPointF(b2_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    qapp.processEvents()
    assert gc.is_editing() is True
    assert gc.editor.text() == "=SUM(A1:B2"

    _send_key(gc.editor, Qt.Key.Key_F4)
    qapp.processEvents()
    assert gc.editor.text() == "=SUM($A$1:$B$2"

    _send_key(gc.editor, Qt.Key.Key_ParenRight, Qt.KeyboardModifier.NoModifier, ")")
    _send_key(gc.editor, Qt.Key.Key_Return)
    qapp.processEvents()
    assert gc.is_editing() is False
    assert b.get_cell_raw(0, 2) == "=SUM($A$1:$B$2)"
    assert b.get_cell_display(0, 2) == "100"

    # F4 inside FormulaBar.fx_input + FormulaBar point-and-click insertion
    gc.jump_to_a1("C2")
    fb = win.formula_bar
    fb.fx_input.setPlainText("=Sheet1!A1")
    cur = fb.fx_input.textCursor()
    cur.setPosition(len("=Sheet1!A1"))
    fb.fx_input.setTextCursor(cur)
    _send_key(fb.fx_input, Qt.Key.Key_F4)
    qapp.processEvents()
    assert fb.fx_input.toPlainText() == "=Sheet1!$A$1"
    fb._on_commit_clicked()
    qapp.processEvents()
    assert b.get_cell_raw(1, 2) == "=Sheet1!$A$1"

    gc.jump_to_a1("C3")
    fb.fx_input.setFocus(Qt.FocusReason.OtherFocusReason)
    fb.fx_input.setPlainText("=SUM(")
    cur2 = fb.fx_input.textCursor()
    cur2.setPosition(len("=SUM("))
    fb.fx_input.setTextCursor(cur2)
    b1_rect = gc._cell_rect(0, 1)
    assert b1_rect is not None
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(b1_rect.center()),
            QPointF(b1_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonRelease,
            QPointF(b1_rect.center()),
            QPointF(b1_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    qapp.processEvents()
    assert fb.fx_input.toPlainText() == "=SUM(B1"
    fb._on_cancel_clicked()

    # Ctrl+; inserts today's date + date num_format; Ctrl+Shift+; inserts time
    gc.jump_to_a1("D5")
    _send_key(win, Qt.Key.Key_Semicolon, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert b.get_cell_style(4, 3)["num_format"] == "yyyy-mm-dd"
    assert b.get_cell_display(4, 3) == date.today().isoformat()

    gc.jump_to_a1("D6")
    _send_key(win, Qt.Key.Key_Semicolon, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    qapp.processEvents()
    assert b.get_cell_style(5, 3)["num_format"] == "hh:mm:ss"
    assert ":" in b.get_cell_display(5, 3)

    # Ctrl+Shift+1/4/5 number format shortcuts
    gc.jump_to_a1("E1")
    b.set_cell_input(0, 4, "1234.5")
    _send_key(win, Qt.Key.Key_1, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert b.get_cell_style(0, 4)["num_format"] == "#,##0.00"
    _send_key(win, Qt.Key.Key_4, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert b.get_cell_style(0, 4)["num_format"] == "$#,##0.00"
    _send_key(win, Qt.Key.Key_5, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert b.get_cell_style(0, 4)["num_format"] == "0.00%"

    # Ctrl+9 / Ctrl+Shift+9 and Ctrl+0 / Ctrl+Shift+0 Hide/Unhide rows & cols
    gc.jump_to_a1("F8")
    _send_key(win, Qt.Key.Key_9, Qt.KeyboardModifier.ControlModifier)
    assert b.is_row_hidden(7) is True
    _send_key(win, Qt.Key.Key_9, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert b.is_row_hidden(7) is False

    _send_key(win, Qt.Key.Key_0, Qt.KeyboardModifier.ControlModifier)
    assert b.is_col_hidden(5) is True
    _send_key(win, Qt.Key.Key_0, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    assert b.is_col_hidden(5) is False

    # HelpDialog via help.open, help.shortcuts, help.about + search filter
    win.execute_command("help.shortcuts")
    qapp.processEvents()
    hdlg = win._help_dialog
    assert isinstance(hdlg, HelpDialog) and hdlg.isVisible()
    assert hdlg.tabs.currentIndex() == 1
    hdlg.filter_edit.setText("Hyperlink")
    qapp.processEvents()
    visible_rows = [
        r for r in range(hdlg.shortcut_table.rowCount()) if not hdlg.shortcut_table.isRowHidden(r)
    ]
    assert len(visible_rows) == 1
    win.execute_command("help.about")
    qapp.processEvents()
    assert win._help_dialog is not None and win._help_dialog.tabs.currentIndex() == 2

    win.close()
    assert qt_warnings == []


def test_phase9e_review_regressions(qapp, qt_warnings) -> None:
    """Verify Phase 9E code-review fixes across F1, point mode, F4, Paste Special, protection & hyperlinks."""
    # F4 identifier & structured-ref & 3D-sheet-range guards
    assert cycle_a1_reference_at_cursor("=Q1Sales", 3) is None
    assert cycle_a1_reference_at_cursor("=B2_total", 2) is None
    assert cycle_a1_reference_at_cursor("=Table1[A1]", 9) is None
    assert cycle_a1_reference_at_cursor("=SUM(Q1:Q4!B2)", 6) is None
    assert cycle_a1_reference_at_cursor("=SUM(Q1:Q4!B2)", 12) == ("=SUM(Q1:Q4!$B$2)", 11, 15)
    assert cycle_a1_reference_at_cursor("=Sheet1!A1", 10) == ("=Sheet1!$A$1", 1, 12)

    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()
    b = win.bridge
    gc = win.grid_canvas
    fb = win.formula_bar

    # F1 opens Help on topics tab
    _send_key(win, Qt.Key.Key_F1)
    qapp.processEvents()
    assert win._help_dialog is not None and win._help_dialog.isVisible()
    assert win._help_dialog.tabs.currentIndex() == 0
    win._help_dialog.close()
    qapp.processEvents()

    # FormulaBar point-and-click survives real Qt focus transfer + Shift+Click + header pointing
    gc.jump_to_a1("C3")
    fb.fx_input.setFocus(Qt.FocusReason.MouseFocusReason)
    qapp.processEvents()
    fb.fx_input.setPlainText("=SUM(")
    cur = fb.fx_input.textCursor()
    cur.setPosition(len("=SUM("))
    fb.fx_input.setTextCursor(cur)
    # Simulate Qt FocusOut transferring focus to GridCanvas before MouseButtonPress
    gc.setFocus(Qt.FocusReason.MouseFocusReason)
    qapp.processEvents()
    b1_rect = gc._cell_rect(0, 1)
    d3_rect = gc._cell_rect(2, 3)
    assert b1_rect is not None and d3_rect is not None
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(b1_rect.center()),
            QPointF(b1_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonRelease,
            QPointF(b1_rect.center()),
            QPointF(b1_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    assert fb.fx_input.toPlainText() == "=SUM(B1"
    # Shift+Click D3 extends anchor B1 -> B1:D3
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(d3_rect.center()),
            QPointF(d3_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.ShiftModifier,
        ),
    )
    assert fb.fx_input.toPlainText() == "=SUM(B1:D3"
    # F4 clears point span even on non-ref after typing '+' and appending column header B:B
    cur = fb.fx_input.textCursor()
    cur.setPosition(len(fb.fx_input.toPlainText()))
    fb.fx_input.setTextCursor(cur)
    fb.fx_input.insertPlainText("+")
    col_b_pos = QPointF(b1_rect.center().x(), max(2.0, gc._col_header_height() * 0.5))
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            col_b_pos,
            col_b_pos,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    assert fb.fx_input.toPlainText() == "=SUM(B1:D3+B:B"
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonRelease,
            col_b_pos,
            col_b_pos,
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        ),
    )
    # Shift+Click after '+' clears span (must insert D3, not B1:D3 or C:C)
    cur = fb.fx_input.textCursor()
    cur.setPosition(len(fb.fx_input.toPlainText()))
    fb.fx_input.setTextCursor(cur)
    fb.fx_input.insertPlainText("+")
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(d3_rect.center()),
            QPointF(d3_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.ShiftModifier,
        ),
    )
    QApplication.sendEvent(
        gc,
        QMouseEvent(
            QMouseEvent.Type.MouseButtonRelease,
            QPointF(d3_rect.center()),
            QPointF(d3_rect.center()),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.ShiftModifier,
        ),
    )
    assert fb.fx_input.toPlainText() == "=SUM(B1:D3+B:B+D3"
    fb._on_cancel_clicked()

    # Single-quoted sheet name unescaping in HyperlinkDialog & defined-name bookmark jump
    quoted_sheet = "It's Q1"
    b.add_sheet(quoted_sheet, switch=False)
    b.set_defined_name("SalesTarget", "Sheet1!F6")
    gc.jump_to_a1("A2")
    b.apply_cell_hyperlink_edit(1, 0, target="", location="'It''s Q1'!B4", display="JumpQ1")
    dlg = HyperlinkDialog(b, 1, 0, win)
    assert dlg.doc_radio.isChecked()
    assert dlg.sheet_list.currentItem() is not None
    assert dlg.sheet_list.currentItem().text() == quoted_sheet
    assert dlg.ref_edit.text() == "B4"
    dlg.close()

    b.apply_cell_hyperlink_edit(2, 0, target="", location="SalesTarget", display="GoDefined")
    assert gc.open_hyperlink_at(2, 0) == "SalesTarget"
    assert b.active_cell() == (5, 5)  # F6

    # Paste Special: small scientific float, style 0 skip, merge overlap rejection, Cut+Formulas shift
    b.set_cell_input(0, 7, "1e-10")   # H1
    b.set_cell_input(0, 8, "2e-11")   # I1
    gc.jump_to_a1("I1")
    gc.copy_selection(cut=False)
    gc.jump_to_a1("H1")
    assert gc.apply_paste_special(paste_mode="values", operation="add")
    assert b.get_cell_value(0, 7) == pytest.approx(1.2e-10, rel=1e-12)

    b.apply_style_range(3, 7, 3, 7, {"font": {"bold": True}})  # H4 bold
    b.set_cell_input(3, 8, "9")                                # I4 unstyled
    b.set_cell_input(0, 10, "7")                               # K1 unstyled
    snap_unstyled = b.copy_rich_snapshot((0, 10, 0, 11), cut=False)  # K1:L1 unstyled
    b.apply_rich_paste(snap_unstyled, 3, 7)                    # overwrite H4:I4
    assert b.get_cell_style(3, 7)["font"]["bold"] is False     # H4 reset to default

    b.merge_cells(4, 7, 5, 8)  # H5:I6
    with pytest.raises(ValueError, match="merged"):
        b.apply_rich_paste(snap_unstyled, 4, 6)  # G5:H5 partially overlaps H5:I6

    b.set_cell_input(0, 11, "=A1*2")  # L1
    snap_cut = b.copy_rich_snapshot((0, 11, 0, 11), cut=True)
    b.apply_rich_paste(snap_cut, 2, 12, paste_mode="formulas")  # M3 shifts rel ref
    assert b.get_cell_raw(2, 12) == "=B3*2"

    # Cross-window Cut+Paste & sibling clipboard replacement & external OS clipboard marquee cancel
    win2 = ExcelMainWindow()
    b.set_cell_input(9, 0, "KeepMe")  # win Sheet1!A10
    win2.bridge.set_cell_input(9, 0, "CutFromWin2")  # win2 Sheet1!A10
    win2.grid_canvas.jump_to_a1("A10")
    win2.grid_canvas.copy_selection(cut=True)
    gc.jump_to_a1("D10")
    assert gc.paste_from_clipboard()
    assert b.get_cell_display(9, 3) == "CutFromWin2"
    assert b.get_cell_display(9, 0) == "KeepMe"  # win's A10 NOT wiped by win2 cut cleanup

    b.set_cell_input(3, 7, "7")
    b.apply_style_range(3, 7, 3, 7, {"font": {"bold": False}})
    gc.jump_to_a1("H4")
    gc.copy_selection(cut=False)
    assert gc.clipboard_marquee() is not None
    # Sibling win2 copies different cell whose text is also "7" with bold style -> dismisses win1 marquee & wins paste
    win2.bridge.set_cell_input(0, 0, "7")
    win2.bridge.apply_style_range(0, 0, 0, 0, {"font": {"bold": True}})
    win2.grid_canvas.jump_to_a1("A1")
    win2.grid_canvas.copy_selection(cut=False)
    assert gc.clipboard_marquee() is None
    gc.jump_to_a1("B2")
    assert gc.paste_from_clipboard()
    assert b.get_cell_style(1, 1)["font"]["bold"] is True
    win2.close()

    cb = QApplication.clipboard()
    if cb is not None:
        for _ in range(3):
            cb.setText("external_text")
            if (cb.text() or "") == "external_text":
                break
            time.sleep(0.01)
        qapp.processEvents()
        assert gc.clipboard_marquee() is None

    # Protected sheet allow_insert_hyperlinks=True, allow_format_cells=False + error-cell suppression + safe Remove
    b.set_cell_input(7, 1, '=HYPERLINK("https://err.test", #N/A)')  # B8 error
    assert b.get_cell_hyperlink(7, 1) is None
    b.set_cell_input(8, 1, "blocker")  # non-error cell at B9
    b.set_cell_input(8, 0, '=HYPERLINK("https://spill1.test", B8:B9)')  # A9:A10 collides with A10 ("CutFromWin2")
    assert b.get_cell_display(8, 0) == "#SPILL!"
    assert b.get_cell_hyperlink(8, 0) is None
    b.set_cell_protection(6, 0, 6, 0, locked=False)  # A7 unlocked
    b.protect_sheet(allow_insert_hyperlinks=True, allow_format_cells=False)
    hl_res = b.apply_cell_hyperlink_edit(6, 0, target="https://prot.test", display="ProtLink")
    assert hl_res is not None and hl_res["target"] == "https://prot.test"
    assert b.get_cell_display(6, 0) == "ProtLink"
    assert b.get_cell_style(6, 0)["font"]["color_rgb"] is None
    notices: list[str] = []
    gc.status_notice.connect(notices.append)
    b.unprotect_sheet()
    b.protect_sheet(allow_insert_hyperlinks=False)
    gc._remove_hyperlink_at(6, 0)
    assert notices and "protected" in notices[-1].lower()
    b.unprotect_sheet()

    # Dynamic =IF(...HYPERLINK...) + viewport render smoke (grab forces full paintEvent)
    b.set_cell_input(7, 0, '=IF(1=1, HYPERLINK("https://dyn.test", "DynGo"), "No")')
    pm = gc.grab()
    assert not pm.isNull()

    # Duplicate sheet with hyperlinks + undo + redo cleanly restores without 6-arg TypeError
    dup = b.duplicate_sheet("Sheet1", switch=False)
    assert len(b.list_cell_hyperlinks(dup)) >= 2
    assert b.undo() is True
    assert b.redo() is True
    assert len(b.list_cell_hyperlinks(dup)) >= 2

    win.close()
    assert qt_warnings == []
