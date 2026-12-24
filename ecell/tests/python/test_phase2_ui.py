from __future__ import annotations

import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QPoint, Qt, qInstallMessageHandler
from PySide6.QtGui import QColor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel_core import MAX_COLS, MAX_ROWS
from hms_excel.app import ExcelMainWindow


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


@pytest.fixture()
def qt_warnings():
    messages: list[str] = []

    def handler(msg_type, context, msg):
        name = getattr(msg_type, "name", str(msg_type))
        if "Warning" in name or "Critical" in name or "Fatal" in name:
            if "QFontDatabase: Cannot find font directory" in msg:
                return
            if "This plugin does not support propagateSizeHints()" in msg:
                return
            messages.append(f"{name}: {msg}")

    prev = qInstallMessageHandler(handler)
    try:
        yield messages
    finally:
        qInstallMessageHandler(prev)


def test_9_tab_ribbon_backstage_and_options(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    assert win.ribbon.tab_labels() == [
        "Trang chủ",
        "Chèn",
        "Bố cục trang",
        "Công thức",
        "Dữ liệu",
        "Xem lại",
        "Hiển thị",
        "Trợ giúp",
        "Nhà phát triển",
    ]
    assert win.is_backstage_open() is False

    # Open File Backstage
    win.ribbon.file_button.click()
    qapp.processEvents()
    assert win.is_backstage_open() is True
    assert win.backstage.current_section() == "Info"

    # Switch to Options, set calc_mode = Manual, enable date_1904
    win.backstage.select_section("Options")
    qapp.processEvents()
    assert win.backstage.current_section() == "Options"

    manual_idx = win.backstage.calc_mode_combo.findData("manual")
    assert manual_idx >= 0
    win.backstage.calc_mode_combo.setCurrentIndex(manual_idx)
    win.backstage.date_1904_chk.setChecked(True)
    qapp.processEvents()

    assert win.bridge.get_calc_mode() == "manual"
    assert win.bridge.get_date_1904() is True

    # Return to workbook via Esc / Back button
    QTest.keyClick(win.backstage, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert win.is_backstage_open() is False

    # Re-open Backstage and test Back button
    win.ribbon.file_button.click()
    qapp.processEvents()
    assert win.is_backstage_open() is True
    win.backstage.back_btn.click()
    qapp.processEvents()
    assert win.is_backstage_open() is False

    # Manual calc defers recalculation until Calculate Now / F9
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.commit_edit("10")
    win.grid_canvas.jump_to_a1("A2")
    win.grid_canvas.commit_edit("=A1*2")
    # Excel evaluates a newly entered formula once even in manual mode
    assert win.bridge.get_cell_value(1, 0) == 20.0

    win.ribbon.select_tab("Formulas")
    win.ribbon.command_button("formulas.recalc_now").click()
    qapp.processEvents()
    assert win.bridge.get_cell_display(1, 0) == "20"

    # Update A1=25, verify deferred until F9
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.commit_edit("25")
    assert win.bridge.get_cell_display(1, 0) == "20"

    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F9)
    qapp.processEvents()
    assert win.bridge.get_cell_display(1, 0) == "50"

    # Verify 1904 date system active
    win.grid_canvas.jump_to_a1("B1")
    win.grid_canvas.commit_edit("=DATE(1904, 3, 1)")
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F9)
    qapp.processEvents()
    assert win.bridge.get_cell_value(0, 1) == 60.0

    # Backstage Display Options toggle Gridlines / Headings / Formula Bar + live date_1904 refresh & shortcut blocking
    win.grid_canvas.jump_to_a1("C1")
    win.grid_canvas.commit_edit("60")
    win.bridge.apply_style_range(0, 2, 0, 2, {"num_format": "yyyy-mm-dd"})
    win.bridge.set_col_width(2, 71.0)  # Excel 16 hash-fills this date below 71px
    assert win.bridge.get_cell_display(0, 2) == "1904-03-01"

    win.ribbon.file_button.click()
    win.backstage.select_section("Options")
    qapp.processEvents()

    # Shortcuts are disabled while Backstage is open and cannot mutate/open dialogs behind Backstage
    assert all(not sc.isEnabled() for sc in win._shortcuts)
    QTest.keyClick(win.backstage, Qt.Key.Key_1, Qt.KeyboardModifier.ControlModifier)
    QTest.keyClick(win.backstage, Qt.Key.Key_B, Qt.KeyboardModifier.ControlModifier)
    QTest.keyClick(win.backstage, Qt.Key.Key_F, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.format_cells_dialog() is None
    assert win.find_replace_dialog() is None
    assert win.bridge.get_cell_style(0, 2)["font"]["bold"] is False

    # Toggling date_1904 live updates serial 60 display "1904-03-01" -> "1900-02-29" -> "1904-03-01"
    win.backstage.date_1904_chk.setChecked(False)
    qapp.processEvents()
    assert win.bridge.get_cell_display(0, 2) == "1900-02-29"
    win.backstage.date_1904_chk.setChecked(True)
    qapp.processEvents()
    assert win.bridge.get_cell_display(0, 2) == "1904-03-01"

    win.backstage.show_gridlines_chk.setChecked(False)
    win.backstage.show_headings_chk.setChecked(False)
    win.backstage.show_formula_bar_chk.setChecked(False)
    qapp.processEvents()
    assert win.grid_canvas.show_gridlines() is False
    assert win.grid_canvas.show_headings() is False
    assert win.formula_bar.isVisible() is False

    win.backstage.show_gridlines_chk.setChecked(True)
    win.backstage.show_headings_chk.setChecked(True)
    win.backstage.show_formula_bar_chk.setChecked(True)
    win.backstage.back_btn.click()
    qapp.processEvents()
    assert all(sc.isEnabled() for sc in win._shortcuts)
    assert win.grid_canvas.show_gridlines() is True
    assert win.grid_canvas.show_headings() is True
    assert win.formula_bar.isVisible() is True

    win.close()
    assert qt_warnings == []


def test_grid_renders_styles_merges_freeze_autofit_and_format_painter(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # Populate A1 with numeric value
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.commit_edit("1234.5")
    win.grid_canvas.jump_to_a1("A1")

    # Open Format Cells via Ctrl+1 and apply Bold + Fill + Outline Border + "#,##0.00"
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_1, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    dlg = win.format_cells_dialog()
    assert dlg is not None and dlg.isVisible()
    dlg.custom_format_edit.setText("#,##0.00")
    dlg.bold_chk.setChecked(True)
    dlg.set_fill_color(0xFFE699)
    dlg.preset_outline_btn.click()
    dlg.ok_btn.click()
    qapp.processEvents()

    assert win.bridge.get_cell_display(0, 0) == "1,234.50"
    a1_style = win.bridge.get_cell_style(0, 0)
    assert a1_style["font"]["bold"] is True
    assert a1_style["fill"]["pattern"] == "solid"
    assert a1_style["fill"]["fg_rgb"] == 0xFFE699
    assert a1_style["borders"]["bottom"]["line_style"] != "none"
    assert a1_style["num_format"] == "#,##0.00"

    # Merge A1:B1 via Ribbon Merge & Center
    win.grid_canvas.jump_to_a1("A1:B1")
    win.ribbon.command_button("home.merge_center").click()
    qapp.processEvents()
    assert (0, 0, 0, 1) in win.bridge.merged_ranges()

    # Clicking B1 routes selection to A1:B1 merge anchor (0, 0)
    b1_rect = win.grid_canvas._cell_rect(0, 1)
    assert b1_rect is not None
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, b1_rect.center())
    qapp.processEvents()
    assert win.bridge.active_cell() == (0, 0)
    assert win.bridge.selection_range() == (0, 0, 0, 1)

    # Format Painter (single-shot) from A1 onto D5
    win.grid_canvas.jump_to_a1("D5")
    win.grid_canvas.commit_edit("9876.5")
    win.grid_canvas.jump_to_a1("A1")
    painter_btn = win.ribbon.command_button("home.format_painter")
    assert painter_btn is not None
    painter_btn.click()
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "single"

    d5_rect = win.grid_canvas._cell_rect(4, 3)
    assert d5_rect is not None
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, d5_rect.center())
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "off"
    assert win.bridge.get_cell_display(4, 3) == "9,876.50"
    d5_style = win.bridge.get_cell_style(4, 3)
    assert d5_style["font"]["bold"] is True
    assert d5_style["fill"]["fg_rgb"] == 0xFFE699

    # Freeze Panes at C3 (2 frozen rows, 2 frozen cols)
    win.grid_canvas.jump_to_a1("C3")
    win.ribbon.select_tab("View")
    win.ribbon.command_button("view.freeze_panes").click()
    qapp.processEvents()
    assert win.bridge.get_freeze_panes() == (2, 2)

    # Scroll scrollable pane far down/right: frozen A1 & B2 remain visible while D500 renders
    win.grid_canvas.scroll_to(499, 10)
    qapp.processEvents()
    assert win.grid_canvas._cell_rect(0, 0) is not None
    assert win.grid_canvas._cell_rect(1, 1) is not None
    assert win.grid_canvas._cell_rect(499, 10) is not None

    # AutoFit column C via double-click on column header divider
    win.grid_canvas.scroll_to(2, 2)
    win.grid_canvas.jump_to_a1("C3")
    win.grid_canvas.commit_edit("Very Long Column Header Content For AutoFit Testing")
    default_c_w = win.bridge.get_col_width(2)
    c_rect = win.grid_canvas._cell_rect(2, 2)
    assert c_rect is not None
    divider_pos = QPoint(c_rect.x() + c_rect.width(), 10)
    QTest.mouseDClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, divider_pos)
    qapp.processEvents()
    assert win.bridge.get_col_width(2) > default_c_w

    # Grab full viewport pixmap cleanly with zero Qt warnings
    pix = win.grid_canvas.grab()
    assert not pix.isNull()

    # Ctrl+Z undoes AutoFit cleanly
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_col_width(2) == pytest.approx(default_c_w)

    # Double-click Format Painter locks persistent painting until Esc
    win.grid_canvas.jump_to_a1("A1")
    QTest.mouseDClick(painter_btn, Qt.MouseButton.LeftButton)
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "locked"

    for target_r, target_c in ((4, 4), (4, 5)):
        rect = win.grid_canvas._cell_rect(target_r, target_c)
        assert rect is not None
        QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, rect.center())
        qapp.processEvents()
        assert win.grid_canvas.format_painter_mode() == "locked"
        assert win.bridge.get_cell_style(target_r, target_c)["font"]["bold"] is True

    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "off"

    # Shift+Home extends selection to column A
    win.grid_canvas.jump_to_a1("D5")
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Home, Qt.KeyboardModifier.ShiftModifier)
    assert win.grid_canvas.selection_range() == (4, 0, 4, 3)

    # Render full matrix of styles (axis defaults, [Red], diagonals, double/dash/thick, wrap + autofit_row, TSV quoting)
    win.bridge.set_freeze_panes(0, 0)
    win.bridge.apply_style_range(5, 0, 5, 16_383, {"fill": {"pattern": "solid", "fg_rgb": 0xE2EFDA}})
    win.bridge.apply_style_range(0, 4, 1_048_575, 4, {"num_format": "#,##0.00_);[Red](#,##0.00)"})
    win.bridge.set_cell_input(5, 4, "-123.4")
    win.bridge.apply_style_range(
        6,
        2,
        6,
        2,
        {
            "font": {"italic": True, "strikethrough": True, "underline": "double", "name": "Consolas", "size": 13.0},
            "fill": {"pattern": "gray25", "fg_rgb": 0x4472C4, "bg_rgb": 0xFFFFFF},
            "borders": {
                "left": {"line_style": "dash", "weight": "medium", "color_rgb": 0xC00000},
                "bottom": {"line_style": "double", "weight": "thin", "color_rgb": 0x000000},
                "diagonal_down": {"line_style": "dot", "weight": "thin", "color_rgb": 0x0070C0},
                "diagonal_up": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x107C41},
            },
            "alignment": {"horizontal": "center", "vertical": "center", "wrap_text": True, "indent": 1},
        },
    )
    win.bridge.set_cell_input(6, 2, "Wrapped line one\nWrapped line two")
    win.grid_canvas.jump_to_a1("C7")
    default_r6_h = win.bridge.get_row_height(6)
    win.ribbon.select_tab("Home")
    win.ribbon.command_button("home.autofit_row").click()
    qapp.processEvents()
    assert win.bridge.get_row_height(6) > default_r6_h

    # TSV quoting round-trip for embedded newline/tab/quote
    win.bridge.set_cell_input(7, 0, 'Line1\nLine2\t"Quoted"')
    win.bridge.set_cell_input(7, 1, "Plain")
    win.grid_canvas.jump_to_a1("A8:B8")
    tsv = win.grid_canvas.copy_selection_tsv()
    assert tsv == '"Line1\nLine2\t""Quoted"""\tPlain'
    win.grid_canvas.jump_to_a1("A10")
    win.grid_canvas.paste_tsv(tsv)
    assert win.bridge.get_cell_display(9, 0) == 'Line1\nLine2\t"Quoted"'
    assert win.bridge.get_cell_display(9, 1) == "Plain"

    pix2 = win.grid_canvas.grab()
    assert not pix2.isNull()

    win.close()
    assert qt_warnings == []


def test_find_replace_and_goto_special_e2e(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    win.bridge.set_range_inputs(
        [
            (0, 0, "apple"),
            (0, 1, "apple pie"),
            (1, 0, "=10+20"),
            (2, 2, "end"),
        ]
    )

    # Open Replace via Ctrl+H
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_H, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    find_dlg = win.find_replace_dialog()
    assert find_dlg is not None and find_dlg.isVisible()
    assert find_dlg.current_mode() == "replace"

    find_dlg.find_input.setText("apple")
    find_dlg.replace_input.setText("orange")
    find_dlg.replace_all_btn.click()
    qapp.processEvents()

    assert win.bridge.get_cell_display(0, 0) == "orange"
    assert win.bridge.get_cell_display(0, 1) == "orange pie"
    find_dlg.close()

    # Open Go To Special via Ctrl+G and select Blanks
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_G, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    goto_dlg = win.goto_special_dialog()
    assert goto_dlg is not None and goto_dlg.isVisible()
    goto_dlg.blanks_radio.setChecked(True)
    goto_dlg.ok_btn.click()
    qapp.processEvents()

    selected_coords = {
        (r, c)
        for r0, c0, r1, c1 in win.bridge.selection_ranges()
        for r in range(r0, r1 + 1)
        for c in range(c0, c1 + 1)
    }
    assert selected_coords == {(0, 2), (1, 1), (1, 2), (2, 0), (2, 1)}

    win.close()
    assert qt_warnings == []


def test_phase2_review_regressions_borders_freeze_atomic_undo_and_sync(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # 1. Outline + Inside H border isolation on A1:C3 (B2 gets top+bottom only, NO left/right)
    #    Plus 1-step atomic Ctrl+Z undoing Bold + Outline + Inside H together
    win.grid_canvas.jump_to_a1("A1:C3")
    dlg = win.open_format_cells_dialog("border")
    qapp.processEvents()
    dlg.bold_chk.setChecked(True)
    dlg.preset_outline_btn.click()
    dlg.inside_h_btn.click()
    dlg.ok_btn.click()
    qapp.processEvents()

    b2 = win.bridge.get_cell_style(1, 1)["borders"]
    assert b2["top"]["line_style"] != "none"
    assert b2["bottom"]["line_style"] != "none"
    assert b2["left"]["line_style"] == "none"
    assert b2["right"]["line_style"] == "none"

    a1_b = win.bridge.get_cell_style(0, 0)["borders"]
    assert a1_b["top"]["line_style"] != "none"
    assert a1_b["left"]["line_style"] != "none"
    assert a1_b["bottom"]["line_style"] != "none"
    assert a1_b["right"]["line_style"] == "none"

    # Single Ctrl+Z reverts ALL of Bold + Outline + Inside H on A1:C3
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_style(1, 1)["font"]["bold"] is False
    assert win.bridge.get_cell_style(1, 1)["borders"]["top"]["line_style"] == "none"
    assert win.bridge.get_cell_style(0, 0)["borders"]["top"]["line_style"] == "none"

    # Multi-range selection with Inside H clicked BEFORE Outline also isolates interior cells
    win.bridge.set_selection((0, 0), [(0, 0, 2, 2), (4, 0, 6, 2)])
    dlg_multi = win.open_format_cells_dialog("border")
    qapp.processEvents()
    dlg_multi.inside_h_btn.click()
    dlg_multi.preset_outline_btn.click()
    dlg_multi.ok_btn.click()
    qapp.processEvents()

    b6 = win.bridge.get_cell_style(5, 1)["borders"]
    assert b6["top"]["line_style"] != "none"
    assert b6["bottom"]["line_style"] != "none"
    assert b6["left"]["line_style"] == "none"
    assert b6["right"]["line_style"] == "none"
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_style(5, 1)["borders"]["top"]["line_style"] == "none"

    # 2. FormatCellsDialog Number tab sync preserves thousands separator when changing negative format
    win.grid_canvas.jump_to_a1("D1")
    win.bridge.set_cell_input(0, 3, "-1234.5")
    win.bridge.apply_style_range(0, 3, 0, 3, {"num_format": "#,##0.00"})
    dlg_num = win.open_format_cells_dialog("number")
    qapp.processEvents()
    assert dlg_num.thousands_chk.isChecked() is True
    assert dlg_num.decimal_places_spin.value() == 2
    neg_red_idx = dlg_num.neg_format_combo.findData(3)
    assert neg_red_idx >= 0
    dlg_num.neg_format_combo.setCurrentIndex(neg_red_idx)
    dlg_num.ok_btn.click()
    qapp.processEvents()
    win.bridge.set_col_width(3, 67.0)  # default 64px hash-fills this text in Excel 16
    assert win.bridge.get_cell_display(0, 3) == "(1,234.50)"

    # 3. Merge & Center 1-step atomic Ctrl+Z (reverts BOTH merge and center alignment)
    win.grid_canvas.jump_to_a1("A1:B1")
    win.ribbon.command_button("home.merge_center").click()
    qapp.processEvents()
    assert (0, 0, 0, 1) in win.bridge.merged_ranges()
    assert win.bridge.get_cell_style(0, 0)["alignment"]["horizontal"] == "center"

    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.merged_ranges() == []
    assert win.bridge.get_cell_style(0, 0)["alignment"]["horizontal"] == "general"

    # 4. Merged cell A1:B1 crossing freeze boundary (0, 1) computes identical full width in both quadrants
    win.grid_canvas.jump_to_a1("A1:B1")
    win.ribbon.command_button("home.merge_center").click()
    win.bridge.set_freeze_panes(0, 1)
    qapp.processEvents()
    frozen_rows, scroll_rows, frozen_cols, scroll_cols, *_ = win.grid_canvas._pane_geometry()
    s_map_r = {r: (y, h) for r, y, h in scroll_rows}
    f_map_c = {c: (x, w) for c, x, w in frozen_cols}
    s_map_c = {c: (x, w) for c, x, w in scroll_cols}
    q0_rect = win.grid_canvas._compute_quadrant_span_rect(
        scroll_rows, frozen_cols, s_map_r, f_map_c, 0, 0, 0, 1
    )
    q1_rect = win.grid_canvas._compute_quadrant_span_rect(
        scroll_rows, scroll_cols, s_map_r, s_map_c, 0, 0, 0, 1
    )
    expected_w = win.grid_canvas._col_width_px(0) + win.grid_canvas._col_width_px(1)
    assert q0_rect.width() == pytest.approx(expected_w)
    assert q1_rect.width() == pytest.approx(expected_w)
    assert q0_rect == q1_rect

    # 5. Inline CellEditor exact quadrant geometry under freeze (2, 1) scrolled (50, 10)
    win.bridge.unmerge_cells(0, 0, 0, 1)
    win.bridge.set_freeze_panes(2, 1)
    win.grid_canvas.scroll_to(50, 10)
    qapp.processEvents()

    # Frozen cell A1
    win.grid_canvas.jump_to_a1("A1")
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    a1_rect = win.grid_canvas._cell_rect(0, 0)
    assert a1_rect is not None
    assert win.grid_canvas.editor.isVisible() is True
    assert win.grid_canvas.editor.geometry().topLeft() == a1_rect.topLeft()
    assert win.grid_canvas.editor.geometry().height() == a1_rect.height()
    QTest.keyClick(win.grid_canvas.editor, Qt.Key.Key_Escape)

    # Scrollable cell K52 (51, 10)
    win.grid_canvas.jump_to_a1("K52")
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    k52_rect = win.grid_canvas._cell_rect(51, 10)
    assert k52_rect is not None
    assert win.grid_canvas.editor.isVisible() is True
    assert win.grid_canvas.editor.geometry().topLeft() == k52_rect.topLeft()
    assert win.grid_canvas.editor.geometry().height() == k52_rect.height()
    QTest.keyClick(win.grid_canvas.editor, Qt.Key.Key_Escape)

    # 6. Non-preset Ribbon font family & font size sync
    win.bridge.apply_style_range(51, 10, 51, 10, {"font": {"name": "Garamond", "size": 15.5}})
    win.grid_canvas.jump_to_a1("K52")
    qapp.processEvents()
    assert win.ribbon.font_family_combo.currentText() == "Garamond"
    assert win.ribbon.font_size_combo.currentText() == "15.5"

    # 7. Multi-cell Format Painter & multi-col AutoFit each undo in 1 Ctrl+Z
    win.bridge.set_freeze_panes(0, 0)
    win.grid_canvas.scroll_to(0, 0)
    win.bridge.apply_style_range(10, 0, 10, 0, {"font": {"bold": True}})
    win.bridge.apply_style_range(10, 1, 10, 1, {"font": {"italic": True}})
    win.grid_canvas.jump_to_a1("A11:B11")
    win.ribbon.command_button("home.format_painter").click()
    c12_rect = win.grid_canvas._cell_rect(11, 2)
    assert c12_rect is not None
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, c12_rect.center())
    qapp.processEvents()
    assert win.bridge.get_cell_style(11, 2)["font"]["bold"] is True
    assert win.bridge.get_cell_style(11, 3)["font"]["italic"] is True
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_style(11, 2)["font"]["bold"] is False
    assert win.bridge.get_cell_style(11, 3)["font"]["italic"] is False

    pix = win.grab()
    assert not pix.isNull()
    win.close()
    assert qt_warnings == []


def test_final_review_fixes_overrides_full_axis_borders_and_ui_polish(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1200, 760)
    win.show()
    qapp.processEvents()

    # Important 1: empty cell in default_style_overrides paints white (0), NOT parent col fill
    win.bridge.apply_style_range(
        0, 0, MAX_ROWS - 1, 0, {"fill": {"pattern": "solid", "fg_rgb": 0xFFFF00}}
    )
    win.bridge.apply_style_range(
        1,
        0,
        1,
        0,
        {"font": None, "fill": None, "borders": None, "alignment": None, "num_format": None},
    )
    assert win.bridge.iter_default_style_overrides(0, 0, 10, 5) == [(1, 0)]
    assert win.bridge.get_cell_style(1, 0)["fill"]["pattern"] == "none"

    win.grid_canvas.jump_to_a1("E10")
    qapp.processEvents()
    img = win.grid_canvas.grab().toImage()
    dpr = img.devicePixelRatio()

    def sample_cell_rgb(r: int, c: int) -> QColor:
        rect = win.grid_canvas._cell_rect(r, c)
        assert rect is not None
        pt = rect.center()
        return img.pixelColor(int(round(pt.x() * dpr)), int(round(pt.y() * dpr)))

    assert sample_cell_rgb(0, 0).rgb() == QColor(0xFF, 0xFF, 0x00).rgb()
    assert sample_cell_rgb(1, 0).rgb() == QColor(0xFF, 0xFF, 0xFF).rgb()
    assert sample_cell_rgb(2, 0).rgb() == QColor(0xFF, 0xFF, 0x00).rgb()

    # Revert Important 1 setup cleanly
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    # Important 2: FormatCellsDialog Inside H + Inside V + Outline on Ctrl+A, full-col, and 70 full rows
    # 2a. Full sheet (Ctrl+A)
    win.bridge.set_selection((0, 0), [(0, 0, MAX_ROWS - 1, MAX_COLS - 1)])
    dlg_sheet = win.open_format_cells_dialog("border")
    qapp.processEvents()
    dlg_sheet.preset_outline_btn.click()
    dlg_sheet.inside_h_btn.click()
    dlg_sheet.inside_v_btn.click()
    dlg_sheet.ok_btn.click()
    qapp.processEvents()
    assert dlg_sheet.result() == dlg_sheet.DialogCode.Accepted

    def_sid, row_styles, col_styles = win.bridge.get_axis_styles()
    assert def_sid != 0
    assert len(row_styles) <= 4
    assert len(col_styles) <= 4
    for r, c, req_sides in (
        (0, 0, ("top", "left", "bottom", "right")),
        (0, MAX_COLS - 1, ("top", "right", "bottom", "left")),
        (MAX_ROWS - 1, 0, ("bottom", "left", "top", "right")),
        (1, 1, ("top", "bottom", "left", "right")),
    ):
        b = win.bridge.get_cell_style(r, c)["borders"]
        for s in req_sides:
            assert b[s]["line_style"] != "none"

    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_axis_styles()[0] == 0

    # 2a-bis. Full sheet (Ctrl+A) Inside H only (preserves none outer top/bottom edges)
    win.bridge.set_selection((0, 0), [(0, 0, MAX_ROWS - 1, MAX_COLS - 1)])
    dlg_sheet_h = win.open_format_cells_dialog("border")
    qapp.processEvents()
    dlg_sheet_h.inside_h_btn.click()
    dlg_sheet_h.ok_btn.click()
    qapp.processEvents()
    assert dlg_sheet_h.result() == dlg_sheet_h.DialogCode.Accepted
    assert win.bridge.get_cell_style(0, 0)["borders"]["top"]["line_style"] == "none"
    assert win.bridge.get_cell_style(0, 0)["borders"]["bottom"]["line_style"] != "none"
    assert win.bridge.get_cell_style(1, 0)["borders"]["top"]["line_style"] != "none"
    assert win.bridge.get_cell_style(MAX_ROWS - 1, 0)["borders"]["bottom"]["line_style"] == "none"
    assert len(win.bridge.get_axis_styles()[1]) <= 4
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_axis_styles()[0] == 0

    # 2b. Full columns C:D (Inside H + Inside V + Outline)
    win.bridge.set_selection((0, 2), [(0, 2, MAX_ROWS - 1, 3)])
    dlg_cols = win.open_format_cells_dialog("border")
    qapp.processEvents()
    dlg_cols.preset_outline_btn.click()
    dlg_cols.inside_h_btn.click()
    dlg_cols.inside_v_btn.click()
    dlg_cols.ok_btn.click()
    qapp.processEvents()
    assert dlg_cols.result() == dlg_cols.DialogCode.Accepted
    assert len(win.bridge.get_axis_styles()[1]) == 0
    for r, c in ((0, 2), (1, 2), (1, 3), (MAX_ROWS - 1, 3)):
        b = win.bridge.get_cell_style(r, c)["borders"]
        assert b["top"]["line_style"] != "none"
        assert b["bottom"]["line_style"] != "none"
        assert b["left"]["line_style"] != "none"
        assert b["right"]["line_style"] != "none"
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    # 2c. 70 full rows (10..79) Inside H + Inside V + Outline
    win.bridge.set_selection((10, 0), [(10, 0, 79, MAX_COLS - 1)])
    dlg_rows = win.open_format_cells_dialog("border")
    qapp.processEvents()
    dlg_rows.preset_outline_btn.click()
    dlg_rows.inside_h_btn.click()
    dlg_rows.inside_v_btn.click()
    dlg_rows.ok_btn.click()
    qapp.processEvents()
    assert dlg_rows.result() == dlg_rows.DialogCode.Accepted
    _, rows_after, cols_after = win.bridge.get_axis_styles()
    assert len(rows_after) == 70
    assert len(cols_after) == 0
    assert win.bridge.get_cell_style(10, 0)["borders"]["top"]["line_style"] != "none"
    assert win.bridge.get_cell_style(10, 0)["borders"]["left"]["line_style"] != "none"
    assert win.bridge.get_cell_style(11, 1)["borders"]["left"]["line_style"] != "none"
    assert win.bridge.get_cell_style(79, MAX_COLS - 1)["borders"]["right"]["line_style"] != "none"
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()

    # Minor 1: Off-quadrant merged anchor with #DIV/0! renders cleanly via iter_styled_cells
    win.bridge.set_cell_input(0, 0, "=1/0")
    win.bridge.merge_cells(0, 0, 0, 2)
    win.bridge.set_freeze_panes(0, 1)
    win.grid_canvas.scroll_to(0, 2)
    qapp.processEvents()
    assert win.bridge.iter_styled_cells(0, 0, 0, 0)[0][2] == "#DIV/0!"
    assert win.bridge.iter_styled_cells(0, 0, 0, 0)[0][6] == "error"
    off_pix = win.grid_canvas.grab()
    assert not off_pix.isNull()
    win.bridge.set_freeze_panes(0, 0)
    win.bridge.unmerge_cells(0, 0, 0, 2)
    win.bridge.set_cell_input(0, 0, "")
    win.grid_canvas.scroll_to(0, 0)
    qapp.processEvents()

    # Minor 2: Format Painter onto column header, row header, and corner + multi-col AutoFit 1-step undo
    win.bridge.apply_style_range(
        0, 0, 0, 0, {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": 0xC6E0B4}}
    )
    win.grid_canvas.jump_to_a1("A1")
    win.ribbon.command_button("home.format_painter").click()
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "single"

    d_rect = win.grid_canvas._cell_rect(0, 3)
    assert d_rect is not None
    col_hdr_pt = QPoint(d_rect.center().x(), max(2, win.grid_canvas._col_header_height() // 2))
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, col_hdr_pt)
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "off"
    assert win.bridge.get_cell_style(0, 3)["font"]["bold"] is True
    assert win.bridge.get_cell_style(250, 3)["fill"]["fg_rgb"] == 0xC6E0B4
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_style(250, 3)["font"]["bold"] is False

    # Row header Format Painter
    win.grid_canvas.jump_to_a1("A1")
    win.ribbon.command_button("home.format_painter").click()
    r5_rect = win.grid_canvas._cell_rect(4, 0)
    assert r5_rect is not None
    row_hdr_pt = QPoint(max(2, win.grid_canvas._row_header_width() // 2), r5_rect.center().y())
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, row_hdr_pt)
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "off"
    assert win.bridge.get_cell_style(4, 20)["fill"]["fg_rgb"] == 0xC6E0B4
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_style(4, 20)["fill"]["fg_rgb"] is None

    # Corner Format Painter
    win.grid_canvas.jump_to_a1("A1")
    win.ribbon.command_button("home.format_painter").click()
    corner_pt = QPoint(
        max(2, win.grid_canvas._row_header_width() // 2),
        max(2, win.grid_canvas._col_header_height() // 2),
    )
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, corner_pt)
    qapp.processEvents()
    assert win.grid_canvas.format_painter_mode() == "off"
    assert win.bridge.get_cell_style(100, 100)["fill"]["fg_rgb"] == 0xC6E0B4
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_style(100, 100)["fill"]["fg_rgb"] is None

    # Multi-column AutoFit reverts in 1 Ctrl+Z
    w_b0 = win.bridge.get_col_width(1)
    w_c0 = win.bridge.get_col_width(2)
    win.bridge.set_cell_input(0, 1, "Long Column B AutoFit Content String")
    win.bridge.set_cell_input(0, 2, "Long Column C AutoFit Content String")
    win.grid_canvas.jump_to_a1("B1:C1")
    win.grid_canvas.autofit_selected_cols()
    qapp.processEvents()
    assert win.bridge.get_col_width(1) > w_b0
    assert win.bridge.get_col_width(2) > w_c0
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_col_width(1) == pytest.approx(w_b0)
    assert win.bridge.get_col_width(2) == pytest.approx(w_c0)

    # Minor 3: FormatCellsDialog catches >1M cell range ValueError cleanly on status_label
    win.bridge.set_selection((0, 0), [(0, 0, 1000, 1000)])
    dlg_err = win.open_format_cells_dialog("font")
    qapp.processEvents()
    dlg_err.italic_chk.setChecked(True)
    dlg_err.ok_btn.click()
    qapp.processEvents()
    assert dlg_err.isVisible() is True
    assert dlg_err.result() == 0
    assert "1,000,000" in dlg_err.status_label.text()
    dlg_err.reject()

    # FindReplaceDialog comments search + qat.save Backstage + Phase 3+ fallback text
    win.bridge.set_comment(0, 0, "Audit note on header")
    find_dlg = win.open_find_replace_dialog("find")
    qapp.processEvents()
    comments_idx = find_dlg.look_in_combo.findData("comments")
    assert comments_idx >= 0
    find_dlg.look_in_combo.setCurrentIndex(comments_idx)
    find_dlg.find_input.setText("note")
    find_dlg.find_next_btn.click()
    qapp.processEvents()
    assert "found at" in find_dlg.status_label.text().lower()
    find_dlg.set_mode("replace")
    find_dlg.look_in_combo.setCurrentIndex(comments_idx)
    find_dlg.replace_input.setText("updated")
    find_dlg.replace_btn.click()
    qapp.processEvents()
    assert "not supported" in find_dlg.status_label.text().lower()
    find_dlg.close()

    win.ribbon.qat_button("qat.save").click()
    qapp.processEvents()
    assert win.is_backstage_open() is True
    assert win.backstage.current_section() == "Save"
    win.close_backstage()
    qapp.processEvents()

    win.execute_command("unimplemented.action")
    assert "Phase 3" in win.status_bar.notice_text()
    assert "Phase 2" not in win.status_bar.notice_text()

    win.close()
    assert qt_warnings == []
