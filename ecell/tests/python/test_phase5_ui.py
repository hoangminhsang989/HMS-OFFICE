from __future__ import annotations

import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import QEvent, QPoint, QPointF, Qt, qInstallMessageHandler
from PySide6.QtGui import QMouseEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox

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


def test_phase5_ribbon_commands_icons_and_shortcuts(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    expected_cmds = [
        "insert.table",
        "home.cond_format",
        "data.sort_asc",
        "data.sort_desc",
        "data.sort_dialog",
        "data.filter",
        "data.filter_clear",
        "data.filter_reapply",
        "data.text_to_columns",
        "data.flash_fill",
        "data.remove_duplicates",
        "data.data_validation",
        "data.circle_invalid",
        "data.goal_seek",
        "data.group",
        "data.ungroup",
        "data.subtotal",
    ]
    for cid in expected_cmds:
        btn = win.ribbon.command_button(cid)
        assert btn is not None, f"Missing Phase 5 ribbon button: {cid}"
        assert not btn.icon().isNull(), f"Null icon on {cid}"

    # Contextual Table Design tab hidden until cursor enters a table
    assert win.ribbon.is_contextual_tab_visible("TabTableDesign") is False

    # Ctrl+T opens CreateTableDialog
    win.bridge.set_range_inputs(
        [(0, 0, "Item"), (0, 1, "Qty"), (1, 0, "Pen"), (1, 1, "10"), (2, 0, "Book"), (2, 1, "20")]
    )
    win.grid_canvas.jump_to_a1("A1:B3")
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_T, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    dlg = win.create_table_dialog()
    assert dlg is not None and dlg.isVisible()
    dlg.accept()
    qapp.processEvents()

    tables = win.bridge.list_tables()
    assert len(tables) == 1
    assert win.ribbon.is_contextual_tab_visible("TabTableDesign") is True

    # Toggle Total Row via Table Design ribbon button
    tot_btn = win.ribbon.command_button("table.total_row")
    assert tot_btn is not None
    tot_btn.click()
    qapp.processEvents()
    assert win.bridge.list_tables()[0]["show_totals"] is True

    # Ctrl+Shift+L toggles AutoFilter off/on
    win.grid_canvas.jump_to_a1("E1")
    win.bridge.set_range_inputs([(0, 4, "K"), (1, 4, "1"), (2, 4, "2")])
    win.grid_canvas.jump_to_a1("E1:E3")
    QTest.keyClick(
        win.grid_canvas,
        Qt.Key.Key_L,
        Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier,
    )
    qapp.processEvents()
    assert win.bridge.get_auto_filter_info() is not None

    win.close()
    assert qt_warnings == []


def test_phase5_dialogs_autofilter_sort_cf_dv_and_data_tools(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    win.bridge.set_range_inputs(
        [
            (0, 0, "Dept"), (0, 1, "Score"),
            (1, 0, "Eng"), (1, 1, "10"),
            (2, 0, "Sales"), (2, 1, "50"),
            (3, 0, "Eng"), (3, 1, "30"),
        ]
    )
    win.grid_canvas.jump_to_a1("A1:B4")
    win.bridge.toggle_auto_filter(0, 0, 3, 1)
    qapp.processEvents()

    # Click AutoFilter dropdown button on A1 -> AutoFilterPopup opens & filters to "Eng"
    popup = win.grid_canvas.open_auto_filter_popup(0, 0)
    assert popup is not None and popup.isVisible()
    popup.set_checked_values(["Eng"], include_blank=False)
    popup.apply_filter()
    qapp.processEvents()
    assert win.bridge.is_row_filter_hidden(2) is True
    assert win.bridge.is_row_filter_hidden(1) is False
    popup.close()

    # Clear filter
    win.ribbon.command_button("data.filter_clear").click()
    qapp.processEvents()
    assert win.bridge.is_row_filter_hidden(2) is False

    # Custom SortDialog
    sort_dlg = win.open_sort_dialog()
    assert sort_dlg is not None and sort_dlg.isVisible()
    sort_dlg.set_levels([{"col_offset": 1, "order": "descending"}])
    sort_dlg.accept()
    qapp.processEvents()
    assert win.bridge.get_cell_value(1, 1) == 50.0

    # ConditionalFormattingDialog
    win.grid_canvas.jump_to_a1("B2:B4")
    cf_dlg = win.open_conditional_formatting_dialog()
    assert cf_dlg is not None and cf_dlg.isVisible()
    cf_dlg.add_quick_rule("cell_is", operator="greater_than", formula1="20", fill_rgb=0xFFC7CE)
    cf_dlg.accept()
    qapp.processEvents()
    assert len(win.bridge.list_cf_rules()) == 1

    # DataValidationDialog + in-cell dropdown + Input Message + Stop alert + Circle Invalid
    win.grid_canvas.jump_to_a1("C2:C4")
    dv_dlg = win.open_data_validation_dialog()
    assert dv_dlg is not None and dv_dlg.isVisible()
    dv_dlg.configure_rule(
        dv_type="list",
        formula1="Yes,No",
        show_dropdown=True,
        input_title="Hint",
        input_message="Select Yes or No",
        alert_style="stop",
        error_title="Bad",
        error_message="Must be Yes or No",
    )
    dv_dlg.accept()
    qapp.processEvents()
    win.grid_canvas.jump_to_a1("C2")
    qapp.processEvents()
    assert win.grid_canvas.active_input_message() == ("Hint", "Select Yes or No")
    assert win.grid_canvas.has_active_dv_dropdown() is True

    # Attempting invalid commit on Stop alert must NOT write invalid value and must not block
    win.grid_canvas.commit_edit("Maybe")
    qapp.processEvents()
    assert win.bridge.get_cell_raw(1, 2) == ""
    assert win.grid_canvas.last_validation_alert() is not None
    if win.grid_canvas.active_validation_alert_box() is not None:
        win.grid_canvas.active_validation_alert_box().close()

    # Select from dropdown picker
    win.grid_canvas.apply_dv_dropdown_choice("Yes")
    qapp.processEvents()
    assert win.bridge.get_cell_display(1, 2) == "Yes"

    # Toggle Circle Invalid Data
    win.bridge.set_cell_input(2, 2, "InvalidItem")
    win.ribbon.command_button("data.circle_invalid").click()
    qapp.processEvents()
    assert win.bridge.circle_invalid_data is True
    assert (2, 2) in win.grid_canvas.visible_invalid_cells()

    # Goal Seek & Remove Duplicates & Subtotal dialogs instantiate & execute cleanly
    win.bridge.set_cell_input(0, 4, "2")
    win.bridge.set_cell_input(0, 5, "=E1*4-20")
    gs_dlg = win.open_goal_seek_dialog()
    gs_dlg.set_inputs("F1", 0.0, "E1")
    gs_dlg.run_goal_seek()
    qapp.processEvents()
    assert abs(win.bridge.get_cell_value(0, 4) - 5.0) < 1e-6
    gs_dlg.close()

    # Outline margin & fold button click
    win.grid_canvas.jump_to_a1("A2:B3")
    win.ribbon.command_button("data.group").click()
    qapp.processEvents()
    assert win.bridge.get_outline_info()["max_row_level"] == 1
    assert win.grid_canvas.outline_row_margin_width() > 0

    # Paint CF DataBar / ColorScale / IconSet + Table + RemoveDuplicatesDialog + SubtotalDialog + Outline collapse
    win.grid_canvas.jump_to_a1("B2:B4")
    cf_dlg2 = win.open_conditional_formatting_dialog()
    cf_dlg2.add_quick_rule("data_bar", fill_rgb=0x638EC6)
    cf_dlg2.add_quick_rule("color_scale")
    cf_dlg2.add_quick_rule("icon_set", icon_set="3Arrows")
    cf_dlg2.accept()
    qapp.processEvents()

    win.bridge.set_range_inputs(
        [
            (5, 0, "Grp"), (5, 1, "Val"),
            (6, 0, "A"), (6, 1, "10"),
            (7, 0, "A"), (7, 1, "10"),
            (8, 0, "B"), (8, 1, "20"),
        ]
    )
    win.grid_canvas.jump_to_a1("A6:B9")
    rd_dlg = win.open_remove_duplicates_dialog()
    assert rd_dlg is not None and rd_dlg.isVisible()
    rd_dlg.accept()
    qapp.processEvents()
    assert rd_dlg.last_result == {"removed_count": 1, "remaining_count": 2}

    win.grid_canvas.jump_to_a1("A6:B8")
    sub_dlg = win.open_subtotal_dialog()
    assert sub_dlg is not None and sub_dlg.isVisible()
    sub_dlg.accept()
    qapp.processEvents()
    assert sub_dlg.last_result is not None and sub_dlg.last_result["groups_inserted"] == 2

    # Paint GridCanvas directly to verify 0 exceptions / Qt warnings on CF DataBar/ColorScale/IconSet + Table + DV + Outline
    win.grid_canvas.repaint()
    qapp.processEvents()

    win.close()
    assert qt_warnings == []


def test_task4_review_ui_regressions(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    # Finding 2: AutoFilterPopup date_tree + date_groups serialization + active_rule hydration
    win.bridge.set_range_inputs(
        [
            (0, 0, "OrderDate"),
            (0, 1, "Score"),
            (1, 0, "45672"),  # 2025-01-15
            (1, 1, "10"),
            (2, 0, "46073"),  # 2026-02-20
            (2, 1, "50"),
            (3, 0, "46080"),  # 2026-02-27
            (3, 1, "30"),
        ]
    )
    win.bridge.apply_style_range(1, 0, 3, 0, {"num_format": "yyyy-mm-dd"})
    win.bridge.toggle_auto_filter(0, 0, 3, 1)
    qapp.processEvents()

    popup_date = win.grid_canvas.open_auto_filter_popup(0, 0)
    assert popup_date is not None
    # date_tree must populate Year -> Month -> Day items with real month names (no duplicate flat values)
    assert len(popup_date._year_items) == 2
    assert popup_date._value_items == {}
    first_year = popup_date._year_items[0]
    first_month = first_year.child(0)
    assert first_month.text(0) == "January"
    # Uncheck 2025 and apply -> date_groups keeps only 2026 -> row 1 hidden!
    first_year.setCheckState(0, Qt.CheckState.Unchecked)
    popup_date.apply_filter()
    qapp.processEvents()
    assert win.bridge.is_row_filter_hidden(1) is True
    assert win.bridge.is_row_filter_hidden(2) is False
    popup_date.close()

    # Custom & Top10 hydration when re-opening AutoFilterPopup
    win.bridge.apply_column_filter(
        1, {"type": "custom", "criteria": [{"op": "greater_than", "val": "20"}], "and_mode": True}
    )
    popup_custom = win.grid_canvas.open_auto_filter_popup(0, 1)
    assert popup_custom is not None
    assert popup_custom.mode_combo.currentData() == "custom"
    assert popup_custom.custom_op.currentData() == "greater_than"
    assert popup_custom.custom_val.text() == "20"
    popup_custom.close()

    win.bridge.apply_column_filter(
        1, {"type": "top10", "top": True, "percent": True, "val": 25.0}
    )
    popup_top10 = win.grid_canvas.open_auto_filter_popup(0, 1)
    assert popup_top10 is not None
    assert popup_top10.mode_combo.currentData() == "top10"
    assert popup_top10.top10_percent.isChecked() is True
    assert popup_top10.top10_count.value() == 25
    popup_top10.close()
    win.bridge.clear_auto_filter()

    # Finding 3 & Finding 6: Exact dv_dropdown center click + FormulaBar invalid commit revert
    win.bridge.set_validation(
        "C1:C3",
        {
            "dv_type": "list",
            "show_dropdown": True,
            "formula1": "\"Red,Blue\"",
            "alert_style": "stop",
            "error_title": "Bad",
            "error_message": "Only Red or Blue",
        },
    )
    win.grid_canvas.jump_to_a1("C1")
    qapp.processEvents()
    btn_rect = win.grid_canvas.dv_dropdown_button_rect()
    assert btn_rect is not None
    btn_center = QPoint(round(btn_rect.center().x()), round(btn_rect.center().y()))
    assert win.grid_canvas._hit_test(btn_rect.center())[0] == "dv_dropdown"
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, btn_center)
    qapp.processEvents()
    assert win.grid_canvas._dv_dropdown_menu is not None
    win.grid_canvas._dv_dropdown_menu.close()

    # Valid edit then rejected FormulaBar commit must revert fx_input back to "Red"
    win.grid_canvas.commit_edit("Red")
    qapp.processEvents()
    assert win.formula_bar.fx_input.toPlainText() == "Red"
    win.formula_bar.fx_input.setPlainText("InvalidColor")
    win.formula_bar._on_commit_clicked()
    qapp.processEvents()
    if win.grid_canvas.active_validation_alert_box() is not None:
        win.grid_canvas.active_validation_alert_box().close()
    assert win.bridge.get_cell_display(0, 2) == "Red"
    assert win.formula_bar.fx_input.toPlainText() == "Red"

    # Finding 4 & Finding 7: Hidden column skip + col outline gutter + row outline non-summary click guard
    win.bridge.set_col_hidden(4, True)  # Col E hidden
    vis_col_indices = [c for c, _, _ in win.grid_canvas._visible_cols()]
    assert 4 not in vis_col_indices
    win.bridge.set_col_hidden(4, False)

    win.bridge.group_rows(5, 6)  # Summary row is row 7 (index 7)
    win.bridge.group_cols(3, 4)  # Summary col is col 5 (index 5)
    qapp.processEvents()
    assert win.grid_canvas.outline_row_margin_width() > 0
    assert win.grid_canvas.outline_col_margin_height() > 0
    # Detail row 5 in gutter has NO fold button -> hit test is NOT outline_fold and does NOT toggle
    assert win.grid_canvas.row_outline_fold_button_rect(5) is None
    assert win.grid_canvas._hit_test(QPoint(5, round(win.grid_canvas._cell_rect(5, 0).center().y())))[0] != "outline_fold"
    # Summary row 7 fold button center toggles row group collapse!
    rfold_rect = win.grid_canvas.row_outline_fold_button_rect(7)
    assert rfold_rect is not None
    QTest.mouseClick(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        QPoint(round(rfold_rect.center().x()), round(rfold_rect.center().y())),
    )
    qapp.processEvents()
    assert win.bridge.is_row_hidden(5) is True
    # Summary col 5 fold button center toggles col group collapse!
    cfold_rect = win.grid_canvas.col_outline_fold_button_rect(5)
    assert cfold_rect is not None
    QTest.mouseClick(
        win.grid_canvas,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        QPoint(round(cfold_rect.center().x()), round(cfold_rect.center().y())),
    )
    qapp.processEvents()
    assert win.bridge.is_col_hidden(3) is True

    # Finding 9 & Finding 12: CF dialog error guard + Blanks/Errors options + dxf borders paint cleanly
    cf_dlg = win.open_conditional_formatting_dialog()
    cf_dlg.fill_edit.setText("ZZZZZZ")
    cf_dlg._on_add_clicked()  # Must not raise!
    assert cf_dlg.error_lbl.isVisible()
    cf_dlg.fill_edit.setText("DDEBF7")
    created_err = cf_dlg.add_quick_rule("blanks_errors", operator="no_errors")
    assert created_err["kind"] == "errors" and created_err["invert"] is True
    cf_dlg.accept()
    win.bridge.add_cf_rule(
        "A1:B2",
        {
            "kind": "expression",
            "formula": "=TRUE",
            "dxf": {"borders": {"bottom": {"line_style": "continuous", "weight": "medium", "color_rgb": "#1F4E79"}}},
        },
    )
    # Minor #4: DXF border edge with color_rgb only (line_style=None) must NOT draw a SolidLine!
    from PySide6.QtCore import QPointF
    from PySide6.QtGui import QImage, QPainter
    img = QImage(32, 32, QImage.Format.Format_ARGB32_Premultiplied)
    img.fill(Qt.GlobalColor.white)
    p = QPainter(img)
    win.grid_canvas._paint_edge_line(
        p,
        QPointF(0.0, 16.0),
        QPointF(32.0, 16.0),
        {"line_style": None, "weight": "thin", "color_rgb": 0xFF0000},
    )
    p.end()
    assert img.pixelColor(16, 16).red() == 255 and img.pixelColor(16, 16).green() == 255 and img.pixelColor(16, 16).blue() == 255

    # Finding 10: Table rename & 1x1 resize prompt dialogs work undoably
    win.bridge.create_table(10, 0, 12, 1, name="InitTbl", has_headers=True)
    win.grid_canvas.jump_to_a1("A11")
    qapp.processEvents()
    ren_dlg = win._cmd_table_rename()
    assert ren_dlg is not None and ren_dlg.isVisible()
    ren_dlg.setTextValue("RenamedTbl")
    ren_dlg.accept()
    qapp.processEvents()
    assert any(t["name"] == "RenamedTbl" for t in win.bridge.list_tables())

    res_dlg = win._cmd_table_resize()
    assert res_dlg is not None and res_dlg.isVisible()
    res_dlg.setTextValue("A11:C13")
    res_dlg.accept()
    qapp.processEvents()
    renamed_tbl = [t for t in win.bridge.list_tables() if t["name"] == "RenamedTbl"][0]
    assert renamed_tbl["range"] == (10, 0, 12, 2)

    win.grid_canvas.repaint()
    qapp.processEvents()
    win.close()
    assert qt_warnings == []


def test_phase5_final_review_ui_seams(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    # 1. AutoFilterPopup Color Filter mode (placeholder + fill & font apply + active_rule hydration)
    win.bridge.set_range_inputs(
        [
            (0, 0, "Tag"), (0, 1, "Note"),
            (1, 0, "R1"), (1, 1, "plain1"),
            (2, 0, "R2"), (2, 1, "plain2"),
            (3, 0, "R3"), (3, 1, "plain3"),
        ]
    )
    win.bridge.apply_style_range(1, 0, 1, 0, {"fill": {"pattern": "solid", "fg_rgb": 0xFFEB9C}})
    win.bridge.apply_style_range(3, 0, 3, 0, {"fill": {"pattern": "solid", "fg_rgb": 0xFFEB9C}})
    win.bridge.apply_style_range(2, 0, 2, 0, {"font": {"color_rgb": 0x9C0006}})
    win.bridge.toggle_auto_filter(0, 0, 3, 1)
    qapp.processEvents()

    # Column 1 has no fill or font colors -> graceful placeholder & disabled combo
    popup_empty_clr = win.grid_canvas.open_auto_filter_popup(0, 1)
    assert popup_empty_clr is not None
    c_mode_idx = popup_empty_clr.mode_combo.findData("color")
    assert c_mode_idx >= 0
    popup_empty_clr.mode_combo.setCurrentIndex(c_mode_idx)
    assert popup_empty_clr.color_panel.isVisible()
    assert popup_empty_clr.color_combo.isEnabled() is False
    assert popup_empty_clr.color_combo.currentData() is None
    popup_empty_clr.apply_filter()  # Must not crash or throw
    qapp.processEvents()

    # Column 0 has Fill #FFEB9C and Font #9C0006
    popup_clr = win.grid_canvas.open_auto_filter_popup(0, 0)
    assert popup_clr is not None
    fill_idx = popup_clr.find_color_index("fill", 0xFFEB9C)
    font_idx = popup_clr.find_color_index("font", 0x9C0006)
    assert fill_idx >= 0 and font_idx >= 0
    assert popup_clr.color_combo.itemData(fill_idx) == ("fill", 0xFFEB9C)
    assert popup_clr.color_combo.itemData(font_idx) == ("font", 0x9C0006)
    popup_clr.mode_combo.setCurrentIndex(popup_clr.mode_combo.findData("color"))
    popup_clr.color_combo.setCurrentIndex(fill_idx)
    popup_clr.apply_filter()
    qapp.processEvents()
    assert win.bridge.is_row_filter_hidden(2) is True
    assert win.bridge.is_row_filter_hidden(1) is False
    assert win.bridge.is_row_filter_hidden(3) is False

    # Re-open hydrates ("fill", 0xFFEB9C) without duplicating combo items, then switch to ("font", 0x9C0006)
    popup_clr2 = win.grid_canvas.open_auto_filter_popup(0, 0)
    assert popup_clr2 is not None
    assert popup_clr2.color_combo.count() == 2
    assert popup_clr2.mode_combo.currentData() == "color"
    assert popup_clr2.color_combo.currentData() == ("fill", 0xFFEB9C)
    popup_clr2.color_combo.setCurrentIndex(popup_clr2.find_color_index("font", 0x9C0006))
    popup_clr2.apply_filter()
    qapp.processEvents()
    assert win.bridge.is_row_filter_hidden(1) is True
    assert win.bridge.is_row_filter_hidden(2) is False
    assert win.bridge.is_row_filter_hidden(3) is True

    popup_clr3 = win.grid_canvas.open_auto_filter_popup(0, 0)
    assert popup_clr3 is not None
    assert popup_clr3.mode_combo.currentData() == "color"
    assert popup_clr3.color_combo.currentData() == ("font", 0x9C0006)
    popup_clr3.close()
    win.bridge.clear_auto_filter()

    # 2. ConditionalFormattingDialog Edit Rule (dxf_id=None, dxf dict, formula1/formula2, stop_if_true, id/priority preserved)
    win.grid_canvas.jump_to_a1("B2:B4")
    cf_dlg = win.open_conditional_formatting_dialog()
    r1 = cf_dlg.add_quick_rule("cell_is", operator="greater_than", formula1="5", fill_rgb=None, font_rgb=None)
    assert r1["dxf_id"] is None
    r2 = cf_dlg.add_quick_rule(
        "cell_is",
        operator="between",
        formula1="10",
        formula2="30",
        fill_rgb=0xFFC7CE,
        font_rgb=0x9C0006,
        stop_if_true=False,
    )
    assert len(win.bridge.list_cf_rules()) == 2

    # Edit rule with dxf_id=None via "Edit Selected Rule" button
    cf_dlg.rules_table.selectRow(0)
    cf_dlg.edit_rule_btn.click()
    qapp.processEvents()
    assert cf_dlg.fill_edit.text() == "" and cf_dlg.font_edit.text() == ""
    cf_dlg.formula1_edit.setText("8")
    cf_dlg.add_rule_btn.click()
    qapp.processEvents()
    rules_after_1 = win.bridge.list_cf_rules()
    assert len(rules_after_1) == 2
    assert rules_after_1[0]["id"] == r1["id"]
    assert rules_after_1[0]["priority"] == r1["priority"]
    assert rules_after_1[0]["formula1"] == "8"
    assert rules_after_1[0]["dxf_id"] is None

    # Double-click second rule -> loads between/formula1/formula2/fill/font -> save updates without duplicating
    cf_dlg.rules_table.cellDoubleClicked.emit(1, 0)
    qapp.processEvents()
    assert cf_dlg.op_combo.currentData() == "between"
    assert cf_dlg.formula1_edit.text() == "10"
    assert cf_dlg.formula2_edit.text() == "30"
    assert cf_dlg.fill_edit.text() == "FFC7CE"
    assert cf_dlg.font_edit.text() == "9C0006"
    cf_dlg.formula1_edit.setText("15")
    cf_dlg.formula2_edit.setText("35")
    cf_dlg.stop_chk.setChecked(True)
    cf_dlg.add_rule_btn.click()
    qapp.processEvents()
    rules_after_2 = win.bridge.list_cf_rules()
    assert len(rules_after_2) == 2
    assert rules_after_2[1]["id"] == r2["id"]
    assert rules_after_2[1]["priority"] == r2["priority"]
    assert rules_after_2[1]["formula1"] == "15"
    assert rules_after_2[1]["formula2"] == "35"
    assert rules_after_2[1]["stop_if_true"] is True

    # Programmatic update_selected_rule on selected row
    cf_dlg.rules_table.selectRow(1)
    updated_prog = cf_dlg.update_selected_rule(formula1="20", stop_if_true=False)
    assert updated_prog["id"] == r2["id"]
    assert updated_prog["priority"] == r2["priority"]
    assert updated_prog["formula1"] == "20"
    assert updated_prog["stop_if_true"] is False
    assert len(win.bridge.list_cf_rules()) == 2
    cf_dlg.accept()

    # 3. 1x1 CurrentRegion auto-expansion in SortDialog, RemoveDuplicatesDialog, and SubtotalDialog
    #    even when an unrelated sheet AutoFilter exists at A1:B4!
    win.bridge.set_range_inputs(
        [
            (4, 4, "Grp"), (4, 5, "Amt"),
            (5, 4, "B"), (5, 5, "20"),
            (6, 4, "A"), (6, 5, "10"),
            (7, 4, "A"), (7, 5, "10"),
        ]
    )
    assert win.bridge.detect_current_region(5, 5) == (4, 4, 7, 5)
    win.grid_canvas.jump_to_a1("F6")
    qapp.processEvents()

    sort_dlg = win.open_sort_dialog()
    assert sort_dlg._range == (4, 4, 7, 5)
    sort_dlg.set_levels([{"col_offset": 0, "order": "ascending"}])
    sort_dlg.accept()
    qapp.processEvents()
    assert win.bridge.get_cell_display(5, 4) == "A"
    assert win.bridge.get_cell_value(5, 5) == 10.0

    win.grid_canvas.jump_to_a1("F6")
    rd_dlg = win.open_remove_duplicates_dialog()
    assert rd_dlg._range == (4, 4, 7, 5)
    rd_dlg.accept()
    qapp.processEvents()
    assert rd_dlg.last_result == {"removed_count": 1, "remaining_count": 2}

    win.grid_canvas.jump_to_a1("F6")
    sub_dlg = win.open_subtotal_dialog()
    assert sub_dlg._range == (4, 4, 6, 5)
    sub_dlg.accept()
    qapp.processEvents()
    assert sub_dlg.last_result is not None and sub_dlg.last_result["groups_inserted"] == 2

    win.close()
    assert qt_warnings == []


def test_phase5_remaining_ui_polish(qapp, qt_warnings, monkeypatch):
    win = ExcelMainWindow()
    win.resize(1280, 800)
    win.show()
    qapp.processEvents()

    # 1. Merged cell Conditional Formatting (DXF fill + data bar) & Invalid Data oval paint
    win.bridge.set_range_inputs([(0, 0, "50"), (2, 0, "80"), (2, 2, "10"), (2, 3, "90")])
    win.bridge.merge_cells(0, 0, 1, 1)  # A1:B2
    win.bridge.merge_cells(2, 0, 2, 1)  # A3:B3
    win.bridge.add_cf_rule(
        "A1:B2",
        {
            "kind": "cell_is",
            "operator": "greater_than",
            "formula1": "10",
            "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE}, "font": {"bold": True, "color_rgb": 0x9C0006}},
        },
    )
    win.bridge.add_cf_rule("A3:D3", {"kind": "data_bar", "color_rgb": 0x638EC6})
    win.bridge.set_validation("A1:B2", {"dv_type": "whole", "operator": "greater_than", "formula1": "100"})
    qapp.processEvents()

    win.grid_canvas.jump_to_a1("F10")
    qapp.processEvents()
    b2_rect = win.grid_canvas._cell_rect(1, 1)
    assert b2_rect is not None
    img_no_circle = win.grid_canvas.grab().toImage()
    b2_center_col = img_no_circle.pixelColor(b2_rect.center())
    assert b2_center_col.red() > 240 and b2_center_col.green() < 210 and b2_center_col.blue() < 215

    win.bridge.set_circle_invalid_data(True)
    qapp.processEvents()
    img_with_circle = win.grid_canvas.grab().toImage()
    edge_diff = False
    for dy in (-4, 0, 4):
        for dx in range(-5, 1):
            px = b2_rect.right() + dx
            py = b2_rect.center().y() + dy
            if img_no_circle.pixelColor(px, py) != img_with_circle.pixelColor(px, py):
                edge_diff = True
                break
        if edge_diff:
            break
    assert edge_diff is True

    # 2. _circle_invalid_data reset & missing signals on new_workbook + undo_group rollback
    circle_sig: list[bool] = []
    val_sig: list[str] = []
    ol_sig: list[str] = []
    win.bridge.circle_invalid_changed.connect(circle_sig.append)
    win.bridge.validation_changed.connect(val_sig.append)
    win.bridge.outline_changed.connect(ol_sig.append)

    with pytest.raises(RuntimeError, match="boom"):
        with win.bridge.undo_group("rollback"):
            win.bridge.set_cell_input(0, 5, "tmp")
            raise RuntimeError("boom")
    assert val_sig and ol_sig

    val_sig.clear()
    ol_sig.clear()
    win.bridge.new_workbook()
    qapp.processEvents()
    assert win.bridge.circle_invalid_data is False
    assert circle_sig[-1] is False
    assert val_sig == ["Sheet1"]
    assert ol_sig == ["Sheet1"]

    # 3. Guarded mutating Qt slots in ExcelMainWindow & ConditionalFormattingDialog
    win.bridge.set_range_inputs([(0, 0, "A"), (0, 1, "B"), (1, 0, "1"), (1, 1, "2"), (2, 0, "3"), (2, 1, "4")])
    win.bridge.create_table(0, 0, 2, 1, name="GuardTbl")
    win.bridge.set_range_inputs([(0, 3, "C"), (0, 4, "D"), (1, 3, "5"), (1, 4, "6")])
    win.bridge.create_table(0, 3, 1, 4, name="GuardTbl2")
    win.bridge.set_selection((0, 0), [(0, 0, 2, 3)])
    win._cmd_table_resize()
    assert "Resize Table failed:" in win.status_bar.notice_label.text()

    win.bridge.set_selection((0, 0), [(0, 0, 1, 1)])
    win._cmd_table_resize()
    assert "Resized GuardTbl" in win.status_bar.notice_label.text()

    win.bridge.set_selection((5, 0), [(5, 0, 6, 0)])
    with monkeypatch.context() as mp:
        mp.setattr(win.bridge, "group_rows", lambda *_a, **_kw: (_ for _ in ()).throw(ValueError("outline boom")))
        win._cmd_outline_group()
        assert "Group outline failed:" in win.status_bar.notice_label.text()

    win.bridge.new_workbook()
    win.bridge.add_cf_rule("A1:A3", {"kind": "cell_is", "operator": "greater_than", "formula1": "5"})
    win.bridge.add_cf_rule("A1:A3", {"kind": "cell_is", "operator": "less_than", "formula1": "2"})
    cf_dlg = win.open_conditional_formatting_dialog()
    cf_dlg.rules_table.selectRow(0)
    monkeypatch.setattr(win.bridge, "reorder_cf_rules", lambda *_a, **_kw: (_ for _ in ()).throw(ValueError("reorder boom")))
    cf_dlg._reorder_selected(1)
    assert not cf_dlg.error_lbl.isHidden() and "reorder boom" in cf_dlg.error_lbl.text()
    monkeypatch.setattr(win.bridge, "delete_cf_rule", lambda *_a, **_kw: (_ for _ in ()).throw(ValueError("delete boom")))
    cf_dlg._delete_selected()
    assert not cf_dlg.error_lbl.isHidden() and "delete boom" in cf_dlg.error_lbl.text()
    monkeypatch.setattr(win.bridge, "clear_cf_rules", lambda *_a, **_kw: (_ for _ in ()).throw(ValueError("clear boom")))
    cf_dlg._clear_selection()
    assert not cf_dlg.error_lbl.isHidden() and "clear boom" in cf_dlg.error_lbl.text()
    cf_dlg.reject()

    # 4. >50,000 hidden rows jump in GridCanvas._pane_geometry + #185ABD row header scope + outline_col_fold cursor
    win.bridge.new_workbook()
    win.bridge.set_range_inputs([(0, 0, "Hdr"), (1, 0, "Keep"), (2, 0, "Hide"), (6, 0, "After")])
    win.bridge.toggle_auto_filter(0, 0, 2, 0)
    win.bridge.apply_column_filter(0, {"type": "values", "values": ["Keep"], "include_blank": False})
    assert win.grid_canvas._active_filtered_row_ranges() == [(1, 2)]

    win.bridge.clear_auto_filter()
    win.bridge.group_rows(2, 60_005)
    win.bridge.toggle_row_outline_group(60_006, True)
    vis_rows = [r for r, _, _ in win.grid_canvas._visible_rows()]
    assert vis_rows[:3] == [0, 1, 60_006]

    win.bridge.group_cols(1, 2)
    qapp.processEvents()
    cfold_rect = win.grid_canvas.col_outline_fold_button_rect(3)
    assert cfold_rect is not None
    ev = QMouseEvent(
        QEvent.Type.MouseMove,
        QPointF(cfold_rect.center()),
        QPointF(win.grid_canvas.mapToGlobal(cfold_rect.center().toPoint())),
        Qt.MouseButton.NoButton,
        Qt.MouseButton.NoButton,
        Qt.KeyboardModifier.NoModifier,
    )
    win.grid_canvas.mouseMoveEvent(ev)
    assert win.grid_canvas.cursor().shape() == Qt.CursorShape.PointingHandCursor

    # 5. AutoFilterPopup parent Month/Year tri-state & (Select All) sync
    win.bridge.new_workbook()
    win.bridge.set_range_inputs([(0, 0, "Date"), (1, 0, "46037"), (2, 0, "46073")])  # 2026-01-15, 2026-02-20
    win.bridge.apply_style_range(1, 0, 2, 0, {"num_format": "yyyy-mm-dd"})
    win.bridge.toggle_auto_filter(0, 0, 2, 0)
    popup_dt = win.grid_canvas.open_auto_filter_popup(0, 0)
    assert popup_dt is not None and len(popup_dt._year_items) == 1
    y_item = popup_dt._year_items[0]
    m_jan = y_item.child(0)
    d_day = m_jan.child(0)
    d_day.setCheckState(0, Qt.CheckState.Unchecked)
    assert m_jan.checkState(0) == Qt.CheckState.Unchecked
    assert y_item.checkState(0) == Qt.CheckState.PartiallyChecked
    assert popup_dt._select_all_item.checkState(0) == Qt.CheckState.PartiallyChecked
    d_day.setCheckState(0, Qt.CheckState.Checked)
    assert m_jan.checkState(0) == Qt.CheckState.Checked
    assert y_item.checkState(0) == Qt.CheckState.Checked
    assert popup_dt._select_all_item.checkState(0) == Qt.CheckState.Checked
    popup_dt.close()

    # 6. SortDialog Cell Color / Font Color target color picker wiring
    win.bridge.new_workbook()
    win.bridge.set_range_inputs([(0, 0, "Item"), (1, 0, "R1"), (2, 0, "R2"), (3, 0, "R3")])
    win.bridge.apply_style_range(1, 0, 1, 0, {"fill": {"pattern": "solid", "fg_rgb": 0xFFEB9C}})
    win.bridge.apply_style_range(2, 0, 2, 0, {"fill": {"pattern": "solid", "fg_rgb": 0xC6EFCE}})
    win.bridge.apply_style_range(3, 0, 3, 0, {"font": {"color_rgb": 0x9C0006}})
    win.grid_canvas.jump_to_a1("A1")
    sort_dlg = win.open_sort_dialog()
    assert sort_dlg is not None
    on_cb = sort_dlg.table.cellWidget(0, 1)
    clr_cb = sort_dlg.table.cellWidget(0, 3)
    assert clr_cb.isEnabled() is False and sort_dlg.table.isColumnHidden(3) is True
    on_cb.setCurrentIndex(on_cb.findData("font_color"))
    assert clr_cb.isEnabled() is True and sort_dlg.table.isColumnHidden(3) is False
    assert clr_cb.findData(0x9C0006) >= 0
    on_cb.setCurrentIndex(on_cb.findData("cell_color"))
    assert clr_cb.isEnabled() is True and sort_dlg.table.isColumnHidden(3) is False
    green_idx = clr_cb.findData(0xC6EFCE)
    assert green_idx >= 0
    clr_cb.setCurrentIndex(green_idx)
    assert sort_dlg.levels()[0]["target_rgb"] == 0xC6EFCE
    sort_dlg.accept()
    qapp.processEvents()
    assert win.bridge.get_cell_display(1, 0) == "R2"

    win.close()
    assert qt_warnings == []
