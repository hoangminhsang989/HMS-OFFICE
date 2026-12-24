from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.ui import ExcelRibbon, ExcelStatusBar, SheetTabBar
from hms_excel.ui.ribbon import resolve_app_icon_path

REPO_ROOT = Path(__file__).resolve().parents[2]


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
            # Qt 6.11 Windows offscreen QPA plugin emits these two platform notices unconditionally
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


def test_main_window_loads_ribbon_sheets_and_live_status_aggregates(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()

    assert win.windowTitle() == "Book1 - HMS-ECELL"
    assert resolve_app_icon_path(win.spec) is not None
    assert not win.windowIcon().isNull()

    assert isinstance(win.ribbon, ExcelRibbon)
    assert isinstance(win.sheet_tabs, SheetTabBar)
    assert isinstance(win.status_bar, ExcelStatusBar)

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
    assert win.ribbon.current_tab() == "Trang chủ"

    # Enter 10, 20, =A1+A2 into A1:A3 through GridCanvas/FormulaBar
    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.commit_edit("10")
    win.grid_canvas.jump_to_a1("A2")
    win.grid_canvas.commit_edit("20")
    win.grid_canvas.jump_to_a1("A3")
    win.formula_bar.fx_input.setPlainText("=A1+A2")
    QTest.keyClick(win.formula_bar.fx_input, Qt.Key.Key_Return)
    qapp.processEvents()

    assert win.bridge.get_cell_display(2, 0) == "30"

    # Select A1:A3 and check live numeric status aggregates
    win.grid_canvas.jump_to_a1("A1:A3")
    qapp.processEvents()

    agg = win.status_bar.aggregate_text()
    assert "Trung bình: 20" in agg
    assert "Số lượng: 3" in agg
    assert "Tổng: 60" in agg
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # Add Sheet2 via SheetTabBar "+" button and switch back to Sheet1
    win.sheet_tabs.add_sheet_button.click()
    qapp.processEvents()

    assert win.sheet_tabs.sheet_names() == ["Sheet1", "Sheet2"]
    assert win.sheet_tabs.active_sheet() == "Sheet2"
    assert win.bridge.active_sheet() == "Sheet2"
    assert win.status_bar.aggregate_text() == ""

    win.sheet_tabs.select_sheet("Sheet1")
    qapp.processEvents()
    assert win.sheet_tabs.active_sheet() == "Sheet1"
    assert win.bridge.get_cell_display(2, 0) == "30"
    assert "Tổng: 60" in win.status_bar.aggregate_text()

    # Clicking the already-active sheet tab must keep it checked and highlighted
    sheet1_btn = win.sheet_tabs.tab_button("Sheet1")
    assert sheet1_btn is not None
    assert sheet1_btn.isChecked() is True
    sheet1_btn.click()
    qapp.processEvents()
    assert sheet1_btn.isChecked() is True
    assert win.sheet_tabs.active_sheet() == "Sheet1"

    pix = win.grab()
    assert not pix.isNull()
    win.close()
    assert qt_warnings == []


def test_ribbon_tabs_collapse_icons_and_qat_undo_redo(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()

    tab_events: list[str] = []
    win.ribbon.tab_changed.connect(tab_events.append)

    win.ribbon.select_tab("Formulas")
    assert win.ribbon.current_tab() == "Công thức"
    assert tab_events == ["Công thức"]

    expanded_h = win.ribbon.height()
    win.ribbon.set_collapsed(True)
    qapp.processEvents()
    assert win.ribbon.is_collapsed() is True
    assert win.ribbon.height() < expanded_h

    win.ribbon.set_collapsed(False)
    qapp.processEvents()
    assert win.ribbon.is_collapsed() is False
    assert win.ribbon.height() >= expanded_h

    # QAT + Ribbon command icons & tooltips populated
    for qat_id in ("qat.save", "qat.undo", "qat.redo"):
        btn = win.ribbon.qat_button(qat_id)
        assert btn is not None
        assert not btn.icon().isNull()
        assert btn.toolTip()

    for cmd_id in ("home.paste", "home.copy", "home.autosum", "formulas.recalc_now", "view.zoom_100"):
        btn = win.ribbon.command_button(cmd_id)
        assert btn is not None
        assert not btn.icon().isNull()
        assert btn.toolTip()

    undo_btn = win.ribbon.qat_button("qat.undo")
    redo_btn = win.ribbon.qat_button("qat.redo")
    assert undo_btn is not None and redo_btn is not None
    assert not undo_btn.isEnabled()
    assert not redo_btn.isEnabled()

    win.grid_canvas.jump_to_a1("B1")
    win.grid_canvas.commit_edit("42")
    qapp.processEvents()
    assert undo_btn.isEnabled()
    assert not redo_btn.isEnabled()

    undo_btn.click()
    qapp.processEvents()
    assert win.bridge.get_cell_display(0, 1) == ""
    assert not undo_btn.isEnabled()
    assert redo_btn.isEnabled()

    redo_btn.click()
    qapp.processEvents()
    assert win.bridge.get_cell_display(0, 1) == "42"
    assert undo_btn.isEnabled()
    assert not redo_btn.isEnabled()

    win.close()
    assert qt_warnings == []


def test_status_bar_zoom_slider_bidirectional_and_edit_mode(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()

    assert win.status_bar.zoom_percent() == 100
    assert win.status_bar.zoom_label.text() == "100%"
    assert win.grid_canvas.zoom() == pytest.approx(1.0)

    win.status_bar.zoom_slider.setValue(150)
    qapp.processEvents()
    assert win.status_bar.zoom_percent() == 150
    assert win.status_bar.zoom_label.text() == "150%"
    assert win.grid_canvas.zoom() == pytest.approx(1.5)

    win.grid_canvas.set_zoom(0.75)
    qapp.processEvents()
    assert win.status_bar.zoom_percent() == 75
    assert win.status_bar.zoom_slider.value() == 75
    assert win.status_bar.zoom_label.text() == "75%"

    win.ribbon.command_button("view.zoom_100").click()
    qapp.processEvents()
    assert win.status_bar.zoom_percent() == 100
    assert win.grid_canvas.zoom() == pytest.approx(1.0)

    # Mode indicator flips to Edit during inline editing and back to Ready on cancel
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    assert win.status_bar.mode_text() == "Chỉnh sửa"

    QTest.keyClick(win.grid_canvas.editor, Qt.Key.Key_Escape)
    qapp.processEvents()
    assert win.status_bar.mode_text() == "Sẵn sàng"

    win.close()
    assert qt_warnings == []


def test_sheet_tabs_add_rename_delete_and_last_sheet_guard(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 600)
    win.show()
    qapp.processEvents()

    # Guard on deleting last remaining sheet must not crash
    assert win.sheet_tabs.delete_sheet("Sheet1") is False
    assert win.sheet_tabs.sheet_names() == ["Sheet1"]

    added = win.sheet_tabs.add_sheet()
    assert added == "Sheet2"
    assert win.sheet_tabs.sheet_names() == ["Sheet1", "Sheet2"]
    assert win.sheet_tabs.active_sheet() == "Sheet2"

    assert win.sheet_tabs.rename_sheet("Sheet2", "Revenue") is True
    assert win.sheet_tabs.sheet_names() == ["Sheet1", "Revenue"]
    assert win.sheet_tabs.active_sheet() == "Revenue"

    assert win.sheet_tabs.delete_sheet("Revenue") is True
    assert win.sheet_tabs.sheet_names() == ["Sheet1"]
    assert win.sheet_tabs.active_sheet() == "Sheet1"

    win.close()
    assert qt_warnings == []


def test_ribbon_commands_autosum_clipboard_and_phase2_notice(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(1024, 720)
    win.show()
    qapp.processEvents()

    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.commit_edit("10")
    win.grid_canvas.jump_to_a1("A2")
    win.grid_canvas.commit_edit("20")
    win.grid_canvas.jump_to_a1("A3")

    autosum_btn = win.ribbon.command_button("home.autosum")
    assert autosum_btn is not None
    autosum_btn.click()
    qapp.processEvents()

    assert win.bridge.get_cell_raw(2, 0) == "=SUM(A1:A2)"
    assert win.bridge.get_cell_display(2, 0) == "30"

    # Copy A1:A3 and paste into B1 via Ribbon commands
    win.grid_canvas.jump_to_a1("A1:A3")
    win.ribbon.command_button("home.copy").click()
    win.grid_canvas.jump_to_a1("B1")
    win.ribbon.command_button("home.paste").click()
    qapp.processEvents()

    assert win.bridge.get_cell_display(0, 1) == "10"
    assert win.bridge.get_cell_display(1, 1) == "20"
    assert win.bridge.get_cell_display(2, 1) == "30"

    # Recalculate command
    win.ribbon.command_button("formulas.recalc_now").click()
    qapp.processEvents()

    # Insert Function opens InsertFunctionDialog; unmapped action updates status notice cleanly
    win.ribbon.command_button("formulas.insert_fn").click()
    qapp.processEvents()
    assert win._insert_fn_dialog is not None and win._insert_fn_dialog.isVisible()
    win._insert_fn_dialog.close()
    qapp.processEvents()
    win.execute_command("future.placeholder")
    assert "Phase 3" in win.status_bar.notice_text()
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # View toggles (gridlines, headings, formula bar)
    assert win.grid_canvas.show_gridlines() is True
    win.ribbon.command_button("view.gridlines").click()
    assert win.grid_canvas.show_gridlines() is False
    win.ribbon.command_button("view.gridlines").click()
    assert win.grid_canvas.show_gridlines() is True

    assert win.grid_canvas.show_headings() is True
    win.ribbon.command_button("view.headings").click()
    assert win.grid_canvas.show_headings() is False
    win.ribbon.command_button("view.headings").click()
    assert win.grid_canvas.show_headings() is True

    assert win.formula_bar.isVisible() is True
    win.ribbon.command_button("view.formula_bar").click()
    assert win.formula_bar.isVisible() is False
    win.ribbon.command_button("view.formula_bar").click()
    assert win.formula_bar.isVisible() is True

    # Cut and Clear commands (Excel deferred cut moves on Paste)
    win.grid_canvas.jump_to_a1("B1")
    win.ribbon.command_button("home.cut").click()
    assert win.bridge.get_cell_display(0, 1) == "10"
    assert win.grid_canvas.clipboard_marquee() is not None
    assert win.grid_canvas.clipboard_marquee()[0] == "cut"
    win.grid_canvas.jump_to_a1("C1")
    win.ribbon.command_button("home.paste").click()
    assert win.bridge.get_cell_display(0, 1) == ""
    assert win.bridge.get_cell_display(0, 2) == "10"
    assert win.grid_canvas.clipboard_marquee() is None
    win.ribbon.command_button("home.clear").click()
    assert win.bridge.get_cell_display(0, 2) == ""

    # Horizontal AutoSum
    win.grid_canvas.jump_to_a1("D1")
    win.grid_canvas.commit_edit("5")
    win.grid_canvas.jump_to_a1("E1")
    win.grid_canvas.commit_edit("15")
    win.grid_canvas.jump_to_a1("F1")
    win.ribbon.command_button("formulas.autosum").click()
    assert win.bridge.get_cell_raw(0, 5) == "=SUM(D1:E1)"
    assert win.bridge.get_cell_display(0, 5) == "20"
    assert "AutoSum" in win.status_bar.notice_text()

    # AutoSum while an inline CellEditor is active must not overwrite the formula with stale text
    win.grid_canvas.jump_to_a1("H1")
    win.grid_canvas.commit_edit("10")
    win.grid_canvas.jump_to_a1("H2")
    win.grid_canvas.commit_edit("20")
    win.grid_canvas.jump_to_a1("H3")
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    assert win.grid_canvas.editor.isVisible() is True
    win.grid_canvas.editor.setText("STALE_INPUT")
    win.ribbon.command_button("home.autosum").click()
    qapp.processEvents()
    assert win.grid_canvas.editor.isVisible() is False
    assert win.bridge.get_cell_raw(2, 7) == "=SUM(H1:H2)"
    assert win.bridge.get_cell_display(2, 7) == "30"
    assert "AutoSum" in win.status_bar.notice_text()

    # Decimal average formatting without trailing .0 on exact integer sum
    win.grid_canvas.jump_to_a1("G1")
    win.grid_canvas.commit_edit("10")
    win.grid_canvas.jump_to_a1("G2")
    win.grid_canvas.commit_edit("25")
    win.grid_canvas.jump_to_a1("G1:G2")
    qapp.processEvents()
    agg = win.status_bar.aggregate_text()
    assert "Trung bình: 17.5" in agg
    assert "Số lượng: 2" in agg
    assert "Tổng: 35" in agg

    pix = win.grab()
    assert not pix.isNull()
    win.close()
    assert qt_warnings == []


def test_sheet_tab_inline_double_click_rename_and_duplicate_guard(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 600)
    win.show()
    qapp.processEvents()

    win.sheet_tabs.add_sheet("Data")
    tab_btn = win.sheet_tabs.tab_button("Data")
    assert tab_btn is not None

    QTest.mouseDClick(tab_btn, Qt.MouseButton.LeftButton)
    qapp.processEvents()
    rename_edit = win.sheet_tabs._rename_edit
    assert rename_edit.isVisible()

    rename_edit.setText("Summary")
    QTest.keyClick(rename_edit, Qt.Key.Key_Return)
    qapp.processEvents()
    assert win.sheet_tabs.sheet_names() == ["Sheet1", "Summary"]
    assert win.bridge.active_sheet() == "Summary"

    # Duplicate rename rejected cleanly via status notice without crash
    assert win.sheet_tabs.rename_sheet("Summary", "sheet1") is False
    assert win.sheet_tabs.sheet_names() == ["Sheet1", "Summary"]
    assert win.status_bar.notice_text()

    with pytest.raises(ValueError):
        win.ribbon.select_tab("NonExistentTab")

    win.close()
    assert qt_warnings == []


def test_cli_version_and_smoke_offscreen_subprocess():
    env = os.environ.copy()
    env["QT_QPA_PLATFORM"] = "offscreen"

    ver_proc = subprocess.run(
        [sys.executable, "-m", "hms_excel", "--version"],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert ver_proc.returncode == 0, ver_proc.stderr
    assert "HMS-ECELL" in ver_proc.stdout
    assert "1048576x16384" in ver_proc.stdout

    smoke_proc = subprocess.run(
        [sys.executable, "-m", "hms_excel", "--smoke"],
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert smoke_proc.returncode == 0, smoke_proc.stderr
    filtered_stderr = [
        line
        for line in smoke_proc.stderr.splitlines()
        if line.strip()
        and "QFontDatabase: Cannot find font directory" not in line
        and "Note that Qt no longer ships fonts" not in line
        and "This plugin does not support propagateSizeHints()" not in line
    ]
    assert filtered_stderr == []


def test_offscreen_inline_edit_preserves_text_and_resets_status_bar(qapp, qt_warnings):
    win = ExcelMainWindow()
    win.resize(900, 600)
    win.show()
    qapp.processEvents()

    win.grid_canvas.jump_to_a1("A1")
    win.grid_canvas.setFocus()
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    assert win.grid_canvas.editor.isVisible() is True
    assert win.status_bar.mode_text() == "Chỉnh sửa"

    QTest.keyClicks(win.grid_canvas.editor, "Edited")
    win.grid_canvas.scroll_to(500, 0)
    qapp.processEvents()
    assert win.grid_canvas.editor.isVisible() is False
    assert win.status_bar.mode_text() == "Chỉnh sửa"

    win.grid_canvas.scroll_to(0, 0)
    qapp.processEvents()
    assert win.grid_canvas.editor.isVisible() is True
    assert win.grid_canvas.editor.text() == "Edited"

    win.grid_canvas.scroll_to(500, 0)
    qapp.processEvents()
    rect_b505 = win.grid_canvas._cell_rect(504, 1)
    assert rect_b505 is not None
    QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, rect_b505.center())
    qapp.processEvents()

    assert win.bridge.get_cell_display(0, 0) == "Edited"
    assert win.grid_canvas.active_cell() == (504, 1)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # Name Box jump while off-screen editing B505 also commits and restores Ready
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    assert win.status_bar.mode_text() == "Chỉnh sửa"
    QTest.keyClicks(win.grid_canvas.editor, "Edited2")
    win.grid_canvas.scroll_to(0, 0)
    qapp.processEvents()
    assert win.grid_canvas.editor.isVisible() is False

    win.grid_canvas.jump_to_a1("C510")
    qapp.processEvents()
    assert win.bridge.get_cell_display(504, 1) == "Edited2"
    assert win.grid_canvas.active_cell() == (509, 2)
    assert win.status_bar.mode_text() == "Sẵn sàng"

    # Ribbon command while off-screen editing C510 dismisses editor cleanly and restores Ready
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_F2)
    qapp.processEvents()
    assert win.status_bar.mode_text() == "Chỉnh sửa"
    QTest.keyClicks(win.grid_canvas.editor, "DISCARD_ME")
    win.grid_canvas.scroll_to(0, 0)
    qapp.processEvents()
    win.ribbon.qat_button("qat.undo").click()
    qapp.processEvents()
    assert win.bridge.get_cell_display(509, 2) == ""
    assert win.status_bar.mode_text() == "Sẵn sàng"

    win.close()
    assert qt_warnings == []
