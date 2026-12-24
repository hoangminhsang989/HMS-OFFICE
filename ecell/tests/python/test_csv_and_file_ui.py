from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt, qInstallMessageHandler
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from hms_excel.__main__ import main as cli_main
from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import CsvImportDialog, TextToColumnsDialog
from hms_excel_core import MAX_COLS, PyWorkbook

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


def test_pyworkbook_csv_import_export_encodings_and_metadata(tmp_path: Path) -> None:
    wb = PyWorkbook()

    # 1. UTF-8 BOM + semicolon + Vietnamese + multiline quoted field + formula
    utf8_bom = b"\xEF\xBB\xBF" + (
        'Tên;Ghi chú;Giá;Đạt;Tổng\n'
        '"Tô phở 55.000đ";"Dòng 1\nDòng 2";55000;TRUE;=C2*2\n'
    ).encode("utf-8")
    enc, delim, preview = wb.detect_csv_metadata(utf8_bom)
    assert enc == "utf-8-bom"
    assert delim == ";"
    assert preview[0] == ["Tên", "Ghi chú", "Giá", "Đạt", "Tổng"]
    assert preview[1][0] == "Tô phở 55.000đ"
    assert preview[1][1] == "Dòng 1\nDòng 2"

    wb.import_csv_bytes(utf8_bom)
    assert wb.get_cell_value("Sheet1", 1, 0) == "Tô phở 55.000đ"
    assert wb.get_cell_value("Sheet1", 1, 1) == "Dòng 1\nDòng 2"
    assert wb.get_cell_value("Sheet1", 1, 2) == 55000.0
    assert wb.get_cell_value("Sheet1", 1, 3) is True
    assert wb.get_cell_value("Sheet1", 1, 4) == 110000.0

    # 2. UTF-16LE BOM
    utf16_le = b"\xFF\xFE" + "Món\tGiá\nTiếng Việt\t55000\n".encode("utf-16-le")
    enc_le, delim_le, _ = wb.detect_csv_metadata(utf16_le)
    assert enc_le == "utf-16le"
    assert delim_le == "\t"
    wb.import_csv_bytes(utf16_le)
    assert wb.get_cell_value("Sheet1", 1, 0) == "Tiếng Việt"
    assert wb.get_cell_value("Sheet1", 1, 1) == 55000.0

    # 3. Windows-1258 auto-detection & Vietnamese NFC decode
    cp1258_bytes = b"Ti\xea\xecng Vi\xea\xf2t;T\xf4 ph\xf5\xd2 55.000\xf0\n1;2.5\n"
    cp1258_path = tmp_path / "vietnamese_1258.csv"
    cp1258_path.write_bytes(cp1258_bytes)
    wb.import_csv_path(str(cp1258_path))
    assert wb.get_cell_value("Sheet1", 0, 0) == "Tiếng Việt"
    assert wb.get_cell_value("Sheet1", 0, 1) == "Tô phở 55.000đ"
    assert wb.get_cell_value("Sheet1", 1, 1) == 2.5

    # 4. Windows-1252 auto-detection
    cp1252_bytes = b"Caf\xe9,Na\xefve,100\x80,\x8a\n"
    enc_52, delim_52, prev_52 = wb.detect_csv_metadata(cp1252_bytes)
    assert enc_52 == "windows-1252"
    assert delim_52 == ","
    assert prev_52[0] == ["Café", "Naïve", "100€", "Š"]

    # 5. Export RFC-4180 bytes & round-trip
    wb2 = PyWorkbook()
    wb2.set_cell_input("Sheet1", 0, 0, 'Say "Hi, Việt"')
    wb2.set_cell_input("Sheet1", 0, 1, "Line A\nLine B")
    wb2.set_cell_input("Sheet1", 0, 2, "42")
    exported = wb2.export_csv_bytes("Sheet1", encoding="utf-8-bom", delimiter=",")
    assert exported.startswith(b"\xEF\xBB\xBF")
    wb3 = PyWorkbook()
    wb3.import_csv_bytes(exported)
    assert wb3.get_cell_value("Sheet1", 0, 0) == 'Say "Hi, Việt"'
    assert wb3.get_cell_value("Sheet1", 0, 1) == "Line A\nLine B"
    assert wb3.get_cell_value("Sheet1", 0, 2) == 42.0


def test_pyworkbook_text_to_columns_atomic_undo_styles_and_max_cols() -> None:
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "Alice,90,Pass")
    wb.set_cell_input("Sheet1", 1, 0, "Bob,85,Pass")
    wb.set_cell_input("Sheet1", 2, 0, "Charlie,70,Fail")
    wb.set_cell_input("Sheet1", 0, 3, "=SUM(B1:B3)")

    wb.apply_style_range("Sheet1", 0, 0, 2, 0, json.dumps({"font": {"bold": True}}))
    wb.apply_style_range(
        "Sheet1", 0, 1, 2, 1, json.dumps({"fill": {"pattern": "solid", "fg_rgb": "#C6E0B4"}})
    )

    wb.text_to_columns_delimited("Sheet1", 0, 0, 2, ",", False, '"')
    assert wb.get_cell_value("Sheet1", 0, 0) == "Alice"
    assert wb.get_cell_value("Sheet1", 0, 1) == 90.0
    assert wb.get_cell_value("Sheet1", 0, 2) == "Pass"
    assert wb.get_cell_value("Sheet1", 2, 1) == 70.0
    assert wb.get_cell_value("Sheet1", 0, 3) == 245.0
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 0))["font"]["bold"] is True
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 1))["fill"]["fg_rgb"] == 0xC6E0B4

    assert wb.undo() is True
    assert wb.get_cell_value("Sheet1", 0, 0) == "Alice,90,Pass"
    assert wb.get_cell_value("Sheet1", 0, 1) is None
    assert wb.get_cell_value("Sheet1", 0, 3) == 0.0
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 0))["font"]["bold"] is True
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 1))["fill"]["fg_rgb"] == 0xC6E0B4

    assert wb.redo() is True
    assert wb.get_cell_value("Sheet1", 1, 1) == 85.0

    wb.set_cell_input("Sheet1", 0, MAX_COLS - 1, "a,b")
    with pytest.raises(ValueError):
        wb.text_to_columns_delimited("Sheet1", 0, MAX_COLS - 1, 0, ",", False, '"')


def test_csv_import_dialog_live_preview_and_import(qapp, qt_warnings, tmp_path: Path) -> None:
    csv_path = tmp_path / "pho_1258.csv"
    csv_path.write_bytes(b"Ti\xea\xecng Vi\xea\xf2t;T\xf4 ph\xf5\xd2 55.000\xf0\n10;20\n")

    bridge = WorkbookBridge()
    dlg = CsvImportDialog(bridge, path=csv_path)
    dlg.show()
    qapp.processEvents()

    assert dlg.preview_table.rowCount() == 2
    assert dlg.preview_table.columnCount() == 2
    assert dlg.preview_table.item(0, 0).text() == "Tiếng Việt"
    assert dlg.preview_table.item(0, 1).text() == "Tô phở 55.000đ"

    # Switching delimiter to comma collapses into 1 column live
    comma_idx = dlg.delimiter_combo.findData(",")
    assert comma_idx >= 0
    dlg.delimiter_combo.setCurrentIndex(comma_idx)
    qapp.processEvents()
    assert dlg.preview_table.columnCount() == 1

    # Switch back to semicolon and import
    semi_idx = dlg.delimiter_combo.findData(";")
    assert semi_idx >= 0
    dlg.delimiter_combo.setCurrentIndex(semi_idx)
    qapp.processEvents()
    assert dlg.preview_table.columnCount() == 2

    dlg.import_btn.click()
    qapp.processEvents()
    assert bridge.get_cell_value(0, 0) == "Tiếng Việt"
    assert bridge.get_cell_value(0, 1) == "Tô phở 55.000đ"
    assert bridge.get_cell_value(1, 0) == 10.0
    assert bridge.current_file_path == str(csv_path)
    assert bridge.is_dirty is False
    assert qt_warnings == []


def test_text_to_columns_dialog_delimited_fixed_and_ctrl_z(qapp, qt_warnings) -> None:
    win = ExcelMainWindow()
    win.show()
    qapp.processEvents()

    # Ribbon button in Data -> Data Tools exists and opens TextToColumnsDialog
    ttc_btn = win.ribbon.command_button("data.text_to_columns")
    assert ttc_btn is not None
    assert not ttc_btn.icon().isNull()

    win.bridge.set_cell_input(0, 0, "Alice,90,Pass")
    win.bridge.set_cell_input(1, 0, "Bob,85,Pass")
    win.bridge.set_cell_input(2, 0, "Charlie,70,Fail")
    win.bridge.apply_style_range(0, 0, 2, 0, {"font": {"bold": True}})
    win.bridge.apply_style_range(
        0, 1, 2, 1, {"fill": {"pattern": "solid", "fg_rgb": 0xFFE699}}
    )
    win.grid_canvas.jump_to_a1("A1:A3")
    qapp.processEvents()

    win.ribbon.select_tab("Data")
    ttc_btn.click()
    qapp.processEvents()

    dlg = win.text_to_columns_dialog()
    assert isinstance(dlg, TextToColumnsDialog)
    assert dlg.isVisible() is True
    assert dlg.preview_table.rowCount() == 3
    assert dlg.preview_table.columnCount() == 3
    assert dlg.preview_table.item(0, 0).text() == "Alice"
    assert dlg.preview_table.item(0, 1).text() == "90"
    assert dlg.preview_table.item(2, 2).text() == "Fail"

    dlg.finish_btn.click()
    qapp.processEvents()

    assert win.bridge.get_cell_value(0, 0) == "Alice"
    assert win.bridge.get_cell_value(0, 1) == 90.0
    assert win.bridge.get_cell_value(0, 2) == "Pass"
    assert win.bridge.get_cell_value(2, 0) == "Charlie"
    assert win.bridge.get_cell_value(2, 1) == 70.0
    assert win.bridge.get_cell_value(2, 2) == "Fail"
    assert win.bridge.get_cell_style(0, 0)["font"]["bold"] is True
    assert win.bridge.get_cell_style(0, 1)["fill"]["fg_rgb"] == 0xFFE699

    # Single Ctrl+Z reverts A1:C3 atomically while preserving styles
    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_value(0, 0) == "Alice,90,Pass"
    assert win.bridge.get_cell_value(1, 0) == "Bob,85,Pass"
    assert win.bridge.get_cell_value(2, 0) == "Charlie,70,Fail"
    assert win.bridge.get_cell_value(0, 1) is None
    assert win.bridge.get_cell_style(0, 0)["font"]["bold"] is True
    assert win.bridge.get_cell_style(0, 1)["fill"]["fg_rgb"] == 0xFFE699

    # Fixed-width mode
    win.bridge.set_cell_input(4, 0, "ALICE00100PASS")
    win.bridge.set_cell_input(5, 0, "BOB  00200FAIL")
    win.grid_canvas.jump_to_a1("A5:A6")
    dlg2 = win.open_text_to_columns_dialog()
    qapp.processEvents()
    dlg2.fixed_width_radio.setChecked(True)
    dlg2.break_positions_edit.setText("5, 10")
    qapp.processEvents()
    assert dlg2.preview_table.columnCount() == 3
    assert dlg2.preview_table.item(0, 0).text() == "ALICE"
    assert dlg2.preview_table.item(0, 1).text() == "00100"
    assert dlg2.preview_table.item(0, 2).text() == "PASS"

    dlg2.finish_btn.click()
    qapp.processEvents()
    assert win.bridge.get_cell_value(4, 0) == "ALICE"
    assert win.bridge.get_cell_value(4, 1) == 100.0
    assert win.bridge.get_cell_value(4, 2) == "PASS"
    assert win.bridge.get_cell_value(5, 0) == "BOB"
    assert win.bridge.get_cell_value(5, 1) == 200.0
    assert win.bridge.get_cell_value(5, 2) == "FAIL"

    QTest.keyClick(win.grid_canvas, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.bridge.get_cell_value(4, 0) == "ALICE00100PASS"
    assert win.bridge.get_cell_value(4, 1) is None

    win.close()
    assert qt_warnings == []


def test_file_open_save_backstage_dirty_title_and_cli_smoke(
    qapp, qt_warnings, tmp_path: Path
) -> None:
    win = ExcelMainWindow()
    win.show()
    qapp.processEvents()

    assert win.windowTitle() == "Book1 - HMS-ECELL"
    assert win.bridge.current_file_path is None
    assert win.bridge.is_dirty is False

    # Editing marks dirty and adds '*' to window title
    win.bridge.set_cell_input(0, 0, "100")
    win.bridge.set_cell_input(1, 0, "=A1*2")
    qapp.processEvents()
    assert win.bridge.is_dirty is True
    assert win.windowTitle() == "Book1* - HMS-ECELL"

    # Save on unnamed workbook via qat.save opens Backstage -> Save
    win.ribbon.qat_button("qat.save").click()
    qapp.processEvents()
    assert win.is_backstage_open() is True
    assert win.backstage.current_section() == "Save"
    win.close_backstage()

    # Programmatic save_file(.xlsx) clears dirty, sets path, updates Recent Files
    xlsx_path = tmp_path / "budget.xlsx"
    win.save_file(xlsx_path)
    qapp.processEvents()
    assert xlsx_path.is_file()
    assert win.bridge.is_dirty is False
    assert win.bridge.current_file_path == str(xlsx_path)
    assert win.windowTitle() == "budget.xlsx - HMS-ECELL"
    assert str(xlsx_path) in win.bridge.recent_files

    ox = openpyxl.load_workbook(xlsx_path, data_only=False)
    assert ox["Sheet1"]["A1"].value == 100
    assert ox["Sheet1"]["A2"].value == "=A1*2"

    # Edit + Ctrl+S saves directly in place without opening Backstage
    win.bridge.set_cell_input(0, 1, "Updated")
    assert win.bridge.is_dirty is True
    assert win.windowTitle() == "budget.xlsx* - HMS-ECELL"
    QTest.keyClick(win, Qt.Key.Key_S, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert win.is_backstage_open() is False
    assert win.bridge.is_dirty is False
    assert win.windowTitle() == "budget.xlsx - HMS-ECELL"

    # Open CSV programmatically + check Backstage Info & Open Recent Files
    csv_path = tmp_path / "sales.csv"
    csv_path.write_text("Item,Price\nPhở,55000\n", encoding="utf-8-sig")
    win.open_file(csv_path)
    qapp.processEvents()
    assert win.bridge.current_file_path == str(csv_path)
    assert win.bridge.is_dirty is False
    assert win.windowTitle() == "sales.csv - HMS-ECELL"
    assert win.bridge.get_cell_value(0, 0) == "Item"
    assert win.bridge.get_cell_value(1, 0) == "Phở"
    assert win.bridge.get_cell_value(1, 1) == 55000.0

    win.open_backstage("Open")
    qapp.processEvents()
    recent_texts = [
        win.backstage.recent_files_list.item(i).text()
        for i in range(win.backstage.recent_files_list.count())
    ]
    assert str(xlsx_path) in recent_texts
    assert str(csv_path) in recent_texts
    win.close_backstage()

    # New workbook resets state
    win.new_workbook()
    qapp.processEvents()
    assert win.bridge.current_file_path is None
    assert win.bridge.is_dirty is False
    assert win.windowTitle() == "Book1 - HMS-ECELL"
    assert win.bridge.get_cell_value(0, 0) is None

    # Open xlsx via CLI entrypoint with --smoke
    rc = cli_main([str(xlsx_path), "--smoke"])
    assert rc == 0

    proc = subprocess.run(
        [sys.executable, "-m", "hms_excel", str(xlsx_path), "--smoke"],
        cwd=str(REPO_ROOT),
        capture_output=True,
        text=True,
        env={**os.environ, "QT_QPA_PLATFORM": "offscreen"},
        timeout=30,
    )
    assert proc.returncode == 0, proc.stderr

    win.close()
    assert qt_warnings == []


def test_fix_round1_regressions(qapp, qt_warnings, tmp_path: Path, monkeypatch) -> None:
    win = ExcelMainWindow()
    win.show()
    qapp.processEvents()

    # 1. Oversized CSV (> MAX_COLS) leaves open workbook, undo stack & dirty state intact
    win.bridge.set_cell_input(0, 0, "Preserve")
    oversized = (",".join(["x"] * (MAX_COLS + 1))).encode("utf-8")
    with pytest.raises(ValueError):
        win.bridge.import_csv_bytes(oversized)
    assert win.bridge.get_cell_value(0, 0) == "Preserve"
    assert win.bridge.can_undo() is True
    assert win.bridge.is_dirty is True

    # 2. Split trailing UTF-8 char in preview slice detects UTF-8 cleanly
    utf8_raw = "Tên;Giá\nTiếng Việt;55000".encode("utf-8")
    cut = len("Tên;Giá\nTi".encode("utf-8")) + 1
    enc, delim, prev = win.bridge.detect_csv_metadata(utf8_raw[:cut])
    assert enc == "utf-8"
    assert delim == ";"
    assert prev[0] == ["Tên", "Giá"]

    # 3. No-op Text-to-Columns & 1x1 merge_cells do not pollute dirty/undo state; whitespace clears
    win.new_workbook()
    qapp.processEvents()
    assert win.bridge.is_dirty is False
    assert win.bridge.can_undo() is False

    win.bridge.merge_cells(0, 0, 0, 0)
    assert win.bridge.is_dirty is False
    assert win.bridge.can_undo() is False

    win.bridge.text_to_columns(5, 0, 7, mode="delimited", delimiters=",")
    assert win.bridge.is_dirty is False
    assert win.bridge.can_undo() is False
    assert (
        win.bridge.workbook.text_to_columns_delimited("Sheet1", 5, 0, 7, ",", False, '"')
        is False
    )

    win.bridge.set_cell_input(9, 0, "   ")
    win.bridge.text_to_columns(
        9, 0, 9, mode="delimited", delimiters=" ", consecutive_delims_as_one=True
    )
    assert win.bridge.get_cell_value(9, 0) is None
    assert win.bridge.undo() is True
    assert win.bridge.get_cell_value(9, 0) == "   "

    # 4. Targeted-sheet import_csv_bytes switches active sheet and resets undo history
    win.bridge.import_csv_bytes(b"col1,col2\n10,20\n", sheet="Imported")
    qapp.processEvents()
    assert win.bridge.active_sheet() == "Imported"
    assert win.bridge.get_cell_value(1, 0) == 10.0
    assert win.bridge.can_undo() is False
    assert win.ribbon.qat_button("qat.undo").isEnabled() is False

    # 5. In-place save errors in Qt slots report cleanly on status_bar without raising
    target = tmp_path / "locked.xlsx"
    win.save_file(target)
    win.bridge.set_cell_input(0, 0, "Edited")
    assert win.bridge.is_dirty is True

    def _boom(*_args, **_kwargs):
        raise PermissionError("Read-only target")

    monkeypatch.setattr(win.bridge, "save_xlsx", _boom)
    QTest.keyClick(win, Qt.Key.Key_S, Qt.KeyboardModifier.ControlModifier)
    qapp.processEvents()
    assert "Save failed:" in win.status_bar.notice_text()
    assert "Read-only target" in win.status_bar.notice_text()
    assert win.bridge.is_dirty is True

    win.open_backstage("Save")
    win.backstage.save_btn.click()
    qapp.processEvents()
    assert win.is_backstage_open() is False
    assert "Save failed:" in win.status_bar.notice_text()

    # 6. Recent Workbooks list emits open_file_requested exactly once on click
    monkeypatch.undo()
    win.open_backstage("Open")
    qapp.processEvents()
    emitted: list[str] = []
    win.backstage.open_file_requested.connect(emitted.append)
    item = win.backstage.recent_files_list.item(0)
    assert item is not None
    rect = win.backstage.recent_files_list.visualItemRect(item)
    QTest.mouseClick(
        win.backstage.recent_files_list.viewport(),
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
        rect.center(),
    )
    qapp.processEvents()
    assert emitted == [str(target)]

    win.close()
    assert qt_warnings == []
