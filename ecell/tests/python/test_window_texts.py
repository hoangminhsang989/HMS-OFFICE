"""Dialogs, menus and messages show in the language of the application."""

from __future__ import annotations

import pytest
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QLabel, QMenu

from hms_excel import i18n
from hms_excel.app import ExcelMainWindow
from hms_excel.phrases import TABLE
from hms_excel.ui import localize
from hms_excel.ui.dialogs import FindReplaceDialog, FormatCellsDialog
from hms_excel.ui.dialogs.sort_dialog import SortDialog


@pytest.fixture
def window(qtbot, monkeypatch, tmp_path):
    monkeypatch.setattr(localize, "enabled", True)
    monkeypatch.setattr(i18n, "_ACTIVE_LANGUAGE", "vi")
    monkeypatch.delenv("HMS_LANG", raising=False)
    win = ExcelMainWindow(user_data_dir=tmp_path)
    qtbot.addWidget(win)
    win.show()
    i18n.set_language("vi", persist=False)
    return win


def labels(dialog) -> set[str]:
    return {w.text() for w in dialog.findChildren(QLabel)}


def test_table_is_well_formed():
    lines = [line for line in TABLE.splitlines() if line]
    assert len({line.split("|")[0] for line in lines}) == len(lines)
    for line in lines:
        texts = line.split("|")
        assert len(texts) == 3 and all(texts), line
        assert len({text.count("{}") for text in texts}) == 1, line


def test_say_translates_whole_texts_and_patterns():
    localize.enabled, before = True, localize.enabled
    try:
        assert localize.say("Find what:", "vi") == "Tìm gì:"
        assert localize.say("Find what:", "ko") == "찾을 내용:"
        assert localize.say("Find what:", "en") == "Find what:"
        assert localize.say("Row height set to 20 pt", "vi") == "Đã đặt chiều cao hàng 20 điểm"
        assert (
            localize.say("Failed to save: You can't change part of an array.", "vi")
            == "Không lưu được: Không thể thay đổi một phần của mảng."
        )
        assert localize.say("Doanh thu", "vi") == "Doanh thu"
    finally:
        localize.enabled = before


def test_find_dialog_and_its_later_messages(window, qtbot):
    dialog = window.open_find_replace_dialog("find")
    assert isinstance(dialog, FindReplaceDialog)
    assert dialog.windowTitle() == "Tìm và thay thế"
    assert "Tìm gì:" in labels(dialog)
    assert dialog.within_combo.itemText(1) == "Sổ tính"
    assert dialog.within_combo.itemData(1) is True
    dialog.status_label.setText("No matching cells found.")
    qtbot.waitUntil(lambda: dialog.status_label.text() == "Không tìm thấy ô nào khớp.", timeout=2000)
    window.apply_language("ko", persist=False)
    assert window.open_find_replace_dialog("find").windowTitle() == "찾기 및 바꾸기"


def test_format_cells_categories_keep_their_keys(window, qtbot):
    dialog = FormatCellsDialog(window.bridge, window)
    qtbot.addWidget(dialog)
    dialog.show()
    items = dialog.category_list.findItems("Currency", Qt.MatchFlag.MatchExactly)
    assert len(items) == 1
    shown = dialog.category_list.itemDelegate().displayText("Currency", dialog.locale())
    assert shown == "Tiền tệ"


def test_column_headings_of_the_user_stay(window, qtbot):
    window.bridge.set_cell_input(0, 0, "Name")
    window.bridge.set_cell_input(1, 0, "b")
    window.bridge.set_cell_input(2, 0, "a")
    dialog = SortDialog(window.bridge, window)
    qtbot.addWidget(dialog)
    dialog.show()
    QApplication.processEvents()
    assert dialog.windowTitle() == "Sắp xếp"
    assert "Name" in dialog.table.cellWidget(0, 0).itemText(0)


def test_menus_and_notices(window, qtbot):
    menu = QMenu(window)
    menu.addAction("Clear Contents")
    menu.popup(window.pos())
    assert menu.actions()[0].text() == "Xóa nội dung"
    menu.close()
    window.status_bar.set_notice("Panes unfrozen")
    assert window.status_bar.notice_label.text() == "Đã bỏ cố định"
