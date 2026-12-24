"""Office16-styled Edit / Insert Hyperlink dialog (Ctrl+K)."""

from __future__ import annotations

import re
from typing import Any

from PySide6.QtCore import Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QPushButton,
    QRadioButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    EXCEL_GREEN_TINT,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class HyperlinkDialog(QDialog):
    """Edit/Insert/Remove cell hyperlink (External URL or Place in This Document)."""

    hyperlink_applied = Signal(dict)
    hyperlink_removed = Signal(tuple)

    def __init__(
        self,
        bridge: WorkbookBridge,
        row: int,
        col: int,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._row = int(row)
        self._col = int(col)
        self._sheet = bridge.active_sheet()

        existing = bridge.get_cell_hyperlink_info(self._row, self._col, sheet=self._sheet)
        raw_val = bridge.get_cell_raw(self._row, self._col, sheet=self._sheet)
        disp_val = bridge.get_cell_display(self._row, self._col, sheet=self._sheet)

        self.setWindowTitle("Insert Hyperlink" if existing is None else "Edit Hyperlink")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QListWidget {{ background-color: #FFFFFF; color: {CELL_TEXT_COLOR};"
            f" border: 1px solid {GRID_LINE_COLOR}; border-radius: 2px; padding: 4px 6px; }}"
            f"QLineEdit:focus, QListWidget:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QRadioButton {{ spacing: 6px; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 14px; border-radius: 2px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        hdr = QLabel(
            f"Target cell: {self._sheet}!{coord_to_a1(self._row, self._col)}",
            self,
        )
        hdr.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-weight: 600;")
        root.addWidget(hdr)

        form = QFormLayout()
        form.setSpacing(6)
        initial_display = (
            (existing.get("display") if existing else None)
            or disp_val
            or (raw_val if not raw_val.startswith("=") else "")
        )
        self.display_edit = QLineEdit(initial_display, self)
        self.display_edit.setPlaceholderText("Text to display in cell")
        form.addRow("Text to display:", self.display_edit)

        self.tooltip_edit = QLineEdit(
            str((existing or {}).get("tooltip") or ""), self
        )
        self.tooltip_edit.setPlaceholderText("Optional hover ScreenTip")
        form.addRow("ScreenTip:", self.tooltip_edit)
        root.addLayout(form)

        mode_row = QHBoxLayout()
        self.web_radio = QRadioButton("Existing File or Web Page", self)
        self.doc_radio = QRadioButton("Place in This Document", self)
        self._mode_group = QButtonGroup(self)
        self._mode_group.addButton(self.web_radio, 0)
        self._mode_group.addButton(self.doc_radio, 1)
        mode_row.addWidget(self.web_radio)
        mode_row.addWidget(self.doc_radio)
        mode_row.addStretch(1)
        root.addLayout(mode_row)

        self.stack = QStackedWidget(self)

        # Page 0: External URL / file path
        web_page = QWidget(self.stack)
        web_layout = QVBoxLayout(web_page)
        web_layout.setContentsMargins(0, 2, 0, 2)
        web_layout.addWidget(QLabel("Address (URL or file path):", web_page))
        self.address_edit = QLineEdit(web_page)
        self.address_edit.setPlaceholderText("https://example.com or C:\\path\\file.xlsx")
        web_layout.addWidget(self.address_edit)
        web_layout.addStretch(1)
        self.stack.addWidget(web_page)

        # Page 1: Place in This Document
        doc_page = QWidget(self.stack)
        doc_layout = QVBoxLayout(doc_page)
        doc_layout.setContentsMargins(0, 2, 0, 2)
        doc_form = QFormLayout()
        doc_form.setSpacing(6)
        self.ref_edit = QLineEdit("A1", doc_page)
        self.ref_edit.setPlaceholderText("Cell reference, e.g. A1 or B2:C4")
        doc_form.addRow("Type the cell reference:", self.ref_edit)
        doc_layout.addLayout(doc_form)
        doc_layout.addWidget(QLabel("Or select a place in this document:", doc_page))
        self.sheet_list = QListWidget(doc_page)
        self.sheet_list.setMaximumHeight(110)
        for name in bridge.sheet_names():
            self.sheet_list.addItem(name)
        doc_layout.addWidget(self.sheet_list)
        self.stack.addWidget(doc_page)

        root.addWidget(self.stack)

        # Pre-populate existing link state
        init_loc = str((existing or {}).get("location") or "")
        init_target = str((existing or {}).get("target") or "")
        if existing is not None and not init_target and init_loc:
            self.doc_radio.setChecked(True)
            self.stack.setCurrentIndex(1)
            if "!" in init_loc:
                sh_part, ref_part = init_loc.rsplit("!", 1)
                sh_raw = sh_part.strip().lstrip("#").strip()
                if len(sh_raw) >= 2 and sh_raw.startswith("'") and sh_raw.endswith("'"):
                    sh_clean = sh_raw[1:-1].replace("''", "'")
                else:
                    sh_clean = sh_raw
                self.ref_edit.setText(ref_part or "A1")
                self._select_sheet_item(sh_clean)
            else:
                self.ref_edit.setText(init_loc.lstrip("#") or "A1")
                self._select_sheet_item(self._sheet)
        else:
            self.web_radio.setChecked(True)
            self.stack.setCurrentIndex(0)
            self.address_edit.setText(
                f"{init_target}#{init_loc}" if init_target and init_loc else init_target
            )
            self._select_sheet_item(self._sheet)

        self._mode_group.idClicked.connect(self.stack.setCurrentIndex)

        self.error_label = QLabel("", self)
        self.error_label.setStyleSheet("color: #C50F1F;")
        self.error_label.hide()
        root.addWidget(self.error_label)

        btn_row = QHBoxLayout()
        self.remove_btn = QPushButton("Remove Link", self)
        self.remove_btn.setEnabled(existing is not None)
        self.remove_btn.clicked.connect(self._on_remove_clicked)
        btn_row.addWidget(self.remove_btn)
        btn_row.addStretch(1)

        self.ok_btn = QPushButton("OK", self)
        self.ok_btn.setObjectName("primaryBtn")
        self.ok_btn.setDefault(True)
        self.ok_btn.clicked.connect(self.accept)

        self.cancel_btn = QPushButton("Cancel", self)
        self.cancel_btn.clicked.connect(self.reject)

        btn_row.addWidget(self.ok_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        if self.web_radio.isChecked():
            self.address_edit.setFocus()
            self.address_edit.selectAll()
        else:
            self.ref_edit.setFocus()
            self.ref_edit.selectAll()

    def _select_sheet_item(self, sheet_name: str) -> None:
        low = sheet_name.lower()
        for i in range(self.sheet_list.count()):
            item = self.sheet_list.item(i)
            if item is not None and item.text().lower() == low:
                self.sheet_list.setCurrentRow(i)
                return
        if self.sheet_list.count() > 0:
            self.sheet_list.setCurrentRow(0)

    def _build_link_payload(self) -> dict[str, Any]:
        display = self.display_edit.text().strip()
        tooltip = self.tooltip_edit.text().strip() or None
        if self.doc_radio.isChecked():
            item = self.sheet_list.currentItem()
            target_sheet = item.text() if item is not None else self._sheet
            ref = self.ref_edit.text().strip() or "A1"
            needs_quote = (
                not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", target_sheet)
                or re.fullmatch(r"[A-Za-z]{1,3}[0-9]+", target_sheet) is not None
                or target_sheet.upper() in ("TRUE", "FALSE")
                or re.fullmatch(r"[Rr][0-9]*[Cc][0-9]*", target_sheet) is not None
            )
            quoted = (
                f"'{target_sheet.replace(chr(39), chr(39)*2)}'"
                if needs_quote
                else target_sheet
            )
            location = f"{quoted}!{ref}"
            return {
                "target": "",
                "location": location,
                "display": display or location,
                "tooltip": tooltip,
            }
        addr = self.address_edit.text().strip()
        location: str | None = None
        target = addr
        if "#" in addr and not addr.startswith("#"):
            target, loc_part = addr.split("#", 1)
            location = loc_part.strip() or None
        elif addr.startswith("#"):
            target = ""
            location = addr.lstrip("#").strip() or None
        return {
            "target": target.strip(),
            "location": location,
            "display": display or addr,
            "tooltip": tooltip,
        }

    def _on_remove_clicked(self) -> None:
        try:
            self._bridge.remove_cell_hyperlink(self._row, self._col, sheet=self._sheet)
        except ValueError as exc:
            self.error_label.setText(str(exc))
            self.error_label.show()
            return
        self.hyperlink_removed.emit((self._row, self._col))
        self.done(QDialog.DialogCode.Accepted)

    def accept(self) -> None:
        payload = self._build_link_payload()
        if not payload["target"] and not payload["location"]:
            self.error_label.setText("Enter a target URL or internal document reference.")
            self.error_label.show()
            return
        try:
            res = self._bridge.apply_cell_hyperlink_edit(
                self._row,
                self._col,
                target=payload["target"],
                location=payload["location"],
                display=payload["display"],
                tooltip=payload["tooltip"],
                sheet=self._sheet,
            )
        except ValueError as exc:
            self.error_label.setText(str(exc))
            self.error_label.show()
            return
        self.hyperlink_applied.emit(res or payload)
        super().accept()
