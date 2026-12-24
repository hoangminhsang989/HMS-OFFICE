"""Office16-styled Create Table dialog (Ctrl+T / Insert -> Table)."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1, parse_a1_or_range
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class CreateTableDialog(QDialog):
    """Prompt user for Excel Table bounds, name, and header flag before creating table."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.created_table: dict | None = None

        r0, c0, r1, c1 = self._bridge.selection_range()
        if (r0, c0) == (r1, c1) and self._bridge.get_table_at(r0, c0) is None:
            region = self._bridge.detect_current_region(r0, c0)
            if region is not None:
                r0, c0, r1, c1 = region
        default_ref = (
            coord_to_a1(r0, c0)
            if (r0, c0) == (r1, c1)
            else f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
        )

        self.setWindowTitle("Create Table")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(340)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit {{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; border-radius: 2px; background: #FFFFFF; }}"
            f"QPushButton {{ padding: 4px 14px; border-radius: 3px; border: 1px solid {GRID_LINE_COLOR}; background: #F5F5F5; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(10)

        form = QFormLayout()
        form.setSpacing(8)
        self.range_edit = QLineEdit(default_ref, self)
        form.addRow("Where is the data for your table?", self.range_edit)

        self.name_edit = QLineEdit("", self)
        self.name_edit.setPlaceholderText("Auto (e.g. Table1)")
        form.addRow("Table name (optional):", self.name_edit)

        self.headers_chk = QCheckBox("My table has headers", self)
        self.headers_chk.setChecked(True)
        form.addRow("", self.headers_chk)
        layout.addLayout(form)

        self.error_label = QLabel("", self)
        self.error_label.setStyleSheet(f"color: #C42B1C; font-size: 8.5pt;")
        self.error_label.setWordWrap(True)
        self.error_label.hide()
        layout.addWidget(self.error_label)

        hint = QLabel("Tip: Press Ctrl+T to quickly format a data region as a structured Table.", self)
        hint.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.setDefault(True)
        ok_btn.clicked.connect(self.accept)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(ok_btn)
        btn_row.addWidget(cancel_btn)
        layout.addLayout(btn_row)

    def accept(self) -> None:
        try:
            (r0, c0), (r1, c1) = parse_a1_or_range(self.range_edit.text().strip())
            raw_name = self.name_edit.text().strip() or None
            self.created_table = self._bridge.create_table(
                r0,
                c0,
                r1,
                c1,
                name=raw_name,
                has_headers=self.headers_chk.isChecked(),
            )
        except Exception as exc:  # noqa: BLE001
            self.error_label.setText(str(exc))
            self.error_label.show()
            return
        super().accept()
