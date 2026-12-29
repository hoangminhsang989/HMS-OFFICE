"""Office16-styled Paste Special dialog (Ctrl+Alt+V)."""

from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.i18n import tr
from hms_excel.ui import localize
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    EXCEL_GREEN_TINT,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


@dataclass(frozen=True)
class PasteSpecialOptions:
    """Selected Excel Paste Special mode, arithmetic op, and flags."""

    paste_mode: str = "all"  # "all" | "formulas" | "values" | "formats" | "comments"
    operation: str = "none"  # "none" | "add" | "subtract" | "multiply" | "divide"
    skip_blanks: bool = False
    transpose: bool = False


class PasteSpecialDialog(QDialog):
    """Excel Paste Special dialog supporting Values/Formulas/Formats/Comments, Ops, Skip Blanks & Transpose."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Paste Special")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(330)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding-top: 8px; font-weight: 600; }}"
            f"QGroupBox::title {{ subcontrol-origin: margin; left: 8px; padding: 0 4px; color: {CELL_TEXT_COLOR}; }}"
            f"QRadioButton, QCheckBox {{ spacing: 6px; padding: 1px 0; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 14px; border-radius: 2px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        paste_box = QGroupBox("Paste", self)
        paste_layout = QVBoxLayout(paste_box)
        paste_layout.setSpacing(4)
        self.paste_group = QButtonGroup(self)
        self._paste_radios: dict[str, QRadioButton] = {}
        for key, label in (
            ("all", "All"),
            ("formulas", "Formulas"),
            ("values", "Values"),
            ("formats", "Formats"),
            ("comments", "Comments and Notes"),
        ):
            rb = QRadioButton(label, paste_box)
            self._paste_radios[key] = rb
            self.paste_group.addButton(rb)
            paste_layout.addWidget(rb)
        self._paste_radios["all"].setChecked(True)
        root.addWidget(paste_box)

        op_box = QGroupBox("Operation", self)
        op_layout = QVBoxLayout(op_box)
        op_layout.setSpacing(4)
        self.op_group = QButtonGroup(self)
        self._op_radios: dict[str, QRadioButton] = {}
        for key, label in (
            ("none", "None"),
            ("add", tr("Cộng", "Add", "더하기") if localize.enabled else "Add"),
            ("subtract", "Subtract"),
            ("multiply", "Multiply"),
            ("divide", "Divide"),
        ):
            rb = QRadioButton(label, op_box)
            self._op_radios[key] = rb
            self.op_group.addButton(rb)
            op_layout.addWidget(rb)
        self._op_radios["none"].setChecked(True)
        root.addWidget(op_box)

        flags_row = QHBoxLayout()
        self.skip_blanks_cb = QCheckBox("Skip blanks", self)
        self.transpose_cb = QCheckBox("Transpose", self)
        flags_row.addWidget(self.skip_blanks_cb)
        flags_row.addWidget(self.transpose_cb)
        flags_row.addStretch(1)
        root.addLayout(flags_row)

        btn_row = QHBoxLayout()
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

    def options(self) -> PasteSpecialOptions:
        paste_mode = next(
            (k for k, rb in self._paste_radios.items() if rb.isChecked()),
            "all",
        )
        operation = next(
            (k for k, rb in self._op_radios.items() if rb.isChecked()),
            "none",
        )
        return PasteSpecialOptions(
            paste_mode=paste_mode,
            operation=operation,
            skip_blanks=self.skip_blanks_cb.isChecked(),
            transpose=self.transpose_cb.isChecked(),
        )
