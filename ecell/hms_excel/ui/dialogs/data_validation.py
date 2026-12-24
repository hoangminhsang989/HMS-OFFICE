"""Office16-styled 3-tab Data Validation dialog (Settings, Input Message, Error Alert)."""

from __future__ import annotations

from typing import Any

from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class DataValidationDialog(QDialog):
    """Data Validation configuration dialog with Settings, Input Message, and Error Alert tabs."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        r0, c0, r1, c1 = self._bridge.selection_range()
        self._range = (r0, c0, r1, c1)
        self._sqref = (
            coord_to_a1(r0, c0)
            if (r0, c0) == (r1, c1)
            else f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
        )

        self.setWindowTitle("Data Validation")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(410, 340)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox, QPlainTextEdit {{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; background: #FFFFFF; border-radius: 2px; }}"
            f"QPushButton {{ padding: 4px 12px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
            f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        self.tabs = QTabWidget(self)

        # Tab 1: Settings
        settings_tab = QWidget(self.tabs)
        s_form = QFormLayout(settings_tab)
        s_form.setSpacing(8)
        self.allow_combo = QComboBox(settings_tab)
        for lbl, key in (
            ("Any value", "any"),
            ("Whole number", "whole"),
            ("Decimal", "decimal"),
            ("List", "list"),
            ("Date", "date"),
            ("Time", "time"),
            ("Text length", "text_length"),
            ("Custom", "custom"),
        ):
            self.allow_combo.addItem(lbl, key)
        self.allow_combo.currentIndexChanged.connect(self._sync_settings_fields)
        s_form.addRow("Allow:", self.allow_combo)

        self.op_combo = QComboBox(settings_tab)
        for lbl, key in (
            ("between", "between"),
            ("not between", "not_between"),
            ("equal to", "equal"),
            ("not equal to", "not_equal"),
            ("greater than", "greater_than"),
            ("less than", "less_than"),
            ("greater than or equal to", "greater_equal"),
            ("less than or equal to", "less_equal"),
        ):
            self.op_combo.addItem(lbl, key)
        self.op_combo.currentIndexChanged.connect(self._sync_settings_fields)
        s_form.addRow("Data:", self.op_combo)

        self.formula1_edit = QLineEdit(settings_tab)
        s_form.addRow("Minimum / Source / Formula:", self.formula1_edit)
        self.formula2_edit = QLineEdit(settings_tab)
        s_form.addRow("Maximum:", self.formula2_edit)

        self.allow_blank_chk = QCheckBox("Ignore blank", settings_tab)
        self.allow_blank_chk.setChecked(True)
        self.dropdown_chk = QCheckBox("In-cell dropdown", settings_tab)
        self.dropdown_chk.setChecked(True)
        s_form.addRow("", self.allow_blank_chk)
        s_form.addRow("", self.dropdown_chk)
        self.tabs.addTab(settings_tab, "Settings")

        # Tab 2: Input Message
        input_tab = QWidget(self.tabs)
        i_form = QFormLayout(input_tab)
        i_form.setSpacing(8)
        self.show_input_chk = QCheckBox("Show input message when cell is selected", input_tab)
        self.show_input_chk.setChecked(True)
        self.input_title_edit = QLineEdit(input_tab)
        self.input_msg_edit = QPlainTextEdit(input_tab)
        self.input_msg_edit.setFixedHeight(80)
        i_form.addRow("", self.show_input_chk)
        i_form.addRow("Title:", self.input_title_edit)
        i_form.addRow("Input message:", self.input_msg_edit)
        self.tabs.addTab(input_tab, "Input Message")

        # Tab 3: Error Alert
        err_tab = QWidget(self.tabs)
        e_form = QFormLayout(err_tab)
        e_form.setSpacing(8)
        self.show_error_chk = QCheckBox("Show error alert after invalid data is entered", err_tab)
        self.show_error_chk.setChecked(True)
        self.alert_style_combo = QComboBox(err_tab)
        self.alert_style_combo.addItem("Stop", "stop")
        self.alert_style_combo.addItem("Warning", "warning")
        self.alert_style_combo.addItem("Information", "information")
        self.error_title_edit = QLineEdit(err_tab)
        self.error_msg_edit = QPlainTextEdit(err_tab)
        self.error_msg_edit.setFixedHeight(80)
        e_form.addRow("", self.show_error_chk)
        e_form.addRow("Style:", self.alert_style_combo)
        e_form.addRow("Title:", self.error_title_edit)
        e_form.addRow("Error message:", self.error_msg_edit)
        self.tabs.addTab(err_tab, "Error Alert")

        layout.addWidget(self.tabs, 1)

        self.error_lbl = QLabel("", self)
        self.error_lbl.setStyleSheet("color: #C42B1C; font-size: 8.5pt;")
        self.error_lbl.hide()
        layout.addWidget(self.error_lbl)

        btns = QHBoxLayout()
        clear_btn = QPushButton("Clear All", self)
        clear_btn.clicked.connect(self._clear_validation)
        btns.addWidget(clear_btn)
        btns.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self.accept)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(ok_btn)
        btns.addWidget(cancel_btn)
        layout.addLayout(btns)

        ar, ac = self._bridge.active_cell()
        existing = self._bridge.get_validation_at(ar, ac)
        if existing is not None:
            self.configure_rule(**existing)
        self._sync_settings_fields()

    def _sync_settings_fields(self) -> None:
        dv_type = str(self.allow_combo.currentData())
        op = str(self.op_combo.currentData())
        needs_op = dv_type in ("whole", "decimal", "date", "time", "text_length")
        self.op_combo.setEnabled(needs_op)
        self.formula1_edit.setEnabled(dv_type != "any")
        self.formula2_edit.setEnabled(needs_op and op in ("between", "not_between"))
        self.dropdown_chk.setEnabled(dv_type == "list")

    def configure_rule(
        self,
        *,
        dv_type: str = "any",
        operator: str = "between",
        formula1: str | None = None,
        formula2: str | None = None,
        allow_blank: bool = True,
        show_dropdown: bool = True,
        show_input: bool = True,
        input_title: str = "",
        input_message: str = "",
        show_error: bool = True,
        alert_style: str = "stop",
        error_title: str = "",
        error_message: str = "",
        **_extra: Any,
    ) -> None:
        """Populate dialog tabs from an explicit Data Validation specification."""
        idx_t = self.allow_combo.findData(dv_type)
        if idx_t >= 0:
            self.allow_combo.setCurrentIndex(idx_t)
        idx_o = self.op_combo.findData(operator)
        if idx_o >= 0:
            self.op_combo.setCurrentIndex(idx_o)
        self.formula1_edit.setText(formula1 or "")
        self.formula2_edit.setText(formula2 or "")
        self.allow_blank_chk.setChecked(bool(allow_blank))
        self.dropdown_chk.setChecked(bool(show_dropdown))
        self.show_input_chk.setChecked(bool(show_input))
        self.input_title_edit.setText(input_title)
        self.input_msg_edit.setPlainText(input_message)
        self.show_error_chk.setChecked(bool(show_error))
        idx_a = self.alert_style_combo.findData(alert_style)
        if idx_a >= 0:
            self.alert_style_combo.setCurrentIndex(idx_a)
        self.error_title_edit.setText(error_title)
        self.error_msg_edit.setPlainText(error_message)
        self._sync_settings_fields()

    def _clear_validation(self) -> None:
        r0, c0, r1, c1 = self._range
        self._bridge.delete_validation(r0, c0, r1, c1)
        super().accept()

    def accept(self) -> None:
        rule = {
            "dv_type": str(self.allow_combo.currentData()),
            "operator": str(self.op_combo.currentData()),
            "formula1": self.formula1_edit.text().strip() or None,
            "formula2": self.formula2_edit.text().strip() or None,
            "allow_blank": self.allow_blank_chk.isChecked(),
            "show_dropdown": self.dropdown_chk.isChecked(),
            "show_input": self.show_input_chk.isChecked(),
            "input_title": self.input_title_edit.text(),
            "input_message": self.input_msg_edit.toPlainText(),
            "show_error": self.show_error_chk.isChecked(),
            "alert_style": str(self.alert_style_combo.currentData()),
            "error_title": self.error_title_edit.text(),
            "error_message": self.error_msg_edit.toPlainText(),
        }
        try:
            self._bridge.set_validation(self._sqref, rule)
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()
            return
        super().accept()
