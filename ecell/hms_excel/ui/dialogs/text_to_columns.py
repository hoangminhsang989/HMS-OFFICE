"""Office16-styled Text to Columns wizard dialog (Delimited & Fixed Width)."""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from PySide6.QtCore import QSignalBlocker, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, break_positions_to_widths, coord_to_a1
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

if TYPE_CHECKING:
    from hms_excel.ui.grid_canvas import GridCanvas

_MAX_PREVIEW_ROWS = 50


def _parse_break_positions(text: str) -> list[int]:
    tokens = [tok for tok in re.split(r"[,\s;]+", text.strip()) if tok]
    if not tokens:
        return []
    positions: list[int] = []
    for tok in tokens:
        val = int(tok)
        if val <= 0:
            raise ValueError("Break positions must be positive integers")
        positions.append(val)
    return sorted(set(positions))


class TextToColumnsDialog(QDialog):
    """Convert selected single-column text into multiple columns atomically."""

    applied = Signal(tuple)

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        grid_canvas: GridCanvas | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._grid_canvas = (
            grid_canvas
            if grid_canvas is not None
            else getattr(parent, "grid_canvas", None)
        )
        r0, c0, r1, c1 = self._bridge.selection_range()
        self._r0 = min(r0, r1)
        self._c0 = min(c0, c1)
        self._r1 = max(r0, r1)
        self._c1 = max(c0, c1)
        self._multi_col_selected = self._c0 != self._c1

        self.setWindowTitle("Convert Text to Columns")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(560, 440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding: 10px 10px 8px 10px; font-weight: 600; }}"
            f"QGroupBox::title {{ subcontrol-origin: margin; left: 8px; padding: 0 4px; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
            f"QLineEdit:focus, QComboBox:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 14px; border-radius: 2px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
            f"QTableWidget {{ gridline-color: {GRID_LINE_COLOR}; border: 1px solid {GRID_LINE_COLOR}; background: #FFFFFF; }}"
            f"QHeaderView::section {{ background: {HEADER_BG_COLOR}; color: {CELL_TEXT_COLOR}; border: none; border-right: 1px solid {GRID_LINE_COLOR}; border-bottom: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(14, 12, 14, 12)
        root.setSpacing(10)

        range_text = (
            coord_to_a1(self._r0, self._c0)
            if (self._r0 == self._r1 and self._c0 == self._c1)
            else f"{coord_to_a1(self._r0, self._c0)}:{coord_to_a1(self._r1, self._c1)}"
        )
        self.source_label = QLabel(f"Source range: {range_text}", self)
        self.source_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-weight: 600;")
        root.addWidget(self.source_label)

        mode_box = QGroupBox("Original Data Type", self)
        mode_layout = QHBoxLayout(mode_box)
        mode_layout.setSpacing(18)
        self.delimited_radio = QRadioButton("Delimited", mode_box)
        self.fixed_width_radio = QRadioButton("Fixed width", mode_box)
        self.delimited_radio.setChecked(True)
        self._mode_group = QButtonGroup(self)
        self._mode_group.addButton(self.delimited_radio)
        self._mode_group.addButton(self.fixed_width_radio)
        mode_layout.addWidget(self.delimited_radio)
        mode_layout.addWidget(self.fixed_width_radio)
        mode_layout.addStretch(1)
        root.addWidget(mode_box)

        self._options_stack = QStackedWidget(self)
        self._options_stack.addWidget(self._build_delimited_page())
        self._options_stack.addWidget(self._build_fixed_page())
        root.addWidget(self._options_stack)

        preview_box = QGroupBox("Data Preview", self)
        preview_layout = QVBoxLayout(preview_box)
        self.preview_table = QTableWidget(0, 0, preview_box)
        self.preview_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.preview_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive
        )
        preview_layout.addWidget(self.preview_table)
        root.addWidget(preview_box, 1)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.finish_btn = QPushButton("Finish", self)
        self.finish_btn.setObjectName("primaryBtn")
        self.finish_btn.setDefault(True)
        self.cancel_btn = QPushButton("Cancel", self)
        btn_row.addWidget(self.finish_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.delimited_radio.toggled.connect(self._on_mode_toggled)
        for chk in (
            self.tab_chk,
            self.semicolon_chk,
            self.comma_chk,
            self.space_chk,
            self.other_chk,
            self.consecutive_delims_chk,
        ):
            chk.toggled.connect(self.refresh_preview)
        self.other_chk.toggled.connect(self._on_other_toggled)
        self.other_delim_edit.textChanged.connect(self.refresh_preview)
        self.text_qualifier_combo.currentIndexChanged.connect(self.refresh_preview)
        self.break_positions_edit.textChanged.connect(self.refresh_preview)
        self.finish_btn.clicked.connect(self.apply)
        self.cancel_btn.clicked.connect(self.reject)

        self.refresh_preview()
        if self._multi_col_selected:
            self.status_label.setText("HMS-ECELL can convert only one column at a time.")

    def _build_delimited_page(self) -> QGroupBox:
        box = QGroupBox("Delimiters & Text Qualifier", self)
        grid = QGridLayout(box)
        grid.setHorizontalSpacing(14)
        grid.setVerticalSpacing(6)

        self.tab_chk = QCheckBox("Tab", box)
        self.semicolon_chk = QCheckBox("Semicolon", box)
        self.comma_chk = QCheckBox("Comma", box)
        self.comma_chk.setChecked(True)
        self.space_chk = QCheckBox("Space", box)
        self.other_chk = QCheckBox("Other:", box)
        self.other_delim_edit = QLineEdit(box)
        self.other_delim_edit.setMaxLength(1)
        self.other_delim_edit.setFixedWidth(40)
        self.other_delim_edit.setEnabled(False)

        self.consecutive_delims_chk = QCheckBox("Treat consecutive delimiters as one", box)
        self.text_qualifier_combo = QComboBox(box)
        self.text_qualifier_combo.addItem('"', '"')
        self.text_qualifier_combo.addItem("'", "'")
        self.text_qualifier_combo.addItem("{none}", "")

        grid.addWidget(self.tab_chk, 0, 0)
        grid.addWidget(self.semicolon_chk, 0, 1)
        grid.addWidget(self.comma_chk, 1, 0)
        grid.addWidget(self.space_chk, 1, 1)

        other_row = QHBoxLayout()
        other_row.setContentsMargins(0, 0, 0, 0)
        other_row.addWidget(self.other_chk)
        other_row.addWidget(self.other_delim_edit)
        other_row.addStretch(1)
        grid.addLayout(other_row, 2, 0, 1, 2)

        grid.addWidget(self.consecutive_delims_chk, 0, 2, 1, 2)
        grid.addWidget(QLabel("Text qualifier:", box), 1, 2)
        grid.addWidget(self.text_qualifier_combo, 1, 3)
        grid.setColumnStretch(4, 1)
        return box

    def _build_fixed_page(self) -> QGroupBox:
        box = QGroupBox("Fixed Width Column Breaks", self)
        form = QFormLayout(box)
        form.setSpacing(6)
        self.break_positions_edit = QLineEdit(box)
        self.break_positions_edit.setText("5, 10")
        self.break_positions_edit.setPlaceholderText("e.g. 5, 10, 15")
        form.addRow("Break positions:", self.break_positions_edit)
        hint = QLabel("Comma-separated character offsets where columns split (e.g. 5, 10, 15).", box)
        hint.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        form.addRow("", hint)
        return box

    def _on_mode_toggled(self, delimited_checked: bool) -> None:
        self._options_stack.setCurrentIndex(0 if delimited_checked else 1)
        self.refresh_preview()

    def _on_other_toggled(self, checked: bool) -> None:
        self.other_delim_edit.setEnabled(bool(checked))
        self.refresh_preview()

    def mode(self) -> str:
        return "fixed" if self.fixed_width_radio.isChecked() else "delimited"

    def selected_delimiters(self) -> str:
        chars: list[str] = []
        if self.tab_chk.isChecked():
            chars.append("\t")
        if self.semicolon_chk.isChecked():
            chars.append(";")
        if self.comma_chk.isChecked():
            chars.append(",")
        if self.space_chk.isChecked():
            chars.append(" ")
        if self.other_chk.isChecked():
            other = self.other_delim_edit.text()
            if other:
                chars.append(other[0])
        return "".join(chars)

    def selected_text_qualifier(self) -> str | None:
        val = self.text_qualifier_combo.currentData()
        if isinstance(val, str) and val:
            return val
        return None

    def _collect_source_samples(self) -> list[str]:
        end_row = min(self._r1, self._r0 + _MAX_PREVIEW_ROWS - 1)
        sparse = {
            r: disp
            for r, _c, disp, _ in self._bridge.iter_non_empty_cells(
                self._r0, self._c0, end_row, self._c0
            )
        }
        return [sparse.get(r, "") for r in range(self._r0, end_row + 1)]

    def refresh_preview(self) -> None:
        samples = self._collect_source_samples()
        try:
            if self.mode() == "fixed":
                breaks = _parse_break_positions(self.break_positions_edit.text())
                if not breaks:
                    parsed_rows = [[s] if s else [] for s in samples]
                else:
                    widths = break_positions_to_widths(breaks)
                    parsed_rows = self._bridge.preview_text_to_columns(
                        samples,
                        mode="fixed",
                        split_widths=widths,
                    )
            else:
                parsed_rows = self._bridge.preview_text_to_columns(
                    samples,
                    mode="delimited",
                    delimiters=self.selected_delimiters(),
                    consecutive_delims_as_one=self.consecutive_delims_chk.isChecked(),
                    text_qualifier=self.selected_text_qualifier(),
                )
            if not self._multi_col_selected:
                self.status_label.clear()
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return

        max_cols = max((len(r) for r in parsed_rows), default=1)
        with QSignalBlocker(self.preview_table):
            self.preview_table.setRowCount(len(parsed_rows))
            self.preview_table.setColumnCount(max_cols)
            self.preview_table.setHorizontalHeaderLabels(
                [f"Col {i + 1}" for i in range(max_cols)]
            )
            for r_idx, row in enumerate(parsed_rows):
                for c_idx in range(max_cols):
                    val = row[c_idx] if c_idx < len(row) else ""
                    self.preview_table.setItem(r_idx, c_idx, QTableWidgetItem(val))

    def apply(self) -> bool:
        if self._multi_col_selected:
            self.status_label.setText("HMS-ECELL can convert only one column at a time.")
            return False

        try:
            if self.mode() == "fixed":
                breaks = _parse_break_positions(self.break_positions_edit.text())
                if not breaks:
                    self.status_label.setText("Enter at least one positive break position.")
                    return False
                bounds = self._bridge.text_to_columns(
                    self._r0,
                    self._c0,
                    self._r1,
                    mode="fixed",
                    break_positions=breaks,
                )
            else:
                bounds = self._bridge.text_to_columns(
                    self._r0,
                    self._c0,
                    self._r1,
                    mode="delimited",
                    delimiters=self.selected_delimiters(),
                    consecutive_delims_as_one=self.consecutive_delims_chk.isChecked(),
                    text_qualifier=self.selected_text_qualifier(),
                )
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return False

        self._bridge.set_selection((bounds[0], bounds[1]), [bounds])
        if self._grid_canvas is not None:
            self._grid_canvas.update()
        self.applied.emit(bounds)
        self.accept()
        return True
