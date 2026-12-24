"""Office16-styled Go To Special dialog (Ctrl+G / F5 -> Special)."""

from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtGui import QFont
from PySide6.QtCore import Signal
from PySide6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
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


class GoToSpecialDialog(QDialog):
    """Select cells by Excel ``XlCellType`` (Constants, Formulas, Blanks, LastCell, Visible)."""

    cells_selected = Signal(list)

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

        self.setWindowTitle("Go To Special")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(290)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding-top: 8px; font-weight: 600; }}"
            f"QGroupBox::title {{ subcontrol-origin: margin; left: 8px; padding: 0 4px; color: {CELL_TEXT_COLOR}; }}"
            f"QRadioButton {{ spacing: 6px; padding: 2px 0; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 14px; border-radius: 2px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        box = QGroupBox("Select", self)
        box_layout = QVBoxLayout(box)
        box_layout.setSpacing(6)

        self.constants_radio = QRadioButton("Constants", box)
        self.formulas_radio = QRadioButton("Formulas", box)
        self.blanks_radio = QRadioButton("Blanks", box)
        self.current_region_radio = QRadioButton("Current region", box)
        self.last_cell_radio = QRadioButton("Last cell", box)
        self.visible_radio = QRadioButton("Visible cells only", box)

        self._group = QButtonGroup(self)
        self._group.setExclusive(True)
        for radio in (
            self.constants_radio,
            self.formulas_radio,
            self.blanks_radio,
            self.current_region_radio,
            self.last_cell_radio,
            self.visible_radio,
        ):
            self._group.addButton(radio)
            box_layout.addWidget(radio)

        self.constants_radio.setChecked(True)
        root.addWidget(box)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.ok_btn = QPushButton("OK", self)
        self.ok_btn.setObjectName("primaryBtn")
        self.ok_btn.setDefault(True)
        self.cancel_btn = QPushButton("Cancel", self)
        btn_row.addWidget(self.ok_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.ok_btn.clicked.connect(self._on_accept_clicked)
        self.cancel_btn.clicked.connect(self.reject)

    def selected_cell_type(self) -> str:
        if self.formulas_radio.isChecked():
            return "formulas"
        if self.blanks_radio.isChecked():
            return "blanks"
        if self.current_region_radio.isChecked():
            return "current_region"
        if self.last_cell_radio.isChecked():
            return "last_cell"
        if self.visible_radio.isChecked():
            return "visible"
        return "constants"

    def set_cell_type(self, cell_type: str | int) -> None:
        if isinstance(cell_type, int):
            mapping = {
                2: self.constants_radio,
                4: self.blanks_radio,
                -4123: self.formulas_radio,
                11: self.last_cell_radio,
                12: self.visible_radio,
            }
            radio = mapping.get(cell_type)
            if radio is not None:
                radio.setChecked(True)
                return
            raise ValueError(f"Unknown XlCellType code: {cell_type}")

        norm = cell_type.strip().lower()
        str_map = {
            "constants": self.constants_radio,
            "xlcelltypeconstants": self.constants_radio,
            "formulas": self.formulas_radio,
            "xlcelltypeformulas": self.formulas_radio,
            "blanks": self.blanks_radio,
            "xlcelltypeblanks": self.blanks_radio,
            "current_region": self.current_region_radio,
            "currentregion": self.current_region_radio,
            "xlcelltypecurrentregion": self.current_region_radio,
            "last_cell": self.last_cell_radio,
            "lastcell": self.last_cell_radio,
            "xlcelltypelastcell": self.last_cell_radio,
            "visible": self.visible_radio,
            "xlcelltypevisible": self.visible_radio,
        }
        radio = str_map.get(norm)
        if radio is None:
            raise ValueError(f"Unknown XlCellType: {cell_type}")
        radio.setChecked(True)

    def apply_selection(self) -> list[tuple[int, int]]:
        sel_ranges = self._bridge.selection_ranges()
        is_single_cell = (
            len(sel_ranges) == 1
            and sel_ranges[0][0] == sel_ranges[0][2]
            and sel_ranges[0][1] == sel_ranges[0][3]
        )
        scan_ranges = None if is_single_cell else sel_ranges
        coords = self._bridge.go_to_special(
            self.selected_cell_type(),
            ranges=scan_ranges,
            select=True,
        )
        if coords:
            if self._grid_canvas is not None:
                self._grid_canvas.ensure_visible(*coords[0])
            self.status_label.setText(f"Selected {len(coords)} cell(s).")
            self.cells_selected.emit(coords)
        else:
            self.status_label.setText("No cells were found.")
        return coords

    def _on_accept_clicked(self) -> None:
        coords = self.apply_selection()
        if coords:
            self.accept()
