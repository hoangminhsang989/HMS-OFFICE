"""Office16-styled Find & Replace dialog (Ctrl+F / Ctrl+H)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QSignalBlocker, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTabBar,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.localize import say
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


class FindReplaceDialog(QDialog):
    """Non-blocking/modal Find and Replace dialog backed by ``WorkbookBridge``."""

    match_selected = Signal(str, int, int)
    replaced_count = Signal(int)

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        initial_tab: str = "find",
        grid_canvas: GridCanvas | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._grid_canvas = (
            grid_canvas
            if grid_canvas is not None
            else getattr(parent, "grid_canvas", None)
        )
        self._results: list[tuple[str, int, int, str, str, str]] = []
        self._user_changed_look_in = False

        self.setWindowTitle("Find and Replace")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumWidth(500)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLabel {{ color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 4px 6px; border-radius: 2px; }}"
            f"QLineEdit:focus, QComboBox:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 12px; border-radius: 2px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
            f"QTabBar::tab {{ background: {HEADER_BG_COLOR}; color: {CELL_TEXT_COLOR}; padding: 6px 16px; border: 1px solid {GRID_LINE_COLOR}; border-bottom: none; border-top-left-radius: 3px; border-top-right-radius: 3px; margin-right: 2px; }}"
            f"QTabBar::tab:selected {{ background: {GRID_BG_COLOR}; color: {EXCEL_GREEN}; font-weight: 600; border-top: 2px solid {EXCEL_GREEN}; }}"
            f"QTableWidget {{ gridline-color: {GRID_LINE_COLOR}; border: 1px solid {GRID_LINE_COLOR}; background: #FFFFFF; }}"
            f"QHeaderView::section {{ background: {HEADER_BG_COLOR}; color: {CELL_TEXT_COLOR}; border: none; border-right: 1px solid {GRID_LINE_COLOR}; border-bottom: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        self.tabs = QTabBar(self)
        self.tabs.addTab("Find")
        self.tabs.addTab("Replace")
        self.tabs.setExpanding(False)
        root.addWidget(self.tabs)

        form = QFormLayout()
        form.setContentsMargins(0, 4, 0, 2)
        form.setSpacing(6)

        self.find_input = QLineEdit(self)
        self.find_input.setPlaceholderText("Text or wildcard (*, ?, ~*, ~?, ~~)")
        form.addRow("Find what:", self.find_input)

        self.replace_label = QLabel("Replace with:", self)
        self.replace_input = QLineEdit(self)
        self.replace_input.setPlaceholderText("Replacement text")
        form.addRow(self.replace_label, self.replace_input)
        root.addLayout(form)

        opts_grid = QGridLayout()
        opts_grid.setContentsMargins(0, 2, 0, 2)
        opts_grid.setHorizontalSpacing(12)
        opts_grid.setVerticalSpacing(6)

        self.within_combo = QComboBox(self)
        self.within_combo.addItem("Sheet", False)
        self.within_combo.addItem("Workbook", True)

        self.search_order_combo = QComboBox(self)
        self.search_order_combo.addItem("By Rows", False)
        self.search_order_combo.addItem("By Columns", True)

        self.look_in_combo = QComboBox(self)
        self.look_in_combo.addItem("Values", "values")
        self.look_in_combo.addItem("Formulas", "formulas")
        self.look_in_combo.addItem("Comments", "comments")

        self.match_case_chk = QCheckBox("Match case", self)
        self.match_entire_chk = QCheckBox("Match entire cell contents", self)

        opts_grid.addWidget(QLabel("Within:", self), 0, 0)
        opts_grid.addWidget(self.within_combo, 0, 1)
        opts_grid.addWidget(self.match_case_chk, 0, 2)

        opts_grid.addWidget(QLabel("Search:", self), 1, 0)
        opts_grid.addWidget(self.search_order_combo, 1, 1)
        opts_grid.addWidget(self.match_entire_chk, 1, 2)

        opts_grid.addWidget(QLabel("Look in:", self), 2, 0)
        opts_grid.addWidget(self.look_in_combo, 2, 1)
        opts_grid.setColumnStretch(1, 1)
        opts_grid.setColumnStretch(2, 1)
        root.addLayout(opts_grid)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(6)

        self.replace_all_btn = QPushButton("Replace All", self)
        self.replace_btn = QPushButton("Replace", self)
        self.find_all_btn = QPushButton("Find All", self)
        self.find_next_btn = QPushButton("Find Next", self)
        self.find_next_btn.setObjectName("primaryBtn")
        self.find_next_btn.setDefault(True)
        self.close_btn = QPushButton("Close", self)

        btn_row.addWidget(self.replace_all_btn)
        btn_row.addWidget(self.replace_btn)
        btn_row.addStretch(1)
        btn_row.addWidget(self.find_all_btn)
        btn_row.addWidget(self.find_next_btn)
        btn_row.addWidget(self.close_btn)
        root.addLayout(btn_row)

        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.status_label)

        self.results_table = QTableWidget(0, 4, self)
        self.results_table.setHorizontalHeaderLabels(["Sheet", "Cell", "Value", "Formula"])
        self.results_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.results_table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.results_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.results_table.verticalHeader().setVisible(False)
        self.results_table.setMinimumHeight(140)
        header = self.results_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        root.addWidget(self.results_table, 1)

        self.tabs.currentChanged.connect(self._on_tab_changed)
        self.look_in_combo.activated.connect(self._mark_look_in_touched)
        self.look_in_combo.currentIndexChanged.connect(self._on_look_in_changed)
        self.find_input.returnPressed.connect(self.find_next)
        self.find_next_btn.clicked.connect(self.find_next)
        self.find_all_btn.clicked.connect(self.find_all)
        self.replace_btn.clicked.connect(self.replace_one)
        self.replace_all_btn.clicked.connect(self.replace_all)
        self.close_btn.clicked.connect(self.close)
        self.results_table.cellClicked.connect(self._on_result_activated)
        self.results_table.cellDoubleClicked.connect(self._on_result_activated)
        self.results_table.currentCellChanged.connect(self._on_current_cell_changed)

        self.set_mode(initial_tab)

    def _mark_look_in_touched(self, _idx: int) -> None:
        self._user_changed_look_in = True

    def _on_look_in_changed(self, _idx: int) -> None:
        if (
            self.current_mode() == "replace"
            and self.look_in_combo.currentData() == "comments"
        ):
            self.status_label.setText("Replacing in cell comments is not supported.")
        elif self.status_label.text() in (
            "Replacing in cell comments is not supported.",
            say("Replacing in cell comments is not supported."),
        ):
            self.status_label.clear()

    def current_mode(self) -> str:
        return "replace" if self.tabs.currentIndex() == 1 else "find"

    def set_mode(self, mode: str) -> None:
        is_replace = mode.strip().lower() == "replace"
        idx = 1 if is_replace else 0
        if self.tabs.currentIndex() != idx:
            with QSignalBlocker(self.tabs):
                self.tabs.setCurrentIndex(idx)
        self._apply_mode_ui(is_replace)

    def _on_tab_changed(self, index: int) -> None:
        self._apply_mode_ui(index == 1)

    def _apply_mode_ui(self, is_replace: bool) -> None:
        self.replace_label.setVisible(is_replace)
        self.replace_input.setVisible(is_replace)
        self.replace_btn.setVisible(is_replace)
        self.replace_all_btn.setVisible(is_replace)
        if not self._user_changed_look_in:
            target = "formulas" if is_replace else "values"
            found_idx = self.look_in_combo.findData(target)
            if found_idx >= 0:
                self.look_in_combo.setCurrentIndex(found_idx)
        self._on_look_in_changed(self.look_in_combo.currentIndex())

    def find_options(self) -> dict[str, Any]:
        return {
            "query": self.find_input.text(),
            "match_case": self.match_case_chk.isChecked(),
            "match_entire_cell": self.match_entire_chk.isChecked(),
            "look_in": self.look_in_combo.currentData(),
            "by_columns": bool(self.search_order_combo.currentData()),
            "whole_workbook": bool(self.within_combo.currentData()),
        }

    def results(self) -> list[tuple[str, int, int, str, str, str]]:
        return list(self._results)

    def _jump_to_match(self, sheet: str, row: int, col: int) -> None:
        if sheet.lower() != self._bridge.active_sheet().lower():
            self._bridge.set_active_sheet(sheet)
        self._bridge.set_selection((row, col))
        if self._grid_canvas is not None:
            self._grid_canvas.ensure_visible(row, col)
        self.match_selected.emit(sheet, row, col)

    def _populate_results_table(
        self, matches: list[tuple[str, int, int, str, str, str]]
    ) -> None:
        self._results = list(matches)
        look_in_comments = self.look_in_combo.currentData() == "comments"
        with QSignalBlocker(self.results_table):
            self.results_table.setRowCount(len(matches))
            for idx, (sheet, r, c, a1, display, raw) in enumerate(matches):
                hidden = self._bridge.is_cell_formula_hidden(r, c, sheet=sheet)
                formula_text = "" if hidden else (raw if raw.startswith("=") else "")
                value_text = display
                if not value_text and look_in_comments:
                    cmt = self._bridge.get_cell_comment(r, c, sheet=sheet)
                    if cmt:
                        value_text = "[Comment] " + " ".join(cmt.splitlines())
                self.results_table.setItem(idx, 0, QTableWidgetItem(sheet))
                self.results_table.setItem(idx, 1, QTableWidgetItem(a1))
                self.results_table.setItem(idx, 2, QTableWidgetItem(value_text))
                self.results_table.setItem(idx, 3, QTableWidgetItem(formula_text))

    def _on_result_activated(self, row_idx: int, _col_idx: int) -> None:
        if 0 <= row_idx < len(self._results):
            sheet, r, c, _a1, _disp, _raw = self._results[row_idx]
            self._jump_to_match(sheet, r, c)

    def _on_current_cell_changed(
        self,
        cur_row: int,
        cur_col: int,
        _prev_row: int,
        _prev_col: int,
    ) -> None:
        if cur_row >= 0:
            self._on_result_activated(cur_row, cur_col)

    def find_all(self) -> list[tuple[str, int, int, str, str, str]]:
        opts = self.find_options()
        if not opts["query"]:
            self._populate_results_table([])
            self.status_label.setText("Enter text to find.")
            return []
        matches = self._bridge.find_cells(
            opts["query"],
            match_case=opts["match_case"],
            match_entire_cell=opts["match_entire_cell"],
            look_in=opts["look_in"],
            by_columns=opts["by_columns"],
            whole_workbook=opts["whole_workbook"],
        )
        self._populate_results_table(matches)
        if matches:
            self.status_label.setText(f"{len(matches)} cell(s) found.")
        else:
            self.status_label.setText("No matching cells found.")
        return matches

    def find_next(self) -> tuple[str, int, int, str, str, str] | None:
        opts = self.find_options()
        if not opts["query"]:
            self.status_label.setText("Enter text to find.")
            return None
        match = self._bridge.find_next(
            opts["query"],
            from_cell=self._bridge.active_cell(),
            match_case=opts["match_case"],
            match_entire_cell=opts["match_entire_cell"],
            look_in=opts["look_in"],
            by_columns=opts["by_columns"],
            whole_workbook=opts["whole_workbook"],
        )
        if match is None:
            self.status_label.setText("No matching cells found.")
            return None
        sheet, r, c, a1, _disp, _raw = match
        self._jump_to_match(sheet, r, c)
        self.status_label.setText(f"Found at {sheet}!{a1}.")
        return match

    def replace_one(self) -> bool:
        opts = self.find_options()
        if opts["look_in"] == "comments":
            self.status_label.setText("Replacing in cell comments is not supported.")
            return False
        if not opts["query"]:
            self.status_label.setText("Enter text to find.")
            return False
        cur_r, cur_c = self._bridge.active_cell()
        try:
            replaced = self._bridge.replace_one(
                cur_r,
                cur_c,
                opts["query"],
                self.replace_input.text(),
                match_case=opts["match_case"],
                match_entire_cell=opts["match_entire_cell"],
                look_in=opts["look_in"],
            )
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return False
        if replaced:
            self.replaced_count.emit(1)
            nxt = self.find_next()
            if nxt is None:
                self.status_label.setText("Replaced 1 cell.")
            return True

        nxt = self.find_next()
        if nxt is not None:
            self.status_label.setText(f"Moved to {nxt[0]}!{nxt[3]}.")
        return False

    def replace_all(self) -> int:
        opts = self.find_options()
        if opts["look_in"] == "comments":
            self.status_label.setText("Replacing in cell comments is not supported.")
            return 0
        if not opts["query"]:
            self.status_label.setText("Enter text to find.")
            return 0
        try:
            count = self._bridge.replace_all(
                opts["query"],
                self.replace_input.text(),
                match_case=opts["match_case"],
                match_entire_cell=opts["match_entire_cell"],
                look_in=opts["look_in"],
                by_columns=opts["by_columns"],
                whole_workbook=opts["whole_workbook"],
            )
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return 0
        if self._results:
            self._populate_results_table(
                self._bridge.find_cells(
                    opts["query"],
                    match_case=opts["match_case"],
                    match_entire_cell=opts["match_entire_cell"],
                    look_in=opts["look_in"],
                    by_columns=opts["by_columns"],
                    whole_workbook=opts["whole_workbook"],
                )
            )
        if count > 0:
            self.status_label.setText(f"Made {count} replacement(s).")
            self.replaced_count.emit(count)
        else:
            self.status_label.setText("No matching cells replaced.")
        return count
