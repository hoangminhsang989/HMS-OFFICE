"""Office16-styled Excel Solver Parameters Dialog."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.data_tools.solver_engine import (
    SolverConstraint,
    SolverModel,
    SolverResult,
    generate_answer_report,
    solve_workbook_model,
)
from hms_excel.ui.theme import (
    CELL_TEXT_COLOR,
    EXCEL_GREEN,
    EXCEL_GREEN_DARK,
    GRID_BG_COLOR,
    GRID_LINE_COLOR,
    HEADER_BG_COLOR,
    SUBTLE_TEXT_COLOR,
    UI_FONT_FAMILY,
    UI_FONT_PT,
)


class SolverDialog(QDialog):
    """Solver Parameters UI configuring Objective, Variable Cells, Constraints & Solving Method."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._constraints: list[SolverConstraint] = []
        self.last_result: SolverResult | None = None
        ar, ac = bridge.active_cell()

        self.setWindowTitle("Solver Parameters")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 460)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit, QComboBox, QListWidget {{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; background: #FFFFFF; border-radius: 2px; }}"
            f"QPushButton {{ padding: 4px 12px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
            f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        form = QFormLayout()
        form.setSpacing(6)
        self.obj_edit = QLineEdit(coord_to_a1(ar, ac), self)
        form.addRow("Set Objective:", self.obj_edit)

        sense_row = QHBoxLayout()
        self.max_radio = QRadioButton("Max", self)
        self.min_radio = QRadioButton("Min", self)
        self.val_radio = QRadioButton("Value Of:", self)
        self.max_radio.setChecked(True)
        grp = QButtonGroup(self)
        grp.addButton(self.max_radio)
        grp.addButton(self.min_radio)
        grp.addButton(self.val_radio)
        self.target_val_edit = QLineEdit("0", self)
        self.target_val_edit.setFixedWidth(78)
        sense_row.addWidget(self.max_radio)
        sense_row.addWidget(self.min_radio)
        sense_row.addWidget(self.val_radio)
        sense_row.addWidget(self.target_val_edit)
        sense_row.addStretch(1)
        form.addRow("To:", sense_row)

        self.vars_edit = QLineEdit("", self)
        self.vars_edit.setPlaceholderText("e.g. A2:B2 or B2,C2")
        form.addRow("By Changing Variable Cells:", self.vars_edit)
        root.addLayout(form)

        root.addWidget(QLabel("Subject to the Constraints:", self))
        add_row = QHBoxLayout()
        self.con_cell_edit = QLineEdit("", self)
        self.con_cell_edit.setPlaceholderText("Cell (e.g. C5)")
        self.con_op_combo = QComboBox(self)
        for op in ("<=", ">=", "=", "int", "bin", "dif"):
            self.con_op_combo.addItem(op, op)
        self.con_rhs_edit = QLineEdit("", self)
        self.con_rhs_edit.setPlaceholderText("RHS (e.g. 100 or D5)")
        add_btn = QPushButton("Add", self)
        add_btn.clicked.connect(self._add_constraint)
        del_btn = QPushButton("Delete", self)
        del_btn.clicked.connect(self._del_constraint)
        add_row.addWidget(self.con_cell_edit, 2)
        add_row.addWidget(self.con_op_combo, 1)
        add_row.addWidget(self.con_rhs_edit, 2)
        add_row.addWidget(add_btn)
        add_row.addWidget(del_btn)
        root.addLayout(add_row)

        self.con_list = QListWidget(self)
        root.addWidget(self.con_list, 1)

        self.non_neg_chk = QCheckBox("Make Unconstrained Variables Non-Negative", self)
        self.non_neg_chk.setChecked(True)
        self.answer_report_chk = QCheckBox("Generate Answer Report worksheet", self)
        root.addWidget(self.non_neg_chk)
        root.addWidget(self.answer_report_chk)

        method_row = QHBoxLayout()
        method_row.addWidget(QLabel("Select a Solving Method:", self))
        self.method_combo = QComboBox(self)
        self.method_combo.addItem("Simplex LP", "simplex_lp")
        self.method_combo.addItem("GRG Nonlinear", "grg_nonlinear")
        self.method_combo.addItem("Evolutionary", "evolutionary")
        method_row.addWidget(self.method_combo, 1)
        root.addLayout(method_row)

        self.status_lbl = QLabel("", self)
        self.status_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        self.status_lbl.setWordWrap(True)
        root.addWidget(self.status_lbl)

        btns = QHBoxLayout()
        btns.addStretch(1)
        solve_btn = QPushButton("Solve", self)
        solve_btn.setObjectName("primaryBtn")
        solve_btn.clicked.connect(self.accept)
        close_btn = QPushButton("Close", self)
        close_btn.clicked.connect(self.reject)
        btns.addWidget(solve_btn)
        btns.addWidget(close_btn)
        root.addLayout(btns)

    def add_constraint(self, cell: str, op: str, rhs: str | float | None = None) -> None:
        con = SolverConstraint(cell=cell, op=op, rhs=rhs)
        self._constraints.append(con)
        rhs_txt = "" if op in ("int", "bin", "dif") else f" {rhs}"
        item = QListWidgetItem(f"{cell} {op}{rhs_txt}", self.con_list)
        item.setData(Qt.ItemDataRole.UserRole, len(self._constraints) - 1)

    def _add_constraint(self) -> None:
        c = self.con_cell_edit.text().strip()
        if not c:
            return
        op = str(self.con_op_combo.currentData())
        rhs = self.con_rhs_edit.text().strip()
        self.add_constraint(c, op, rhs)
        self.con_cell_edit.clear()
        self.con_rhs_edit.clear()

    def _del_constraint(self) -> None:
        row = self.con_list.currentRow()
        if row >= 0:
            self.con_list.takeItem(row)
            self._constraints.pop(row)

    def build_model(self) -> SolverModel:
        sense = "max" if self.max_radio.isChecked() else ("min" if self.min_radio.isChecked() else "value")
        return SolverModel(
            objective_cell=self.obj_edit.text().strip(),
            sense=sense,
            target_value=float(self.target_val_edit.text().strip() or "0"),
            changing_cells=[self.vars_edit.text().strip()],
            constraints=list(self._constraints),
            method=str(self.method_combo.currentData()),
            assume_non_negative=self.non_neg_chk.isChecked(),
        )

    def run_solve(self) -> SolverResult | None:
        try:
            model = self.build_model()
            res = solve_workbook_model(self._bridge, model, apply_solution=True)
            self.last_result = res
            if self.answer_report_chk.isChecked():
                generate_answer_report(self._bridge, model, res)
            self.status_lbl.setText(
                f"{'Solved' if res.success else 'Stopped'} ({res.method}): "
                f"obj {res.original_objective:g} -> {res.final_objective:g} ({res.message})"
            )
            return res
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Solver error: {exc}")
            return None

    def accept(self) -> None:
        res = self.run_solve()
        if res is not None and res.success:
            super().accept()
