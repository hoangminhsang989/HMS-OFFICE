"""Power Query Editor and Workbook Queries & Connections dialogs."""

from __future__ import annotations

import json
import threading
from typing import Any

from PySide6.QtCore import QThread, Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge, a1_to_coord
from hms_excel.data_tools.power_query import (
    PowerQueryDefinition,
    QueryCancelledError,
    QueryStep,
    TabularData,
    build_query_snapshot,
    evaluate_all_queries_snapshot,
    evaluate_query,
    load_queries_from_workbook,
    load_query_to_sheet,
    parse_m_script,
    refresh_all_workbook,
    render_m_script,
    save_queries_to_workbook,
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


def _pq_style() -> str:
    return (
        f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
        f"QLineEdit, QComboBox, QPlainTextEdit, QListWidget, QTableWidget "
        f"{{ border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; background: #FFFFFF; border-radius: 2px; }}"
        f"QPushButton {{ padding: 4px 10px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
        f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
    )


def _coerce_scalar_literal(raw: str) -> Any:
    s = raw.strip()
    if not s or s.lower() == "null":
        return None
    if len(s) >= 2 and ((s[0] == '"' and s[-1] == '"') or (s[0] == "'" and s[-1] == "'")):
        return s[1:-1]
    low = s.lower()
    if low == "true":
        return True
    if low == "false":
        return False
    try:
        if any(ch in s for ch in (".", "e", "E")):
            return float(s)
        return int(s)
    except ValueError:
        return s


def _format_scalar_edit(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "true" if val else "false"
    return str(val)


def _format_step_label(idx: int, step: QueryStep) -> str:
    p = step.params
    if step.op in ("AddCalculatedColumn", "ConditionalColumn"):
        detail = str(p.get("name", ""))
    elif step.op == "FilterRows":
        detail = str(p["m_expr"]) if p.get("m_expr") else f"{p.get('column', '')} {p.get('op', '')} {p.get('value', '')}".strip()
    elif step.op == "MergeJoin":
        detail = f"-> {p.get('right_query', '')} ({p.get('join_kind', 'left')})"
    elif step.op == "NestedJoin":
        detail = f"-> {p.get('right_query', '')} [{p.get('new_column', '')}]"
    elif step.op == "ExpandTableColumn":
        detail = f"{p.get('column', '')} ({', '.join(str(x) for x in (p.get('columns') or []))})"
    elif step.op == "AppendQueries":
        detail = ", ".join(str(x) for x in (p.get("queries") or []))
    elif step.op == "ReplaceValue":
        detail = f"{p.get('old_value')!r} -> {p.get('new_value')!r}"
    elif step.op == "PivotColumns":
        detail = f"{p.get('attribute_col', '')} / {p.get('value_col', '')} ({p.get('agg', 'sum')})"
    elif step.op == "UnpivotColumns":
        cols = p.get("columns") or p.get("id_columns") or []
        detail = f"{p.get('mode', 'other')}: {', '.join(str(c) for c in cols)}"
    elif step.op in ("FillDown", "FillUp", "DistinctRows", "SelectColumns", "RemoveColumns", "ReorderColumns"):
        detail = ", ".join(str(c) for c in (p.get("columns") or []))
    elif step.op == "ChangeType":
        detail = ", ".join(f"{k}:{v}" for k, v in dict(p.get("col_types") or {}).items())
    elif step.op == "TransformColumns":
        detail = ", ".join(f"{t.get('column', '')}:{t.get('op') or t.get('m_fn', '')}" for t in (p.get("transforms") or []))
    elif step.op == "RenameColumns":
        detail = ", ".join(f"{a}->{b}" for a, b in (p.get("renames") or []))
    elif step.op == "GroupBy":
        detail = f"by ({', '.join(str(k) for k in (p.get('keys') or []))})"
    elif step.name:
        detail = step.name
    else:
        detail = ""
    return f"{idx}. {step.op}: {detail}" if detail else f"{idx}. {step.op}"


def _make_checkable_list(
    parent: QWidget,
    items: list[str],
    checked: set[str] | list[str] | None = None,
) -> QListWidget:
    lw = QListWidget(parent)
    checked_low = {str(x).lower() for x in (checked or ())}
    for idx, col in enumerate(items):
        it = QListWidgetItem(col, lw)
        it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
        is_chk = (col.lower() in checked_low) if checked is not None else (idx == 0)
        it.setCheckState(Qt.CheckState.Checked if is_chk else Qt.CheckState.Unchecked)
    return lw


def _checked_list_items(lw: QListWidget) -> list[str]:
    out: list[str] = []
    for i in range(lw.count()):
        it = lw.item(i)
        if it.checkState() == Qt.CheckState.Checked:
            out.append(it.text())
    return out


class CustomColumnWizardDialog(QDialog):
    """Visual wizard creating or editing a ``AddCalculatedColumn`` step."""

    def __init__(
        self,
        columns: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Custom Column")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 320)
        self.setStyleSheet(_pq_style())

        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.name_edit = QLineEdit(str(existing.params.get("name", "Custom")) if existing else "Custom", self)
        self.formula_edit = QLineEdit(
            str(existing.params.get("expression", "")) if existing else "", self
        )
        self.formula_edit.setPlaceholderText("e.g. [Qty] * [Price] or if [Amount] > 100 then \"Hi\" else \"Lo\"")
        form.addRow("New column name:", self.name_edit)
        form.addRow("Custom column formula:", self.formula_edit)
        lay.addLayout(form)

        lay.addWidget(QLabel("Available columns (double-click to insert):", self))
        self.col_list = QListWidget(self)
        for c in columns:
            self.col_list.addItem(c)
        self.col_list.itemDoubleClicked.connect(lambda it: self._insert_col(it.text()))
        lay.addWidget(self.col_list, 1)

        row = QHBoxLayout()
        ins_btn = QPushButton("Insert Column", self)
        ins_btn.clicked.connect(self._insert_selected_col)
        row.addWidget(ins_btn)
        row.addStretch(1)
        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        row.addWidget(box)
        lay.addLayout(row)

    def _insert_col(self, name: str) -> None:
        cur = self.formula_edit.text()
        sep = " " if cur and not cur.endswith(" ") else ""
        self.formula_edit.setText(f"{cur}{sep}[{name}]")

    def _insert_selected_col(self) -> None:
        it = self.col_list.currentItem()
        if it is not None:
            self._insert_col(it.text())

    def accept(self) -> None:
        if not self.name_edit.text().strip() or not self.formula_edit.text().strip():
            QMessageBox.warning(self, "Custom Column", "Enter both column name and formula.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        name = self.name_edit.text().strip()
        expr = self.formula_edit.text().strip()
        return QueryStep(op="AddCalculatedColumn", params={"name": name, "expression": expr})


class ConditionalColumnWizardDialog(QDialog):
    """Visual If / Else If / Else wizard creating or editing a ``ConditionalColumn`` step."""

    OPS = ("eq", "ne", "gt", "ge", "lt", "le", "contains", "startswith", "endswith", "isnull", "notnull")

    def __init__(
        self,
        columns: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._columns = list(columns)
        self.setWindowTitle("Add Conditional Column")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(580, 360)
        self.setStyleSheet(_pq_style())

        lay = QVBoxLayout(self)
        top = QFormLayout()
        self.name_edit = QLineEdit(
            str(existing.params.get("name", "Tier")) if existing else "Tier", self
        )
        top.addRow("New column name:", self.name_edit)
        lay.addLayout(top)

        self.clauses_table = QTableWidget(0, 4, self)
        self.clauses_table.setHorizontalHeaderLabels(["Column", "Operator", "Value", "Output"])
        self.clauses_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.clauses_table, 1)

        clause_btns = QHBoxLayout()
        self.add_clause_btn = QPushButton("+ Add Clause", self)
        self.add_clause_btn.clicked.connect(lambda: self.add_clause_row())
        self.del_clause_btn = QPushButton("Delete Clause", self)
        self.del_clause_btn.clicked.connect(self._remove_selected_clause)
        clause_btns.addWidget(self.add_clause_btn)
        clause_btns.addWidget(self.del_clause_btn)
        clause_btns.addStretch(1)
        lay.addLayout(clause_btns)

        else_form = QFormLayout()
        else_init = _format_scalar_edit(existing.params.get("else_value")) if existing else ""
        self.else_edit = QLineEdit(else_init, self)
        self.else_edit.setPlaceholderText("Optional fallback value (leave blank for null)")
        else_form.addRow("Otherwise:", self.else_edit)
        lay.addLayout(else_form)

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

        if existing and existing.params.get("clauses"):
            for cl in existing.params["clauses"]:
                self.add_clause_row(
                    column=str(cl.get("column", "")),
                    op=str(cl.get("op", "eq")),
                    value=_format_scalar_edit(cl.get("value")),
                    output=_format_scalar_edit(cl.get("output")),
                )
        else:
            self.add_clause_row()

    def add_clause_row(
        self,
        column: str = "",
        op: str = "gt",
        value: Any = "",
        output: Any = "",
    ) -> int:
        row = self.clauses_table.rowCount()
        self.clauses_table.insertRow(row)

        col_combo = QComboBox(self.clauses_table)
        col_combo.setEditable(True)
        for c in self._columns:
            col_combo.addItem(c)
        if column:
            idx = col_combo.findText(column)
            if idx >= 0:
                col_combo.setCurrentIndex(idx)
            else:
                col_combo.setCurrentText(column)
        elif self._columns:
            col_combo.setCurrentIndex(0)

        op_combo = QComboBox(self.clauses_table)
        for o in self.OPS:
            op_combo.addItem(o, o)
        oidx = op_combo.findData(op)
        if oidx >= 0:
            op_combo.setCurrentIndex(oidx)

        val_edit = QLineEdit(_format_scalar_edit(value) if not isinstance(value, str) else value, self.clauses_table)
        out_edit = QLineEdit(_format_scalar_edit(output) if not isinstance(output, str) else output, self.clauses_table)

        self.clauses_table.setCellWidget(row, 0, col_combo)
        self.clauses_table.setCellWidget(row, 1, op_combo)
        self.clauses_table.setCellWidget(row, 2, val_edit)
        self.clauses_table.setCellWidget(row, 3, out_edit)
        return row

    def _remove_selected_clause(self) -> None:
        row = self.clauses_table.currentRow()
        if row >= 0 and self.clauses_table.rowCount() > 1:
            self.clauses_table.removeRow(row)

    def accept(self) -> None:
        if not self.name_edit.text().strip():
            QMessageBox.warning(self, "Conditional Column", "Enter a column name.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        clauses: list[dict[str, Any]] = []
        for r in range(self.clauses_table.rowCount()):
            col_w = self.clauses_table.cellWidget(r, 0)
            op_w = self.clauses_table.cellWidget(r, 1)
            val_w = self.clauses_table.cellWidget(r, 2)
            out_w = self.clauses_table.cellWidget(r, 3)
            col_name = col_w.currentText().strip() if isinstance(col_w, QComboBox) else ""
            op_val = str(op_w.currentData()) if isinstance(op_w, QComboBox) else "eq"
            raw_v = val_w.text() if isinstance(val_w, QLineEdit) else ""
            raw_o = out_w.text() if isinstance(out_w, QLineEdit) else ""
            if not col_name:
                continue
            clauses.append(
                {
                    "column": col_name,
                    "op": op_val,
                    "value": _coerce_scalar_literal(raw_v),
                    "output": _coerce_scalar_literal(raw_o),
                }
            )
        return QueryStep(
            op="ConditionalColumn",
            params={
                "name": self.name_edit.text().strip(),
                "clauses": clauses,
                "else_value": _coerce_scalar_literal(self.else_edit.text()),
            },
        )


class MergeQueriesWizardDialog(QDialog):
    """Visual wizard configuring a ``MergeJoin`` step against another workbook query."""

    def __init__(
        self,
        left_columns: list[str],
        other_queries: dict[str, list[str]],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._other_queries = dict(other_queries)
        self.setWindowTitle("Merge Queries")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 260)
        self.setStyleSheet(_pq_style())

        form = QFormLayout(self)
        self.left_key_combo = QComboBox(self)
        self.left_key_combo.setEditable(True)
        self.left_key_combo.addItems(left_columns)

        self.right_query_combo = QComboBox(self)
        for qn in other_queries:
            self.right_query_combo.addItem(qn)

        self.right_key_combo = QComboBox(self)
        self.right_key_combo.setEditable(True)
        self.right_query_combo.currentTextChanged.connect(self._sync_right_cols)

        self.join_kind_combo = QComboBox(self)
        for lbl, jk in (
            ("Left Outer (all from left, matching from right)", "left"),
            ("Inner (only matching rows)", "inner"),
            ("Right Outer (all from right, matching from left)", "right"),
            ("Full Outer (all rows from both)", "full"),
        ):
            self.join_kind_combo.addItem(lbl, jk)

        self.prefix_edit = QLineEdit("", self)
        self.prefix_edit.setPlaceholderText("Optional column prefix (default: <Query>.)")

        form.addRow("Left Key Column:", self.left_key_combo)
        form.addRow("Right Query:", self.right_query_combo)
        form.addRow("Right Key Column:", self.right_key_combo)
        form.addRow("Join Kind:", self.join_kind_combo)
        form.addRow("Column Prefix:", self.prefix_edit)

        self._sync_right_cols(self.right_query_combo.currentText())

        if existing:
            p = existing.params
            if p.get("left_key"):
                self.left_key_combo.setCurrentText(str(p["left_key"]))
            if p.get("right_query"):
                idx = self.right_query_combo.findText(str(p["right_query"]))
                if idx >= 0:
                    self.right_query_combo.setCurrentIndex(idx)
            if p.get("right_key"):
                self.right_key_combo.setCurrentText(str(p["right_key"]))
            if p.get("join_kind"):
                jidx = self.join_kind_combo.findData(str(p["join_kind"]).lower())
                if jidx >= 0:
                    self.join_kind_combo.setCurrentIndex(jidx)
            if "prefix" in p:
                self.prefix_edit.setText(str(p["prefix"]))

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        form.addRow("", box)

    def _sync_right_cols(self, qname: str) -> None:
        self.right_key_combo.clear()
        self.right_key_combo.addItems(self._other_queries.get(qname, []))

    def accept(self) -> None:
        if (
            not self.right_query_combo.currentText().strip()
            or not self.left_key_combo.currentText().strip()
            or not self.right_key_combo.currentText().strip()
        ):
            QMessageBox.warning(self, "Merge Queries", "Select right query and join keys.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        rq = self.right_query_combo.currentText().strip()
        params: dict[str, Any] = {
            "right_query": rq,
            "left_key": self.left_key_combo.currentText().strip(),
            "right_key": self.right_key_combo.currentText().strip(),
            "join_kind": str(self.join_kind_combo.currentData()),
        }
        pref = self.prefix_edit.text().strip()
        if pref:
            params["prefix"] = pref
        return QueryStep(op="MergeJoin", params=params)


class AppendQueriesWizardDialog(QDialog):
    """Visual wizard configuring an ``AppendQueries`` step."""

    def __init__(
        self,
        other_query_names: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Append Queries")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(380, 260)
        self.setStyleSheet(_pq_style())

        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Select tables/queries to append after current table:", self))
        self.queries_list = QListWidget(self)
        checked = {str(n).lower() for n in (existing.params.get("queries", []) if existing else [])}
        for qn in other_query_names:
            it = QListWidgetItem(qn, self.queries_list)
            it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            it.setCheckState(
                Qt.CheckState.Checked if qn.lower() in checked else Qt.CheckState.Unchecked
            )
        lay.addWidget(self.queries_list, 1)

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def accept(self) -> None:
        chosen = self.selected_queries()
        if not chosen:
            QMessageBox.warning(self, "Append Queries", "Check at least one query to append.")
            return
        super().accept()

    def selected_queries(self) -> list[str]:
        out: list[str] = []
        for i in range(self.queries_list.count()):
            it = self.queries_list.item(i)
            if it.checkState() == Qt.CheckState.Checked:
                out.append(it.text())
        return out

    def to_step(self) -> QueryStep:
        return QueryStep(op="AppendQueries", params={"queries": self.selected_queries()})


class _JsonStepEditDialog(QDialog):
    """Generic parameter editor for steps like FilterRows / SortRows."""

    def __init__(self, step: QueryStep, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._step = step
        self.setWindowTitle(f"Edit Step: {step.op}")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(420, 240)
        self.setStyleSheet(_pq_style())
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"Step parameters JSON ({step.op}):", self))
        self.json_edit = QPlainTextEdit(json.dumps(step.params, indent=2, ensure_ascii=False), self)
        self.json_edit.setFont(QFont("Consolas", 9))
        lay.addWidget(self.json_edit, 1)
        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def accept(self) -> None:
        try:
            parsed = json.loads(self.json_edit.toPlainText())
            if not isinstance(parsed, dict):
                raise ValueError("JSON root must be an object")
            self._parsed = parsed
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Invalid Step JSON", str(exc))
            return
        super().accept()

    def to_step(self) -> QueryStep:
        return QueryStep(op=self._step.op, params=self._parsed, name=self._step.name)


class ColumnSelectDialog(QDialog):
    """Reusable multi-column selector wizard for FillDown / FillUp / DistinctRows."""

    def __init__(
        self,
        title: str,
        columns: list[str],
        op: str,
        existing: QueryStep | None = None,
        allow_empty: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._op = existing.op if existing else op
        self._allow_empty = allow_empty
        self.setWindowTitle(title)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(360, 280)
        self.setStyleSheet(_pq_style())
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Select target columns:", self))
        preset = list(existing.params.get("columns", [])) if existing else None
        self.cols_list = _make_checkable_list(self, columns, checked=preset)
        lay.addWidget(self.cols_list, 1)
        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def accept(self) -> None:
        if not self._allow_empty and not _checked_list_items(self.cols_list):
            QMessageBox.warning(self, self.windowTitle(), "Select at least one column.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        return QueryStep(op=self._op, params={"columns": _checked_list_items(self.cols_list)})


class ReplaceValuesWizardDialog(QDialog):
    """Visual wizard creating or editing a ``ReplaceValue`` (Table.ReplaceValue) step."""

    def __init__(
        self,
        columns: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Replace Values")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(420, 320)
        self.setStyleSheet(_pq_style())
        lay = QVBoxLayout(self)
        form = QFormLayout()
        self.old_edit = QLineEdit(_format_scalar_edit(existing.params.get("old_value")) if existing else "", self)
        self.old_edit.setPlaceholderText("Value to find (leave blank or 'null' for null)")
        self.new_edit = QLineEdit(_format_scalar_edit(existing.params.get("new_value")) if existing else "", self)
        self.new_edit.setPlaceholderText("Replace with (leave blank or 'null' for null)")
        self.match_entire_chk = QCheckBox("Match entire cell contents (Replacer.ReplaceValue)", self)
        self.match_entire_chk.setChecked(bool(existing.params.get("match_entire", False)) if existing else False)
        form.addRow("Value to find:", self.old_edit)
        form.addRow("Replace with:", self.new_edit)
        form.addRow("", self.match_entire_chk)
        lay.addLayout(form)
        lay.addWidget(QLabel("Columns:", self))
        preset = list(existing.params.get("columns", [])) if existing else None
        self.cols_list = _make_checkable_list(self, columns, checked=preset)
        lay.addWidget(self.cols_list, 1)
        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def accept(self) -> None:
        if not _checked_list_items(self.cols_list):
            QMessageBox.warning(self, "Replace Values", "Select at least one column.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        return QueryStep(
            op="ReplaceValue",
            params={
                "columns": _checked_list_items(self.cols_list),
                "old_value": _coerce_scalar_literal(self.old_edit.text()),
                "new_value": _coerce_scalar_literal(self.new_edit.text()),
                "match_entire": self.match_entire_chk.isChecked(),
            },
        )


class PivotUnpivotWizardDialog(QDialog):
    """Visual wizard for ``Table.Pivot``, ``Table.UnpivotOtherColumns``, and ``Table.Unpivot``."""

    def __init__(
        self,
        columns: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Pivot / Unpivot Columns")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 360)
        self.setStyleSheet(_pq_style())
        lay = QVBoxLayout(self)

        top = QFormLayout()
        self.mode_combo = QComboBox(self)
        self.mode_combo.addItem("Unpivot Other Columns (keep checked ID columns)", "unpivot_other")
        self.mode_combo.addItem("Unpivot Selected Columns (unpivot checked columns)", "unpivot_selected")
        self.mode_combo.addItem("Pivot Column (values become column headers)", "pivot")
        top.addRow("Operation:", self.mode_combo)
        lay.addLayout(top)

        self.stack = QStackedWidget(self)
        # Page 0: Unpivot
        unp_w = QWidget(self)
        unp_l = QVBoxLayout(unp_w)
        preset_unp = (
            list(existing.params.get("columns") or existing.params.get("id_columns") or [])
            if existing and existing.op == "UnpivotColumns"
            else None
        )
        self.unpivot_cols_list = _make_checkable_list(unp_w, columns, checked=preset_unp)
        unp_l.addWidget(QLabel("Select columns (ID columns to keep or columns to unpivot):", unp_w))
        unp_l.addWidget(self.unpivot_cols_list, 1)
        uf = QFormLayout()
        self.attr_name_edit = QLineEdit(
            str(existing.params.get("attribute_col", "Attribute")) if existing else "Attribute",
            unp_w,
        )
        self.val_name_edit = QLineEdit(
            str(existing.params.get("value_col", "Value")) if existing else "Value",
            unp_w,
        )
        uf.addRow("Attribute column name:", self.attr_name_edit)
        uf.addRow("Value column name:", self.val_name_edit)
        unp_l.addLayout(uf)
        self.stack.addWidget(unp_w)

        # Page 1: Pivot
        piv_w = QWidget(self)
        pf = QFormLayout(piv_w)
        self.pivot_attr_combo = QComboBox(piv_w)
        self.pivot_attr_combo.addItems(columns)
        self.pivot_val_combo = QComboBox(piv_w)
        self.pivot_val_combo.addItems(columns)
        if len(columns) > 1:
            self.pivot_val_combo.setCurrentIndex(1)
        self.pivot_agg_combo = QComboBox(piv_w)
        for lbl, key in (
            ("Sum (List.Sum)", "sum"),
            ("Average (List.Average)", "avg"),
            ("Count (List.Count)", "count"),
            ("Min (List.Min)", "min"),
            ("Max (List.Max)", "max"),
            ("Don't Aggregate", "none"),
        ):
            self.pivot_agg_combo.addItem(lbl, key)
        if existing and existing.op == "PivotColumns":
            ai = self.pivot_attr_combo.findText(str(existing.params.get("attribute_col", "")))
            if ai >= 0:
                self.pivot_attr_combo.setCurrentIndex(ai)
            vi = self.pivot_val_combo.findText(str(existing.params.get("value_col", "")))
            if vi >= 0:
                self.pivot_val_combo.setCurrentIndex(vi)
            gi = self.pivot_agg_combo.findData(str(existing.params.get("agg", "sum")).lower())
            if gi >= 0:
                self.pivot_agg_combo.setCurrentIndex(gi)
        pf.addRow("Names column (pivot headers):", self.pivot_attr_combo)
        pf.addRow("Values column:", self.pivot_val_combo)
        pf.addRow("Aggregate function:", self.pivot_agg_combo)
        self.stack.addWidget(piv_w)

        lay.addWidget(self.stack, 1)
        self.mode_combo.currentIndexChanged.connect(self._sync_stack)
        if existing and existing.op == "PivotColumns":
            self.mode_combo.setCurrentIndex(self.mode_combo.findData("pivot"))
        elif existing and existing.op == "UnpivotColumns" and str(existing.params.get("mode", "other")).lower() == "selected":
            self.mode_combo.setCurrentIndex(self.mode_combo.findData("unpivot_selected"))
        self._sync_stack()

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def _sync_stack(self) -> None:
        self.stack.setCurrentIndex(1 if self.mode_combo.currentData() == "pivot" else 0)

    def accept(self) -> None:
        mode = str(self.mode_combo.currentData())
        if mode == "pivot":
            if not self.pivot_attr_combo.currentText() or self.pivot_attr_combo.currentText() == self.pivot_val_combo.currentText():
                QMessageBox.warning(self, "Pivot Column", "Choose distinct attribute and value columns.")
                return
        elif not _checked_list_items(self.unpivot_cols_list):
            QMessageBox.warning(self, "Unpivot Columns", "Select at least one column.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        mode = str(self.mode_combo.currentData())
        if mode == "pivot":
            return QueryStep(
                op="PivotColumns",
                params={
                    "attribute_col": self.pivot_attr_combo.currentText(),
                    "value_col": self.pivot_val_combo.currentText(),
                    "agg": str(self.pivot_agg_combo.currentData()),
                },
            )
        cols = _checked_list_items(self.unpivot_cols_list)
        attr_n = self.attr_name_edit.text().strip() or "Attribute"
        val_n = self.val_name_edit.text().strip() or "Value"
        if mode == "unpivot_selected":
            return QueryStep(
                op="UnpivotColumns",
                params={"columns": cols, "attribute_col": attr_n, "value_col": val_n, "mode": "selected"},
            )
        return QueryStep(
            op="UnpivotColumns",
            params={"id_columns": cols, "attribute_col": attr_n, "value_col": val_n, "mode": "other"},
        )


class TransformColumnWizardDialog(QDialog):
    """Visual wizard for ``ChangeType``, ``TransformColumns`` (``Text.*``), and ``RenameColumns``."""

    def __init__(
        self,
        columns: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Transform / Change Type / Rename")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 360)
        self.setStyleSheet(_pq_style())
        lay = QVBoxLayout(self)

        top = QFormLayout()
        self.action_combo = QComboBox(self)
        self.action_combo.addItem("Change Column Types (TransformColumnTypes)", "change_type")
        self.action_combo.addItem("Text Format Transform (Text.Upper / Trim / ...)", "text_transform")
        self.action_combo.addItem("Rename Column (Table.RenameColumns)", "rename")
        top.addRow("Action:", self.action_combo)
        lay.addLayout(top)

        self.stack = QStackedWidget(self)
        # Page 0: ChangeType
        ct_w = QWidget(self)
        ct_l = QVBoxLayout(ct_w)
        self.types_table = QTableWidget(len(columns), 2, ct_w)
        self.types_table.setHorizontalHeaderLabels(["Column", "Target M Type"])
        self.types_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        existing_types = dict(existing.params.get("col_types", {})) if existing and existing.op == "ChangeType" else {}
        for row_idx, col in enumerate(columns):
            it = QTableWidgetItem(col)
            it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.types_table.setItem(row_idx, 0, it)
            cb = QComboBox(self.types_table)
            for lbl, tval in (
                ("(unchanged)", ""),
                ("Whole Number (Int64.Type)", "int64"),
                ("Decimal Number (type number)", "number"),
                ("Text (type text)", "text"),
                ("Date (type date)", "date"),
                ("DateTime (type datetime)", "datetime"),
                ("True/False (type logical)", "logical"),
            ):
                cb.addItem(lbl, tval)
            cur_t = str(existing_types.get(col, "")).lower()
            ti = cb.findData(cur_t)
            if ti >= 0:
                cb.setCurrentIndex(ti)
            self.types_table.setCellWidget(row_idx, 1, cb)
        ct_l.addWidget(self.types_table, 1)
        self.stack.addWidget(ct_w)

        # Page 1: TransformColumns
        tf_w = QWidget(self)
        tf_l = QVBoxLayout(tf_w)
        tf_form = QFormLayout()
        self.text_op_combo = QComboBox(tf_w)
        for lbl, opk in (
            ("UPPERCASE (Text.Upper)", "upper"),
            ("lowercase (Text.Lower)", "lower"),
            ("Capitalize Each Word (Text.Proper)", "proper"),
            ("Trim Whitespace (Text.Trim)", "trim"),
            ("Clean Control Chars (Text.Clean)", "clean"),
        ):
            self.text_op_combo.addItem(lbl, opk)
        tf_form.addRow("Text Transform:", self.text_op_combo)
        tf_l.addLayout(tf_form)
        preset_tf = (
            [str(t.get("column", "")) for t in (existing.params.get("transforms") or [])]
            if existing and existing.op == "TransformColumns"
            else None
        )
        if existing and existing.op == "TransformColumns" and existing.params.get("transforms"):
            ti = self.text_op_combo.findData(str(existing.params["transforms"][0].get("op", "trim")).lower())
            if ti >= 0:
                self.text_op_combo.setCurrentIndex(ti)
        self.text_cols_list = _make_checkable_list(tf_w, columns, checked=preset_tf)
        tf_l.addWidget(self.text_cols_list, 1)
        self.stack.addWidget(tf_w)

        # Page 2: Rename
        rn_w = QWidget(self)
        rn_f = QFormLayout(rn_w)
        self.rename_old_combo = QComboBox(rn_w)
        self.rename_old_combo.addItems(columns)
        self.rename_new_edit = QLineEdit(rn_w)
        if existing and existing.op == "RenameColumns" and existing.params.get("renames"):
            pair = existing.params["renames"][0]
            oi = self.rename_old_combo.findText(str(pair[0]))
            if oi >= 0:
                self.rename_old_combo.setCurrentIndex(oi)
            self.rename_new_edit.setText(str(pair[1]))
        rn_f.addRow("Current column:", self.rename_old_combo)
        rn_f.addRow("New column name:", self.rename_new_edit)
        self.stack.addWidget(rn_w)

        lay.addWidget(self.stack, 1)
        self.action_combo.currentIndexChanged.connect(lambda _i: self.stack.setCurrentIndex(self.action_combo.currentIndex()))
        if existing and existing.op == "TransformColumns":
            self.action_combo.setCurrentIndex(1)
        elif existing and existing.op == "RenameColumns":
            self.action_combo.setCurrentIndex(2)
        self.stack.setCurrentIndex(self.action_combo.currentIndex())

        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        lay.addWidget(box)

    def accept(self) -> None:
        act = str(self.action_combo.currentData())
        if act == "change_type":
            has_any = any(
                str(self.types_table.cellWidget(r, 1).currentData() or "")
                for r in range(self.types_table.rowCount())
            )
            if not has_any:
                QMessageBox.warning(self, "Change Type", "Choose at least one column type.")
                return
        elif act == "text_transform":
            if not _checked_list_items(self.text_cols_list):
                QMessageBox.warning(self, "Text Transform", "Select at least one column.")
                return
        elif act == "rename" and not self.rename_new_edit.text().strip():
            QMessageBox.warning(self, "Rename Column", "Enter a new column name.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        act = str(self.action_combo.currentData())
        if act == "change_type":
            col_types = {}
            for r in range(self.types_table.rowCount()):
                typ = str(self.types_table.cellWidget(r, 1).currentData() or "")
                if typ:
                    col_types[self.types_table.item(r, 0).text()] = typ
            return QueryStep(op="ChangeType", params={"col_types": col_types})
        if act == "text_transform":
            opk = str(self.text_op_combo.currentData())
            return QueryStep(
                op="TransformColumns",
                params={"transforms": [{"column": c, "op": opk, "type": "text"} for c in _checked_list_items(self.text_cols_list)]},
            )
        return QueryStep(
            op="RenameColumns",
            params={"renames": [[self.rename_old_combo.currentText(), self.rename_new_edit.text().strip()]]},
        )


class GroupByWizardDialog(QDialog):
    """Visual wizard for ``Table.Group`` (GroupBy) with multi-key & multiple aggregations."""

    def __init__(
        self,
        columns: list[str],
        existing: QueryStep | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._columns = list(columns)
        self.setWindowTitle("Group By")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(500, 380)
        self.setStyleSheet(_pq_style())
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Group By Key Columns:", self))
        preset_keys = list(existing.params.get("keys", [])) if existing else None
        self.keys_list = _make_checkable_list(self, columns, checked=preset_keys)
        self.keys_list.setMaximumHeight(110)
        lay.addWidget(self.keys_list)

        lay.addWidget(QLabel("Aggregations:", self))
        self.agg_table = QTableWidget(0, 3, self)
        self.agg_table.setHorizontalHeaderLabels(["New Column Name", "Operation", "Column"])
        self.agg_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.agg_table, 1)

        if existing and existing.params.get("aggregations"):
            for a in existing.params["aggregations"]:
                self._add_agg_row(a)
        else:
            self._add_agg_row()

        rbtn = QHBoxLayout()
        add_b = QPushButton("+ Add Aggregation", self)
        add_b.clicked.connect(lambda: self._add_agg_row())
        del_b = QPushButton("Remove Selected", self)
        del_b.clicked.connect(lambda: self.agg_table.removeRow(self.agg_table.currentRow()) if self.agg_table.rowCount() > 1 and self.agg_table.currentRow() >= 0 else None)
        rbtn.addWidget(add_b)
        rbtn.addWidget(del_b)
        rbtn.addStretch(1)
        box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, self)
        box.accepted.connect(self.accept)
        box.rejected.connect(self.reject)
        rbtn.addWidget(box)
        lay.addLayout(rbtn)

    def _add_agg_row(self, agg: dict[str, Any] | None = None) -> None:
        r = self.agg_table.rowCount()
        self.agg_table.insertRow(r)
        name_e = QLineEdit(str(agg.get("name", f"Agg{r + 1}")) if agg else f"Total{r + 1}")
        op_c = QComboBox()
        for o in ("sum", "avg", "min", "max", "count", "count_rows"):
            op_c.addItem(o, o)
        if agg and agg.get("op"):
            idx = op_c.findData(str(agg["op"]).lower())
            if idx >= 0:
                op_c.setCurrentIndex(idx)
        col_c = QComboBox()
        col_c.addItems(self._columns)
        if agg and agg.get("column"):
            ci = col_c.findText(str(agg["column"]))
            if ci >= 0:
                col_c.setCurrentIndex(ci)
        self.agg_table.setCellWidget(r, 0, name_e)
        self.agg_table.setCellWidget(r, 1, op_c)
        self.agg_table.setCellWidget(r, 2, col_c)

    def accept(self) -> None:
        if self.agg_table.rowCount() == 0:
            QMessageBox.warning(self, "Group By", "Add at least one aggregation.")
            return
        super().accept()

    def to_step(self) -> QueryStep:
        aggs = []
        for r in range(self.agg_table.rowCount()):
            nm = self.agg_table.cellWidget(r, 0).text().strip() or f"Agg{r + 1}"
            op = str(self.agg_table.cellWidget(r, 1).currentData())
            col = self.agg_table.cellWidget(r, 2).currentText()
            entry: dict[str, Any] = {"name": nm, "op": op}
            if op != "count_rows":
                entry["column"] = col
            aggs.append(entry)
        return QueryStep(op="GroupBy", params={"keys": _checked_list_items(self.keys_list), "aggregations": aggs})


class _PreviewWorker(QThread):
    progress_changed = Signal(str)
    finished_result = Signal(object, str, bool)

    def __init__(
        self,
        query: PowerQueryDefinition,
        snap_bridge: Any,
        all_queries: dict[str, PowerQueryDefinition],
        cancel_event: threading.Event,
    ) -> None:
        super().__init__()
        self._query = query
        self._snap_bridge = snap_bridge
        self._all_queries = all_queries
        self._cancel_event = cancel_event

    def run(self) -> None:
        try:
            tbl = evaluate_query(
                self._query,
                bridge=self._snap_bridge,
                all_queries=self._all_queries,
                cancel_event=self._cancel_event,
                progress_cb=self.progress_changed.emit,
            )
            self.finished_result.emit(tbl, "", False)
        except QueryCancelledError:
            self.finished_result.emit(None, "Preview cancelled.", True)
        except Exception as exc:  # noqa: BLE001
            self.finished_result.emit(None, f"Error: {exc}", False)


class _WorkbookRefreshWorker(QThread):
    progress_changed = Signal(str)
    finished_result = Signal(object, str, bool)

    def __init__(
        self,
        snap_bridge: Any,
        queries: list[PowerQueryDefinition],
        cancel_event: threading.Event,
    ) -> None:
        super().__init__()
        self._snap_bridge = snap_bridge
        self._queries = queries
        self._cancel_event = cancel_event

    def run(self) -> None:
        try:
            results = evaluate_all_queries_snapshot(
                self._snap_bridge,
                self._queries,
                cancel_event=self._cancel_event,
                progress_cb=self.progress_changed.emit,
            )
            self.finished_result.emit(results, "", False)
        except QueryCancelledError:
            self.finished_result.emit(None, "Refresh cancelled.", True)
        except Exception as exc:  # noqa: BLE001
            self.finished_result.emit(None, f"Refresh failed: {exc}", False)


class PowerQueryDialog(QDialog):
    """Interactive Power Query Editor configuring connectors, M steps, preview, and target Table."""

    async_preview_done = Signal()

    @staticmethod
    def _extract_source_fields(source_kind: str, sp: dict[str, Any]) -> tuple[str, str]:
        src_val = str(
            sp.get("path")
            or sp.get("url")
            or sp.get("db_path")
            or sp.get("dir_path")
            or sp.get("connection_string")
            or sp.get("dsn")
            or sp.get("ref")
            or ""
        )
        if source_kind == "excel_workbook":
            if sp.get("table"):
                extra_val = f"Table:{sp['table']}"
            elif sp.get("named_range"):
                extra_val = f"Name:{sp['named_range']}"
            elif sp.get("range_ref"):
                extra_val = str(sp["range_ref"])
            elif sp.get("sheet"):
                extra_val = str(sp["sheet"])
            else:
                extra_val = ""
        elif source_kind == "rest_api":
            extra_val = str(sp.get("data_path") or "")
        else:
            extra_val = str(
                sp.get("sql")
                or sp.get("glob_pattern")
                or sp.get("record_path")
                or sp.get("table_index")
                or ""
            )
        return src_val, extra_val

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        initial_kind: str = "csv",
        query: PowerQueryDefinition | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._steps: list[QueryStep] = list(query.steps) if query else []
        self._orig_query_kind: str = query.source_kind if query else ""
        self._base_source_params: dict[str, Any] = dict(query.source_params) if query else {}
        self._orig_table_name: str = query.table_name if query else ""
        self._orig_model_table: str = query.model_table if query else ""
        self._raw_m_code: str = query.m_code if (query and query.source_kind == "m_script") else ""
        self._preserved_m_code: str = ""
        self.last_preview: TabularData | None = None
        self.last_query: PowerQueryDefinition | None = None
        self._worker: _PreviewWorker | None = None
        self._cancel_event: threading.Event | None = None
        self._retired_workers: list[QThread] = []

        self.setWindowTitle("Power Query Editor")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(820, 560)
        self.setStyleSheet(_pq_style())

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(8)

        form = QFormLayout()
        form.setSpacing(6)
        self.name_edit = QLineEdit(query.name if query else "Query1", self)
        self.kind_combo = QComboBox(self)
        for lbl, k in (
            ("Text / CSV", "csv"),
            ("Spreadsheet / ODS Workbook", "excel_workbook"),
            ("Folder (Combine Files)", "combine_folder"),
            ("JSON Document", "json"),
            ("HTML Table", "html"),
            ("REST API (Auth / Paginated)", "rest_api"),
            ("ODBC / DSN (Read-Only SQL)", "odbc"),
            ("SQLite Database", "sqlite"),
            ("Folder Files", "folder"),
            ("Web URL", "web"),
            ("Sheet / Table Range", "range"),
            ("Real Power Query M Script", "m_script"),
        ):
            self.kind_combo.addItem(lbl, k)
        idx = self.kind_combo.findData(query.source_kind if query else initial_kind)
        if idx >= 0:
            self.kind_combo.setCurrentIndex(idx)

        src_row = QHBoxLayout()
        src_init, extra_init = (
            self._extract_source_fields(query.source_kind, query.source_params)
            if query
            else ("", "")
        )
        self.source_edit = QLineEdit(src_init, self)
        self.browse_btn = QPushButton("Browse...", self)
        self.browse_btn.clicked.connect(self._browse_source)
        src_row.addWidget(self.source_edit, 1)
        src_row.addWidget(self.browse_btn)

        self.extra_edit = QLineEdit(extra_init, self)
        self.extra_edit.setPlaceholderText(
            "Optional SQL, Table:/Name:/Sheet, glob, data_path, or JSON options"
        )

        tgt_row = QHBoxLayout()
        init_target_sheet = (
            query.target_sheet
            if query is not None and (query.target_sheet or query.load_to_model)
            else "PQ_Output"
        )
        self.target_sheet_edit = QLineEdit(init_target_sheet, self)
        init_cell = "A1"
        if query is not None and (query.target_row or query.target_col):
            # Convert 0-based row/col cleanly back to A1 coordinates
            col_n = int(query.target_col) + 1
            letters: list[str] = []
            while col_n > 0:
                col_n, rem = divmod(col_n - 1, 26)
                letters.append(chr(ord("A") + rem))
            init_cell = f"{''.join(reversed(letters))}{int(query.target_row) + 1}"
        self.target_cell_edit = QLineEdit(init_cell, self)
        self.create_table_chk = QCheckBox("Load as Data Table", self)
        self.create_table_chk.setChecked(query.create_table if query else True)
        self.load_to_model_chk = QCheckBox("Add to Data Model", self)
        self.load_to_model_chk.setChecked(bool(query.load_to_model) if query else False)
        tgt_row.addWidget(self.target_sheet_edit, 2)
        tgt_row.addWidget(QLabel("Cell:", self))
        tgt_row.addWidget(self.target_cell_edit, 1)
        tgt_row.addWidget(self.create_table_chk)
        tgt_row.addWidget(self.load_to_model_chk)

        form.addRow("Query Name:", self.name_edit)
        form.addRow("Connector:", self.kind_combo)
        form.addRow("Source Path / URL / Conn:", src_row)
        form.addRow("Query Options:", self.extra_edit)
        form.addRow("Destination Sheet:", tgt_row)
        root.addLayout(form)
        self.kind_combo.currentIndexChanged.connect(self._on_kind_changed)
        self.source_edit.textChanged.connect(self._sync_m_view)
        self.extra_edit.textChanged.connect(self._sync_m_view)
        self.load_to_model_chk.toggled.connect(self._sync_m_view)

        # Quick transform toolbar
        bar = QHBoxLayout()
        self.filter_col_edit = QLineEdit("", self)
        self.filter_col_edit.setPlaceholderText("Column")
        self.filter_op_combo = QComboBox(self)
        for op in ("eq", "ne", "gt", "ge", "lt", "le", "contains", "startswith", "notnull"):
            self.filter_op_combo.addItem(op, op)
        self.filter_val_edit = QLineEdit("", self)
        self.filter_val_edit.setPlaceholderText("Value")
        add_filter_btn = QPushButton("+ Filter", self)
        add_filter_btn.clicked.connect(self._add_filter_step)
        add_sort_btn = QPushButton("+ Sort Asc", self)
        add_sort_btn.clicked.connect(self._add_sort_step)
        clear_steps_btn = QPushButton("Clear Steps", self)
        clear_steps_btn.clicked.connect(self._clear_steps)
        preview_btn = QPushButton("Preview", self)
        preview_btn.clicked.connect(self.refresh_preview)
        bar.addWidget(QLabel("Filter/Sort:", self))
        bar.addWidget(self.filter_col_edit)
        bar.addWidget(self.filter_op_combo)
        bar.addWidget(self.filter_val_edit)
        bar.addWidget(add_filter_btn)
        bar.addWidget(add_sort_btn)
        bar.addWidget(clear_steps_btn)
        bar.addStretch(1)
        bar.addWidget(preview_btn)
        root.addLayout(bar)

        wiz_bar = QHBoxLayout()
        self.custom_col_btn = QPushButton("Custom Column...", self)
        self.custom_col_btn.clicked.connect(self.open_custom_column_wizard)
        self.cond_col_btn = QPushButton("Conditional Column...", self)
        self.cond_col_btn.clicked.connect(self.open_conditional_column_wizard)
        self.merge_btn = QPushButton("Merge Queries...", self)
        self.merge_btn.clicked.connect(self.open_merge_queries_wizard)
        self.append_btn = QPushButton("Append Queries...", self)
        self.append_btn.clicked.connect(self.open_append_queries_wizard)
        self.async_preview_btn = QPushButton("Async Preview", self)
        self.async_preview_btn.clicked.connect(self.refresh_preview_async)
        self.cancel_refresh_btn = QPushButton("Cancel Refresh", self)
        self.cancel_refresh_btn.setEnabled(False)
        self.cancel_refresh_btn.clicked.connect(self.cancel_async_refresh)
        self.progress_bar = QProgressBar(self)
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setMaximumWidth(130)
        self.progress_bar.setVisible(False)
        wiz_bar.addWidget(self.custom_col_btn)
        wiz_bar.addWidget(self.cond_col_btn)
        wiz_bar.addWidget(self.merge_btn)
        wiz_bar.addWidget(self.append_btn)
        wiz_bar.addStretch(1)
        wiz_bar.addWidget(self.progress_bar)
        wiz_bar.addWidget(self.async_preview_btn)
        wiz_bar.addWidget(self.cancel_refresh_btn)
        root.addLayout(wiz_bar)

        wiz_bar2 = QHBoxLayout()
        self.transform_btn = QPushButton("Transform / Type...", self)
        self.transform_btn.clicked.connect(self.open_transform_column_wizard)
        self.replace_btn = QPushButton("Replace Values...", self)
        self.replace_btn.clicked.connect(self.open_replace_values_wizard)
        self.pivot_btn = QPushButton("Pivot / Unpivot...", self)
        self.pivot_btn.clicked.connect(self.open_pivot_unpivot_wizard)
        self.groupby_btn = QPushButton("Group By...", self)
        self.groupby_btn.clicked.connect(self.open_group_by_wizard)
        self.filldown_btn = QPushButton("Fill Down...", self)
        self.filldown_btn.clicked.connect(self.open_fill_down_wizard)
        self.distinct_btn = QPushButton("Remove Duplicates...", self)
        self.distinct_btn.clicked.connect(self.open_distinct_rows_wizard)
        wiz_bar2.addWidget(self.transform_btn)
        wiz_bar2.addWidget(self.replace_btn)
        wiz_bar2.addWidget(self.pivot_btn)
        wiz_bar2.addWidget(self.groupby_btn)
        wiz_bar2.addWidget(self.filldown_btn)
        wiz_bar2.addWidget(self.distinct_btn)
        wiz_bar2.addStretch(1)
        root.addLayout(wiz_bar2)

        center_split = QSplitter(Qt.Orientation.Horizontal, self)
        self.preview_table = QTableWidget(self)
        center_split.addWidget(self.preview_table)

        steps_box = QGroupBox("Applied Steps", self)
        steps_lay = QVBoxLayout(steps_box)
        steps_lay.setContentsMargins(6, 6, 6, 6)
        self.steps_list = QListWidget(steps_box)
        self.steps_list.itemDoubleClicked.connect(lambda _it: self.edit_selected_step())
        steps_lay.addWidget(self.steps_list, 1)

        step_btns = QHBoxLayout()
        self.step_up_btn = QPushButton("Up", steps_box)
        self.step_up_btn.clicked.connect(self.move_step_up)
        self.step_down_btn = QPushButton("Down", steps_box)
        self.step_down_btn.clicked.connect(self.move_step_down)
        self.step_edit_btn = QPushButton("Edit...", steps_box)
        self.step_edit_btn.clicked.connect(self.edit_selected_step)
        self.step_del_btn = QPushButton("Delete", steps_box)
        self.step_del_btn.clicked.connect(self.delete_selected_step)
        step_btns.addWidget(self.step_up_btn)
        step_btns.addWidget(self.step_down_btn)
        step_btns.addWidget(self.step_edit_btn)
        step_btns.addWidget(self.step_del_btn)
        steps_lay.addLayout(step_btns)
        center_split.addWidget(steps_box)
        center_split.setStretchFactor(0, 3)
        center_split.setStretchFactor(1, 1)
        root.addWidget(center_split, 2)

        m_hdr = QHBoxLayout()
        m_hdr.addWidget(QLabel("Power Query Formula (M):", self))
        self.excel_m_chk = QCheckBox("Power Query M Syntax", self)
        self.excel_m_chk.setChecked(False)
        self.excel_m_chk.toggled.connect(self._sync_m_view)
        self.apply_m_btn = QPushButton("Apply M", self)
        self.apply_m_btn.clicked.connect(self.apply_m_script_edits)
        m_hdr.addStretch(1)
        m_hdr.addWidget(self.excel_m_chk)
        m_hdr.addWidget(self.apply_m_btn)
        root.addLayout(m_hdr)

        self.m_editor = QPlainTextEdit(self)
        self.m_editor.setMaximumHeight(96)
        self.m_editor.setFont(QFont("Consolas", 9))
        self._m_dirty = False
        self._syncing_m = False
        self.m_editor.textChanged.connect(self._on_m_edited)
        root.addWidget(self.m_editor, 1)

        self.status_lbl = QLabel("", self)
        self.status_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        root.addWidget(self.status_lbl)

        btns = QHBoxLayout()
        btns.addStretch(1)
        load_btn = QPushButton("Close && Load", self)
        load_btn.setObjectName("primaryBtn")
        load_btn.clicked.connect(self.accept)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.clicked.connect(self.reject)
        btns.addWidget(load_btn)
        btns.addWidget(cancel_btn)
        root.addLayout(btns)
        self._sync_m_view()

    def _on_kind_changed(self) -> None:
        kind = str(self.kind_combo.currentData())
        placeholders = {
            "excel_workbook": "Optional: Sheet1, Table:TableName, Name:NamedRange, or A1:D20 (or JSON)",
            "combine_folder": "Optional glob pattern (e.g. *.csv or *.xlsx) or JSON options",
            "rest_api": "Optional data_path (e.g. data.items) or JSON auth/pagination options",
            "odbc": "Read-only SQL SELECT/WITH query (or JSON with sql/dsn/username)",
            "sqlite": "SQL SELECT query or table name (default sqlite_master)",
            "folder": "Optional glob pattern (e.g. *.csv)",
            "json": "Optional JSON dot record_path",
            "html": "Optional 0-based HTML table index",
        }
        self.extra_edit.setPlaceholderText(
            placeholders.get(
                kind,
                "Optional SQLite SQL/table, record_path, glob pattern, or table index",
            )
        )
        self._sync_m_view()

    def _browse_source(self) -> None:
        kind = str(self.kind_combo.currentData())
        if kind in ("folder", "combine_folder"):
            chosen = QFileDialog.getExistingDirectory(self, "Select Folder")
        elif kind == "excel_workbook":
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                "Select Spreadsheet / ODS Workbook",
                "",
                "Spreadsheets (*.xlsx *.xlsm *.xlsb *.xls *.xltx *.xltm *.ods);;All Files (*)",
            )
        elif kind == "csv":
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                "Select CSV / Text File",
                "",
                "Delimited Text (*.csv *.tsv *.txt);;All Files (*)",
            )
        elif kind == "json":
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                "Select JSON File",
                "",
                "JSON Files (*.json);;All Files (*)",
            )
        elif kind == "sqlite":
            chosen, _ = QFileDialog.getOpenFileName(
                self,
                "Select SQLite Database",
                "",
                "SQLite DB (*.db *.sqlite *.sqlite3);;All Files (*)",
            )
        else:
            chosen, _ = QFileDialog.getOpenFileName(self, "Select Data Source")
        if chosen:
            self.source_edit.setText(chosen)
            self._sync_m_view()

    def _build_query_def(self) -> PowerQueryDefinition:
        import json as _json

        kind = str(self.kind_combo.currentData())
        src = self.source_edit.text().strip()
        extra = self.extra_edit.text().strip()
        parsed_extra: dict[str, object] = {}
        if extra.startswith("{") and extra.endswith("}"):
            try:
                cand = _json.loads(extra)
                if isinstance(cand, dict):
                    parsed_extra = cand
            except _json.JSONDecodeError:
                parsed_extra = {}

        sp: dict[str, object] = (
            dict(self._base_source_params) if kind == self._orig_query_kind else {}
        )
        if kind in ("csv", "json", "html"):
            sp["path"] = src
            if kind == "json" and extra:
                sp["record_path"] = extra
            elif kind == "html" and extra.isdigit():
                sp["table_index"] = int(extra)
        elif kind == "excel_workbook":
            sp["path"] = src
            if parsed_extra:
                sp.update(parsed_extra)
            elif extra:
                low = extra.lower()
                for key_rm in ("table", "named_range", "range_ref", "sheet"):
                    sp.pop(key_rm, None)
                if low.startswith("table:"):
                    sp["table"] = extra.split(":", 1)[1].strip()
                elif low.startswith("name:") or low.startswith("named_range:"):
                    sp["named_range"] = extra.split(":", 1)[1].strip()
                elif ":" in extra or "!" in extra:
                    sp["range_ref"] = extra
                else:
                    sp["sheet"] = extra
        elif kind == "sqlite":
            sp["db_path"] = src
            sp["sql"] = extra or "sqlite_master"
        elif kind == "folder":
            sp["dir_path"] = src
            if extra:
                sp["glob_pattern"] = extra
        elif kind == "combine_folder":
            sp["dir_path"] = src
            if parsed_extra:
                sp.update(parsed_extra)
            elif extra:
                sp["glob_pattern"] = extra
        elif kind == "web":
            sp["url"] = src
            if parsed_extra:
                sp.update(parsed_extra)
        elif kind == "rest_api":
            sp["url"] = src
            if parsed_extra:
                sp.update(parsed_extra)
            elif extra:
                sp["data_path"] = extra
        elif kind == "odbc":
            if src and "=" not in src and ";" not in src:
                sp["dsn"] = src
                sp.pop("connection_string", None)
            elif src:
                sp["connection_string"] = src
            if parsed_extra:
                sp.update(parsed_extra)
            elif extra or "sql" not in sp:
                sp["sql"] = extra or "SELECT 1 AS Value"
        else:
            sp["ref"] = src or "Sheet1!A1:D10"
        tr, tc = a1_to_coord(self.target_cell_edit.text().strip() or "A1")
        q_name = self.name_edit.text().strip() or "Query1"
        t_sheet = self.target_sheet_edit.text().strip()
        if not t_sheet and not self.load_to_model_chk.isChecked():
            t_sheet = self._bridge.active_sheet()
        c_tbl = self.create_table_chk.isChecked()
        load_model = self.load_to_model_chk.isChecked()
        if self._m_dirty:
            q = parse_m_script(q_name, self.m_editor.toPlainText())
            if q.source_kind == "m_script":
                q.source_params = {**self._base_source_params, **q.source_params}
            else:
                q.source_params = {**sp, **q.source_params}
            q.target_sheet = t_sheet
            q.target_row = tr
            q.target_col = tc
            q.create_table = c_tbl
            q.load_to_model = load_model
            q.table_name = self._orig_table_name
            q.model_table = self._orig_model_table
            return q
        if kind == "m_script" and self._raw_m_code.strip() and not self._steps:
            return PowerQueryDefinition(
                name=q_name,
                source_kind="m_script",
                source_params=dict(self._base_source_params),
                steps=[],
                target_sheet=t_sheet,
                target_row=tr,
                target_col=tc,
                table_name=self._orig_table_name,
                create_table=c_tbl,
                m_code=self._raw_m_code,
                load_to_model=load_model,
                model_table=self._orig_model_table,
            )
        q = PowerQueryDefinition(
            name=q_name,
            source_kind=kind,
            source_params=sp,
            steps=list(self._steps),
            target_sheet=t_sheet,
            target_row=tr,
            target_col=tc,
            table_name=self._orig_table_name,
            create_table=c_tbl,
            load_to_model=load_model,
            model_table=self._orig_model_table,
        )
        excel_mode = hasattr(self, "excel_m_chk") and self.excel_m_chk.isChecked()
        q.m_code = self._preserved_m_code or render_m_script(q, excel_style=excel_mode)
        return q

    def _on_m_edited(self) -> None:
        if not self._syncing_m:
            self._m_dirty = True
            self._preserved_m_code = ""

    def _refresh_steps_list(self, select_row: int | None = None) -> None:
        prev_row = self.steps_list.currentRow() if hasattr(self, "steps_list") else -1
        if not hasattr(self, "steps_list"):
            return
        self.steps_list.blockSignals(True)
        self.steps_list.clear()
        for idx, s in enumerate(self._steps, start=1):
            self.steps_list.addItem(_format_step_label(idx, s))
        self.steps_list.blockSignals(False)
        target_row = select_row if select_row is not None else prev_row
        if 0 <= target_row < self.steps_list.count():
            self.steps_list.setCurrentRow(target_row)
        elif self.steps_list.count() > 0:
            self.steps_list.setCurrentRow(self.steps_list.count() - 1)

    def _sync_m_view(self, *_args: Any, select_step_row: int | None = None) -> None:
        self._syncing_m = True
        try:
            self._m_dirty = False
            self._preserved_m_code = ""
            q = self._build_query_def()
            excel_mode = hasattr(self, "excel_m_chk") and self.excel_m_chk.isChecked()
            self.m_editor.setPlainText(render_m_script(q, excel_style=excel_mode))
            self._refresh_steps_list(select_row=select_step_row)
        finally:
            self._syncing_m = False

    def apply_m_script_edits(self) -> bool:
        """Parse manual M script edits into Applied Steps / m_script mode and refresh preview."""
        q_name = self.name_edit.text().strip() or "Query1"
        raw_m = self.m_editor.toPlainText()
        try:
            parsed = parse_m_script(q_name, raw_m)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Invalid Power Query M", str(exc))
            return False
        self._steps = list(parsed.steps)
        self._orig_query_kind = parsed.source_kind
        self._base_source_params = dict(parsed.source_params)
        self._raw_m_code = raw_m if parsed.source_kind == "m_script" else ""
        self._preserved_m_code = raw_m
        self._syncing_m = True
        self.kind_combo.blockSignals(True)
        self.source_edit.blockSignals(True)
        self.extra_edit.blockSignals(True)
        try:
            k_idx = self.kind_combo.findData(parsed.source_kind)
            if k_idx >= 0:
                self.kind_combo.setCurrentIndex(k_idx)
            src_txt, extra_txt = self._extract_source_fields(parsed.source_kind, parsed.source_params)
            self.source_edit.setText(src_txt)
            self.extra_edit.setText(extra_txt)
            self._m_dirty = False
            self._refresh_steps_list()
        finally:
            self.extra_edit.blockSignals(False)
            self.source_edit.blockSignals(False)
            self.kind_combo.blockSignals(False)
            self._syncing_m = False
        self.refresh_preview()
        return True

    def _add_filter_step(self) -> None:
        col = self.filter_col_edit.text().strip()
        if not col:
            return
        self._steps.append(
            QueryStep(
                op="FilterRows",
                params={
                    "column": col,
                    "op": str(self.filter_op_combo.currentData()),
                    "value": self.filter_val_edit.text().strip(),
                },
            )
        )
        self._sync_m_view(select_step_row=len(self._steps) - 1)

    def _add_sort_step(self) -> None:
        col = self.filter_col_edit.text().strip()
        if not col:
            return
        self._steps.append(QueryStep(op="SortRows", params={"specs": [[col, True]]}))
        self._sync_m_view(select_step_row=len(self._steps) - 1)

    def _clear_steps(self) -> None:
        self._steps.clear()
        self._sync_m_view(select_step_row=-1)

    def _current_columns_for_wizard(self) -> list[str]:
        if self.last_preview and self.last_preview.columns:
            return list(self.last_preview.columns)
        try:
            q = self._build_query_def()
            existing = {x.name: x for x in load_queries_from_workbook(self._bridge)}
            tbl = evaluate_query(q, bridge=self._bridge, all_queries=existing)
            return list(tbl.columns)
        except Exception:  # noqa: BLE001
            return []

    def _other_queries_schema(self) -> dict[str, list[str]]:
        cur_name = self.name_edit.text().strip().lower()
        all_q = load_queries_from_workbook(self._bridge)
        qmap = {x.name: x for x in all_q}
        out: dict[str, list[str]] = {}
        for other in all_q:
            if other.name.lower() == cur_name:
                continue
            try:
                cols = evaluate_query(other, bridge=self._bridge, all_queries=qmap).columns
            except Exception:  # noqa: BLE001
                cols = []
            out[other.name] = list(cols)
        return out

    def move_step_up(self) -> bool:
        row = self.steps_list.currentRow()
        if row <= 0 or row >= len(self._steps):
            return False
        self._steps[row - 1], self._steps[row] = self._steps[row], self._steps[row - 1]
        self._sync_m_view(select_step_row=row - 1)
        return True

    def move_step_down(self) -> bool:
        row = self.steps_list.currentRow()
        if row < 0 or row >= len(self._steps) - 1:
            return False
        self._steps[row], self._steps[row + 1] = self._steps[row + 1], self._steps[row]
        self._sync_m_view(select_step_row=row + 1)
        return True

    def delete_selected_step(self) -> bool:
        row = self.steps_list.currentRow()
        if row < 0 or row >= len(self._steps):
            return False
        self._steps.pop(row)
        next_sel = min(row, len(self._steps) - 1) if self._steps else -1
        self._sync_m_view(select_step_row=next_sel)
        return True

    def edit_selected_step(self) -> bool:
        row = self.steps_list.currentRow()
        if row < 0 or row >= len(self._steps):
            return False
        step = self._steps[row]
        cols = self._current_columns_for_wizard()
        if step.op == "AddCalculatedColumn":
            dlg: QDialog = CustomColumnWizardDialog(cols, existing=step, parent=self)
        elif step.op == "ConditionalColumn":
            dlg = ConditionalColumnWizardDialog(cols, existing=step, parent=self)
        elif step.op == "MergeJoin":
            dlg = MergeQueriesWizardDialog(cols, self._other_queries_schema(), existing=step, parent=self)
        elif step.op == "AppendQueries":
            dlg = AppendQueriesWizardDialog(list(self._other_queries_schema().keys()), existing=step, parent=self)
        elif step.op == "ReplaceValue":
            dlg = ReplaceValuesWizardDialog(cols, existing=step, parent=self)
        elif step.op in ("PivotColumns", "UnpivotColumns"):
            dlg = PivotUnpivotWizardDialog(cols, existing=step, parent=self)
        elif step.op in ("ChangeType", "RenameColumns"):
            dlg = TransformColumnWizardDialog(cols, existing=step, parent=self)
        elif step.op == "TransformColumns":
            has_custom_m = any(t.get("m_fn") for t in (step.params.get("transforms") or []))
            dlg = _JsonStepEditDialog(step, parent=self) if has_custom_m else TransformColumnWizardDialog(cols, existing=step, parent=self)
        elif step.op == "GroupBy":
            has_custom_agg = any(a.get("m_agg") for a in (step.params.get("aggregations") or []))
            dlg = _JsonStepEditDialog(step, parent=self) if has_custom_agg else GroupByWizardDialog(cols, existing=step, parent=self)
        elif step.op in ("FillDown", "FillUp", "DistinctRows"):
            dlg = ColumnSelectDialog(
                f"Edit {step.op}",
                cols,
                step.op,
                existing=step,
                allow_empty=(step.op == "DistinctRows"),
                parent=self,
            )
        else:
            dlg = _JsonStepEditDialog(step, parent=self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self._steps[row] = dlg.to_step()  # type: ignore[attr-defined]
            self._sync_m_view(select_step_row=row)
            return True
        return False

    def _exec_wizard_add(self, dlg: QDialog) -> bool:
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self._steps.append(dlg.to_step())  # type: ignore[attr-defined]
            self._sync_m_view(select_step_row=len(self._steps) - 1)
            return True
        return False

    def open_custom_column_wizard(self) -> bool:
        return self._exec_wizard_add(CustomColumnWizardDialog(self._current_columns_for_wizard(), parent=self))

    def open_conditional_column_wizard(self) -> bool:
        return self._exec_wizard_add(ConditionalColumnWizardDialog(self._current_columns_for_wizard(), parent=self))

    def open_merge_queries_wizard(self) -> bool:
        others = self._other_queries_schema()
        if not others:
            QMessageBox.information(self, "Merge Queries", "Save at least one other query to merge with.")
            return False
        return self._exec_wizard_add(MergeQueriesWizardDialog(self._current_columns_for_wizard(), others, parent=self))

    def open_append_queries_wizard(self) -> bool:
        others = list(self._other_queries_schema().keys())
        if not others:
            QMessageBox.information(self, "Append Queries", "Save at least one other query to append.")
            return False
        return self._exec_wizard_add(AppendQueriesWizardDialog(others, parent=self))

    def open_transform_column_wizard(self) -> bool:
        return self._exec_wizard_add(TransformColumnWizardDialog(self._current_columns_for_wizard(), parent=self))

    def open_replace_values_wizard(self) -> bool:
        return self._exec_wizard_add(ReplaceValuesWizardDialog(self._current_columns_for_wizard(), parent=self))

    def open_pivot_unpivot_wizard(self) -> bool:
        return self._exec_wizard_add(PivotUnpivotWizardDialog(self._current_columns_for_wizard(), parent=self))

    def open_group_by_wizard(self) -> bool:
        return self._exec_wizard_add(GroupByWizardDialog(self._current_columns_for_wizard(), parent=self))

    def open_fill_down_wizard(self) -> bool:
        return self._exec_wizard_add(ColumnSelectDialog("Fill Down Columns", self._current_columns_for_wizard(), "FillDown", parent=self))

    def open_distinct_rows_wizard(self) -> bool:
        return self._exec_wizard_add(
            ColumnSelectDialog(
                "Remove Duplicates (leave unchecked for all columns)",
                self._current_columns_for_wizard(),
                "DistinctRows",
                allow_empty=True,
                parent=self,
            )
        )

    def _populate_preview_table(self, tbl: TabularData) -> None:
        self.last_preview = tbl
        self.preview_table.setColumnCount(len(tbl.columns))
        self.preview_table.setHorizontalHeaderLabels(tbl.columns)
        show_rows = tbl.rows[:100]
        self.preview_table.setRowCount(len(show_rows))
        for ri, row in enumerate(show_rows):
            for ci in range(len(tbl.columns)):
                val = row[ci] if ci < len(row) else None
                self.preview_table.setItem(ri, ci, QTableWidgetItem("" if val is None else str(val)))
        self.status_lbl.setText(f"Previewed {len(tbl.rows)} row(s), {len(tbl.columns)} column(s).")

    def refresh_preview(self) -> TabularData | None:
        try:
            q = self._build_query_def()
            existing = {x.name: x for x in load_queries_from_workbook(self._bridge)}
            tbl = evaluate_query(q, bridge=self._bridge, all_queries=existing)
            self._populate_preview_table(tbl)
            return tbl
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Error: {exc}")
            return None

    def refresh_preview_async(self) -> None:
        self._stop_worker()
        try:
            q = self._build_query_def()
            existing_list = load_queries_from_workbook(self._bridge)
            existing = {x.name: x for x in existing_list}
            snap_bridge = build_query_snapshot(self._bridge, [q] + existing_list)
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Error: {exc}")
            return
        self._cancel_event = threading.Event()
        worker = _PreviewWorker(q, snap_bridge, existing, self._cancel_event)
        worker.progress_changed.connect(self.status_lbl.setText)
        worker.finished_result.connect(self._on_async_preview_done)
        self._worker = worker
        self.progress_bar.setVisible(True)
        self.async_preview_btn.setEnabled(False)
        self.cancel_refresh_btn.setEnabled(True)
        self.status_lbl.setText(f"Evaluating {q.name}...")
        worker.start()

    def _retire_worker(self, worker: QThread | None, *, wait_ms: int = 5000) -> None:
        if worker is None:
            return
        for sig in (worker.progress_changed, worker.finished_result):
            try:
                sig.disconnect()
            except (RuntimeError, TypeError):
                pass
        if worker.isRunning() and not worker.wait(wait_ms):
            self._retired_workers.append(worker)
            worker.finished.connect(lambda w=worker: self._cleanup_retired_worker(w))
        else:
            worker.deleteLater()

    def _cleanup_retired_worker(self, worker: QThread) -> None:
        if worker in self._retired_workers:
            self._retired_workers.remove(worker)
        worker.deleteLater()

    def _on_async_preview_done(self, tbl: Any, err: str, _cancelled: bool) -> None:
        self.progress_bar.setVisible(False)
        self.async_preview_btn.setEnabled(True)
        self.cancel_refresh_btn.setEnabled(False)
        worker = self._worker
        self._worker = None
        self._cancel_event = None
        self._retire_worker(worker, wait_ms=2000)
        if isinstance(tbl, TabularData):
            self._populate_preview_table(tbl)
        elif err:
            self.status_lbl.setText(err)
        self.async_preview_done.emit()

    def cancel_async_refresh(self) -> None:
        if self._cancel_event is not None:
            self._cancel_event.set()
            self.status_lbl.setText("Cancelling preview...")

    def _stop_worker(self) -> None:
        if self._cancel_event is not None:
            self._cancel_event.set()
        worker = self._worker
        self._worker = None
        self._cancel_event = None
        self._retire_worker(worker, wait_ms=5000)
        if hasattr(self, "progress_bar"):
            self.progress_bar.setVisible(False)
            self.async_preview_btn.setEnabled(True)
            self.cancel_refresh_btn.setEnabled(False)

    def reject(self) -> None:
        self._stop_worker()
        super().reject()

    def closeEvent(self, event: Any) -> None:  # noqa: N802
        self._stop_worker()
        super().closeEvent(event)

    def accept(self) -> None:
        self._stop_worker()
        try:
            q = self._build_query_def()
            self.last_preview = load_query_to_sheet(self._bridge, q, persist=True)
            self.last_query = q
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Load failed: {exc}")
            return
        super().accept()


class QueriesConnectionsDialog(QDialog):
    """Workbook Queries & Connections manager listing saved Power Query definitions."""

    async_refresh_done = Signal()

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._worker: _WorkbookRefreshWorker | None = None
        self._cancel_event: threading.Event | None = None
        self._retired_workers: list[QThread] = []
        self.setWindowTitle("Queries & Connections")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(460, 340)
        self.setStyleSheet(_pq_style())

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        self.list_widget = QListWidget(self)
        layout.addWidget(self.list_widget, 1)

        self.progress_bar = QProgressBar(self)
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setVisible(False)
        layout.addWidget(self.progress_bar)

        self.status_lbl = QLabel("", self)
        self.status_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        layout.addWidget(self.status_lbl)

        btns = QHBoxLayout()
        self.ref_btn = QPushButton("Refresh All", self)
        self.ref_btn.setObjectName("primaryBtn")
        self.ref_btn.clicked.connect(self.refresh_all_async)
        self.cancel_btn = QPushButton("Cancel", self)
        self.cancel_btn.setEnabled(False)
        self.cancel_btn.clicked.connect(self.cancel_refresh)
        del_btn = QPushButton("Delete Selected", self)
        del_btn.clicked.connect(self.delete_selected)
        close_btn = QPushButton("Close", self)
        close_btn.clicked.connect(self.accept)
        btns.addWidget(self.ref_btn)
        btns.addWidget(self.cancel_btn)
        btns.addWidget(del_btn)
        btns.addStretch(1)
        btns.addWidget(close_btn)
        layout.addLayout(btns)
        self.refresh()

    def refresh(self) -> None:
        self.list_widget.clear()
        queries = load_queries_from_workbook(self._bridge)
        for q in queries:
            item = QListWidgetItem(
                f"{q.name}  ({q.source_kind} -> {q.target_sheet or 'unloaded'}, {len(q.steps)} step(s))",
                self.list_widget,
            )
            item.setData(Qt.ItemDataRole.UserRole, q.name)
        self.status_lbl.setText(f"{len(queries)} workbook query definition(s).")

    def refresh_all(self) -> None:
        try:
            res = refresh_all_workbook(self._bridge)
            self.refresh()
            self.status_lbl.setText(
                f"Refreshed {len(res['queries'])} query(s), "
                f"{len(res['model_tables'])} model table(s), "
                f"{len(res['pivots'])} PivotTable(s), {res['charts']} chart(s)."
            )
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Refresh failed: {exc}")

    def refresh_all_async(self) -> None:
        self._stop_worker()
        try:
            queries = load_queries_from_workbook(self._bridge)
            snap_bridge = build_query_snapshot(self._bridge, queries)
        except Exception as exc:  # noqa: BLE001
            self.status_lbl.setText(f"Refresh failed: {exc}")
            return
        self._cancel_event = threading.Event()
        worker = _WorkbookRefreshWorker(snap_bridge, queries, self._cancel_event)
        worker.progress_changed.connect(self.status_lbl.setText)
        worker.finished_result.connect(self._on_async_refresh_done)
        self._worker = worker
        self.progress_bar.setVisible(True)
        self.ref_btn.setEnabled(False)
        self.cancel_btn.setEnabled(True)
        self.status_lbl.setText("Starting background refresh...")
        worker.start()

    def _retire_worker(self, worker: QThread | None, *, wait_ms: int = 5000) -> None:
        if worker is None:
            return
        for sig in (worker.progress_changed, worker.finished_result):
            try:
                sig.disconnect()
            except (RuntimeError, TypeError):
                pass
        if worker.isRunning() and not worker.wait(wait_ms):
            self._retired_workers.append(worker)
            worker.finished.connect(lambda w=worker: self._cleanup_retired_worker(w))
        else:
            worker.deleteLater()

    def _cleanup_retired_worker(self, worker: QThread) -> None:
        if worker in self._retired_workers:
            self._retired_workers.remove(worker)
        worker.deleteLater()

    def _on_async_refresh_done(self, results: Any, err: str, cancelled: bool) -> None:
        self.progress_bar.setVisible(False)
        self.ref_btn.setEnabled(True)
        self.cancel_btn.setEnabled(False)
        worker = self._worker
        self._worker = None
        self._cancel_event = None
        self._retire_worker(worker, wait_ms=2000)
        if cancelled:
            self.status_lbl.setText(err or "Refresh cancelled.")
        elif err:
            self.status_lbl.setText(err)
        else:
            try:
                res = refresh_all_workbook(
                    self._bridge,
                    progress_cb=self.status_lbl.setText,
                    precomputed_results=results if isinstance(results, dict) else None,
                )
                self.refresh()
                self.status_lbl.setText(
                    f"Refreshed {len(res['queries'])} query(s), "
                    f"{len(res['model_tables'])} model table(s), "
                    f"{len(res['pivots'])} PivotTable(s), {res['charts']} chart(s)."
                )
            except Exception as exc:  # noqa: BLE001
                self.status_lbl.setText(f"Refresh failed: {exc}")
        self.async_refresh_done.emit()

    def cancel_refresh(self) -> None:
        if self._cancel_event is not None:
            self._cancel_event.set()
            self.status_lbl.setText("Cancelling refresh...")

    def _stop_worker(self) -> None:
        if self._cancel_event is not None:
            self._cancel_event.set()
        worker = self._worker
        self._worker = None
        self._cancel_event = None
        self._retire_worker(worker, wait_ms=5000)
        if hasattr(self, "progress_bar"):
            self.progress_bar.setVisible(False)
            self.ref_btn.setEnabled(True)
            self.cancel_btn.setEnabled(False)

    def accept(self) -> None:
        self._stop_worker()
        super().accept()

    def reject(self) -> None:
        self._stop_worker()
        super().reject()

    def closeEvent(self, event: Any) -> None:  # noqa: N802
        self._stop_worker()
        super().closeEvent(event)

    def delete_selected(self) -> None:
        item = self.list_widget.currentItem()
        if item is None:
            return
        name = str(item.data(Qt.ItemDataRole.UserRole))
        queries = [q for q in load_queries_from_workbook(self._bridge) if q.name != name]
        save_queries_to_workbook(self._bridge, queries)
        self.refresh()
