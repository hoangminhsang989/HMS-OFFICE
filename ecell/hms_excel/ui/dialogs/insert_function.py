"""Excel-style Insert Function (fx) dialog backed by extracted 456 worksheet specs."""

from __future__ import annotations

from typing import Iterable

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from hms_excel.spec_loader import WorksheetFunctionSpec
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

_MOST_RECENTLY_USED: tuple[str, ...] = (
    "SUM",
    "AVERAGE",
    "IF",
    "XLOOKUP",
    "VLOOKUP",
    "COUNT",
    "COUNTA",
    "COUNTIF",
    "SUMIF",
    "MAX",
    "MIN",
    "INDEX",
    "MATCH",
    "TEXT",
    "CONCAT",
)


def _split_formula_args(inside: str) -> list[str]:
    """Split top-level formula arguments outside quotes, brackets, braces, and nested parens."""
    parts: list[str] = []
    buf: list[str] = []
    depth_paren = 0
    depth_brace = 0
    depth_bracket = 0
    in_dq = False
    in_sq = False
    i = 0
    n = len(inside)
    while i < n:
        ch = inside[i]
        if in_dq:
            buf.append(ch)
            if ch == '"':
                if i + 1 < n and inside[i + 1] == '"':
                    buf.append('"')
                    i += 1
                else:
                    in_dq = False
        elif in_sq:
            buf.append(ch)
            if ch == "'":
                if i + 1 < n and inside[i + 1] == "'":
                    buf.append("'")
                    i += 1
                else:
                    in_sq = False
        else:
            if ch == '"':
                in_dq = True
                buf.append(ch)
            elif ch == "'":
                in_sq = True
                buf.append(ch)
            elif ch == "(":
                depth_paren += 1
                buf.append(ch)
            elif ch == ")":
                depth_paren = max(0, depth_paren - 1)
                buf.append(ch)
            elif ch == "{":
                depth_brace += 1
                buf.append(ch)
            elif ch == "}":
                depth_brace = max(0, depth_brace - 1)
                buf.append(ch)
            elif ch == "[":
                depth_bracket += 1
                buf.append(ch)
            elif ch == "]":
                depth_bracket = max(0, depth_bracket - 1)
                buf.append(ch)
            elif ch == "," and depth_paren == 0 and depth_brace == 0 and depth_bracket == 0:
                parts.append("".join(buf).strip())
                buf.clear()
            else:
                buf.append(ch)
        i += 1
    parts.append("".join(buf).strip())
    return parts


class InsertFunctionDialog(QDialog):
    """Browse/search Excel functions and compose a ready-to-insert formula string."""

    formula_submitted = Signal(str)

    def __init__(
        self,
        functions: Iterable[WorksheetFunctionSpec],
        *,
        initial_formula: str = "",
        initial_category: str | None = None,
        initial_function: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Insert Function")
        self.resize(520, 620)
        self.setMinimumSize(480, 560)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))

        self._all_functions = sorted(functions, key=lambda f: f.name.upper())
        self._by_name: dict[str, WorksheetFunctionSpec] = {
            f.name.upper(): f for f in self._all_functions
        }
        self._active_spec: WorksheetFunctionSpec | None = None
        self._arg_edits: list[QLineEdit] = []
        self._built_formula = ""

        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QLineEdit {{ background: #FFFFFF; border: 1px solid {GRID_LINE_COLOR};"
            f"  border-radius: 2px; padding: 2px 6px; min-height: 20px; }}"
            f"QLineEdit:focus {{ border-color: {EXCEL_GREEN}; }}"
            f"QPushButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR};"
            f"  padding: 5px 14px; border-radius: 2px; min-width: 72px; }}"
            f"QPushButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF;"
            f"  border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 12)
        root.setSpacing(8)

        search_form = QFormLayout()
        search_form.setSpacing(6)
        self.search_edit = QLineEdit(self)
        self.search_edit.setPlaceholderText("Search by function name or parameter (e.g. SUM, VLOOKUP, rate)")
        search_form.addRow("Search for a function:", self.search_edit)

        self.category_combo = QComboBox(self)
        self.category_combo.addItem("All Categories", "__all__")
        self.category_combo.addItem("Most Recently Used", "__mru__")
        categories = sorted(
            {f.category.strip() for f in self._all_functions if f.category and f.category.strip()}
        )
        for cat in categories:
            self.category_combo.addItem(cat, cat)
        search_form.addRow("Or select a category:", self.category_combo)
        root.addLayout(search_form)

        list_lbl = QLabel("Select a function:", self)
        root.addWidget(list_lbl)

        self.function_list = QListWidget(self)
        self.function_list.setMinimumHeight(140)
        root.addWidget(self.function_list, 1)

        self.signature_label = QLabel("", self)
        self.signature_label.setWordWrap(True)
        self.signature_label.setStyleSheet("font-weight: 600; color: #1F1F1F; padding-top: 2px;")
        root.addWidget(self.signature_label)

        self.details_label = QLabel("", self)
        self.details_label.setWordWrap(True)
        self.details_label.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        root.addWidget(self.details_label)

        self._args_scroll = QScrollArea(self)
        self._args_scroll.setWidgetResizable(True)
        self._args_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._args_scroll.setMinimumHeight(130)
        self._args_scroll.setMaximumHeight(225)
        self._args_container = QWidget(self._args_scroll)
        self._args_container.setStyleSheet(f"background-color: {GRID_BG_COLOR};")
        self._args_form = QFormLayout(self._args_container)
        self._args_form.setContentsMargins(0, 4, 6, 4)
        self._args_form.setSpacing(6)
        self._args_scroll.setWidget(self._args_container)
        root.addWidget(self._args_scroll)

        self.preview_label = QLabel("Formula: =", self)
        self.preview_label.setWordWrap(True)
        self.preview_label.setStyleSheet(
            f"background: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR};"
            f" padding: 5px 8px; color: {CELL_TEXT_COLOR};"
        )
        root.addWidget(self.preview_label)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.ok_btn = QPushButton("OK", self)
        self.ok_btn.setObjectName("primaryBtn")
        self.ok_btn.setDefault(True)
        self.cancel_btn = QPushButton("Cancel", self)
        btn_row.addWidget(self.ok_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.search_edit.textChanged.connect(self._refresh_function_list)
        self.category_combo.currentIndexChanged.connect(self._refresh_function_list)
        self.function_list.currentItemChanged.connect(self._on_function_selected)
        self.function_list.itemDoubleClicked.connect(lambda _it: self._accept_formula())
        self.ok_btn.clicked.connect(self._accept_formula)
        self.cancel_btn.clicked.connect(self.reject)

        if initial_category:
            cat_idx = self.category_combo.findData(initial_category)
            if cat_idx < 0:
                cat_idx = self.category_combo.findText(initial_category)
            if cat_idx >= 0:
                self.category_combo.setCurrentIndex(cat_idx)

        self._refresh_function_list()
        if initial_function and not (initial_formula.strip().startswith("=") and "(" in initial_formula):
            self._select_function_by_name(initial_function)
            if self.function_list.currentRow() < 0 and self.category_combo.currentData() != "__all__":
                self.category_combo.setCurrentIndex(0)
                self._refresh_function_list()
                self._select_function_by_name(initial_function)
        else:
            self._preselect_from_formula(initial_formula)

    def _preselect_from_formula(self, formula: str) -> None:
        raw = formula.strip()
        if raw.startswith("="):
            raw = raw[1:].strip()
        if "(" in raw:
            fn_name = raw.split("(", 1)[0].strip().upper()
            if fn_name in self._by_name:
                self._select_function_by_name(fn_name)
                inside = raw[raw.find("(") + 1 :]
                if inside.endswith(")"):
                    inside = inside[:-1]
                if inside.strip():
                    parts = _split_formula_args(inside)
                    while len(self._arg_edits) < len(parts):
                        self._append_arg_row(len(self._arg_edits), self._active_spec)
                    for idx, val in enumerate(parts):
                        self._arg_edits[idx].setText(val)
                return
        if self.function_list.count() > 0 and self.function_list.currentRow() < 0:
            self.function_list.setCurrentRow(0)

    def _select_function_by_name(self, name: str) -> None:
        target = name.upper()
        for row in range(self.function_list.count()):
            item = self.function_list.item(row)
            if item is not None and item.text().upper() == target:
                self.function_list.setCurrentRow(row)
                self.function_list.scrollToItem(item)
                return

    def _refresh_function_list(self) -> None:
        query = self.search_edit.text().strip().lower()
        cat = self.category_combo.currentData()
        cur_name = (
            self.function_list.currentItem().text().upper()
            if self.function_list.currentItem() is not None
            else ""
        )

        if cat == "__mru__":
            mru_set = set(_MOST_RECENTLY_USED)
            pool = [
                self._by_name[name]
                for name in _MOST_RECENTLY_USED
                if name in self._by_name
            ]
            pool.extend(
                f for f in self._all_functions if f.name.upper() not in mru_set
            )
            pool = pool[: len(_MOST_RECENTLY_USED)] if not query else pool
        elif cat == "__all__" or not cat:
            pool = self._all_functions
        else:
            pool = [f for f in self._all_functions if f.category == cat]

        if query:
            pool = [
                f
                for f in pool
                if query in f.name.lower()
                or query in f.category.lower()
                or any(query in p.lower() for p in f.params)
            ]

        self.function_list.blockSignals(True)
        self.function_list.clear()
        for spec in pool:
            item = QListWidgetItem(spec.name)
            item.setData(Qt.ItemDataRole.UserRole, spec.name.upper())
            self.function_list.addItem(item)
        self.function_list.blockSignals(False)

        if cur_name:
            self._select_function_by_name(cur_name)
        if self.function_list.currentRow() < 0 and self.function_list.count() > 0:
            self.function_list.setCurrentRow(0)
        elif self.function_list.count() == 0:
            self._clear_arg_inputs()
            self.signature_label.setText("No matching worksheet function")
            self.details_label.setText("")
            self.preview_label.setText("Formula: =")

    def _clear_arg_inputs(self) -> None:
        self._arg_edits.clear()
        while self._args_form.rowCount() > 0:
            self._args_form.removeRow(0)

    def _append_arg_row(self, idx: int, spec: WorksheetFunctionSpec | None) -> None:
        params = list(spec.params) if spec is not None else []
        pname = params[idx] if idx < len(params) else f"Arg{idx + 1}"
        min_args = spec.min_args if spec is not None else 0
        req_tag = "*" if idx < min_args else "(optional)"
        edit = QLineEdit(self._args_container)
        edit.setMinimumHeight(24)
        edit.setPlaceholderText(f"{pname} {req_tag}")
        edit.textChanged.connect(self._update_preview)
        self._args_form.addRow(f"{pname}:", edit)
        self._arg_edits.append(edit)

    def _on_function_selected(
        self,
        current: QListWidgetItem | None,
        _previous: QListWidgetItem | None = None,
    ) -> None:
        if current is None:
            return
        spec = self._by_name.get(str(current.data(Qt.ItemDataRole.UserRole) or current.text()).upper())
        if spec is None:
            return
        self._active_spec = spec
        params_list = list(spec.params)
        param_sig = ", ".join(params_list)
        self.signature_label.setText(f"{spec.name}({param_sig})")
        if spec.max_args > spec.min_args:
            arg_note = f"{spec.min_args}..{spec.max_args} args"
        else:
            arg_note = f"{spec.min_args} arg(s)"
        cat_text = spec.category or "General"
        self.details_label.setText(
            f"Category: {cat_text} | {arg_note} | Returns: {spec.return_type or 'Variant'}"
        )

        self._clear_arg_inputs()
        total_slots = len(params_list)
        if total_slots == 0 and spec.max_args > 0:
            total_slots = min(3, spec.max_args)
        for idx in range(total_slots):
            self._append_arg_row(idx, spec)

        self._update_preview()

    def selected_function_name(self) -> str:
        item = self.function_list.currentItem()
        return item.text() if item is not None else ""

    def built_formula(self) -> str:
        name = self.selected_function_name()
        if not name:
            return self._built_formula
        args = [e.text().strip() for e in self._arg_edits]
        while args and not args[-1]:
            args.pop()
        joined = ", ".join(args)
        return f"={name}({joined})"

    def _update_preview(self) -> None:
        formula = self.built_formula()
        self.preview_label.setText(f"Formula: {formula}" if formula else "Formula: =")

    def _accept_formula(self) -> None:
        formula = self.built_formula()
        if not formula:
            return
        self._built_formula = formula
        self.formula_submitted.emit(formula)
        self.accept()
