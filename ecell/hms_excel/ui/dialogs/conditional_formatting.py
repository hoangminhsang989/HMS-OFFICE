"""Office16-styled Conditional Formatting New Rule & Manage Rules dialog."""

from __future__ import annotations

import copy
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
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


_UNSET: Any = object()


def _format_sqref_default(bridge: WorkbookBridge) -> str:
    r0, c0, r1, c1 = bridge.selection_range()
    return (
        coord_to_a1(r0, c0)
        if (r0, c0) == (r1, c1)
        else f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}"
    )


class ConditionalFormattingDialog(QDialog):
    """Manage Rules & Create New Conditional Formatting Rules dialog."""

    def __init__(self, bridge: WorkbookBridge, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._editing_rule_id: int | None = None
        self._editing_rule_snapshot: dict[str, Any] | None = None
        self._editing_base_dxf: dict[str, Any] | None = None
        self.setWindowTitle("Conditional Formatting Rules Manager")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(640, 460)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding: 10px 8px 8px 8px; font-weight: 600; }}"
            f"QPushButton {{ padding: 4px 10px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; background: {HEADER_BG_COLOR}; }}"
            f"QPushButton#primaryBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QLineEdit, QComboBox {{ border: 1px solid {GRID_LINE_COLOR}; padding: 2px 5px; background: #FFFFFF; }}"
            f"QTableWidget {{ border: 1px solid {GRID_LINE_COLOR}; gridline-color: {GRID_LINE_COLOR}; background: #FFFFFF; }}"
        )

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(8)

        # Manage rules toolbar + table
        bar = QHBoxLayout()
        up_btn = QPushButton("Move Up", self)
        up_btn.clicked.connect(lambda: self._reorder_selected(-1))
        down_btn = QPushButton("Move Down", self)
        down_btn.clicked.connect(lambda: self._reorder_selected(1))
        self.edit_rule_btn = QPushButton("Edit Selected Rule", self)
        self.edit_rule_btn.clicked.connect(self._load_selected_for_edit)
        del_btn = QPushButton("Delete Rule", self)
        del_btn.clicked.connect(self._delete_selected)
        clr_btn = QPushButton("Clear Selection Rules", self)
        clr_btn.clicked.connect(self._clear_selection)
        bar.addWidget(up_btn)
        bar.addWidget(down_btn)
        bar.addWidget(self.edit_rule_btn)
        bar.addWidget(del_btn)
        bar.addWidget(clr_btn)
        bar.addStretch(1)
        layout.addLayout(bar)

        self.rules_table = QTableWidget(0, 4, self)
        self.rules_table.setHorizontalHeaderLabels(["Rule Type", "Details", "Applies to", "Stop If True"])
        self.rules_table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.rules_table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.rules_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.rules_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        self.rules_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        self.rules_table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.rules_table.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        self.rules_table.cellDoubleClicked.connect(lambda row, _col: self._load_rule_row_for_edit(row))
        layout.addWidget(self.rules_table, 1)

        # Rule builder (New / Edit)
        self.rule_grp = QGroupBox("New Rule", self)
        form = QFormLayout(self.rule_grp)
        form.setSpacing(6)

        self.sqref_edit = QLineEdit(_format_sqref_default(self._bridge), self.rule_grp)
        form.addRow("Applies to:", self.sqref_edit)

        self.kind_combo = QComboBox(self.rule_grp)
        for lbl, key in (
            ("Cell Value", "cell_is"),
            ("Use a Formula", "expression"),
            ("Text Contains", "text"),
            ("Blanks / Errors", "blanks_errors"),
            ("Date Occurring", "time_period"),
            ("Top / Bottom Rank", "top_bottom"),
            ("Above / Below Average", "above_average"),
            ("Unique / Duplicate", "unique_duplicate"),
            ("Data Bar", "data_bar"),
            ("Color Scale", "color_scale"),
            ("Icon Set", "icon_set"),
        ):
            self.kind_combo.addItem(lbl, key)
        form.addRow("Rule Type:", self.kind_combo)

        self.op_combo = QComboBox(self.rule_grp)
        for lbl, key in (
            ("greater than", "greater_than"),
            ("less than", "less_than"),
            ("greater or equal", "greater_equal"),
            ("less or equal", "less_equal"),
            ("equal", "equal"),
            ("not equal", "not_equal"),
            ("between", "between"),
            ("not between", "not_between"),
            ("contains", "contains"),
            ("not contains", "not_contains"),
            ("begins with", "begins_with"),
            ("ends with", "ends_with"),
            ("contains blanks", "blanks"),
            ("not contains blanks", "no_blanks"),
            ("contains errors", "errors"),
            ("not contains errors", "no_errors"),
        ):
            self.op_combo.addItem(lbl, key)
        self.kind_combo.currentIndexChanged.connect(self._on_kind_changed)
        form.addRow("Operator / Subtype:", self.op_combo)

        vals_row = QHBoxLayout()
        self.formula1_edit = QLineEdit("0", self.rule_grp)
        self.formula1_edit.setPlaceholderText("Formula1 / Value")
        self.formula2_edit = QLineEdit("", self.rule_grp)
        self.formula2_edit.setPlaceholderText("Formula2 (Between)")
        vals_row.addWidget(self.formula1_edit)
        vals_row.addWidget(self.formula2_edit)
        form.addRow("Values / Formula:", vals_row)

        style_row = QHBoxLayout()
        self.fill_edit = QLineEdit("FFC7CE", self.rule_grp)
        self.fill_edit.setMaximumWidth(86)
        self.font_edit = QLineEdit("9C0006", self.rule_grp)
        self.font_edit.setMaximumWidth(86)
        self.stop_chk = QCheckBox("Stop If True", self.rule_grp)
        self.add_rule_btn = QPushButton("Add Rule", self.rule_grp)
        self.add_rule_btn.clicked.connect(self._on_add_clicked)
        self.cancel_edit_btn = QPushButton("Cancel Edit", self.rule_grp)
        self.cancel_edit_btn.clicked.connect(self._cancel_edit)
        self.cancel_edit_btn.hide()
        style_row.addWidget(QLabel("Fill #", self.rule_grp))
        style_row.addWidget(self.fill_edit)
        style_row.addWidget(QLabel("Font #", self.rule_grp))
        style_row.addWidget(self.font_edit)
        style_row.addWidget(self.stop_chk)
        style_row.addStretch(1)
        style_row.addWidget(self.cancel_edit_btn)
        style_row.addWidget(self.add_rule_btn)
        form.addRow("Format / Apply:", style_row)
        layout.addWidget(self.rule_grp)

        self.error_lbl = QLabel("", self)
        self.error_lbl.setStyleSheet("color: #C42B1C; font-size: 8.5pt;")
        self.error_lbl.hide()
        layout.addWidget(self.error_lbl)

        btns = QHBoxLayout()
        btns.addStretch(1)
        ok_btn = QPushButton("Close", self)
        ok_btn.setObjectName("primaryBtn")
        ok_btn.clicked.connect(self.accept)
        btns.addWidget(ok_btn)
        layout.addLayout(btns)

        self._refresh_rules_table()

    def _refresh_rules_table(self) -> None:
        rules = self._bridge.list_cf_rules()
        self.rules_table.setRowCount(0)
        select_row = -1
        for rule in rules:
            r = self.rules_table.rowCount()
            self.rules_table.insertRow(r)
            rid = int(rule["id"])
            if self._editing_rule_id == rid:
                select_row = r
            kind = str(rule.get("kind", ""))
            if kind == "cell_is":
                op = str(rule.get("operator", ""))
                f1 = "" if rule.get("formula1") is None else str(rule.get("formula1"))
                f2 = rule.get("formula2")
                detail = f"{op} {f1}..{f2}" if f2 is not None and str(f2) != "" else f"{op} {f1}"
            else:
                detail = str(rule.get("formula") or rule.get("text") or rule.get("icon_set") or kind)
            it0 = QTableWidgetItem(kind)
            it0.setData(Qt.ItemDataRole.UserRole, rid)
            self.rules_table.setItem(r, 0, it0)
            self.rules_table.setItem(r, 1, QTableWidgetItem(detail))
            self.rules_table.setItem(r, 2, QTableWidgetItem(str(rule.get("sqref", ""))))
            chk = QCheckBox(self.rules_table)
            chk.setChecked(bool(rule.get("stop_if_true", False)))
            chk.toggled.connect(
                lambda checked, rule_id=rid: self._toggle_stop_if_true(rule_id, checked)
            )
            self.rules_table.setCellWidget(r, 3, chk)
        if select_row >= 0:
            self.rules_table.selectRow(select_row)
        elif self._editing_rule_id is not None:
            self._cancel_edit()

    def _toggle_stop_if_true(self, rule_id: int, checked: bool) -> None:
        self.error_lbl.hide()
        try:
            self._bridge.update_cf_rule(rule_id, stop_if_true=bool(checked))
            if self._editing_rule_id == rule_id:
                self.stop_chk.setChecked(bool(checked))
                if self._editing_rule_snapshot is not None:
                    self._editing_rule_snapshot["stop_if_true"] = bool(checked)
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()
            self._refresh_rules_table()

    def _reorder_selected(self, delta: int) -> None:
        self.error_lbl.hide()
        row = self.rules_table.currentRow()
        try:
            rules = self._bridge.list_cf_rules()
            target = row + delta
            if row < 0 or target < 0 or target >= len(rules):
                return
            ids = [int(r["id"]) for r in rules]
            ids[row], ids[target] = ids[target], ids[row]
            self._bridge.reorder_cf_rules(ids)
            self._refresh_rules_table()
            self.rules_table.selectRow(target)
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()

    def _delete_selected(self) -> None:
        self.error_lbl.hide()
        row = self.rules_table.currentRow()
        if row < 0:
            return
        it = self.rules_table.item(row, 0)
        if it is None:
            return
        rid = int(it.data(Qt.ItemDataRole.UserRole))
        try:
            self._bridge.delete_cf_rule(rid)
            if self._editing_rule_id == rid:
                self._cancel_edit()
            self._refresh_rules_table()
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()

    def _clear_selection(self) -> None:
        self.error_lbl.hide()
        try:
            r0, c0, r1, c1 = self._bridge.selection_range()
            self._bridge.clear_cf_rules(r0, c0, r1, c1)
            self._refresh_rules_table()
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()

    def _selected_rule_id(self) -> int | None:
        row = self.rules_table.currentRow()
        if row < 0:
            return None
        it = self.rules_table.item(row, 0)
        if it is None:
            return None
        return int(it.data(Qt.ItemDataRole.UserRole))

    @staticmethod
    def _unpack_rule_fields(rule: dict[str, Any]) -> tuple[str, str | None, str, str]:
        kind = str(rule.get("kind", "cell_is"))
        ui_kind = kind
        ui_op: str | None = None
        f1 = ""
        f2 = ""
        if kind == "cell_is":
            raw_op = str(rule.get("operator", "greater_than")).lower()
            ui_op = {
                "greater": "greater_than",
                "less": "less_than",
                "greater_than_or_equal": "greater_equal",
                "less_than_or_equal": "less_equal",
            }.get(raw_op, raw_op)
            f1 = "" if rule.get("formula1") is None else str(rule.get("formula1"))
            f2 = "" if rule.get("formula2") is None else str(rule.get("formula2"))
        elif kind == "expression":
            f1 = "" if rule.get("formula") is None else str(rule.get("formula"))
        elif kind == "text_rule":
            ui_kind = "text"
            raw_op = str(rule.get("op", "contains_text")).lower()
            ui_op = {
                "contains_text": "contains",
                "not_contains_text": "not_contains",
            }.get(raw_op, raw_op)
            f1 = "" if rule.get("text") is None else str(rule.get("text"))
        elif kind == "blanks":
            ui_kind = "blanks_errors"
            ui_op = "no_blanks" if rule.get("invert") else "blanks"
        elif kind == "errors":
            ui_kind = "blanks_errors"
            ui_op = "no_errors" if rule.get("invert") else "errors"
        elif kind == "time_period":
            f1 = "" if rule.get("period") is None else str(rule.get("period"))
        elif kind == "top_bottom":
            f1 = str(rule.get("rank", 10))
        elif kind == "icon_set":
            f1 = "" if rule.get("icon_set") is None else str(rule.get("icon_set"))
        return ui_kind, ui_op, f1, f2

    def _extract_dxf_colors(
        self, rule: dict[str, Any]
    ) -> tuple[dict[str, Any] | None, int | None, int | None]:
        kind = str(rule.get("kind", ""))
        if kind == "data_bar":
            raw_bar = rule.get("color_rgb")
            return None, (None if raw_bar is None else int(raw_bar) & 0xFFFFFF), None
        dxf_id = rule.get("dxf_id")
        if dxf_id is None:
            return None, None, None
        dxf_dict = self._bridge.get_dxf(int(dxf_id))
        if not isinstance(dxf_dict, dict):
            return None, None, None
        fill_obj = dxf_dict.get("fill") or {}
        fg = fill_obj.get("fg_rgb")
        if fg is None:
            fg = fill_obj.get("bg_rgb")
        font_obj = dxf_dict.get("font") or {}
        fc = font_obj.get("color_rgb")
        return (
            copy.deepcopy(dxf_dict),
            (None if fg is None else int(fg) & 0xFFFFFF),
            (None if fc is None else int(fc) & 0xFFFFFF),
        )

    def _load_selected_for_edit(self) -> None:
        rid = self._selected_rule_id()
        if rid is not None:
            self.load_rule_for_edit(rid)

    def _load_rule_row_for_edit(self, row: int) -> None:
        if row < 0:
            return
        self.rules_table.selectRow(row)
        it = self.rules_table.item(row, 0)
        if it is not None:
            self.load_rule_for_edit(int(it.data(Qt.ItemDataRole.UserRole)))

    def load_rule_for_edit(self, rule_id: int) -> dict[str, Any]:
        """Load an existing rule into the form for in-place editing."""
        self.error_lbl.hide()
        rules = self._bridge.list_cf_rules()
        match = next((r for r in rules if int(r["id"]) == int(rule_id)), None)
        if match is None:
            raise ValueError(f"Conditional formatting rule {rule_id} not found")

        self._editing_rule_id = int(match["id"])
        self._editing_rule_snapshot = copy.deepcopy(match)
        base_dxf, fill_rgb, font_rgb = self._extract_dxf_colors(match)
        self._editing_base_dxf = base_dxf

        ui_kind, ui_op, f1, f2 = self._unpack_rule_fields(match)
        self.sqref_edit.setText(str(match.get("sqref", "")))
        k_idx = self.kind_combo.findData(ui_kind)
        if k_idx >= 0:
            self.kind_combo.setCurrentIndex(k_idx)
        if ui_op is not None:
            o_idx = self.op_combo.findData(ui_op)
            if o_idx >= 0:
                self.op_combo.setCurrentIndex(o_idx)
        self.formula1_edit.setText(f1)
        self.formula2_edit.setText(f2)
        self.fill_edit.setText(f"{fill_rgb:06X}" if fill_rgb is not None else "")
        self.font_edit.setText(f"{font_rgb:06X}" if font_rgb is not None else "")
        self.stop_chk.setChecked(bool(match.get("stop_if_true", False)))

        self.rule_grp.setTitle(f"Edit Rule #{self._editing_rule_id}")
        self.add_rule_btn.setText("Save Rule")
        self.cancel_edit_btn.show()
        return match

    def _cancel_edit(self) -> None:
        self._editing_rule_id = None
        self._editing_rule_snapshot = None
        self._editing_base_dxf = None
        self.rule_grp.setTitle("New Rule")
        self.add_rule_btn.setText("Add Rule")
        self.cancel_edit_btn.hide()
        self.error_lbl.hide()

    def _on_kind_changed(self) -> None:
        kind = str(self.kind_combo.currentData())
        default_op = {
            "blanks_errors": "blanks",
            "text": "contains",
            "cell_is": "greater_than",
        }.get(kind)
        if default_op is not None:
            idx = self.op_combo.findData(default_op)
            if idx >= 0:
                self.op_combo.setCurrentIndex(idx)

    @staticmethod
    def _parse_hex_rgb(text: str, field_name: str) -> int | None:
        cleaned = text.strip().lstrip("#")
        if not cleaned:
            return None
        if len(cleaned) != 6:
            raise ValueError(f"{field_name} must be a 6-digit hex RGB color (e.g. FFC7CE)")
        try:
            return int(cleaned, 16)
        except ValueError as exc:
            raise ValueError(f"{field_name} must be a valid hex RGB color") from exc

    def _on_add_clicked(self) -> None:
        self.error_lbl.hide()
        kind = str(self.kind_combo.currentData())
        op = str(self.op_combo.currentData())
        f1 = self.formula1_edit.text().strip()
        f2 = self.formula2_edit.text().strip() or None
        try:
            fill_rgb = self._parse_hex_rgb(self.fill_edit.text(), "Fill #")
            font_rgb = self._parse_hex_rgb(self.font_edit.text(), "Font #")
            if self._editing_rule_id is not None:
                self.update_selected_rule(
                    kind,
                    rule_id=self._editing_rule_id,
                    operator=op,
                    formula1=f1,
                    formula2=f2,
                    fill_rgb=fill_rgb,
                    font_rgb=font_rgb,
                    stop_if_true=self.stop_chk.isChecked(),
                    sqref=self.sqref_edit.text().strip(),
                )
            else:
                self.add_quick_rule(
                    kind,
                    operator=op,
                    formula1=f1,
                    formula2=f2,
                    fill_rgb=fill_rgb,
                    font_rgb=font_rgb,
                    stop_if_true=self.stop_chk.isChecked(),
                    sqref=self.sqref_edit.text().strip(),
                )
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()

    @staticmethod
    def _merge_dxf(
        base_dxf: dict[str, Any] | None,
        fill_rgb: int | None,
        font_rgb: int | None,
    ) -> dict[str, Any]:
        dxf: dict[str, Any] = {}
        if isinstance(base_dxf, dict):
            for key in ("font", "fill", "borders", "num_fmt"):
                val = base_dxf.get(key)
                if val is not None:
                    dxf[key] = copy.deepcopy(val)
        if fill_rgb is not None:
            fill_dict = dict(dxf.get("fill") or {})
            fill_dict["pattern"] = fill_dict.get("pattern") or "solid"
            fill_dict["fg_rgb"] = int(fill_rgb)
            dxf["fill"] = fill_dict
        else:
            dxf.pop("fill", None)
        if font_rgb is not None:
            font_dict = dict(dxf.get("font") or {})
            font_dict["color_rgb"] = int(font_rgb)
            dxf["font"] = font_dict
        elif isinstance(dxf.get("font"), dict):
            dxf["font"].pop("color_rgb", None)
            if all(v is None for v in dxf["font"].values()):
                dxf.pop("font", None)
        return dxf

    def _build_rule_spec(
        self,
        kind: str,
        *,
        operator: str,
        formula1: str,
        formula2: str | None,
        fill_rgb: int | None,
        font_rgb: int | None,
        icon_set: str,
        base_rule: dict[str, Any] | None = None,
        base_dxf: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        dxf = self._merge_dxf(base_dxf, fill_rgb, font_rgb)
        dxf_part = {"dxf": dxf} if dxf else {}

        if kind == "cell_is":
            spec: dict[str, Any] = {
                "kind": "cell_is",
                "operator": operator,
                "formula1": formula1,
                **dxf_part,
            }
            if formula2:
                spec["formula2"] = formula2
            return spec
        if kind == "expression":
            return {"kind": "expression", "formula": formula1 or "=TRUE", **dxf_part}
        if kind == "text":
            text_op = operator if ("contains" in operator or "with" in operator) else "contains"
            return {"kind": "text", "op": text_op, "text": formula1, **dxf_part}
        if kind == "blanks_errors":
            op_low = (operator or "blanks").strip().lower()
            if op_low in ("no_blanks", "not_contains_blanks", "not_blanks"):
                return {"kind": "blanks", "invert": True, **dxf_part}
            if op_low in ("errors", "contains_errors"):
                return {"kind": "errors", "invert": False, **dxf_part}
            if op_low in ("no_errors", "not_contains_errors", "not_errors"):
                return {"kind": "errors", "invert": True, **dxf_part}
            return {"kind": "blanks", "invert": False, **dxf_part}
        if kind == "time_period":
            period = (
                formula1
                if formula1
                else str((base_rule or {}).get("period") or "today")
            )
            return {"kind": "time_period", "period": period, **dxf_part}
        if kind == "top_bottom":
            rank_raw = (formula1 or "10").strip()
            try:
                rank_val = int(rank_raw)
            except ValueError as exc:
                self.error_lbl.setText(f"Invalid rank '{rank_raw}': must be an integer")
                self.error_lbl.show()
                raise ValueError(f"Invalid rank '{rank_raw}': must be an integer") from exc
            if rank_val <= 0:
                self.error_lbl.setText("Rank must be a positive integer")
                self.error_lbl.show()
                raise ValueError("Rank must be a positive integer")
            prev = base_rule if (base_rule or {}).get("kind") == "top_bottom" else {}
            return {
                "kind": "top_bottom",
                "rank": rank_val,
                "bottom": bool(prev.get("bottom", False)),
                "percent": bool(prev.get("percent", False)),
                **dxf_part,
            }
        if kind == "above_average":
            prev = base_rule if (base_rule or {}).get("kind") == "above_average" else {}
            spec = {
                "kind": "above_average",
                "above": bool(prev.get("above", True)),
                "equal_average": bool(prev.get("equal_average", False)),
                **dxf_part,
            }
            if prev.get("std_dev") is not None:
                spec["std_dev"] = int(prev["std_dev"])
            return spec
        if kind == "unique_duplicate":
            prev = base_rule if (base_rule or {}).get("kind") == "unique_duplicate" else {}
            return {
                "kind": "unique_duplicate",
                "unique": bool(prev.get("unique", False)),
                **dxf_part,
            }
        if kind == "data_bar":
            prev = base_rule if (base_rule or {}).get("kind") == "data_bar" else {}
            spec = {
                "kind": "data_bar",
                "min_cfvo": prev.get("min_cfvo", {"cfvo_type": "min"}),
                "max_cfvo": prev.get("max_cfvo", {"cfvo_type": "max"}),
                "color_rgb": fill_rgb if fill_rgb is not None else int(prev.get("color_rgb", 0x638EC6)),
                "gradient": bool(prev.get("gradient", True)),
                "show_value": bool(prev.get("show_value", True)),
            }
            if prev.get("negative_color_rgb") is not None:
                spec["negative_color_rgb"] = int(prev["negative_color_rgb"])
            if prev.get("border_color_rgb") is not None:
                spec["border_color_rgb"] = int(prev["border_color_rgb"])
            return spec
        if kind == "color_scale":
            prev = base_rule if (base_rule or {}).get("kind") == "color_scale" else {}
            default_pts = [
                ({"cfvo_type": "min"}, 0xF8696B),
                ({"cfvo_type": "percentile", "val": "50"}, 0xFFEB84),
                ({"cfvo_type": "max"}, 0x63BE7B),
            ]
            return {
                "kind": "color_scale",
                "points": prev.get("points", default_pts),
            }
        prev = base_rule if (base_rule or {}).get("kind") == "icon_set" else {}
        return {
            "kind": "icon_set",
            "icon_set": icon_set or str(prev.get("icon_set") or "3Arrows"),
            "thresholds": prev.get(
                "thresholds",
                [
                    {"cfvo_type": "percent", "val": "0"},
                    {"cfvo_type": "percent", "val": "33"},
                    {"cfvo_type": "percent", "val": "67"},
                ],
            ),
            "reverse": bool(prev.get("reverse", False)),
            "show_value": bool(prev.get("show_value", True)),
        }

    def add_quick_rule(
        self,
        kind: str,
        *,
        operator: str = "greater_than",
        formula1: str = "0",
        formula2: str | None = None,
        fill_rgb: int | None = 0xFFC7CE,
        font_rgb: int | None = None,
        icon_set: str = "3Arrows",
        stop_if_true: bool = False,
        sqref: str | None = None,
    ) -> dict[str, Any]:
        """Add a Conditional Formatting rule directly and update rule list."""
        self.error_lbl.hide()
        target_sqref = sqref or self.sqref_edit.text().strip() or _format_sqref_default(self._bridge)
        spec = self._build_rule_spec(
            kind,
            operator=operator,
            formula1=formula1,
            formula2=formula2,
            fill_rgb=fill_rgb,
            font_rgb=font_rgb,
            icon_set=icon_set,
        )
        try:
            created = self._bridge.add_cf_rule(target_sqref, spec, stop_if_true=stop_if_true)
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()
            raise
        self._refresh_rules_table()
        return created

    def update_selected_rule(
        self,
        kind: str | None = None,
        *,
        rule_id: int | None = None,
        operator: str | None = None,
        formula1: str | None = None,
        formula2: str | None = _UNSET,
        fill_rgb: int | None = _UNSET,
        font_rgb: int | None = _UNSET,
        icon_set: str | None = None,
        stop_if_true: bool | None = None,
        sqref: str | None = None,
    ) -> dict[str, Any]:
        """Update the currently edited or selected Conditional Formatting rule preserving id & priority."""
        self.error_lbl.hide()
        target_id = (
            int(rule_id)
            if rule_id is not None
            else (self._editing_rule_id if self._editing_rule_id is not None else self._selected_rule_id())
        )
        if target_id is None:
            msg = "Select a conditional formatting rule to edit."
            self.error_lbl.setText(msg)
            self.error_lbl.show()
            raise ValueError(msg)

        rules = self._bridge.list_cf_rules()
        existing = next((r for r in rules if int(r["id"]) == target_id), None)
        if existing is None:
            msg = f"Conditional formatting rule {target_id} not found"
            self.error_lbl.setText(msg)
            self.error_lbl.show()
            raise ValueError(msg)

        in_form_edit = self._editing_rule_id == target_id
        ext_kind, ext_op, ext_f1, ext_f2 = self._unpack_rule_fields(existing)
        ext_dxf, ext_fill, ext_font = self._extract_dxf_colors(existing)

        resolved_kind = (
            kind
            if kind is not None
            else (str(self.kind_combo.currentData()) if in_form_edit else ext_kind)
        )
        resolved_op = (
            operator
            if operator is not None
            else (
                str(self.op_combo.currentData())
                if in_form_edit
                else (ext_op or "greater_than")
            )
        )
        resolved_f1 = (
            formula1
            if formula1 is not None
            else (self.formula1_edit.text().strip() if in_form_edit else ext_f1)
        )
        if formula2 is _UNSET:
            resolved_f2: str | None = (
                (self.formula2_edit.text().strip() or None)
                if in_form_edit
                else (ext_f2 or None)
            )
        else:
            resolved_f2 = formula2
        if fill_rgb is _UNSET:
            resolved_fill = (
                self._parse_hex_rgb(self.fill_edit.text(), "Fill #")
                if in_form_edit
                else ext_fill
            )
        else:
            resolved_fill = fill_rgb
        if font_rgb is _UNSET:
            resolved_font = (
                self._parse_hex_rgb(self.font_edit.text(), "Font #")
                if in_form_edit
                else ext_font
            )
        else:
            resolved_font = font_rgb
        resolved_icon = (
            icon_set
            if icon_set is not None
            else str(existing.get("icon_set") or "3Arrows")
        )
        resolved_stop = (
            bool(stop_if_true)
            if stop_if_true is not None
            else (
                self.stop_chk.isChecked()
                if in_form_edit
                else bool(existing.get("stop_if_true", False))
            )
        )
        resolved_sqref = (
            sqref
            if sqref is not None and sqref.strip()
            else (
                self.sqref_edit.text().strip()
                if in_form_edit and self.sqref_edit.text().strip()
                else str(existing.get("sqref", ""))
            )
        )
        base_dxf = self._editing_base_dxf if in_form_edit else ext_dxf
        base_rule = self._editing_rule_snapshot if in_form_edit else existing
        spec = self._build_rule_spec(
            resolved_kind,
            operator=resolved_op,
            formula1=resolved_f1,
            formula2=resolved_f2,
            fill_rgb=resolved_fill,
            font_rgb=resolved_font,
            icon_set=resolved_icon,
            base_rule=base_rule,
            base_dxf=base_dxf,
        )

        try:
            updated = self._bridge.update_cf_rule(
                target_id,
                sqref=resolved_sqref,
                rule=spec,
                priority=int(existing["priority"]),
                stop_if_true=resolved_stop,
            )
        except Exception as exc:  # noqa: BLE001
            self.error_lbl.setText(str(exc))
            self.error_lbl.show()
            raise

        self._cancel_edit()
        self._refresh_rules_table()
        for r in range(self.rules_table.rowCount()):
            it = self.rules_table.item(r, 0)
            if it is not None and int(it.data(Qt.ItemDataRole.UserRole)) == target_id:
                self.rules_table.selectRow(r)
                break
        return updated
