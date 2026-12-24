"""Office16-styled AutoFilter header dropdown popup (Sort, Search, Value/Date tree, Top 10, Custom)."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QSpinBox,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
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


class AutoFilterPopup(QDialog):
    """Anchored Excel AutoFilter dropdown supporting Sort, Search, Values/Date tree, Custom, and Top 10."""

    filter_applied = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge,
        col_offset: int,
        *,
        table_name: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._col_offset = int(col_offset)
        self._table_name = table_name
        self.setWindowTitle("Filter")
        if QApplication.platformName() == "offscreen":
            self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        else:
            self.setWindowFlags(Qt.WindowType.Popup | Qt.WindowType.FramelessWindowHint)
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(270, 390)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; border: 1px solid #A0A0A0; color: {CELL_TEXT_COLOR}; }}"
            f"QPushButton {{ padding: 4px 10px; border: 1px solid {GRID_LINE_COLOR}; border-radius: 2px; background: {HEADER_BG_COLOR}; text-align: left; }}"
            f"QPushButton:hover {{ background: #E9F3EC; border-color: {EXCEL_GREEN}; }}"
            f"QPushButton#okBtn {{ background: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; text-align: center; }}"
            f"QPushButton#cancelBtn {{ text-align: center; }}"
            f"QLineEdit, QComboBox, QSpinBox {{ border: 1px solid {GRID_LINE_COLOR}; padding: 2px 5px; background: #FFFFFF; }}"
        )

        self._options: dict[str, Any] = self._bridge.get_column_filter_options(
            self._col_offset, table_name=self._table_name
        )
        self._value_items: dict[str, QTreeWidgetItem] = {}
        self._year_items: list[QTreeWidgetItem] = []
        self._blank_item: QTreeWidgetItem | None = None
        self._select_all_item: QTreeWidgetItem | None = None
        self._suppress_tree_events = False
        self._extra_custom_criterion: dict[str, Any] | None = None
        self._custom_and_mode: bool = True

        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        layout.setSpacing(6)

        sort_asc_btn = QPushButton("Sort A to Z / Smallest to Largest", self)
        sort_asc_btn.clicked.connect(lambda: self._sort_column("ascending"))
        sort_desc_btn = QPushButton("Sort Z to A / Largest to Smallest", self)
        sort_desc_btn.clicked.connect(lambda: self._sort_column("descending"))
        clear_btn = QPushButton("Clear Filter From Column", self)
        clear_btn.clicked.connect(self._clear_column_filter)
        layout.addWidget(sort_asc_btn)
        layout.addWidget(sort_desc_btn)
        layout.addWidget(clear_btn)

        sep = QFrame(self)
        sep.setFrameShape(QFrame.Shape.HLine)
        sep.setStyleSheet(f"color: {GRID_LINE_COLOR};")
        layout.addWidget(sep)

        mode_row = QHBoxLayout()
        mode_lbl = QLabel("Filter mode:", self)
        mode_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR};")
        self.mode_combo = QComboBox(self)
        self.mode_combo.addItem("Values & Dates", "values")
        self.mode_combo.addItem("Custom Criteria", "custom")
        self.mode_combo.addItem("Top 10", "top10")
        self.mode_combo.addItem("Color", "color")
        self.mode_combo.currentIndexChanged.connect(self._sync_mode_visibility)
        mode_row.addWidget(mode_lbl)
        mode_row.addWidget(self.mode_combo, 1)
        layout.addLayout(mode_row)

        self.values_panel = QWidget(self)
        v_layout = QVBoxLayout(self.values_panel)
        v_layout.setContentsMargins(0, 0, 0, 0)
        v_layout.setSpacing(4)
        self.search_edit = QLineEdit(self.values_panel)
        self.search_edit.setPlaceholderText("Search...")
        self.search_edit.textChanged.connect(self._filter_tree_text)
        v_layout.addWidget(self.search_edit)

        self.tree = QTreeWidget(self.values_panel)
        self.tree.setHeaderHidden(True)
        self.tree.setRootIsDecorated(True)
        self.tree.itemChanged.connect(self._on_tree_item_changed)
        v_layout.addWidget(self.tree, 1)
        layout.addWidget(self.values_panel, 1)

        self.custom_panel = QWidget(self)
        c_layout = QVBoxLayout(self.custom_panel)
        c_layout.setContentsMargins(0, 2, 0, 2)
        c_layout.setSpacing(4)
        self.custom_op = QComboBox(self.custom_panel)
        for label, key in (
            ("Equals", "equal"),
            ("Does Not Equal", "not_equal"),
            ("Contains", "contains"),
            ("Does Not Contain", "does_not_contain"),
            ("Begins With", "begins_with"),
            ("Ends With", "ends_with"),
            ("Greater Than", "greater_than"),
            ("Greater Than Or Equal", "greater_equal"),
            ("Less Than", "less_than"),
            ("Less Than Or Equal", "less_equal"),
        ):
            self.custom_op.addItem(label, key)
        self.custom_val = QLineEdit(self.custom_panel)
        self.custom_val.setPlaceholderText("Criteria value...")
        c_layout.addWidget(QLabel("Condition:", self.custom_panel))
        c_layout.addWidget(self.custom_op)
        c_layout.addWidget(self.custom_val)
        c_layout.addStretch(1)
        self.custom_panel.hide()
        layout.addWidget(self.custom_panel, 1)

        self.top10_panel = QWidget(self)
        t_layout = QVBoxLayout(self.top10_panel)
        t_layout.setContentsMargins(0, 2, 0, 2)
        t_layout.setSpacing(6)
        t_layout.addWidget(QLabel("Show Top / Bottom AutoFilter:", self.top10_panel))
        top10_row = QHBoxLayout()
        top10_row.setSpacing(6)
        self.top10_dir = QComboBox(self.top10_panel)
        self.top10_dir.setObjectName("top10DirCombo")
        self.top10_dir.addItem("Top", True)
        self.top10_dir.addItem("Bottom", False)
        self.top10_count = QSpinBox(self.top10_panel)
        self.top10_count.setObjectName("top10CountSpin")
        self.top10_count.setRange(1, 500)
        self.top10_count.setValue(10)
        top10_row.addWidget(self.top10_dir)
        top10_row.addWidget(self.top10_count, 1)
        t_layout.addLayout(top10_row)
        self.top10_percent = QCheckBox("Percent of selected values", self.top10_panel)
        self.top10_percent.setObjectName("top10PercentCheck")
        t_layout.addWidget(self.top10_percent)
        self.top10_summary = QLabel(self.top10_panel)
        self.top10_summary.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; font-size: 8.5pt;")
        t_layout.addWidget(self.top10_summary)
        self.top10_dir.currentIndexChanged.connect(self._update_top10_summary)
        self.top10_count.valueChanged.connect(lambda _v: self._update_top10_summary())
        self.top10_percent.toggled.connect(lambda _c: self._update_top10_summary())
        self._update_top10_summary()
        t_layout.addStretch(1)
        self.top10_panel.hide()
        layout.addWidget(self.top10_panel, 1)

        self.color_panel = QWidget(self)
        clr_layout = QVBoxLayout(self.color_panel)
        clr_layout.setContentsMargins(0, 2, 0, 2)
        clr_layout.setSpacing(4)
        clr_layout.addWidget(QLabel("Filter by color:", self.color_panel))
        self.color_combo = QComboBox(self.color_panel)
        self._has_color_options = False
        self._populate_color_combo()
        clr_layout.addWidget(self.color_combo)
        clr_layout.addStretch(1)
        self.color_panel.hide()
        layout.addWidget(self.color_panel, 1)

        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        ok_btn = QPushButton("OK", self)
        ok_btn.setObjectName("okBtn")
        ok_btn.clicked.connect(self.apply_filter)
        cancel_btn = QPushButton("Cancel", self)
        cancel_btn.setObjectName("cancelBtn")
        cancel_btn.clicked.connect(self.reject)
        btn_row.addWidget(ok_btn)
        btn_row.addWidget(cancel_btn)
        layout.addLayout(btn_row)

        self._populate_tree()
        self._hydrate_from_active_rule()

    def _populate_tree(self) -> None:
        self._suppress_tree_events = True
        try:
            self.tree.clear()
            self._value_items.clear()
            self._year_items.clear()
            self._blank_item = None

            sel_all = QTreeWidgetItem(self.tree, ["(Select All)"])
            sel_all.setFlags(sel_all.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            sel_all.setCheckState(0, Qt.CheckState.Checked)
            self._select_all_item = sel_all

            # Date groups (Year -> Month -> Day) from Rust `date_tree` (fallback `date_groups`)
            date_nodes = self._options.get("date_tree", self._options.get("date_groups", []))
            for yg in date_nodes:
                y_item = QTreeWidgetItem(self.tree, [str(yg["year"])])
                y_item.setFlags(y_item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                y_item.setData(0, Qt.ItemDataRole.UserRole, ("year", int(yg["year"])))
                y_item.setCheckState(
                    0, Qt.CheckState.Checked if yg.get("checked", True) else Qt.CheckState.Unchecked
                )
                self._year_items.append(y_item)
                for mg in yg.get("months", []):
                    month_label = str(mg.get("name", mg.get("label", str(mg["month"]))))
                    m_item = QTreeWidgetItem(y_item, [month_label])
                    m_item.setFlags(m_item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                    m_item.setData(0, Qt.ItemDataRole.UserRole, ("month", int(yg["year"]), int(mg["month"])))
                    m_item.setCheckState(
                        0, Qt.CheckState.Checked if mg.get("checked", True) else Qt.CheckState.Unchecked
                    )
                    for dg in mg.get("days", []):
                        d_item = QTreeWidgetItem(m_item, [str(dg["day"])])
                        d_item.setFlags(d_item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                        d_item.setData(
                            0,
                            Qt.ItemDataRole.UserRole,
                            ("day", int(yg["year"]), int(mg["month"]), int(dg["day"])),
                        )
                        d_item.setCheckState(
                            0,
                            Qt.CheckState.Checked if dg.get("checked", True) else Qt.CheckState.Unchecked,
                        )

            for uv in self._options.get("unique_values", []):
                if date_nodes and uv.get("is_date"):
                    continue
                val = str(uv["value"])
                item = QTreeWidgetItem(self.tree, [val])
                item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                item.setData(0, Qt.ItemDataRole.UserRole, ("value", val))
                item.setCheckState(
                    0, Qt.CheckState.Checked if uv.get("checked", True) else Qt.CheckState.Unchecked
                )
                self._value_items[val] = item

            if int(self._options.get("blank_count", 0)) > 0:
                b_item = QTreeWidgetItem(self.tree, ["(Blanks)"])
                b_item.setFlags(b_item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                b_item.setData(0, Qt.ItemDataRole.UserRole, ("blank",))
                b_item.setCheckState(
                    0,
                    Qt.CheckState.Checked
                    if self._options.get("blank_checked", True)
                    else Qt.CheckState.Unchecked,
                )
                self._blank_item = b_item

            self._sync_select_all_state()
        finally:
            self._suppress_tree_events = False

    def _all_leaf_check_states(self) -> list[bool]:
        states: list[bool] = []
        for y_item in self._year_items:
            if y_item.childCount() == 0:
                states.append(y_item.checkState(0) == Qt.CheckState.Checked)
                continue
            for mi in range(y_item.childCount()):
                m_item = y_item.child(mi)
                if m_item is None:
                    continue
                if m_item.childCount() == 0:
                    states.append(m_item.checkState(0) == Qt.CheckState.Checked)
                    continue
                for di in range(m_item.childCount()):
                    d_item = m_item.child(di)
                    if d_item is not None:
                        states.append(d_item.checkState(0) == Qt.CheckState.Checked)
        for item in self._value_items.values():
            states.append(item.checkState(0) == Qt.CheckState.Checked)
        if self._blank_item is not None:
            states.append(self._blank_item.checkState(0) == Qt.CheckState.Checked)
        return states

    def _sync_select_all_state(self) -> None:
        if self._select_all_item is None:
            return
        states = self._all_leaf_check_states()
        if not states or all(states):
            self._select_all_item.setCheckState(0, Qt.CheckState.Checked)
        elif not any(states):
            self._select_all_item.setCheckState(0, Qt.CheckState.Unchecked)
        else:
            self._select_all_item.setCheckState(0, Qt.CheckState.PartiallyChecked)

    def _populate_color_combo(self) -> None:
        self.color_combo.clear()
        self._has_color_options = False
        for rgb in self._options.get("fill_colors", []):
            val = int(rgb) & 0xFFFFFF
            self.color_combo.addItem(f"Fill #{val:06X}", ("fill", val))
            self._has_color_options = True
        for rgb in self._options.get("font_colors", []):
            val = int(rgb) & 0xFFFFFF
            self.color_combo.addItem(f"Font #{val:06X}", ("font", val))
            self._has_color_options = True
        if not self._has_color_options:
            self.color_combo.addItem("No fill or font colors", None)
            self.color_combo.setEnabled(False)
        else:
            self.color_combo.setEnabled(True)

    def find_color_index(self, kind: str, target_rgb: int | None) -> int:
        want_rgb = None if target_rgb is None else (int(target_rgb) & 0xFFFFFF)
        target = (kind, want_rgb)
        for i in range(self.color_combo.count()):
            if self.color_combo.itemData(i) == target:
                return i
        return -1

    def _hydrate_from_active_rule(self) -> None:
        rule = self._options.get("active_rule")
        if not isinstance(rule, dict):
            return
        rtype = str(rule.get("type", "")).lower()
        if rtype == "custom":
            idx = self.mode_combo.findData("custom")
            if idx >= 0:
                self.mode_combo.setCurrentIndex(idx)
            self._custom_and_mode = bool(rule.get("and_mode", True))
            criteria = rule.get("criteria") or []
            self._extra_custom_criterion = criteria[1] if len(criteria) > 1 else None
            if criteria:
                c0 = criteria[0]
                op_raw = str(c0.get("op", "equals")).lower()
                val_raw = str(c0.get("val", ""))
                op_key, disp_val = self._unpack_custom_op_val(op_raw, val_raw)
                op_idx = self.custom_op.findData(op_key)
                if op_idx >= 0:
                    self.custom_op.setCurrentIndex(op_idx)
                self.custom_val.setText(disp_val)
            self._sync_mode_visibility()
        elif rtype == "top10":
            idx = self.mode_combo.findData("top10")
            if idx >= 0:
                self.mode_combo.setCurrentIndex(idx)
            dir_idx = self.top10_dir.findData(bool(rule.get("top", True)))
            if dir_idx >= 0:
                self.top10_dir.setCurrentIndex(dir_idx)
            self.top10_percent.setChecked(bool(rule.get("percent", False)))
            self.top10_count.setValue(max(1, int(round(float(rule.get("val", 10.0))))))
            self._sync_mode_visibility()
        elif rtype == "color":
            idx = self.mode_combo.findData("color")
            if idx >= 0:
                self.mode_combo.setCurrentIndex(idx)
            is_font = bool(rule.get("is_font", False))
            kind = "font" if is_font else "fill"
            raw_rgb = rule.get("target_rgb")
            want_rgb = None if raw_rgb is None else (int(raw_rgb) & 0xFFFFFF)
            if want_rgb is not None:
                target_data: tuple[str, int | None] = (kind, want_rgb)
                label = f"{'Font' if is_font else 'Fill'} #{want_rgb:06X}"
            else:
                target_data = (kind, None)
                label = "Automatic Font Color" if is_font else "No Fill"
            c_idx = self.find_color_index(kind, want_rgb)
            if c_idx < 0:
                if not self._has_color_options:
                    self.color_combo.clear()
                    self._has_color_options = True
                self.color_combo.setEnabled(True)
                self.color_combo.addItem(label, target_data)
                c_idx = self.color_combo.count() - 1
            if c_idx >= 0:
                self.color_combo.setCurrentIndex(c_idx)
            self._sync_mode_visibility()
        else:
            idx = self.mode_combo.findData("values")
            if idx >= 0:
                self.mode_combo.setCurrentIndex(idx)
            self._sync_mode_visibility()

    @staticmethod
    def _unpack_custom_op_val(op_raw: str, val_raw: str) -> tuple[str, str]:
        if op_raw in ("equals", "equal"):
            if (
                len(val_raw) >= 2
                and val_raw.startswith("*")
                and val_raw.endswith("*")
                and "*" not in val_raw[1:-1]
                and "?" not in val_raw[1:-1]
            ):
                return "contains", val_raw[1:-1]
            if val_raw.endswith("*") and not val_raw.startswith("*") and "*" not in val_raw[:-1] and "?" not in val_raw[:-1]:
                return "begins_with", val_raw[:-1]
            if val_raw.startswith("*") and not val_raw.endswith("*") and "*" not in val_raw[1:] and "?" not in val_raw[1:]:
                return "ends_with", val_raw[1:]
            return "equal", val_raw
        if op_raw in ("not_equals", "not_equal", "notequal"):
            if (
                len(val_raw) >= 2
                and val_raw.startswith("*")
                and val_raw.endswith("*")
                and "*" not in val_raw[1:-1]
                and "?" not in val_raw[1:-1]
            ):
                return "does_not_contain", val_raw[1:-1]
            return "not_equal", val_raw
        mapping = {
            "greater": "greater_than",
            "greater_than": "greater_than",
            "greaterthan": "greater_than",
            "greater_equal": "greater_equal",
            "greaterthanorequal": "greater_equal",
            "less": "less_than",
            "less_than": "less_than",
            "lessthan": "less_than",
            "less_equal": "less_equal",
            "lessthanorequal": "less_equal",
        }
        return mapping.get(op_raw, "equal"), val_raw

    def _on_tree_item_changed(self, item: QTreeWidgetItem, _col: int) -> None:
        if self._suppress_tree_events:
            return
        self._suppress_tree_events = True
        try:
            state = item.checkState(0)
            if item is self._select_all_item:
                for i in range(self.tree.topLevelItemCount()):
                    top = self.tree.topLevelItem(i)
                    if top is not None and top is not self._select_all_item:
                        self._set_subtree_check(top, state)
            else:
                if item.childCount() > 0:
                    self._set_subtree_check(item, state)
                self._sync_parent_check_state(item.parent())
                self._sync_select_all_state()
        finally:
            self._suppress_tree_events = False

    def _sync_parent_check_state(self, parent: QTreeWidgetItem | None) -> None:
        while parent is not None:
            states = [
                parent.child(i).checkState(0)
                for i in range(parent.childCount())
                if parent.child(i) is not None
            ]
            if states:
                if all(s == Qt.CheckState.Checked for s in states):
                    parent.setCheckState(0, Qt.CheckState.Checked)
                elif all(s == Qt.CheckState.Unchecked for s in states):
                    parent.setCheckState(0, Qt.CheckState.Unchecked)
                else:
                    parent.setCheckState(0, Qt.CheckState.PartiallyChecked)
            parent = parent.parent()

    def _set_subtree_check(self, item: QTreeWidgetItem, state: Qt.CheckState) -> None:
        item.setCheckState(0, state)
        for i in range(item.childCount()):
            child = item.child(i)
            if child is not None:
                self._set_subtree_check(child, state)

    def _filter_tree_text(self, text: str) -> None:
        needle = text.strip().lower()
        for val, item in self._value_items.items():
            item.setHidden(bool(needle) and needle not in val.lower())
        for y_item in self._year_items:
            y_txt = y_item.text(0).lower()
            y_hit = not needle or needle in y_txt
            any_m_visible = False
            for mi in range(y_item.childCount()):
                m_item = y_item.child(mi)
                if m_item is None:
                    continue
                m_txt = m_item.text(0).lower()
                m_hit = y_hit or needle in m_txt
                any_d_visible = False
                for di in range(m_item.childCount()):
                    d_item = m_item.child(di)
                    if d_item is None:
                        continue
                    d_hit = m_hit or needle in d_item.text(0).lower()
                    d_item.setHidden(not d_hit)
                    if d_hit:
                        any_d_visible = True
                m_vis = m_hit or any_d_visible
                m_item.setHidden(not m_vis)
                if m_vis:
                    any_m_visible = True
            y_item.setHidden(not (y_hit or any_m_visible))

    def _collect_checked_date_groups(self) -> list[dict[str, Any]]:
        groups: list[dict[str, Any]] = []
        for y_item in self._year_items:
            if y_item.isHidden():
                continue
            y_data = y_item.data(0, Qt.ItemDataRole.UserRole)
            if not y_data:
                continue
            year = int(y_data[1])
            month_nodes = [
                y_item.child(i)
                for i in range(y_item.childCount())
                if y_item.child(i) is not None and not y_item.child(i).isHidden()
            ]
            if not month_nodes:
                if y_item.checkState(0) == Qt.CheckState.Checked:
                    groups.append({"grouping": "year", "year": year})
                continue

            all_months_full = y_item.checkState(0) == Qt.CheckState.Checked
            month_groups: list[dict[str, Any]] = []
            for m_item in month_nodes:
                m_data = m_item.data(0, Qt.ItemDataRole.UserRole)
                if not m_data:
                    continue
                month = int(m_data[2])
                day_nodes = [
                    m_item.child(j)
                    for j in range(m_item.childCount())
                    if m_item.child(j) is not None and not m_item.child(j).isHidden()
                ]
                if not day_nodes:
                    if m_item.checkState(0) == Qt.CheckState.Checked:
                        month_groups.append({"grouping": "month", "year": year, "month": month})
                    else:
                        all_months_full = False
                    continue

                checked_days = [
                    int(d_item.data(0, Qt.ItemDataRole.UserRole)[3])
                    for d_item in day_nodes
                    if d_item.checkState(0) == Qt.CheckState.Checked
                ]
                if len(checked_days) == len(day_nodes) and m_item.checkState(0) == Qt.CheckState.Checked:
                    month_groups.append({"grouping": "month", "year": year, "month": month})
                else:
                    all_months_full = False
                    for day in checked_days:
                        month_groups.append(
                            {"grouping": "day", "year": year, "month": month, "day": day}
                        )

            if all_months_full and y_item.childCount() == len(month_nodes):
                groups.append({"grouping": "year", "year": year})
            else:
                groups.extend(month_groups)
        return groups

    def _sync_mode_visibility(self) -> None:
        mode = self.mode_combo.currentData()
        self.values_panel.setVisible(mode == "values")
        self.custom_panel.setVisible(mode == "custom")
        self.top10_panel.setVisible(mode == "top10")
        self.color_panel.setVisible(mode == "color")

    def set_checked_values(self, values: list[str], *, include_blank: bool = False) -> None:
        """Programmatically select checked filter values (for ribbon/test automation)."""
        wanted = set(values)
        self._suppress_tree_events = True
        try:
            if self._select_all_item is not None:
                self._select_all_item.setCheckState(0, Qt.CheckState.Unchecked)
            for y_item in self._year_items:
                self._set_subtree_check(y_item, Qt.CheckState.Unchecked)
            for val, item in self._value_items.items():
                item.setCheckState(
                    0, Qt.CheckState.Checked if val in wanted else Qt.CheckState.Unchecked
                )
            if self._blank_item is not None:
                self._blank_item.setCheckState(
                    0, Qt.CheckState.Checked if include_blank else Qt.CheckState.Unchecked
                )
            self._sync_select_all_state()
        finally:
            self._suppress_tree_events = False

    def apply_filter(self) -> None:
        """Apply current AutoFilter rule state to WorkbookBridge and close popup."""
        mode = self.mode_combo.currentData()
        if mode == "custom":
            op = str(self.custom_op.currentData())
            val = self.custom_val.text()
            criteria = [{"op": op, "val": val}]
            if self._extra_custom_criterion is not None:
                criteria.append(self._extra_custom_criterion)
            rule: dict[str, Any] = {
                "type": "custom",
                "criteria": criteria,
                "and_mode": bool(self._custom_and_mode),
            }
        elif mode == "top10":
            rule = {
                "type": "top10",
                "top": bool(self.top10_dir.currentData()),
                "percent": self.top10_percent.isChecked(),
                "val": float(self.top10_count.value()),
            }
        elif mode == "color":
            selected = self.color_combo.currentData()
            if not isinstance(selected, tuple) or len(selected) != 2:
                self.reject()
                return
            kind, rgb = selected
            rule = {
                "type": "color",
                "target_rgb": None if rgb is None else int(rgb),
                "is_font": (kind == "font"),
            }
        else:
            checked_vals = [
                val
                for val, item in self._value_items.items()
                if not item.isHidden() and item.checkState(0) == Qt.CheckState.Checked
            ]
            date_groups = self._collect_checked_date_groups()
            include_blank = (
                self._blank_item is not None
                and self._blank_item.checkState(0) == Qt.CheckState.Checked
            )
            rule = {
                "type": "values",
                "values": checked_vals,
                "include_blank": include_blank,
                "date_groups": date_groups,
            }

        self._bridge.apply_column_filter(self._col_offset, rule, table_name=self._table_name)
        self.filter_applied.emit()
        self.accept()

    def _update_top10_summary(self) -> None:
        if not hasattr(self, "top10_summary"):
            return
        d_txt = "Top" if bool(self.top10_dir.currentData()) else "Bottom"
        cnt = int(self.top10_count.value())
        unit = "%" if self.top10_percent.isChecked() else (" item" if cnt == 1 else " items")
        self.top10_summary.setText(f"Filter shows {d_txt} {cnt}{unit} by numeric value.")

    def _clear_column_filter(self) -> None:
        self._bridge.clear_column_filter(self._col_offset, table_name=self._table_name)
        self.filter_applied.emit()
        self.accept()

    def _sort_column(self, order: str) -> None:
        if self._table_name:
            tbls = [t for t in self._bridge.list_tables() if t["name"].lower() == self._table_name.lower()]
            if tbls:
                r0, c0, r1, c1 = tbls[0]["range"]
                if tbls[0].get("show_totals") and r1 > r0 + 1:
                    r1 -= 1
                self._bridge.sort_range(
                    r0, c0, r1, c1,
                    [{"col_offset": self._col_offset, "order": order}],
                    has_header=bool(tbls[0].get("has_headers", True)),
                )
        else:
            af = self._bridge.get_auto_filter_info()
            if af is not None:
                r0, c0, r1, c1 = af["range"]
                self._bridge.sort_range(
                    r0, c0, r1, c1,
                    [{"col_offset": self._col_offset, "order": order}],
                    has_header=True,
                )
        self.filter_applied.emit()
        self.accept()
