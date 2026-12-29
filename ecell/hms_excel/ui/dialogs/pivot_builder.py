from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.localize import OWN_TEXT

PIVOT_AGG_CHOICES: tuple[tuple[str, str], ...] = (
    ("Sum", "sum"),
    ("Count", "count"),
    ("Average", "average"),
    ("Max", "max"),
    ("Min", "min"),
    ("Product", "product"),
    ("Count Numbers", "count_nums"),
    ("StdDev", "std_dev"),
    ("StdDevp", "std_dev_p"),
    ("Var", "var"),
    ("Varp", "var_p"),
)

SHOW_VALUES_AS_CHOICES: tuple[tuple[str, str], ...] = (
    ("No Calculation", "normal"),
    ("% of Row Total", "percent_of_row"),
    ("% of Column Total", "percent_of_col"),
    ("% of Grand Total", "percent_of_total"),
    ("% of Parent Row Total", "percent_of_parent_row"),
    ("% of Parent Column Total", "percent_of_parent_col"),
    ("Running Total In", "running_total"),
    ("% Running Total In", "percent_running_total"),
    ("Difference From", "difference_from"),
    ("% Difference From", "percent_difference_from"),
    ("Rank Smallest to Largest", "rank_ascending"),
    ("Rank Largest to Smallest", "rank_descending"),
)


def _a1_col(c: int) -> str:
    n = int(c) + 1
    out: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


class PivotBuilderPane(QDialog):
    """Interactive PivotTable Fields & Layout Builder supporting Rows/Columns/Filters/Values,
    Show Values As, Grouping, Calculated Fields, Totals, and Slicers."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        pivot_id: int | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._pivot_id = pivot_id
        self.result_pivot: dict[str, Any] | None = None
        self._data_fields: list[dict[str, Any]] = []
        self._calculated_fields: list[dict[str, Any]] = []
        self._calculated_items: list[dict[str, Any]] = []
        self._field_filters: dict[str, list[dict[str, Any]]] = {}
        self._grouping_specs: dict[str, dict[str, Any]] = {}
        self._field_specs: dict[str, dict[str, Any]] = {}

        self.setWindowTitle("PivotTable Fields & Builder")
        self.setMinimumSize(680, 560)

        root = QVBoxLayout(self)

        # Top source & destination controls
        src_form = QFormLayout()
        sels = bridge.selection_ranges()
        r0, c0, r1, c1 = sels[0] if sels else (0, 0, 4, 2)
        default_src = f"{bridge.active_sheet()}!{_a1_col(c0)}{r0+1}:{_a1_col(c1)}{r1+1}"
        self.model_table_combo = QComboBox(self)
        self.model_table_combo.setProperty(OWN_TEXT, True)
        self.model_table_combo.addItem("(Worksheet Range / Table)", None)
        for tbl in (bridge.get_data_model().get("tables") or []):
            tname = str(tbl["name"])
            self.model_table_combo.addItem(f"Data Model: {tname}", tname)
        self.model_table_combo.currentIndexChanged.connect(self._on_model_source_changed)
        src_form.addRow("Source Mode:", self.model_table_combo)

        self.source_edit = QLineEdit(default_src, self)
        self.dest_sheet_edit = QLineEdit(bridge.active_sheet(), self)
        self.dest_cell_edit = QLineEdit(f"{_a1_col(c0)}{r1+3}", self)
        src_form.addRow("Source Range / Table:", self.source_edit)
        dest_row = QHBoxLayout()
        dest_row.addWidget(self.dest_sheet_edit, 2)
        dest_row.addWidget(QLabel("Cell:", self))
        dest_row.addWidget(self.dest_cell_edit, 1)
        src_form.addRow("Destination:", dest_row)
        root.addLayout(src_form)

        # Middle split: Available fields + 4 role zones
        mid = QHBoxLayout()
        avail_col = QVBoxLayout()
        avail_col.addWidget(QLabel("Available Fields:", self))
        self.avail_list = QListWidget(self)
        avail_col.addWidget(self.avail_list)

        assign_row1 = QHBoxLayout()
        for lbl, zone in (("+ Filter", "filter"), ("+ Column", "column"), ("+ Row", "row"), ("+ Value", "value")):
            b = QPushButton(lbl, self)
            b.clicked.connect(lambda _c=False, z=zone: self._assign_selected_field(z))
            assign_row1.addWidget(b)
        avail_col.addLayout(assign_row1)

        avail_col.addWidget(QLabel("DAX Measures (Data Model):", self))
        self.dax_list = QListWidget(self)
        self.dax_list.setMaximumHeight(64)
        avail_col.addWidget(self.dax_list)
        add_dax_btn = QPushButton("+ Measure -> Values", self)
        add_dax_btn.clicked.connect(self._assign_selected_measure)
        avail_col.addWidget(add_dax_btn)

        slicer_btn = QPushButton("Insert Slicer for Selected Field", self)
        slicer_btn.clicked.connect(self._insert_slicer_for_selected)
        avail_col.addWidget(slicer_btn)
        timeline_btn = QPushButton("Insert Timeline for Selected Date Field", self)
        timeline_btn.clicked.connect(self._insert_timeline_for_selected)
        avail_col.addWidget(timeline_btn)
        mid.addLayout(avail_col, 2)

        zones_col = QVBoxLayout()
        self.filter_list = QListWidget(self)
        self.col_list = QListWidget(self)
        self.row_list = QListWidget(self)
        self.val_list = QListWidget(self)
        for title, lw in (
            ("Filters", self.filter_list),
            ("Columns", self.col_list),
            ("Rows", self.row_list),
            ("Values", self.val_list),
        ):
            hdr_row = QHBoxLayout()
            hdr_row.addWidget(QLabel(title + ":", self))
            rm_btn = QPushButton("Remove", self)
            rm_btn.setMaximumWidth(64)
            rm_btn.clicked.connect(lambda _c=False, w=lw: self._remove_from_zone(w))
            hdr_row.addStretch()
            hdr_row.addWidget(rm_btn)
            zones_col.addLayout(hdr_row)
            lw.setMaximumHeight(68)
            zones_col.addWidget(lw)
        mid.addLayout(zones_col, 3)
        root.addLayout(mid)

        # Value field configuration
        vf_box = QGroupBox("Value Field Settings & Totals", self)
        vf_form = QFormLayout(vf_box)
        self.agg_combo = QComboBox(vf_box)
        for lbl, key in PIVOT_AGG_CHOICES:
            self.agg_combo.addItem(lbl, key)
        self.sva_combo = QComboBox(vf_box)
        for lbl, key in SHOW_VALUES_AS_CHOICES:
            self.sva_combo.addItem(lbl, key)
        self.base_field_edit = QLineEdit(vf_box)
        self.base_field_edit.setPlaceholderText("Optional base field")
        self.agg_combo.currentIndexChanged.connect(self._update_selected_value_field)
        self.sva_combo.currentIndexChanged.connect(self._update_selected_value_field)
        self.base_field_edit.editingFinished.connect(self._update_selected_value_field)
        vf_form.addRow("Summarize By:", self.agg_combo)
        vf_form.addRow("Show Values As:", self.sva_combo)
        vf_form.addRow("Base Field:", self.base_field_edit)

        tot_row = QHBoxLayout()
        self.chk_row_grand = QCheckBox("Row Grand Totals", vf_box)
        self.chk_row_grand.setChecked(True)
        self.chk_col_grand = QCheckBox("Column Grand Totals", vf_box)
        self.chk_col_grand.setChecked(True)
        tot_row.addWidget(self.chk_row_grand)
        tot_row.addWidget(self.chk_col_grand)
        vf_form.addRow("Grand Totals:", tot_row)

        lay_row = QHBoxLayout()
        self.report_layout_combo = QComboBox(vf_box)
        self.report_layout_combo.addItem("Tabular Form", "tabular")
        self.report_layout_combo.addItem("Outline Form", "outline")
        self.report_layout_combo.addItem("Compact Form", "compact")
        self.chk_repeat_labels = QCheckBox("Repeat All Labels", vf_box)
        self.chk_repeat_labels.setChecked(True)
        self.chk_blank_rows = QCheckBox("Blank Rows", vf_box)
        self.chk_blank_rows.setChecked(False)
        lay_row.addWidget(self.report_layout_combo)
        lay_row.addWidget(self.chk_repeat_labels)
        lay_row.addWidget(self.chk_blank_rows)
        vf_form.addRow("Report Layout:", lay_row)
        root.addWidget(vf_box)

        # Calculated Fields & Calculated Items & Field Filters
        cf_box = QGroupBox("Calculated Fields, Items & Filters", self)
        cf_lay = QVBoxLayout(cf_box)
        cf_row = QHBoxLayout()
        self.calc_name_edit = QLineEdit(cf_box)
        self.calc_name_edit.setPlaceholderText("Calc Field Name (e.g. Margin)")
        self.calc_formula_edit = QLineEdit(cf_box)
        self.calc_formula_edit.setPlaceholderText("Formula (e.g. =Sales - Cost)")
        add_cf_btn = QPushButton("+ Calc Field", cf_box)
        add_cf_btn.clicked.connect(self._add_calc_field)
        cf_row.addWidget(self.calc_name_edit, 1)
        cf_row.addWidget(self.calc_formula_edit, 2)
        cf_row.addWidget(add_cf_btn)
        cf_lay.addLayout(cf_row)

        ci_row = QHBoxLayout()
        self.ci_field_edit = QLineEdit(cf_box)
        self.ci_field_edit.setPlaceholderText("Item Field (e.g. Region)")
        self.ci_name_edit = QLineEdit(cf_box)
        self.ci_name_edit.setPlaceholderText("Item Name")
        self.ci_formula_edit = QLineEdit(cf_box)
        self.ci_formula_edit.setPlaceholderText("=East + West")
        add_ci_btn = QPushButton("+ Calc Item", cf_box)
        add_ci_btn.clicked.connect(self._add_calc_item)
        ci_row.addWidget(self.ci_field_edit, 1)
        ci_row.addWidget(self.ci_name_edit, 1)
        ci_row.addWidget(self.ci_formula_edit, 2)
        ci_row.addWidget(add_ci_btn)
        cf_lay.addLayout(ci_row)

        pf_row = QHBoxLayout()
        self.pf_field_edit = QLineEdit(cf_box)
        self.pf_field_edit.setPlaceholderText("Filter Field")
        self.pf_type_combo = QComboBox(cf_box)
        for lbl, key in (
            ("Label Contains", "label_contains"),
            ("Label Begins With", "label_begins_with"),
            ("Value >", "value_greater_than"),
            ("Value <", "value_less_than"),
            ("Top N Count", "top_count"),
            ("Bottom N Count", "bottom_count"),
        ):
            self.pf_type_combo.addItem(lbl, key)
        self.pf_val_edit = QLineEdit(cf_box)
        self.pf_val_edit.setPlaceholderText("Value / N")
        add_pf_btn = QPushButton("+ Filter", cf_box)
        add_pf_btn.clicked.connect(self._add_field_filter)
        clr_pf_btn = QPushButton("Clear Filters", cf_box)
        clr_pf_btn.clicked.connect(self._clear_field_filters)
        pf_row.addWidget(self.pf_field_edit, 1)
        pf_row.addWidget(self.pf_type_combo, 1)
        pf_row.addWidget(self.pf_val_edit, 1)
        pf_row.addWidget(add_pf_btn)
        pf_row.addWidget(clr_pf_btn)
        cf_lay.addLayout(pf_row)
        root.addWidget(cf_box)

        # Grouping quick controls
        grp_box = QGroupBox("Field Grouping (Selected Available / Row Field)", self)
        grp_row = QHBoxLayout(grp_box)
        self.grp_kind_combo = QComboBox(grp_box)
        self.grp_kind_combo.addItem("None", "none")
        self.grp_kind_combo.addItem("Date: Year / Quarter / Month", "date_yqm")
        self.grp_kind_combo.addItem("Date: Year / Month", "date_ym")
        self.grp_kind_combo.addItem("Numeric Bucket Interval", "numeric")
        self.grp_interval_spin = QDoubleSpinBox(grp_box)
        self.grp_interval_spin.setRange(0.01, 1e9)
        self.grp_interval_spin.setValue(10.0)
        set_grp_btn = QPushButton("Set Grouping", grp_box)
        set_grp_btn.clicked.connect(self._apply_grouping_to_selected)
        grp_row.addWidget(self.grp_kind_combo, 2)
        grp_row.addWidget(self.grp_interval_spin, 1)
        grp_row.addWidget(set_grp_btn)
        root.addWidget(grp_box)

        # Footer action bar
        foot = QHBoxLayout()
        self.pivot_chart_btn = QPushButton("PivotChart...", self)
        self.pivot_chart_btn.clicked.connect(self._create_pivot_chart)
        foot.addWidget(self.pivot_chart_btn)
        foot.addStretch()
        self.apply_btn = QPushButton("Apply / Update PivotTable", self)
        self.apply_btn.clicked.connect(self.apply_pivot)
        close_btn = QPushButton("Close", self)
        close_btn.clicked.connect(self.close)
        foot.addWidget(self.apply_btn)
        foot.addWidget(close_btn)
        root.addLayout(foot)

        self.val_list.currentRowChanged.connect(self._sync_value_controls)
        self._populate_dax_measures()
        if pivot_id is not None:
            self._load_existing_pivot(pivot_id)
        else:
            self._populate_fields_from_range(r0, c0, c1)

    def _on_model_source_changed(self) -> None:
        m_tbl = self.model_table_combo.currentData()
        if m_tbl:
            self.source_edit.setEnabled(False)
            self.avail_list.clear()
            for disp, _t, _c in self._bridge.expand_model_fields(str(m_tbl)):
                self.avail_list.addItem(disp)
        else:
            self.source_edit.setEnabled(True)
            sels = self._bridge.selection_ranges()
            r0, c0, _r1, c1 = sels[0] if sels else (0, 0, 4, 2)
            self._populate_fields_from_range(r0, c0, c1)
        self._populate_dax_measures()

    def _populate_dax_measures(self) -> None:
        self.dax_list.clear()
        for m in (self._bridge.get_data_model().get("measures") or []):
            mname = str(m["name"])
            item = QListWidgetItem(f"{mname} [{m['table']}]")
            item.setData(Qt.ItemDataRole.UserRole, mname)
            self.dax_list.addItem(item)

    def _assign_selected_measure(self) -> None:
        item = self.dax_list.currentItem()
        if item is None:
            return
        mname = str(item.data(Qt.ItemDataRole.UserRole) or item.text())
        df = {"measure_name": mname, "field_name": mname, "caption": mname}
        self._data_fields.append(df)
        self.val_list.addItem(f"[DAX] {mname}")
        self.val_list.setCurrentRow(self.val_list.count() - 1)

    def _populate_fields_from_range(self, hdr_row: int, c0: int, c1: int) -> None:
        self.avail_list.clear()
        for c in range(min(c0, c1), max(c0, c1) + 1):
            name = (self._bridge.get_cell_display(hdr_row, c) or f"Column {c - c0 + 1}").strip()
            self.avail_list.addItem(name)

    def _load_existing_pivot(self, pivot_id: int) -> None:
        for pt in self._bridge.list_pivot_tables(all_sheets=True):
            if int(pt["id"]) != int(pivot_id):
                continue
            self.result_pivot = pt
            try:
                cache = self._bridge.get_pivot_cache(int(pt["cache_id"]))
            except Exception:  # noqa: BLE001
                cache = {}
            m_tbl = cache.get("source_model_table")
            if m_tbl:
                idx = self.model_table_combo.findData(m_tbl)
                if idx >= 0:
                    self.model_table_combo.setCurrentIndex(idx)
            self.dest_sheet_edit.setText(str(pt.get("sheet", self._bridge.active_sheet())))
            fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint") or [0, 0, 0, 0]
            self.dest_cell_edit.setText(f"{_a1_col(fp[1])}{int(fp[0]) + 1}")
            self.chk_row_grand.setChecked(bool(pt.get("row_grand_totals", True)))
            self.chk_col_grand.setChecked(bool(pt.get("col_grand_totals", True)))
            rlay = str(
                pt.get("report_layout")
                or ("compact" if pt.get("compact_layout") else "tabular")
            ).lower()
            rl_idx = self.report_layout_combo.findData(rlay)
            if rl_idx >= 0:
                self.report_layout_combo.setCurrentIndex(rl_idx)
            self.chk_repeat_labels.setChecked(bool(pt.get("repeat_all_labels", True)))
            self.chk_blank_rows.setChecked(bool(pt.get("insert_blank_rows", False)))
            self.avail_list.clear()
            if m_tbl:
                try:
                    for disp, _tbl, _col in self._bridge.expand_model_fields(str(m_tbl)):
                        self.avail_list.addItem(disp)
                except Exception:  # noqa: BLE001
                    pass
            else:
                for cf in cache.get("fields") or []:
                    cf_name = str(cf.get("name", "")).strip()
                    if cf_name:
                        self.avail_list.addItem(cf_name)
            existing_avail = {self.avail_list.item(i).text() for i in range(self.avail_list.count())}
            self.filter_list.clear()
            self.col_list.clear()
            self.row_list.clear()
            self.val_list.clear()
            self._field_filters = {}
            self._field_specs = {}
            for f in pt.get("fields") or []:
                fname = str(f.get("name", ""))
                self._field_specs[fname.lower()] = dict(f)
                if fname not in existing_avail:
                    self.avail_list.addItem(fname)
                    existing_avail.add(fname)
                ori = f.get("orientation")
                if ori == "row":
                    self.row_list.addItem(fname)
                elif ori == "column":
                    self.col_list.addItem(fname)
                elif ori == "page":
                    self.filter_list.addItem(fname)
                if f.get("grouping"):
                    self._grouping_specs[fname] = dict(f["grouping"])
                if f.get("filters"):
                    self._field_filters[fname] = [dict(fl) for fl in f["filters"]]
            self._data_fields = [dict(df) for df in pt.get("data_fields") or []]
            for df in self._data_fields:
                lbl = (
                    f"[DAX] {df['measure_name']}"
                    if df.get("measure_name")
                    else str(df.get("caption") or df.get("field_name"))
                )
                self.val_list.addItem(lbl)
            self._calculated_fields = [dict(cf) for cf in pt.get("calculated_fields") or []]
            self._calculated_items = [dict(ci) for ci in pt.get("calculated_items") or []]
            break

    def _selected_field_name(self) -> str | None:
        item = self.avail_list.currentItem()
        if item is not None:
            return item.text()
        item = self.row_list.currentItem()
        if item is not None:
            return item.text()
        return None

    def _assign_selected_field(self, zone: str) -> None:
        fname = self._selected_field_name()
        if not fname:
            return
        if zone == "value":
            df = {
                "field_name": fname,
                "function": str(self.agg_combo.currentData()),
                "caption": f"{PIVOT_AGG_CHOICES[self.agg_combo.currentIndex()][0]} of {fname}",
            }
            self._data_fields.append(df)
            self.val_list.addItem(df["caption"])
            self.val_list.setCurrentRow(self.val_list.count() - 1)
            return
        target = {"filter": self.filter_list, "column": self.col_list, "row": self.row_list}[zone]
        for lw in (self.filter_list, self.col_list, self.row_list):
            for i in range(lw.count() - 1, -1, -1):
                if lw.item(i).text().lower() == fname.lower():
                    lw.takeItem(i)
        target.addItem(fname)

    def _remove_from_zone(self, lw: QListWidget) -> None:
        row = lw.currentRow()
        if row < 0:
            return
        lw.takeItem(row)
        if lw is self.val_list and 0 <= row < len(self._data_fields):
            self._data_fields.pop(row)

    def _sync_value_controls(self, row: int) -> None:
        if row < 0 or row >= len(self._data_fields):
            return
        df = self._data_fields[row]
        idx = self.agg_combo.findData(df.get("function", "sum"))
        if idx >= 0:
            self.agg_combo.setCurrentIndex(idx)
        sv_idx = self.sva_combo.findData(df.get("calculation", "normal"))
        if sv_idx >= 0:
            self.sva_combo.setCurrentIndex(sv_idx)
        self.base_field_edit.setText(str(df.get("base_field") or ""))

    def _update_selected_value_field(self) -> None:
        row = self.val_list.currentRow()
        if row < 0 or row >= len(self._data_fields):
            return
        df = self._data_fields[row]
        df["function"] = str(self.agg_combo.currentData())
        calc = str(self.sva_combo.currentData())
        if calc != "normal":
            df["calculation"] = calc
        else:
            df.pop("calculation", None)
        bf = self.base_field_edit.text().strip()
        if bf:
            df["base_field"] = bf
        else:
            df.pop("base_field", None)

    def _add_calc_field(self) -> None:
        name = self.calc_name_edit.text().strip()
        formula = self.calc_formula_edit.text().strip()
        if not name or not formula:
            return
        self._calculated_fields.append({"name": name, "formula": formula})
        self._data_fields.append({"field_name": name, "function": "sum", "caption": f"Sum of {name}"})
        self.val_list.addItem(f"Sum of {name}")
        self.calc_name_edit.clear()
        self.calc_formula_edit.clear()

    def _add_calc_item(self) -> None:
        fname = self.ci_field_edit.text().strip() or (self._selected_field_name() or "")
        name = self.ci_name_edit.text().strip()
        formula = self.ci_formula_edit.text().strip()
        if not fname or not name or not formula:
            return
        self._calculated_items.append(
            {"field_name": fname, "name": name, "formula": formula}
        )
        self.ci_name_edit.clear()
        self.ci_formula_edit.clear()

    def _add_field_filter(self) -> None:
        fname = self.pf_field_edit.text().strip() or (self._selected_field_name() or "")
        val1 = self.pf_val_edit.text().strip()
        if not fname or not val1:
            return
        ftype = str(self.pf_type_combo.currentData())
        spec: dict[str, Any] = {"filter_type": ftype, "value1": val1}
        if ftype.startswith(("value_", "top_", "bottom_")) and self._data_fields:
            df0 = self._data_fields[0]
            df_ref = df0.get("caption") or df0.get("field_name")
            if df_ref:
                spec["data_field"] = str(df_ref)
        self._field_filters.setdefault(fname, []).append(spec)
        self.pf_val_edit.clear()

    def _clear_field_filters(self) -> None:
        fname = self.pf_field_edit.text().strip() or (self._selected_field_name() or "")
        if fname:
            self._field_filters.pop(fname, None)
        else:
            self._field_filters.clear()

    def _create_pivot_chart(self) -> None:
        if self._pivot_id is None and not self.apply_pivot():
            return
        pt = self.result_pivot or {}
        if not pt:
            return
        from hms_excel.ui.dialogs.chart_dialog import ChartDialog

        pivot_source = {
            "pivot_table_id": int(pt["id"]),
            "pivot_name": str(pt.get("name") or f"PivotTable{pt['id']}"),
            "fmt_id": 0,
        }
        dlg = ChartDialog(self._bridge, pivot_source=pivot_source, parent=self)
        dlg.exec()

    def _apply_grouping_to_selected(self) -> None:
        fname = self._selected_field_name()
        if not fname:
            return
        kind = str(self.grp_kind_combo.currentData())
        if kind == "none":
            self._grouping_specs.pop(fname, None)
        elif kind == "date_yqm":
            self._grouping_specs[fname] = {"kind": "date", "levels": ["year", "quarter", "month"]}
        elif kind == "date_ym":
            self._grouping_specs[fname] = {"kind": "date", "levels": ["year", "month"]}
        elif kind == "numeric":
            self._grouping_specs[fname] = {"kind": "numeric", "by": float(self.grp_interval_spin.value())}

    def _insert_slicer_for_selected(self) -> None:
        fname = self._selected_field_name()
        if not fname or self._pivot_id is None:
            if not self.result_pivot:
                self.apply_pivot()
        pt = self.result_pivot or {}
        cid = pt.get("cache_id")
        if cid is None or not fname:
            return
        self._bridge.create_pivot_slicer(
            field_name=fname,
            cache_id=int(cid),
            sheet=pt.get("sheet"),
            target_pivot_ids=[int(pt["id"])],
        )

    def _insert_timeline_for_selected(self) -> None:
        fname = self._selected_field_name()
        if not fname or self._pivot_id is None:
            if not self.result_pivot:
                self.apply_pivot()
        pt = self.result_pivot or {}
        cid = pt.get("cache_id")
        if cid is None or not fname:
            return
        self._bridge.create_pivot_timeline(
            field_name=fname,
            cache_id=int(cid),
            sheet=pt.get("sheet"),
            target_pivot_ids=[int(pt["id"])],
        )

    def configure_pivot(
        self,
        *,
        source_range: str | None = None,
        source_model_table: str | None = None,
        dest_sheet: str | None = None,
        dest_top_left: str | None = None,
        row_fields: list[str] | None = None,
        col_fields: list[str] | None = None,
        filter_fields: list[str] | None = None,
        data_fields: list[dict[str, Any]] | None = None,
        calculated_fields: list[dict[str, Any]] | None = None,
        calculated_items: list[dict[str, Any]] | None = None,
        field_filters: dict[str, list[dict[str, Any]]] | None = None,
        row_grand: bool | None = None,
        col_grand: bool | None = None,
        report_layout: str | None = None,
        repeat_all_labels: bool | None = None,
        insert_blank_rows: bool | None = None,
    ) -> None:
        """Programmatically configure PivotBuilderPane fields for UI testing or presets."""
        if source_model_table is not None:
            idx = self.model_table_combo.findData(source_model_table)
            if idx >= 0:
                self.model_table_combo.setCurrentIndex(idx)
        elif source_range is not None:
            self.model_table_combo.setCurrentIndex(0)
            self.source_edit.setText(source_range)
        if dest_sheet is not None:
            self.dest_sheet_edit.setText(dest_sheet)
        if dest_top_left is not None:
            self.dest_cell_edit.setText(dest_top_left)
        if row_fields is not None:
            self.row_list.clear()
            for f in row_fields:
                self.row_list.addItem(f)
        if col_fields is not None:
            self.col_list.clear()
            for f in col_fields:
                self.col_list.addItem(f)
        if filter_fields is not None:
            self.filter_list.clear()
            for f in filter_fields:
                self.filter_list.addItem(f)
        if data_fields is not None:
            self._data_fields = [dict(df) for df in data_fields]
            self.val_list.clear()
            for df in self._data_fields:
                lbl = (
                    f"[DAX] {df['measure_name']}"
                    if df.get("measure_name")
                    else str(df.get("caption") or df.get("field_name"))
                )
                self.val_list.addItem(lbl)
        if calculated_fields is not None:
            self._calculated_fields = [dict(cf) for cf in calculated_fields]
        if calculated_items is not None:
            self._calculated_items = [dict(ci) for ci in calculated_items]
        if field_filters is not None:
            self._field_filters = {
                str(k): [dict(fl) for fl in v] for k, v in field_filters.items()
            }
        if row_grand is not None:
            self.chk_row_grand.setChecked(bool(row_grand))
        if col_grand is not None:
            self.chk_col_grand.setChecked(bool(col_grand))
        if report_layout is not None:
            rl_idx = self.report_layout_combo.findData(str(report_layout).lower())
            if rl_idx >= 0:
                self.report_layout_combo.setCurrentIndex(rl_idx)
        if repeat_all_labels is not None:
            self.chk_repeat_labels.setChecked(bool(repeat_all_labels))
        if insert_blank_rows is not None:
            self.chk_blank_rows.setChecked(bool(insert_blank_rows))

    def apply_pivot(self) -> dict[str, Any] | None:
        fields: list[dict[str, Any]] = []
        for orient, lw in (("page", self.filter_list), ("column", self.col_list), ("row", self.row_list)):
            for i in range(lw.count()):
                fname = lw.item(i).text()
                base_spec = dict(self._field_specs.get(fname.lower()) or {})
                base_spec.pop("grouping", None)
                base_spec.pop("filters", None)
                base_spec["name"] = fname
                base_spec["orientation"] = orient
                if fname in self._grouping_specs:
                    base_spec["grouping"] = self._grouping_specs[fname]
                if fname in self._field_filters:
                    base_spec["filters"] = list(self._field_filters[fname])
                fields.append(base_spec)
        rlayout = str(self.report_layout_combo.currentData() or "tabular")
        repeat_labels = self.chk_repeat_labels.isChecked()
        blank_rows = self.chk_blank_rows.isChecked()
        try:
            if self._pivot_id is None:
                m_tbl = self.model_table_combo.currentData()
                self.result_pivot = self._bridge.create_pivot_table(
                    dest_sheet=self.dest_sheet_edit.text().strip() or self._bridge.active_sheet(),
                    top_left=self.dest_cell_edit.text().strip() or "A1",
                    source_range=None if m_tbl else self.source_edit.text().strip(),
                    source_model_table=str(m_tbl) if m_tbl else None,
                    fields=fields,
                    data_fields=list(self._data_fields),
                    calculated_fields=list(self._calculated_fields),
                    calculated_items=list(self._calculated_items),
                    compact_layout=(rlayout == "compact"),
                    report_layout=rlayout,
                    repeat_all_labels=repeat_labels,
                    insert_blank_rows=blank_rows,
                    row_grand_totals=self.chk_row_grand.isChecked(),
                    col_grand_totals=self.chk_col_grand.isChecked(),
                )
                self._pivot_id = int(self.result_pivot["id"])
            else:
                self.result_pivot = self._bridge.update_pivot_table(
                    self._pivot_id,
                    fields=fields,
                    data_fields=list(self._data_fields),
                    calculated_fields=list(self._calculated_fields),
                    calculated_items=list(self._calculated_items),
                    compact_layout=(rlayout == "compact"),
                    report_layout=rlayout,
                    repeat_all_labels=repeat_labels,
                    insert_blank_rows=blank_rows,
                    row_grand_totals=self.chk_row_grand.isChecked(),
                    col_grand_totals=self.chk_col_grand.isChecked(),
                )
        except Exception as exc:
            QMessageBox.warning(self, "PivotTable Error", str(exc))
            return None
        return self.result_pivot
