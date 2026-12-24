from __future__ import annotations

import re
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QDoubleSpinBox,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.charts.chart_renderer import render_chart_to_image

CHART_TYPE_CHOICES: tuple[tuple[str, str], ...] = (
    ("Column — Clustered", "column_clustered"),
    ("Column — Stacked", "column_stacked"),
    ("Column — 100% Stacked", "column_stacked_100"),
    ("Column — 3D", "column_3d"),
    ("Column — 3D Clustered", "column_3d_clustered"),
    ("Column — 3D Stacked", "column_3d_stacked"),
    ("Column — 3D 100% Stacked", "column_3d_stacked_100"),
    ("Bar — Clustered", "bar_clustered"),
    ("Bar — Stacked", "bar_stacked"),
    ("Bar — 100% Stacked", "bar_stacked_100"),
    ("Bar — 3D Clustered", "bar_3d_clustered"),
    ("Bar — 3D Stacked", "bar_3d_stacked"),
    ("Bar — 3D 100% Stacked", "bar_3d_stacked_100"),
    ("Line", "line"),
    ("Line with Markers", "line_markers"),
    ("Line — Stacked", "line_stacked"),
    ("Area", "area"),
    ("Area — Stacked", "area_stacked"),
    ("Area — 100% Stacked", "area_stacked_100"),
    ("Pie", "pie"),
    ("Pie — Exploded", "pie_exploded"),
    ("Pie — 3D", "pie_3d"),
    ("Pie — 3D Exploded", "pie_3d_exploded"),
    ("Doughnut", "doughnut"),
    ("XY Scatter", "xy_scatter"),
    ("XY Scatter with Lines", "xy_scatter_lines"),
    ("XY Scatter Smooth", "xy_scatter_smooth"),
    ("Radar", "radar"),
    ("Radar with Markers", "radar_markers"),
    ("Radar — Filled", "radar_filled"),
    ("Waterfall", "waterfall"),
    ("Treemap", "treemap"),
    ("Sunburst", "sunburst"),
    ("Histogram", "histogram"),
    ("Pareto", "pareto"),
    ("Box & Whisker", "box_whisker"),
    ("Funnel", "funnel"),
    ("Bubble", "bubble"),
    ("Bubble 3D", "bubble_3d"),
    ("Stock (HLC)", "stock_hlc"),
    ("Stock (OHLC)", "stock_ohlc"),
    ("Surface (3D Contour)", "surface"),
    ("Surface (2D Heatmap)", "surface_heatmap"),
    ("Surface (Wireframe)", "surface_wireframe"),
    ("Combo — Clustered Column + Line", "combo_column_line"),
    ("Combo — Clustered Column + Line (Secondary Y)", "combo_column_line_secondary"),
)

_COMBO_PRESETS: dict[str, tuple[str, bool]] = {
    "combo_column_line": ("column_clustered", False),
    "combo_column_line_secondary": ("column_clustered", True),
}


def _resolve_combo_preset(ct: str) -> tuple[str, bool, bool]:
    if ct in _COMBO_PRESETS:
        base_ct, use_sec = _COMBO_PRESETS[ct]
        return base_ct, True, use_sec
    return ct, False, False


class ChartDialog(QDialog):
    """Interactive Chart creation & customization dialog with live QPainter preview."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        chart_id: int | None = None,
        default_chart_type: str = "column_clustered",
        default_range: tuple[int, int, int, int] | None = None,
        pivot_source: dict[str, Any] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._chart_id = chart_id
        self.result_chart: dict[str, Any] | None = None
        if default_range is None:
            sels = bridge.selection_ranges()
            default_range = sels[0] if sels else (0, 0, 4, 2)
        self._selection = default_range
        self._source_range: str | None = None
        self._pivot_source: dict[str, Any] | None = dict(pivot_source) if pivot_source else None
        self._series_override: list[dict[str, Any]] | None = None
        self._existing: dict[str, Any] | None = None
        self._last_preview_snapshot: dict[str, Any] = {}

        self.setWindowTitle("Edit Chart" if chart_id is not None else "Insert / Configure Chart")
        self.setMinimumSize(700, 480)

        outer = QVBoxLayout(self)
        cols = QHBoxLayout()
        left = QVBoxLayout()
        right = QVBoxLayout()

        # Core settings
        form = QFormLayout()
        self.type_combo = QComboBox(self)
        for label, key in CHART_TYPE_CHOICES:
            self.type_combo.addItem(label, key)
        t_idx = self.type_combo.findData(default_chart_type)
        if t_idx >= 0:
            self.type_combo.setCurrentIndex(t_idx)
        form.addRow("Chart Type:", self.type_combo)

        self.title_edit = QLineEdit(self)
        self.title_edit.setPlaceholderText("Chart Title")
        form.addRow("Title:", self.title_edit)

        self.row_col_combo = QComboBox(self)
        self.row_col_combo.addItem("Columns", "columns")
        self.row_col_combo.addItem("Rows", "rows")
        form.addRow("Series In:", self.row_col_combo)

        self.legend_pos_combo = QComboBox(self)
        for label, key in (
            ("Bottom", "bottom"),
            ("Top", "top"),
            ("Right", "right"),
            ("Left", "left"),
            ("Top Right", "top_right"),
            ("Hidden", "none"),
        ):
            self.legend_pos_combo.addItem(label, key)
        form.addRow("Legend:", self.legend_pos_combo)

        self.blanks_combo = QComboBox(self)
        self.blanks_combo.addItem("Gaps (Not Plotted)", "not_plotted")
        self.blanks_combo.addItem("Zero", "zero")
        self.blanks_combo.addItem("Connect (Interpolated)", "interpolated")
        form.addRow("Blanks:", self.blanks_combo)

        ax_row = QHBoxLayout()
        self.y_title_edit = QLineEdit(self)
        self.y_title_edit.setPlaceholderText("Primary Y Title")
        self.sec_y_title_edit = QLineEdit(self)
        self.sec_y_title_edit.setPlaceholderText("2nd Y Title (e.g. Margin %)")
        self.sec_y_numfmt_combo = QComboBox(self)
        self.sec_y_numfmt_combo.setEditable(True)
        for nf_lbl in ("General", "0%", "0.0%", "#,##0", "$#,##0"):
            self.sec_y_numfmt_combo.addItem(nf_lbl)
        ax_row.addWidget(self.y_title_edit, 1)
        ax_row.addWidget(self.sec_y_title_edit, 1)
        ax_row.addWidget(self.sec_y_numfmt_combo, 1)
        form.addRow("Y Axes / 2nd Fmt:", ax_row)

        self.chk_visible_only = QCheckBox("Plot Visible Cells Only", self)
        self.chk_visible_only.setChecked(True)
        form.addRow("", self.chk_visible_only)

        self.pivot_source_combo = QComboBox(self)
        self.pivot_source_combo.addItem("(Worksheet Range)", None)
        for pt in self._bridge.list_pivot_tables(all_sheets=True):
            pname = str(pt.get("name") or f"PivotTable{pt.get('id')}")
            psheet = str(pt.get("sheet") or "")
            pid = int(pt["id"])
            self.pivot_source_combo.addItem(f"{psheet}!{pname}", {"pivot_table_id": pid, "pivot_name": pname, "fmt_id": 0})
        self._sync_pivot_source_combo()
        form.addRow("Pivot Source:", self.pivot_source_combo)
        left.addLayout(form)

        # Series inspector when editing (or editing after preview)
        ser_box = QGroupBox("Series & Combo / Trendlines", self)
        ser_lay = QVBoxLayout(ser_box)
        self.series_list = QListWidget(ser_box)
        self.series_list.setMaximumHeight(90)
        ser_lay.addWidget(self.series_list)

        ser_form = QFormLayout()
        self.ser_type_combo = QComboBox(ser_box)
        self.ser_type_combo.addItem("(Inherit Chart Type)", None)
        for label, key in CHART_TYPE_CHOICES:
            self.ser_type_combo.addItem(label, key)
        ser_form.addRow("Series Override:", self.ser_type_combo)

        self.ser_axis_combo = QComboBox(ser_box)
        self.ser_axis_combo.addItem("Primary Axis", "primary")
        self.ser_axis_combo.addItem("Secondary Y Axis", "secondary")
        ser_form.addRow("Axis Group:", self.ser_axis_combo)

        self.trend_combo = QComboBox(ser_box)
        for label, key in (
            ("None", "none"),
            ("Linear", "linear"),
            ("Exponential", "exponential"),
            ("Logarithmic", "logarithmic"),
            ("Polynomial", "polynomial"),
            ("Power", "power"),
            ("Moving Average", "moving_average"),
        ):
            self.trend_combo.addItem(label, key)
        ser_form.addRow("Trendline:", self.trend_combo)

        self.trend_order_spin = QSpinBox(ser_box)
        self.trend_order_spin.setRange(2, 6)
        self.trend_order_spin.setValue(2)
        ser_form.addRow("Poly/MA Order:", self.trend_order_spin)

        dl_row = QHBoxLayout()
        self.chk_trend_eq = QCheckBox("Equation", ser_box)
        self.chk_trend_r2 = QCheckBox("R²", ser_box)
        dl_row.addWidget(self.chk_trend_eq)
        dl_row.addWidget(self.chk_trend_r2)
        ser_form.addRow("Trendline:", dl_row)

        dl_opts = QHBoxLayout()
        self.chk_dl_val = QCheckBox("Value", ser_box)
        self.chk_dl_pct = QCheckBox("Percent", ser_box)
        self.chk_dl_ser = QCheckBox("Series", ser_box)
        self.chk_dl_cat = QCheckBox("Category", ser_box)
        dl_opts.addWidget(self.chk_dl_val)
        dl_opts.addWidget(self.chk_dl_pct)
        dl_opts.addWidget(self.chk_dl_ser)
        dl_opts.addWidget(self.chk_dl_cat)
        self.dl_pos_combo = QComboBox(ser_box)
        for label, key in (
            ("Auto", ""),
            ("Outside End / Above", "outEnd"),
            ("Center", "ctr"),
            ("Inside End", "inEnd"),
            ("Left", "l"),
            ("Right", "r"),
            ("Below", "b"),
        ):
            self.dl_pos_combo.addItem(label, key)
        dl_opts.addWidget(self.dl_pos_combo)
        ser_form.addRow("Data Labels:", dl_opts)

        err_row = QHBoxLayout()
        self.err_type_combo = QComboBox(ser_box)
        for label, key in (
            ("None", "none"),
            ("Standard Error", "standard_error"),
            ("Percentage", "percentage"),
            ("Fixed Value", "fixed"),
            ("Std Dev", "std_dev"),
        ):
            self.err_type_combo.addItem(label, key)
        self.err_dir_combo = QComboBox(ser_box)
        self.err_dir_combo.addItem("Both", "both")
        self.err_dir_combo.addItem("Plus (+)", "plus")
        self.err_dir_combo.addItem("Minus (-)", "minus")
        self.err_val_spin = QDoubleSpinBox(ser_box)
        self.err_val_spin.setRange(0.0, 100000.0)
        self.err_val_spin.setDecimals(2)
        self.err_val_spin.setValue(5.0)
        err_row.addWidget(self.err_type_combo)
        err_row.addWidget(self.err_dir_combo)
        err_row.addWidget(self.err_val_spin)
        ser_form.addRow("Error Bars:", err_row)

        self.ser_color_btn = QPushButton("Series Color...", ser_box)
        self.ser_color_btn.clicked.connect(self._pick_series_color)
        ser_form.addRow("Color:", self.ser_color_btn)
        ser_lay.addLayout(ser_form)
        left.addWidget(ser_box)

        # Right preview
        prev_box = QGroupBox("Live Preview", self)
        prev_lay = QVBoxLayout(prev_box)
        self.preview_label = QLabel(prev_box)
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setMinimumSize(320, 240)
        prev_lay.addWidget(self.preview_label)
        right.addWidget(prev_box)

        cols.addLayout(left, 3)
        cols.addLayout(right, 3)
        outer.addLayout(cols)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            Qt.Orientation.Horizontal,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        outer.addWidget(buttons)

        self._loading = False
        if chart_id is not None:
            self._load_existing(chart_id)
        else:
            self._populate_new_preview_state()

        self.series_list.currentRowChanged.connect(self._on_series_selected)
        for sig in (
            self.legend_pos_combo.currentIndexChanged,
            self.blanks_combo.currentIndexChanged,
        ):
            sig.connect(self._refresh_preview)
        self.type_combo.currentIndexChanged.connect(self._on_type_changed)
        self.row_col_combo.currentIndexChanged.connect(self._on_row_col_changed)
        self.title_edit.textChanged.connect(self._refresh_preview)
        self.y_title_edit.textChanged.connect(self._refresh_preview)
        self.sec_y_title_edit.textChanged.connect(self._refresh_preview)
        self.sec_y_numfmt_combo.currentTextChanged.connect(self._refresh_preview)
        self.chk_visible_only.toggled.connect(self._refresh_preview)
        self.ser_type_combo.currentIndexChanged.connect(self._commit_series_controls)
        self.ser_axis_combo.currentIndexChanged.connect(self._commit_series_controls)
        self.trend_combo.currentIndexChanged.connect(self._commit_series_controls)
        self.trend_order_spin.valueChanged.connect(self._commit_series_controls)
        self.chk_trend_eq.toggled.connect(self._commit_series_controls)
        self.chk_trend_r2.toggled.connect(self._commit_series_controls)
        self.chk_dl_val.toggled.connect(self._commit_series_controls)
        self.chk_dl_pct.toggled.connect(self._commit_series_controls)
        self.chk_dl_ser.toggled.connect(self._commit_series_controls)
        self.chk_dl_cat.toggled.connect(self._commit_series_controls)
        self.dl_pos_combo.currentIndexChanged.connect(self._commit_series_controls)
        self.err_type_combo.currentIndexChanged.connect(self._commit_series_controls)
        self.err_dir_combo.currentIndexChanged.connect(self._commit_series_controls)
        self.err_val_spin.valueChanged.connect(self._commit_series_controls)
        self._refresh_preview()

    @staticmethod
    def _parse_sheet_range(src: str | None) -> tuple[str | None, int, int, int, int] | None:
        if not src:
            return None
        txt = str(src).strip()
        sheet: str | None = None
        if "!" in txt:
            sp, rng_part = txt.rsplit("!", 1)
            sp = sp.strip()
            if sp.startswith("'") and sp.endswith("'") and len(sp) >= 2:
                sp = sp[1:-1].replace("''", "'")
            sheet = sp or None
        else:
            rng_part = txt
        parts = rng_part.split(":", 1)
        m0 = re.match(r"^\$?([A-Za-z]+)\$?(\d+)$", parts[0].strip())
        if not m0:
            return None
        m1 = re.match(r"^\$?([A-Za-z]+)\$?(\d+)$", parts[1].strip()) if len(parts) == 2 else m0
        if not m1:
            return None
        c0 = _col_idx(m0.group(1))
        r0 = max(0, int(m0.group(2)) - 1)
        c1 = _col_idx(m1.group(1))
        r1 = max(0, int(m1.group(2)) - 1)
        return sheet, min(r0, r1), min(c0, c1), max(r0, r1), max(c0, c1)

    @staticmethod
    def _apply_combo_preset_to_series(
        sers: list[dict[str, Any]], *, is_combo: bool, use_sec: bool
    ) -> None:
        if not sers:
            return
        if is_combo:
            if len(sers) == 1:
                sers[0]["chart_type"] = "column_clustered"
                sers[0]["axis_group"] = "primary"
            else:
                for s in sers[:-1]:
                    s["chart_type"] = "column_clustered"
                    s["axis_group"] = "primary"
                sers[-1]["chart_type"] = "line_markers"
                sers[-1]["axis_group"] = "secondary" if use_sec else "primary"
        else:
            for s in sers:
                s.pop("chart_type", None)
                s["axis_group"] = "primary"

    def _populate_new_preview_state(self) -> None:
        r0, c0, r1, c1 = self._selection
        raw_ct = str(self.type_combo.currentData())
        base_ct, is_combo, use_sec = _resolve_combo_preset(raw_ct)
        try:
            spec = self._bridge.preview_chart_from_selection(
                r0,
                c0,
                r1,
                c1,
                chart_type=base_ct,
                row_col=str(self.row_col_combo.currentData()),
            )
            self._source_range = spec.get("source_range")
            sers = [dict(s) for s in (spec.get("series") or [])]
            if is_combo:
                self._apply_combo_preset_to_series(sers, is_combo=True, use_sec=use_sec)
            self._series_override = sers
        except Exception:
            self._source_range = None
            self._series_override = []
        self._rebuild_series_list()

    def _on_type_changed(self) -> None:
        if self._loading:
            return
        if self._chart_id is None:
            self._populate_new_preview_state()
        else:
            raw_ct = str(self.type_combo.currentData())
            _base_ct, is_combo, use_sec = _resolve_combo_preset(raw_ct)
            if self._series_override:
                self._apply_combo_preset_to_series(
                    self._series_override, is_combo=is_combo, use_sec=use_sec
                )
                if not is_combo:
                    self._loading = True
                    try:
                        self.sec_y_title_edit.clear()
                        self.sec_y_numfmt_combo.setCurrentText("General")
                    finally:
                        self._loading = False
                self._rebuild_series_list()
        self._refresh_preview()

    def _on_row_col_changed(self) -> None:
        if self._loading:
            return
        if self._chart_id is None:
            self._populate_new_preview_state()
        else:
            parsed = self._parse_sheet_range(
                self._source_range or (self._existing.get("source_range") if self._existing else None)
            )
            if parsed is not None:
                sh, r0, c0, r1, c1 = parsed
                base_ct, is_combo, use_sec = _resolve_combo_preset(str(self.type_combo.currentData()))
                try:
                    spec = self._bridge.preview_chart_from_selection(
                        r0,
                        c0,
                        r1,
                        c1,
                        sheet=sh,
                        chart_type=base_ct,
                        row_col=str(self.row_col_combo.currentData()),
                    )
                    self._source_range = spec.get("source_range")
                    sers = [dict(s) for s in (spec.get("series") or [])]
                    if is_combo:
                        self._apply_combo_preset_to_series(
                            sers, is_combo=True, use_sec=use_sec
                        )
                    self._series_override = sers
                    self._rebuild_series_list()
                except Exception:
                    pass
        self._refresh_preview()

    def _load_existing(self, chart_id: int) -> None:
        for ch in self._bridge.list_charts():
            if int(ch["id"]) == int(chart_id):
                self._existing = ch
                self._loading = True
                try:
                    sers = [dict(s) for s in ch.get("series") or []]
                    has_col = any(s.get("chart_type") == "column_clustered" for s in sers)
                    has_line = any(s.get("chart_type") == "line_markers" for s in sers)
                    has_sec = bool(ch.get("secondary_y_axis")) or any(
                        s.get("axis_group") == "secondary" for s in sers
                    )
                    target_type = ch.get("chart_type")
                    if target_type == "column_clustered" and has_col and has_line:
                        target_type = (
                            "combo_column_line_secondary" if has_sec else "combo_column_line"
                        )
                    idx = self.type_combo.findData(target_type)
                    if idx >= 0:
                        self.type_combo.setCurrentIndex(idx)
                    self.title_edit.setText(ch.get("title") or "")
                    y_ax = ch.get("y_axis") or {}
                    sy_ax = ch.get("secondary_y_axis") or {}
                    self.y_title_edit.setText(str(y_ax.get("title") or ""))
                    self.sec_y_title_edit.setText(str(sy_ax.get("title") or ""))
                    self.sec_y_numfmt_combo.setCurrentText(str(sy_ax.get("num_format") or "General"))
                    rc_idx = self.row_col_combo.findData(ch.get("row_col", "columns"))
                    if rc_idx >= 0:
                        self.row_col_combo.setCurrentIndex(rc_idx)
                    lpos = ch.get("legend_pos", "bottom") if ch.get("show_legend", True) else "none"
                    l_idx = self.legend_pos_combo.findData(lpos)
                    if l_idx >= 0:
                        self.legend_pos_combo.setCurrentIndex(l_idx)
                    b_idx = self.blanks_combo.findData(ch.get("display_blanks_as", "not_plotted"))
                    if b_idx >= 0:
                        self.blanks_combo.setCurrentIndex(b_idx)
                    self.chk_visible_only.setChecked(bool(ch.get("plot_visible_only", True)))
                    self._source_range = ch.get("source_range")
                    if ch.get("pivot_source"):
                        self._pivot_source = dict(ch["pivot_source"])
                    else:
                        self._pivot_source = None
                    self._sync_pivot_source_combo()
                    self._series_override = sers
                    self._rebuild_series_list()
                finally:
                    self._loading = False
                break

    def _sync_pivot_source_combo(self) -> None:
        if self._pivot_source is None:
            self.pivot_source_combo.setCurrentIndex(0)
            return
        pid_target = int(self._pivot_source.get("pivot_table_id") or 0)
        pname_target = str(self._pivot_source.get("pivot_name") or "").strip().lower()
        matched_idx = -1
        for ci_idx in range(1, self.pivot_source_combo.count()):
            pdata = self.pivot_source_combo.itemData(ci_idx)
            if not isinstance(pdata, dict):
                continue
            pdata_id = int(pdata.get("pivot_table_id") or 0)
            pdata_name = str(pdata.get("pivot_name") or "").strip().lower()
            if (pid_target and pdata_id == pid_target) or (
                pname_target and pdata_name == pname_target
            ):
                matched_idx = ci_idx
                break
        if matched_idx < 0:
            pname = str(self._pivot_source.get("pivot_name") or f"PivotTable{pid_target}")
            self.pivot_source_combo.addItem(pname, dict(self._pivot_source))
            matched_idx = self.pivot_source_combo.count() - 1
        self.pivot_source_combo.setCurrentIndex(matched_idx)

    def _rebuild_series_list(self) -> None:
        self.series_list.clear()
        for idx, s in enumerate(self._series_override or []):
            self.series_list.addItem(str(s.get("name") or f"Series {idx+1}"))
        if self.series_list.count() > 0:
            self.series_list.setCurrentRow(0)
            self._on_series_selected(0)

    def _on_series_selected(self, row: int) -> None:
        if not self._series_override or row < 0 or row >= len(self._series_override):
            return
        self._loading = True
        try:
            s = self._series_override[row]
            st_idx = self.ser_type_combo.findData(s.get("chart_type"))
            self.ser_type_combo.setCurrentIndex(st_idx if st_idx >= 0 else 0)
            ax_idx = self.ser_axis_combo.findData(s.get("axis_group", "primary"))
            self.ser_axis_combo.setCurrentIndex(ax_idx if ax_idx >= 0 else 0)
            tls = s.get("trendlines") or []
            if tls:
                tl = tls[0]
                tl_idx = self.trend_combo.findData(tl.get("trend_type", "none"))
                self.trend_combo.setCurrentIndex(tl_idx if tl_idx >= 0 else 0)
                self.trend_order_spin.setValue(int(tl.get("order") or tl.get("period") or 2))
                self.chk_trend_eq.setChecked(bool(tl.get("display_equation", False)))
                self.chk_trend_r2.setChecked(bool(tl.get("display_r_squared", False)))
            else:
                self.trend_combo.setCurrentIndex(0)
                self.chk_trend_eq.setChecked(False)
                self.chk_trend_r2.setChecked(False)
            dl = s.get("data_labels") or {}
            self.chk_dl_val.setChecked(bool(dl.get("show_value", False)))
            self.chk_dl_pct.setChecked(bool(dl.get("show_percent", False)))
            self.chk_dl_ser.setChecked(bool(dl.get("show_series_name", False)))
            self.chk_dl_cat.setChecked(bool(dl.get("show_category", False)))
            dl_pos = str(dl.get("position") or "")
            p_idx = self.dl_pos_combo.findData(dl_pos)
            self.dl_pos_combo.setCurrentIndex(p_idx if p_idx >= 0 else 0)
            eb = s.get("error_bars") or {}
            if isinstance(eb, dict) and eb:
                et_idx = self.err_type_combo.findData(eb.get("error_type", "standard_error"))
                self.err_type_combo.setCurrentIndex(et_idx if et_idx >= 0 else 0)
                ed_idx = self.err_dir_combo.findData(eb.get("direction", "both"))
                self.err_dir_combo.setCurrentIndex(ed_idx if ed_idx >= 0 else 0)
                self.err_val_spin.setValue(float(eb.get("value", 5.0)))
            else:
                self.err_type_combo.setCurrentIndex(0)
                self.err_dir_combo.setCurrentIndex(0)
        finally:
            self._loading = False

    def _commit_series_controls(self) -> None:
        if self._loading or not self._series_override:
            return
        row = self.series_list.currentRow()
        if row < 0 or row >= len(self._series_override):
            return
        s = self._series_override[row]
        ov_type = self.ser_type_combo.currentData()
        if ov_type is not None:
            s["chart_type"] = ov_type
        else:
            s.pop("chart_type", None)
        s["axis_group"] = str(self.ser_axis_combo.currentData())
        tr_type = str(self.trend_combo.currentData())
        if tr_type == "none":
            s["trendlines"] = []
        else:
            s["trendlines"] = [
                {
                    "trend_type": tr_type,
                    "order": self.trend_order_spin.value(),
                    "period": self.trend_order_spin.value(),
                    "display_equation": self.chk_trend_eq.isChecked(),
                    "display_r_squared": self.chk_trend_r2.isChecked(),
                }
            ]
        dl_val = self.chk_dl_val.isChecked()
        dl_pct = self.chk_dl_pct.isChecked()
        dl_ser = self.chk_dl_ser.isChecked()
        dl_cat = self.chk_dl_cat.isChecked()
        dl_pos = str(self.dl_pos_combo.currentData() or "")
        if dl_val or dl_pct or dl_ser or dl_cat:
            s["data_labels"] = {
                "show_value": dl_val,
                "show_percent": dl_pct,
                "show_series_name": dl_ser,
                "show_category": dl_cat,
                "position": dl_pos or None,
            }
        else:
            s["data_labels"] = None

        err_t = str(self.err_type_combo.currentData() or "none")
        if err_t == "none":
            s["error_bars"] = None
        else:
            s["error_bars"] = {
                "error_type": err_t,
                "direction": str(self.err_dir_combo.currentData() or "both"),
                "value": float(self.err_val_spin.value()),
                "no_end_cap": False,
            }
        self._refresh_preview()

    def _pick_series_color(self) -> None:
        if not self._series_override:
            return
        row = self.series_list.currentRow()
        if row < 0 or row >= len(self._series_override):
            return
        cur = self._series_override[row].get("color_rgb") or 0x4472C4
        chosen = QColorDialog.getColor(QColor(f"#{int(cur):06X}"), self, "Series Color")
        if chosen.isValid():
            self._series_override[row]["color_rgb"] = (
                (chosen.red() << 16) | (chosen.green() << 8) | chosen.blue()
            )
            self._refresh_preview()

    def set_chart_config(
        self,
        *,
        chart_type: str | None = None,
        title: str | None = None,
        row_col: str | None = None,
        show_legend: bool | None = None,
        legend_pos: str | None = None,
        series: list[dict[str, Any]] | None = None,
    ) -> None:
        """Programmatically configure ChartDialog state."""
        if chart_type is not None:
            idx = self.type_combo.findData(chart_type)
            if idx >= 0:
                self.type_combo.setCurrentIndex(idx)
        if title is not None:
            self.title_edit.setText(title)
        if row_col is not None:
            idx = self.row_col_combo.findData(row_col)
            if idx >= 0:
                self.row_col_combo.setCurrentIndex(idx)
        if show_legend is False:
            idx = self.legend_pos_combo.findData("none")
            if idx >= 0:
                self.legend_pos_combo.setCurrentIndex(idx)
        elif legend_pos is not None:
            idx = self.legend_pos_combo.findData(legend_pos)
            if idx >= 0:
                self.legend_pos_combo.setCurrentIndex(idx)
        if series is not None:
            self._series_override = [dict(s) for s in series]
            self._rebuild_series_list()
        self._refresh_preview()

    def _collect_axis_overrides(self) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
        y_title = self.y_title_edit.text().strip() or None
        sec_title = self.sec_y_title_edit.text().strip() or None
        sec_nf_raw = self.sec_y_numfmt_combo.currentText().strip()
        sec_nf = None if not sec_nf_raw or sec_nf_raw == "General" else sec_nf_raw
        has_sec = any(
            s.get("axis_group") == "secondary" for s in (self._series_override or [])
        ) or sec_title is not None or sec_nf is not None

        y_ax: dict[str, Any] | None = None
        if y_title is not None or (self._existing and self._existing.get("y_axis")):
            y_base = dict((self._existing or {}).get("y_axis") or {})
            y_base["axis_type"] = "value"
            y_base["axis_group"] = "primary"
            y_base["title"] = y_title
            y_ax = y_base

        sec_y_ax: dict[str, Any] | None = None
        if has_sec:
            sy_base = dict((self._existing or {}).get("secondary_y_axis") or {})
            sy_base["axis_type"] = "value"
            sy_base["axis_group"] = "secondary"
            sy_base.setdefault("crosses", "max")
            if sec_title is not None or "title" in sy_base:
                sy_base["title"] = sec_title
            if sec_nf is not None or "num_format" in sy_base:
                sy_base["num_format"] = sec_nf
            sec_y_ax = sy_base

        return y_ax, sec_y_ax

    def _refresh_preview(self) -> None:
        if self._loading:
            return
        ct, _is_combo, _use_sec = _resolve_combo_preset(str(self.type_combo.currentData()))
        title = self.title_edit.text().strip() or None
        lpos = str(self.legend_pos_combo.currentData())
        show_legend = lpos != "none"
        eff_lpos = "bottom" if lpos == "none" else lpos
        row_col = str(self.row_col_combo.currentData())
        blanks = str(self.blanks_combo.currentData())
        vis_only = self.chk_visible_only.isChecked()
        psrc = self.pivot_source_combo.currentData()
        y_ax, sec_y_ax = self._collect_axis_overrides()
        try:
            snap = dict(
                self._bridge.preview_chart_snapshot(
                    chart_id=self._chart_id,
                    chart_type=ct,
                    title=title,
                    clear_title=(title is None),
                    show_legend=show_legend,
                    legend_pos=eff_lpos,
                    plot_visible_only=vis_only,
                    display_blanks_as=blanks,
                    row_col=row_col,
                    source_range=self._source_range,
                    pivot_source=psrc if isinstance(psrc, dict) else None,
                    clear_pivot_source=(psrc is None and self._pivot_source is not None),
                    series=self._series_override,
                    y_axis=y_ax,
                    secondary_y_axis=sec_y_ax,
                )
            )
        except Exception:
            snap = {
                "chart_type": ct,
                "title": title,
                "show_legend": show_legend,
                "legend_pos": eff_lpos,
                "display_blanks_as": blanks,
                "series": [],
            }
        self._last_preview_snapshot = snap
        img, _ = render_chart_to_image(snap, 320, 220)
        self.preview_label.setPixmap(QPixmap.fromImage(img))

    def accept(self) -> None:
        ct, _is_combo, _use_sec = _resolve_combo_preset(str(self.type_combo.currentData()))
        title = self.title_edit.text().strip() or None
        lpos = str(self.legend_pos_combo.currentData())
        show_legend = lpos != "none"
        eff_lpos = "bottom" if lpos == "none" else lpos
        row_col = str(self.row_col_combo.currentData())
        blanks = str(self.blanks_combo.currentData())
        vis_only = self.chk_visible_only.isChecked()
        psrc = self.pivot_source_combo.currentData()
        psrc_dict = dict(psrc) if isinstance(psrc, dict) else None
        y_ax, sec_y_ax = self._collect_axis_overrides()

        has_series_custom = bool(self._series_override) and any(
            bool(s.get("trendlines"))
            or s.get("axis_group") == "secondary"
            or s.get("chart_type") is not None
            or s.get("color_rgb") is not None
            or s.get("data_labels") is not None
            or s.get("error_bars") is not None
            for s in self._series_override
        )

        try:
            if self._chart_id is None:
                if has_series_custom or psrc_dict is not None or y_ax is not None or sec_y_ax is not None:
                    r0, c0, r1, c1 = self._selection
                    sx = self._bridge.col_x_offset(c1 + 1) + 16.0
                    sy = self._bridge.row_y_offset(r0)
                    self.result_chart = self._bridge.create_chart(
                        chart_type=ct,
                        title=title,
                        x=sx,
                        y=sy,
                        row_col=row_col,
                        source_range=None if psrc_dict is not None else self._source_range,
                        pivot_source=psrc_dict,
                        show_legend=show_legend,
                        legend_pos=eff_lpos,
                        plot_visible_only=vis_only,
                        display_blanks_as=blanks,
                        series=self._series_override,
                        y_axis=y_ax,
                        secondary_y_axis=sec_y_ax,
                    )
                else:
                    r0, c0, r1, c1 = self._selection
                    self.result_chart = self._bridge.create_chart_from_selection(
                        r0,
                        c0,
                        r1,
                        c1,
                        chart_type=ct,
                        row_col=row_col,
                        title=title,
                    )
                    if not show_legend or eff_lpos != "bottom" or blanks != "not_plotted" or not vis_only:
                        self.result_chart = self._bridge.update_chart(
                            int(self.result_chart["id"]),
                            show_legend=show_legend,
                            legend_pos=eff_lpos,
                            display_blanks_as=blanks,
                            plot_visible_only=vis_only,
                        )
            else:
                self.result_chart = self._bridge.update_chart(
                    self._chart_id,
                    chart_type=ct,
                    title=title,
                    clear_title=(title is None),
                    row_col=row_col,
                    source_range=None if psrc_dict is not None else self._source_range,
                    pivot_source=psrc_dict,
                    clear_pivot_source=(psrc_dict is None and self._pivot_source is not None),
                    show_legend=show_legend,
                    legend_pos=eff_lpos,
                    plot_visible_only=vis_only,
                    display_blanks_as=blanks,
                    series=self._series_override,
                    y_axis=y_ax,
                    secondary_y_axis=sec_y_ax,
                    clear_secondary_y_axis=(sec_y_ax is None and bool((self._existing or {}).get("secondary_y_axis"))),
                )
        except Exception as exc:
            QMessageBox.warning(self, "Chart Error", str(exc))
            return
        super().accept()


def _col_idx(letters: str) -> int:
    acc = 0
    for ch in letters.upper():
        acc = acc * 26 + (ord(ch) - ord("A") + 1)
    return max(0, acc - 1)


def _col(c: int) -> str:
    n = int(c) + 1
    out: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))
