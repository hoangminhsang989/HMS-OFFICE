from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge


def _a1_col(c: int) -> str:
    n = int(c) + 1
    out: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def _range_to_a1(r0: int, c0: int, r1: int, c1: int) -> str:
    tl = f"{_a1_col(min(c0, c1))}{min(r0, r1) + 1}"
    br = f"{_a1_col(max(c0, c1))}{max(r0, r1) + 1}"
    return tl if tl == br else f"{tl}:{br}"


class SparklineDialog(QDialog):
    """Create or edit a SparklineGroup (Line, Column, Win/Loss, scaling, highlights)."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        default_type: str = "line",
        default_data_range: str = "",
        default_location_range: str = "",
        group_id: int | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._group_id = group_id
        self.created_group: dict[str, Any] | None = None
        self.setWindowTitle("Edit Sparklines" if group_id is not None else "Create Sparklines")
        self.setMinimumWidth(420)

        root = QVBoxLayout(self)

        # Infer default ranges from current selection if omitted
        if not default_data_range:
            sels = bridge.selection_ranges()
            if sels:
                r0, c0, r1, c1 = sels[0]
                default_data_range = _range_to_a1(r0, c0, r1, c1)
                if not default_location_range:
                    if c1 >= c0:
                        default_location_range = _range_to_a1(r0, c1 + 1, r1, c1 + 1)
                    else:
                        default_location_range = _range_to_a1(r1 + 1, c0, r1 + 1, c1)

        form = QFormLayout()
        self.data_edit = QLineEdit(default_data_range, self)
        self.loc_edit = QLineEdit(default_location_range, self)
        self.loc_edit.setEnabled(group_id is None)
        self.data_edit.setEnabled(group_id is None)
        form.addRow("Data Range:", self.data_edit)
        form.addRow("Location Range:", self.loc_edit)

        self.type_combo = QComboBox(self)
        for label, key in (("Line", "line"), ("Column", "column"), ("Win/Loss (Stacked)", "stacked")):
            self.type_combo.addItem(label, key)
        idx = self.type_combo.findData(default_type)
        if idx >= 0:
            self.type_combo.setCurrentIndex(idx)
        form.addRow("Sparkline Type:", self.type_combo)

        self.blanks_combo = QComboBox(self)
        self.blanks_combo.addItem("Zero", "zero")
        self.blanks_combo.addItem("Gaps", "not_plotted")
        self.blanks_combo.addItem("Connect data points (Span)", "interpolated")
        form.addRow("Empty Cells As:", self.blanks_combo)

        self.line_weight_spin = QDoubleSpinBox(self)
        self.line_weight_spin.setRange(0.25, 10.0)
        self.line_weight_spin.setSingleStep(0.25)
        self.line_weight_spin.setValue(0.75)
        form.addRow("Line Weight (pt):", self.line_weight_spin)
        root.addLayout(form)

        # Axis Scaling
        scale_box = QGroupBox("Vertical Axis Scaling", self)
        scale_form = QFormLayout(scale_box)
        self.min_scale_combo = QComboBox(scale_box)
        self.max_scale_combo = QComboBox(scale_box)
        for cb in (self.min_scale_combo, self.max_scale_combo):
            cb.addItem("Automatic for Each Sparkline", "individual")
            cb.addItem("Same for All Sparklines (Group)", "group")
            cb.addItem("Custom Value", "custom")
        self.manual_min_spin = QDoubleSpinBox(scale_box)
        self.manual_min_spin.setRange(-1e9, 1e9)
        self.manual_min_spin.setEnabled(False)
        self.manual_max_spin = QDoubleSpinBox(scale_box)
        self.manual_max_spin.setRange(-1e9, 1e9)
        self.manual_max_spin.setValue(100.0)
        self.manual_max_spin.setEnabled(False)
        self.min_scale_combo.currentIndexChanged.connect(
            lambda: self.manual_min_spin.setEnabled(self.min_scale_combo.currentData() == "custom")
        )
        self.max_scale_combo.currentIndexChanged.connect(
            lambda: self.manual_max_spin.setEnabled(self.max_scale_combo.currentData() == "custom")
        )
        scale_form.addRow("Minimum:", self.min_scale_combo)
        scale_form.addRow("Custom Min:", self.manual_min_spin)
        scale_form.addRow("Maximum:", self.max_scale_combo)
        scale_form.addRow("Custom Max:", self.manual_max_spin)
        root.addWidget(scale_box)

        # Highlight & Display Options
        opts_box = QGroupBox("Show Points & Options", self)
        opts_row = QHBoxLayout(opts_box)
        col1 = QVBoxLayout()
        col2 = QVBoxLayout()
        self.chk_high = QCheckBox("High Point", opts_box)
        self.chk_low = QCheckBox("Low Point", opts_box)
        self.chk_neg = QCheckBox("Negative Points", opts_box)
        self.chk_markers = QCheckBox("Markers", opts_box)
        self.chk_first = QCheckBox("First Point", opts_box)
        self.chk_last = QCheckBox("Last Point", opts_box)
        self.chk_axis = QCheckBox("Show X Axis", opts_box)
        self.chk_hidden = QCheckBox("Show Hidden Cells", opts_box)
        for w in (self.chk_high, self.chk_low, self.chk_neg, self.chk_markers):
            col1.addWidget(w)
        for w in (self.chk_first, self.chk_last, self.chk_axis, self.chk_hidden):
            col2.addWidget(w)
        opts_row.addLayout(col1)
        opts_row.addLayout(col2)
        root.addWidget(opts_box)

        # Colors
        self._colors: dict[str, int] = {
            "series_rgb": 0x376092,
            "high_rgb": 0x00B050,
            "low_rgb": 0xD00000,
            "negative_rgb": 0xC00000,
        }
        clr_row = QHBoxLayout()
        for label, key in (
            ("Series Color", "series_rgb"),
            ("High Color", "high_rgb"),
            ("Low Color", "low_rgb"),
            ("Negative Color", "negative_rgb"),
        ):
            btn = QPushButton(label, self)
            btn.clicked.connect(lambda _c=False, k=key, b=btn: self._pick_color(k, b))
            self._apply_btn_swatch(btn, self._colors[key])
            clr_row.addWidget(btn)
        root.addLayout(clr_row)

        if group_id is not None:
            self._load_existing(group_id)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            Qt.Orientation.Horizontal,
            self,
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        root.addWidget(buttons)

    def _apply_btn_swatch(self, btn: QPushButton, rgb: int) -> None:
        r, g, b = (rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF
        lum = 0.299 * r + 0.587 * g + 0.114 * b
        fg = "#000000" if lum > 140 else "#FFFFFF"
        btn.setStyleSheet(f"background-color: #{rgb:06X}; color: {fg}; padding: 3px 6px;")

    def _pick_color(self, key: str, btn: QPushButton) -> None:
        cur = self._colors.get(key, 0x376092)
        chosen = QColorDialog.getColor(
            QColor(f"#{cur:06X}"),
            self,
            f"Select {key}",
        )
        if chosen.isValid():
            val = (chosen.red() << 16) | (chosen.green() << 8) | chosen.blue()
            self._colors[key] = val
            self._apply_btn_swatch(btn, val)

    def _load_existing(self, group_id: int) -> None:
        for grp in self._bridge.list_sparkline_groups():
            if int(grp["id"]) == int(group_id):
                self.set_inputs(
                    spark_type=grp.get("spark_type"),
                    min_axis_type=grp.get("min_axis_type"),
                    max_axis_type=grp.get("max_axis_type"),
                    manual_min=grp.get("manual_min"),
                    manual_max=grp.get("manual_max"),
                    display_blanks_as=grp.get("display_blanks_as"),
                    show_high=grp.get("show_high"),
                    show_low=grp.get("show_low"),
                    show_first=grp.get("show_first"),
                    show_last=grp.get("show_last"),
                    show_negative=grp.get("show_negative"),
                    show_markers=grp.get("show_markers"),
                    display_hidden=grp.get("display_hidden"),
                )
                break

    def set_inputs(
        self,
        *,
        data_range: str | None = None,
        location_range: str | None = None,
        spark_type: str | None = None,
        min_axis_type: str | None = None,
        max_axis_type: str | None = None,
        manual_min: float | None = None,
        manual_max: float | None = None,
        display_blanks_as: str | None = None,
        show_high: bool | None = None,
        show_low: bool | None = None,
        show_first: bool | None = None,
        show_last: bool | None = None,
        show_negative: bool | None = None,
        show_markers: bool | None = None,
        display_hidden: bool | None = None,
    ) -> None:
        """Programmatically configure SparklineDialog fields."""
        if data_range is not None:
            self.data_edit.setText(data_range)
        if location_range is not None:
            self.loc_edit.setText(location_range)
        if spark_type is not None:
            idx = self.type_combo.findData(spark_type)
            if idx >= 0:
                self.type_combo.setCurrentIndex(idx)
        if min_axis_type is not None:
            idx = self.min_scale_combo.findData(min_axis_type)
            if idx >= 0:
                self.min_scale_combo.setCurrentIndex(idx)
        if max_axis_type is not None:
            idx = self.max_scale_combo.findData(max_axis_type)
            if idx >= 0:
                self.max_scale_combo.setCurrentIndex(idx)
        if manual_min is not None:
            self.manual_min_spin.setValue(float(manual_min))
        if manual_max is not None:
            self.manual_max_spin.setValue(float(manual_max))
        if display_blanks_as is not None:
            idx = self.blanks_combo.findData(display_blanks_as)
            if idx >= 0:
                self.blanks_combo.setCurrentIndex(idx)
        for chk, val in (
            (self.chk_high, show_high),
            (self.chk_low, show_low),
            (self.chk_first, show_first),
            (self.chk_last, show_last),
            (self.chk_neg, show_negative),
            (self.chk_markers, show_markers),
            (self.chk_hidden, display_hidden),
        ):
            if val is not None:
                chk.setChecked(bool(val))

    def accept(self) -> None:
        min_scale = str(self.min_scale_combo.currentData())
        max_scale = str(self.max_scale_combo.currentData())
        m_min = self.manual_min_spin.value() if min_scale == "custom" else None
        m_max = self.manual_max_spin.value() if max_scale == "custom" else None
        try:
            if self._group_id is None:
                self.created_group = self._bridge.create_sparkline_group(
                    self.data_edit.text().strip(),
                    self.loc_edit.text().strip(),
                    spark_type=str(self.type_combo.currentData()),
                    min_axis_type=min_scale,
                    max_axis_type=max_scale,
                    manual_min=m_min,
                    manual_max=m_max,
                    display_blanks_as=str(self.blanks_combo.currentData()),
                    line_weight_pt=self.line_weight_spin.value(),
                    display_x_axis=self.chk_axis.isChecked(),
                    display_hidden=self.chk_hidden.isChecked(),
                    show_markers=self.chk_markers.isChecked(),
                    show_high=self.chk_high.isChecked(),
                    show_low=self.chk_low.isChecked(),
                    show_first=self.chk_first.isChecked(),
                    show_last=self.chk_last.isChecked(),
                    show_negative=self.chk_neg.isChecked(),
                    colors=dict(self._colors),
                )
            else:
                self.created_group = self._bridge.update_sparkline_group(
                    self._group_id,
                    spark_type=str(self.type_combo.currentData()),
                    min_axis_type=min_scale,
                    max_axis_type=max_scale,
                    manual_min=m_min,
                    manual_max=m_max,
                    display_blanks_as=str(self.blanks_combo.currentData()),
                    line_weight_pt=self.line_weight_spin.value(),
                    display_x_axis=self.chk_axis.isChecked(),
                    display_hidden=self.chk_hidden.isChecked(),
                    show_markers=self.chk_markers.isChecked(),
                    show_high=self.chk_high.isChecked(),
                    show_low=self.chk_low.isChecked(),
                    show_first=self.chk_first.isChecked(),
                    show_last=self.chk_last.isChecked(),
                    show_negative=self.chk_neg.isChecked(),
                    colors=dict(self._colors),
                )
        except Exception as exc:
            QMessageBox.warning(self, "Sparkline Error", str(exc))
            return
        super().accept()
