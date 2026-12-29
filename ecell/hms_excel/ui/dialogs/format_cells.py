"""Office16 Format Cells dialog (Ctrl+1) with Number, Alignment, Font, Border, and Fill tabs."""

from __future__ import annotations

import copy
import html
import re
from typing import Any

from PySide6.QtCore import QRectF, QSignalBlocker, Qt, Signal
from PySide6.QtGui import QColor, QFont, QPainter, QPen
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QTabWidget,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import MAX_COLS, MAX_ROWS

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.cell_render_helpers import paint_cell_fill_parity
from hms_excel.ui.localize import CHOICES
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

_NUMBER_CATEGORIES: list[tuple[str, str]] = [
    ("General", "General"),
    ("Number", "#,##0.00"),
    ("Currency", "$#,##0.00"),
    ("Accounting", '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'),
    ("Date", "yyyy-mm-dd"),
    ("Time", "hh:mm:ss"),
    ("Percentage", "0.00%"),
    ("Fraction", "# ?/?"),
    ("Scientific", "0.00E+00"),
    ("Text", "@"),
    ("Custom", "General"),
]

_PRESET_FORMATS_BY_CAT: dict[str, list[str]] = {
    "General": ["General"],
    "Number": ["0.00", "#,##0.00", "#,##0", "#,##0.00_);[Red](#,##0.00)"],
    "Currency": ["$#,##0.00", "$#,##0", "$#,##0.00;[Red]($#,##0.00)"],
    "Accounting": ['_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'],
    "Date": ["yyyy-mm-dd", "dd/mm/yyyy", "mm/dd/yyyy", "dd-mmm-yyyy"],
    "Time": ["hh:mm:ss", "hh:mm", "[h]:mm:ss"],
    "Percentage": ["0%", "0.0%", "0.00%"],
    "Fraction": ["# ?/?", "# ??/??", "# ?/10"],
    "Scientific": ["0.00E+00", "0.0E+00"],
    "Text": ["@"],
    "Custom": ["General", "#,##0.00", "0.00%", "yyyy-mm-dd", '[>=1000]#,##0"K";#,##0'],
}

_SWATCH_COLORS: list[int] = [
    0x000000,
    0xFFFFFF,
    0xD9D9D9,
    0x808080,
    0xC00000,
    0xFF0000,
    0xFFC000,
    0xFFFF00,
    0x92D050,
    0x00B050,
    0x00B0F0,
    0x0070C0,
    0x002060,
    0x7030A0,
    0xFFE699,
    0xBDD7EE,
    0xC6E0B4,
    0xF8CBAD,
]


def _rgb_to_hex(rgb: int | None) -> str:
    if rgb is None:
        return "#000000"
    return f"#{rgb & 0xFFFFFF:06X}"


class _FillPreviewFrame(QFrame):
    """Live fill swatch rendering solid, hatch patterns, and gradients via ``paint_cell_fill_parity``."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._fill_spec: dict[str, Any] = {
            "pattern": "none",
            "fg_rgb": None,
            "bg_rgb": None,
            "gradient_degree": 0,
        }

    def set_fill_spec(self, spec: dict[str, Any]) -> None:
        self._fill_spec = dict(spec)
        self.update()

    def paintEvent(self, _event) -> None:  # type: ignore[override]
        painter = QPainter(self)
        try:
            r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
            painter.fillRect(r, QColor("#FFFFFF"))
            paint_cell_fill_parity(painter, r, self._fill_spec)
            painter.setPen(QPen(QColor(GRID_LINE_COLOR), 1.0))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(r)
        finally:
            painter.end()


class _FillEffectsDialog(QDialog):
    """Excel Fill Effects dialog for two-color linear/center cell gradients."""

    _STYLES: tuple[tuple[str, str, int], ...] = (
        ("Horizontal", "linear_gradient", 90),
        ("Vertical", "linear_gradient", 0),
        ("Diagonal up", "linear_gradient", 135),
        ("Diagonal down", "linear_gradient", 45),
        ("From center", "rectangular_gradient", 0),
    )

    def __init__(
        self,
        *,
        fg_rgb: int,
        bg_rgb: int,
        pattern: str,
        degree: int,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Fill Effects")
        self.setModal(True)
        self.resize(360, 290)
        self._fg_rgb = int(fg_rgb) & 0xFFFFFF
        self._bg_rgb = int(bg_rgb) & 0xFFFFFF
        self._pattern = (
            pattern if pattern in ("linear_gradient", "rectangular_gradient") else "linear_gradient"
        )
        self._degree = int(degree) % 360

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        col_box = QGroupBox("Colors", self)
        col_form = QFormLayout(col_box)
        self.color1_btn = QPushButton(col_box)
        self.color1_btn.clicked.connect(lambda: self._pick(1))
        self.color2_btn = QPushButton(col_box)
        self.color2_btn.clicked.connect(lambda: self._pick(2))
        col_form.addRow("Color 1:", self.color1_btn)
        col_form.addRow("Color 2:", self.color2_btn)
        lay.addWidget(col_box)

        row = QHBoxLayout()
        style_box = QGroupBox("Shading styles", self)
        style_lay = QVBoxLayout(style_box)
        self._radios: list[tuple[QRadioButton, str, int]] = []
        matched = False
        for lbl, pat_val, deg_val in self._STYLES:
            rb = QRadioButton(lbl, style_box)
            if (
                not matched
                and pat_val == self._pattern
                and (pat_val == "rectangular_gradient" or deg_val == self._degree)
            ):
                rb.setChecked(True)
                matched = True
            rb.toggled.connect(lambda ch, p=pat_val, d=deg_val: self._on_style_toggled(ch, p, d))
            style_lay.addWidget(rb)
            self._radios.append((rb, pat_val, deg_val))
        if not matched and self._radios:
            self._radios[0][0].setChecked(True)
        row.addWidget(style_box, 1)

        prev_box = QGroupBox("Sample", self)
        prev_lay = QVBoxLayout(prev_box)
        self.sample_frame = _FillPreviewFrame(prev_box)
        self.sample_frame.setMinimumSize(110, 96)
        prev_lay.addWidget(self.sample_frame)
        row.addWidget(prev_box)
        lay.addLayout(row)

        btns = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        btns.accepted.connect(self.accept)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)
        self._refresh()

    def _pick(self, which: int) -> None:
        cur = self._fg_rgb if which == 1 else self._bg_rgb
        chosen = QColorDialog.getColor(QColor(_rgb_to_hex(cur)), self, f"Gradient Color {which}")
        if chosen.isValid():
            rgb = chosen.rgb() & 0xFFFFFF
            if which == 1:
                self._fg_rgb = rgb
            else:
                self._bg_rgb = rgb
            self._refresh()

    def _on_style_toggled(self, checked: bool, pat: str, deg: int) -> None:
        if checked:
            self._pattern = pat
            self._degree = deg
            self._refresh()

    def _refresh(self) -> None:
        self.color1_btn.setText(_rgb_to_hex(self._fg_rgb))
        self.color2_btn.setText(_rgb_to_hex(self._bg_rgb))
        self.sample_frame.set_fill_spec(self.result_fill())

    def result_fill(self) -> dict[str, Any]:
        return {
            "pattern": self._pattern,
            "fg_rgb": self._fg_rgb,
            "bg_rgb": self._bg_rgb,
            "gradient_degree": self._degree if self._pattern == "linear_gradient" else 0,
        }


def _build_numeric_pattern(decimals: int, thousands: bool, neg_mode: int, symbol: str = "") -> str:
    frac = ("." + "0" * decimals) if decimals > 0 else ""
    base = f"#,##0{frac}" if thousands else f"0{frac}"
    pos = f"{symbol}{base}"
    if neg_mode == 1:
        return f"{pos};[Red]-{pos}"
    if neg_mode == 2:
        return f"{pos}_);({pos})"
    if neg_mode == 3:
        return f"{pos}_);[Red]({pos})"
    return pos


def _parse_numeric_format_details(fmt: str) -> tuple[str, int, bool, int, str]:
    """Infer ``(category, decimals, thousands, neg_mode, currency_sym)`` from a format string."""
    sections = fmt.split(";")
    pos = sections[0] if sections else fmt
    neg = sections[1] if len(sections) > 1 else ""

    currency_sym = "$"
    has_currency = False
    for sym in ("$", "€", "£", "₫", "¥"):
        if sym in pos:
            currency_sym = sym
            has_currency = True
            break

    thousands = "#,#" in pos or ",##" in pos
    dec_match = re.search(r"\.(0+)", pos)
    decimals = len(dec_match.group(1)) if dec_match else (0 if ("0" in pos or "#" in pos) else 2)

    neg_low = neg.lower()
    if "[red]" in neg_low and "(" in neg:
        neg_mode = 3
    elif "(" in neg:
        neg_mode = 2
    elif "[red]" in neg_low:
        neg_mode = 1
    else:
        neg_mode = 0

    matched_cat = "Custom"
    for cat, presets in _PRESET_FORMATS_BY_CAT.items():
        if fmt in presets:
            matched_cat = cat
            break
    if fmt == "General":
        matched_cat = "General"
    elif fmt == "@":
        matched_cat = "Text"
    elif matched_cat == "Custom":
        pos_clean = re.sub(r'"[^"]*"', "", pos).strip()
        if has_currency and "_($" not in fmt:
            matched_cat = "Currency"
        elif "%" in pos_clean:
            matched_cat = "Percentage"
        elif "E+" in pos_clean.upper() or "E-" in pos_clean.upper():
            matched_cat = "Scientific"
        elif "/" in pos_clean and ("?" in pos_clean or "0" in pos_clean):
            matched_cat = "Fraction"
        elif re.fullmatch(r"[#0,.]+(?:_\))?", pos_clean):
            matched_cat = "Number"

    return matched_cat, min(10, max(0, decimals)), thousands, neg_mode, currency_sym


class FormatCellsDialog(QDialog):
    """6-tab Excel Format Cells dialog (Number, Alignment, Font, Border, Fill, Protection)."""

    style_applied = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        initial_tab: str = "number",
        row: int | None = None,
        col: int | None = None,
        ranges: list[tuple[int, int, int, int]] | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        active_r, active_c = self._bridge.active_cell()
        r = active_r if row is None else int(row)
        c = active_c if col is None else int(col)
        self._initial_cell = (r, c)
        if ranges is not None:
            self._initial_ranges = list(ranges)
        elif row is not None or col is not None:
            self._initial_ranges = [(r, c, r, c)]
        else:
            self._initial_ranges = list(self._bridge.selection_ranges())
        self._initial_style: dict[str, Any] = self._bridge.get_cell_style(r, c)
        self._initial_protection: dict[str, bool] = self._bridge.get_cell_protection(r, c)
        self._initial_value = self._bridge.get_cell_value(r, c)
        self._sample_value: Any = self._initial_value if self._initial_value is not None else 1234.567

        self._initial_merged = self._is_selection_merged()
        self._font_color_rgb: int | None = self._initial_style["font"].get("color_rgb")
        self._fill_fg_rgb: int | None = self._initial_style["fill"].get("fg_rgb")
        self._fill_bg_rgb: int | None = self._initial_style["fill"].get("bg_rgb")
        self._fill_grad_degree: int = int(self._initial_style["fill"].get("gradient_degree", 0) or 0)
        self._border_color_rgb: int | None = 0x000000

        borders_init = copy.deepcopy(self._initial_style["borders"])
        inside_h_init = {"line_style": "none", "weight": "thin", "color_rgb": None}
        inside_v_init = {"line_style": "none", "weight": "thin", "color_rgb": None}
        if self._initial_ranges:
            r0, c0, r1, c1 = self._initial_ranges[-1]
            tl_b = self._bridge.get_cell_style(r0, c0)["borders"] if (r0, c0) != (r, c) else borders_init
            br_b = self._bridge.get_cell_style(r1, c1)["borders"] if (r1, c1) != (r0, c0) else tl_b
            borders_init["top"] = copy.deepcopy(tl_b["top"])
            borders_init["left"] = copy.deepcopy(tl_b["left"])
            borders_init["bottom"] = copy.deepcopy(br_b["bottom"])
            borders_init["right"] = copy.deepcopy(br_b["right"])
            if r1 > r0:
                top_mid = tl_b["bottom"]
                bot_mid = self._bridge.get_cell_style(r0 + 1, c0)["borders"]["top"]
                if top_mid.get("line_style", "none") != "none" and top_mid == bot_mid:
                    inside_h_init = copy.deepcopy(top_mid)
            if c1 > c0:
                left_mid = tl_b["right"]
                right_mid = self._bridge.get_cell_style(r0, c0 + 1)["borders"]["left"]
                if left_mid.get("line_style", "none") != "none" and left_mid == right_mid:
                    inside_v_init = copy.deepcopy(left_mid)

        self._edges: dict[str, dict[str, Any]] = {
            "left": dict(borders_init["left"]),
            "right": dict(borders_init["right"]),
            "top": dict(borders_init["top"]),
            "bottom": dict(borders_init["bottom"]),
            "diagonal_down": dict(borders_init["diagonal_down"]),
            "diagonal_up": dict(borders_init["diagonal_up"]),
            "inside_h": inside_h_init,
            "inside_v": inside_v_init,
        }
        self._initial_edges = copy.deepcopy(self._edges)
        self._touched_edges: set[str] = set()

        self.setWindowTitle("Format Cells")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.setMinimumSize(540, 440)
        self.setStyleSheet(
            f"QDialog {{ background-color: {GRID_BG_COLOR}; color: {CELL_TEXT_COLOR}; }}"
            f"QGroupBox {{ border: 1px solid {GRID_LINE_COLOR}; border-radius: 3px; margin-top: 8px; padding: 10px 8px 8px 8px; font-weight: 600; }}"
            f"QGroupBox::title {{ subcontrol-origin: margin; left: 8px; padding: 0 4px; }}"
            f"QLineEdit, QComboBox, QSpinBox, QListWidget {{ background-color: #FFFFFF; border: 1px solid {GRID_LINE_COLOR}; padding: 3px 6px; border-radius: 2px; }}"
            f"QPushButton, QToolButton {{ background-color: {HEADER_BG_COLOR}; border: 1px solid {GRID_LINE_COLOR}; padding: 5px 12px; border-radius: 2px; }}"
            f"QPushButton:hover, QToolButton:hover {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; }}"
            f"QToolButton:checked {{ background-color: {EXCEL_GREEN_TINT}; border-color: {EXCEL_GREEN}; font-weight: 600; color: {EXCEL_GREEN_DARK}; }}"
            f"QPushButton#primaryBtn {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; border-color: {EXCEL_GREEN_DARK}; font-weight: 600; }}"
            f"QPushButton#primaryBtn:hover {{ background-color: {EXCEL_GREEN_DARK}; }}"
        )

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 10, 12, 10)
        root.setSpacing(10)

        self.tabs = QTabWidget(self)
        root.addWidget(self.tabs, 1)

        self._build_number_tab()
        self._build_alignment_tab()
        self._build_font_tab()
        self._build_border_tab()
        self._build_fill_tab()
        self._build_protection_tab()

        btn_row = QHBoxLayout()
        self.status_label = QLabel("", self)
        self.status_label.setStyleSheet("color: #C42B1C;")
        self.status_label.setWordWrap(True)
        btn_row.addWidget(self.status_label, 1)
        self.ok_btn = QPushButton("OK", self)
        self.ok_btn.setObjectName("primaryBtn")
        self.ok_btn.setDefault(True)
        self.cancel_btn = QPushButton("Cancel", self)
        btn_row.addWidget(self.ok_btn)
        btn_row.addWidget(self.cancel_btn)
        root.addLayout(btn_row)

        self.ok_btn.clicked.connect(self._on_ok_clicked)
        self.cancel_btn.clicked.connect(self.reject)

        self._load_initial_state()
        self.select_tab(initial_tab)

    def _is_selection_merged(self) -> bool:
        if not self._initial_ranges:
            return False
        r0, c0, r1, c1 = self._initial_ranges[-1]
        for mr0, mc0, mr1, mc1 in self._bridge.merged_ranges():
            if r0 <= mr1 and r1 >= mr0 and c0 <= mc1 and c1 >= mc0:
                return True
        return False

    def select_tab(self, name: str) -> None:
        tab_map = {
            "number": 0,
            "alignment": 1,
            "font": 2,
            "border": 3,
            "fill": 4,
            "protection": 5,
        }
        idx = tab_map.get(name.strip().lower(), 0)
        self.tabs.setCurrentIndex(idx)

    # ---- Tab builders ----

    def _build_number_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QHBoxLayout(tab)
        layout.setSpacing(12)

        left_col = QVBoxLayout()
        left_col.addWidget(QLabel("Category:", tab))
        self.category_list = QListWidget(tab)
        self.category_list.setFixedWidth(140)
        self.category_list.setProperty(CHOICES, True)
        for cat, _ in _NUMBER_CATEGORIES:
            self.category_list.addItem(QListWidgetItem(cat))
        self.category_list.currentTextChanged.connect(self._on_category_changed)
        left_col.addWidget(self.category_list, 1)
        layout.addLayout(left_col)

        right_col = QVBoxLayout()
        sample_box = QGroupBox("Sample", tab)
        sample_layout = QVBoxLayout(sample_box)
        self.preview_label = QLabel("", sample_box)
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setMinimumHeight(34)
        sample_layout.addWidget(self.preview_label)
        right_col.addWidget(sample_box)

        opts = QFormLayout()
        opts.setSpacing(8)
        self._num_opts_form = opts

        self.decimal_places_lbl = QLabel("Decimal places:", tab)
        self.decimal_places_spin = QSpinBox(tab)
        self.decimal_places_spin.setRange(0, 10)
        self.decimal_places_spin.setValue(2)
        self.decimal_places_spin.valueChanged.connect(self._on_number_option_changed)
        opts.addRow(self.decimal_places_lbl, self.decimal_places_spin)

        self.thousands_chk = QCheckBox("Use 1000 Separator (,)", tab)
        self.thousands_chk.toggled.connect(self._on_number_option_changed)
        opts.addRow("", self.thousands_chk)

        self.currency_lbl = QLabel("Symbol:", tab)
        self.currency_combo = QComboBox(tab)
        for sym in ("$", "€", "£", "₫", "¥"):
            self.currency_combo.addItem(sym, sym)
        self.currency_combo.currentIndexChanged.connect(self._on_number_option_changed)
        opts.addRow(self.currency_lbl, self.currency_combo)

        self.neg_format_lbl = QLabel("Negative numbers:", tab)
        self.neg_format_combo = QComboBox(tab)
        self.neg_format_combo.addItem("-1,234.10", 0)
        self.neg_format_combo.addItem("-1,234.10 (Red)", 1)
        self.neg_format_combo.addItem("(1,234.10)", 2)
        self.neg_format_combo.addItem("(1,234.10) (Red)", 3)
        self.neg_format_combo.currentIndexChanged.connect(self._on_number_option_changed)
        opts.addRow(self.neg_format_lbl, self.neg_format_combo)

        self.custom_format_lbl = QLabel("Format code:", tab)
        self.custom_format_edit = QLineEdit(tab)
        self.custom_format_edit.textChanged.connect(self._update_number_preview)
        opts.addRow(self.custom_format_lbl, self.custom_format_edit)
        right_col.addLayout(opts)

        self.presets_lbl = QLabel("Type:", tab)
        right_col.addWidget(self.presets_lbl)
        self.format_preset_list = QListWidget(tab)
        self.format_preset_list.setMaximumHeight(130)
        self.format_preset_list.currentTextChanged.connect(self._on_preset_selected)
        right_col.addWidget(self.format_preset_list, 1)

        self.number_hint_lbl = QLabel("", tab)
        self.number_hint_lbl.setWordWrap(True)
        self.number_hint_lbl.setStyleSheet(f"color: {SUBTLE_TEXT_COLOR}; padding-top: 4px;")
        right_col.addWidget(self.number_hint_lbl)

        self.format_error_label = QLabel("", tab)
        self.format_error_label.setStyleSheet("color: #C42B1C;")
        right_col.addWidget(self.format_error_label)
        right_col.addStretch(1)

        layout.addLayout(right_col, 1)
        self.tabs.addTab(tab, "Number")

    def _build_alignment_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QVBoxLayout(tab)
        layout.setSpacing(10)

        align_box = QGroupBox("Text alignment", tab)
        form = QFormLayout(align_box)
        form.setSpacing(8)

        self.h_align_combo = QComboBox(align_box)
        for label, val in (
            ("General", "general"),
            ("Left", "left"),
            ("Center", "center"),
            ("Right", "right"),
            ("Fill", "fill"),
            ("Justify", "justify"),
            ("Center Across Selection", "center_across_selection"),
            ("Distributed", "distributed"),
        ):
            self.h_align_combo.addItem(label, val)
        form.addRow("Horizontal:", self.h_align_combo)

        self.v_align_combo = QComboBox(align_box)
        for label, val in (
            ("Top", "top"),
            ("Center", "center"),
            ("Bottom", "bottom"),
            ("Justify", "justify"),
            ("Distributed", "distributed"),
        ):
            self.v_align_combo.addItem(label, val)
        form.addRow("Vertical:", self.v_align_combo)

        self.indent_spin = QSpinBox(align_box)
        self.indent_spin.setRange(0, 15)
        form.addRow("Indent:", self.indent_spin)
        layout.addWidget(align_box)

        ctrl_box = QGroupBox("Text control", tab)
        ctrl_layout = QVBoxLayout(ctrl_box)
        self.wrap_text_chk = QCheckBox("Wrap text", ctrl_box)
        self.shrink_chk = QCheckBox("Shrink to fit", ctrl_box)
        self.merge_cells_chk = QCheckBox("Merge cells", ctrl_box)
        ctrl_layout.addWidget(self.wrap_text_chk)
        ctrl_layout.addWidget(self.shrink_chk)
        ctrl_layout.addWidget(self.merge_cells_chk)
        layout.addWidget(ctrl_box)

        orient_box = QGroupBox("Orientation", tab)
        orient_form = QFormLayout(orient_box)
        self.rotation_spin = QSpinBox(orient_box)
        self.rotation_spin.setRange(-90, 90)
        self.rotation_spin.setSuffix("°")
        orient_form.addRow("Degrees (-90 to 90):", self.rotation_spin)
        self.vertical_text_chk = QCheckBox("Vertical stacked text (255°)", orient_box)
        self.vertical_text_chk.toggled.connect(lambda checked: self.rotation_spin.setEnabled(not checked))
        orient_form.addRow("", self.vertical_text_chk)
        layout.addWidget(orient_box)
        layout.addStretch(1)
        self.tabs.addTab(tab, "Alignment")

    def _build_font_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QVBoxLayout(tab)
        layout.setSpacing(10)

        grid = QGridLayout()
        grid.setSpacing(8)
        grid.addWidget(QLabel("Font:", tab), 0, 0)
        grid.addWidget(QLabel("Size:", tab), 0, 1)

        self.font_name_combo = QComboBox(tab)
        self.font_name_combo.setEditable(True)
        for fam in (
            "Calibri",
            "Segoe UI",
            "Arial",
            "Times New Roman",
            "Consolas",
            "Tahoma",
            "Verdana",
            "Courier New",
        ):
            self.font_name_combo.addItem(fam)
        self.font_name_combo.currentTextChanged.connect(self._update_font_preview)
        grid.addWidget(self.font_name_combo, 1, 0)

        self.font_size_spin = QSpinBox(tab)
        self.font_size_spin.setRange(6, 72)
        self.font_size_spin.setValue(11)
        self.font_size_spin.valueChanged.connect(self._update_font_preview)
        grid.addWidget(self.font_size_spin, 1, 1)
        layout.addLayout(grid)

        style_row = QHBoxLayout()
        self.bold_chk = QCheckBox("Bold", tab)
        self.italic_chk = QCheckBox("Italic", tab)
        for chk in (self.bold_chk, self.italic_chk):
            chk.toggled.connect(self._update_font_preview)
            style_row.addWidget(chk)
        style_row.addStretch(1)
        layout.addLayout(style_row)

        opts = QFormLayout()
        self.underline_combo = QComboBox(tab)
        for label, val in (
            ("None", "none"),
            ("Single", "single"),
            ("Double", "double"),
            ("Single Accounting", "single_accounting"),
            ("Double Accounting", "double_accounting"),
        ):
            self.underline_combo.addItem(label, val)
        self.underline_combo.currentIndexChanged.connect(self._update_font_preview)
        opts.addRow("Underline:", self.underline_combo)

        color_row = QHBoxLayout()
        self.font_color_btn = QPushButton("Automatic", tab)
        self.font_color_btn.clicked.connect(self._pick_font_color)
        self.font_color_reset_btn = QPushButton("Reset", tab)
        self.font_color_reset_btn.clicked.connect(lambda: self.set_font_color(None))
        color_row.addWidget(self.font_color_btn)
        color_row.addWidget(self.font_color_reset_btn)
        color_row.addStretch(1)
        opts.addRow("Color:", color_row)
        layout.addLayout(opts)

        effects_box = QGroupBox("Effects", tab)
        eff_row = QHBoxLayout(effects_box)
        self.strikethrough_chk = QCheckBox("Strikethrough", effects_box)
        self.superscript_chk = QCheckBox("Superscript", effects_box)
        self.subscript_chk = QCheckBox("Subscript", effects_box)
        self.strikethrough_chk.toggled.connect(self._update_font_preview)
        self.superscript_chk.toggled.connect(self._on_superscript_toggled)
        self.subscript_chk.toggled.connect(self._on_subscript_toggled)
        eff_row.addWidget(self.strikethrough_chk)
        eff_row.addWidget(self.superscript_chk)
        eff_row.addWidget(self.subscript_chk)
        eff_row.addStretch(1)
        layout.addWidget(effects_box)

        prev_box = QGroupBox("Preview", tab)
        prev_layout = QVBoxLayout(prev_box)
        self.font_preview_label = QLabel("AaBbCcYyZz 123", prev_box)
        self.font_preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.font_preview_label.setMinimumHeight(44)
        prev_layout.addWidget(self.font_preview_label)
        layout.addWidget(prev_box)
        layout.addStretch(1)
        self.tabs.addTab(tab, "Font")

    def _build_border_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QHBoxLayout(tab)
        layout.setSpacing(12)

        left = QVBoxLayout()
        left.addWidget(QLabel("Style:", tab))
        self.border_style_list = QListWidget(tab)
        self.border_style_list.setProperty(CHOICES, True)
        for label, val in (
            ("None", "none"),
            ("Continuous", "continuous"),
            ("Dash", "dash"),
            ("Dot", "dot"),
            ("Double", "double"),
            ("Dash Dot", "dash_dot"),
            ("Dash Dot Dot", "dash_dot_dot"),
            ("Slant Dash Dot", "slant_dash_dot"),
        ):
            item = QListWidgetItem(label)
            item.setData(Qt.ItemDataRole.UserRole, val)
            self.border_style_list.addItem(item)
        self.border_style_list.setCurrentRow(1)
        left.addWidget(self.border_style_list, 1)

        weight_form = QFormLayout()
        self.border_weight_combo = QComboBox(tab)
        for label, val in (
            ("Hairline", "hairline"),
            ("Thin", "thin"),
            ("Medium", "medium"),
            ("Thick", "thick"),
        ):
            self.border_weight_combo.addItem(label, val)
        self.border_weight_combo.setCurrentIndex(1)
        weight_form.addRow("Weight:", self.border_weight_combo)

        self.border_color_btn = QPushButton("Color: #000000", tab)
        self.border_color_btn.clicked.connect(self._pick_border_color)
        weight_form.addRow("Color:", self.border_color_btn)
        left.addLayout(weight_form)
        layout.addLayout(left, 1)

        right = QVBoxLayout()
        preset_box = QGroupBox("Presets", tab)
        preset_row = QHBoxLayout(preset_box)
        self.preset_none_btn = QPushButton("None", preset_box)
        self.preset_outline_btn = QPushButton("Outline", preset_box)
        self.preset_inside_btn = QPushButton("Inside", preset_box)
        self.preset_none_btn.clicked.connect(self._apply_border_none)
        self.preset_outline_btn.clicked.connect(self._apply_border_outline)
        self.preset_inside_btn.clicked.connect(self._apply_border_inside)
        preset_row.addWidget(self.preset_none_btn)
        preset_row.addWidget(self.preset_outline_btn)
        preset_row.addWidget(self.preset_inside_btn)
        right.addWidget(preset_box)

        edge_box = QGroupBox("Border Edges", tab)
        edge_grid = QGridLayout(edge_box)

        def edge_btn(text: str, key: str) -> QToolButton:
            btn = QToolButton(edge_box)
            btn.setText(text)
            btn.setCheckable(True)
            btn.setMinimumWidth(84)
            btn.clicked.connect(lambda checked, k=key: self._on_edge_toggled(k, checked))
            return btn

        self.top_border_btn = edge_btn("Top", "top")
        self.bottom_border_btn = edge_btn("Bottom", "bottom")
        self.left_border_btn = edge_btn("Left", "left")
        self.right_border_btn = edge_btn("Right", "right")
        self.diag_down_btn = edge_btn("Diag \\", "diagonal_down")
        self.diag_up_btn = edge_btn("Diag /", "diagonal_up")
        self.inside_h_btn = edge_btn("Inside H", "inside_h")
        self.inside_v_btn = edge_btn("Inside V", "inside_v")

        edge_grid.addWidget(self.top_border_btn, 0, 1)
        edge_grid.addWidget(self.left_border_btn, 1, 0)
        edge_grid.addWidget(self.inside_v_btn, 1, 1)
        edge_grid.addWidget(self.right_border_btn, 1, 2)
        edge_grid.addWidget(self.bottom_border_btn, 2, 1)
        edge_grid.addWidget(self.diag_down_btn, 3, 0)
        edge_grid.addWidget(self.inside_h_btn, 3, 1)
        edge_grid.addWidget(self.diag_up_btn, 3, 2)
        right.addWidget(edge_box)

        self._edge_buttons = {
            "top": self.top_border_btn,
            "bottom": self.bottom_border_btn,
            "left": self.left_border_btn,
            "right": self.right_border_btn,
            "diagonal_down": self.diag_down_btn,
            "diagonal_up": self.diag_up_btn,
            "inside_h": self.inside_h_btn,
            "inside_v": self.inside_v_btn,
        }
        right.addStretch(1)
        layout.addLayout(right, 1)
        self.tabs.addTab(tab, "Border")

    def _build_fill_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QVBoxLayout(tab)
        layout.setSpacing(10)

        top_row = QHBoxLayout()
        self.no_fill_btn = QPushButton("No Color", tab)
        self.no_fill_btn.clicked.connect(lambda: self.set_fill_color(None))
        self.more_fill_btn = QPushButton("More Colors...", tab)
        self.more_fill_btn.clicked.connect(self._pick_fill_color)
        self.fill_effects_btn = QPushButton("Fill Effects...", tab)
        self.fill_effects_btn.clicked.connect(self._open_fill_effects_dialog)
        top_row.addWidget(self.no_fill_btn)
        top_row.addWidget(self.more_fill_btn)
        top_row.addWidget(self.fill_effects_btn)
        top_row.addStretch(1)
        layout.addLayout(top_row)

        swatch_box = QGroupBox("Background Color", tab)
        swatch_grid = QGridLayout(swatch_box)
        swatch_grid.setSpacing(4)
        for idx, rgb in enumerate(_SWATCH_COLORS):
            btn = QToolButton(swatch_box)
            btn.setFixedSize(26, 22)
            btn.setToolTip(_rgb_to_hex(rgb))
            btn.setStyleSheet(
                f"QToolButton {{ background-color: {_rgb_to_hex(rgb)}; border: 1px solid #8A8886; padding: 0px; }}"
                f"QToolButton:hover {{ border: 2px solid {EXCEL_GREEN}; }}"
            )
            btn.clicked.connect(lambda _c=False, col=rgb: self.set_fill_color(col))
            swatch_grid.addWidget(btn, idx // 9, idx % 9)
        layout.addWidget(swatch_box)

        pat_form = QFormLayout()
        self.fill_pattern_combo = QComboBox(tab)
        for label, val in (
            ("None", "none"),
            ("Solid", "solid"),
            ("Linear Gradient", "linear_gradient"),
            ("From Center Gradient", "rectangular_gradient"),
            ("75% Gray", "gray75"),
            ("50% Gray", "gray50"),
            ("25% Gray", "gray25"),
            ("12.5% Gray", "gray16"),
            ("6.25% Gray", "gray8"),
            ("Horizontal Stripe", "horizontal"),
            ("Vertical Stripe", "vertical"),
            ("Diagonal Stripe", "down"),
            ("Reverse Diagonal", "up"),
            ("Diagonal Crosshatch", "criss_cross"),
            ("Grid", "grid"),
        ):
            self.fill_pattern_combo.addItem(label, val)
        self.fill_pattern_combo.currentIndexChanged.connect(self._on_fill_pattern_changed)
        pat_form.addRow("Pattern Style:", self.fill_pattern_combo)

        self.gradient_dir_lbl = QLabel("Gradient Shading:", tab)
        self.gradient_dir_combo = QComboBox(tab)
        for label, deg in (
            ("Vertical (Left to Right)", 0),
            ("Horizontal (Top to Bottom)", 90),
            ("Diagonal Down", 45),
            ("Diagonal Up", 135),
        ):
            self.gradient_dir_combo.addItem(label, deg)
        self.gradient_dir_combo.currentIndexChanged.connect(self._on_gradient_dir_changed)
        pat_form.addRow(self.gradient_dir_lbl, self.gradient_dir_combo)

        self.fill_bg_btn = QPushButton("Automatic", tab)
        self.fill_bg_btn.clicked.connect(self._pick_fill_bg_color)
        self.fill_bg_lbl = QLabel("Pattern Background:", tab)
        pat_form.addRow(self.fill_bg_lbl, self.fill_bg_btn)
        layout.addLayout(pat_form)

        prev_box = QGroupBox("Sample", tab)
        prev_layout = QVBoxLayout(prev_box)
        self.fill_preview_frame = _FillPreviewFrame(prev_box)
        self.fill_preview_frame.setMinimumHeight(40)
        prev_layout.addWidget(self.fill_preview_frame)
        layout.addWidget(prev_box)
        layout.addStretch(1)
        self.tabs.addTab(tab, "Fill")

    def _build_protection_tab(self) -> None:
        tab = QWidget(self.tabs)
        layout = QVBoxLayout(tab)
        layout.setSpacing(10)
        self.locked_chk = QCheckBox("Locked", tab)
        self.hidden_chk = QCheckBox("Hidden", tab)
        note = QLabel(
            "Locking cells or hiding formulas has no effect until you protect the worksheet "
            "(Review tab, Protect group, Protect Sheet button).",
            tab,
        )
        note.setWordWrap(True)
        layout.addWidget(self.locked_chk)
        layout.addWidget(self.hidden_chk)
        layout.addWidget(note)
        layout.addStretch(1)
        self.tabs.addTab(tab, "Protection")

    # ---- State loading & synchronization ----

    def _load_initial_state(self) -> None:
        fmt = self._initial_style.get("num_format", "General") or "General"
        with QSignalBlocker(self.custom_format_edit):
            self.custom_format_edit.setText(fmt)

        matched_cat, decimals, thousands, neg_mode, sym = _parse_numeric_format_details(fmt)
        with QSignalBlocker(self.decimal_places_spin):
            self.decimal_places_spin.setValue(decimals)
        with QSignalBlocker(self.thousands_chk):
            self.thousands_chk.setChecked(thousands)
        with QSignalBlocker(self.currency_combo):
            sym_idx = self.currency_combo.findData(sym)
            if sym_idx >= 0:
                self.currency_combo.setCurrentIndex(sym_idx)
        with QSignalBlocker(self.neg_format_combo):
            neg_idx = self.neg_format_combo.findData(neg_mode)
            if neg_idx >= 0:
                self.neg_format_combo.setCurrentIndex(neg_idx)

        items = self.category_list.findItems(matched_cat, Qt.MatchFlag.MatchExactly)
        if items:
            with QSignalBlocker(self.category_list):
                self.category_list.setCurrentItem(items[0])
            self._populate_presets_for_category(matched_cat)
            self._sync_number_category_controls(matched_cat)
        self._update_number_preview()

        align = self._initial_style["alignment"]
        with QSignalBlocker(self.h_align_combo):
            idx = self.h_align_combo.findData(align.get("horizontal", "general"))
            if idx >= 0:
                self.h_align_combo.setCurrentIndex(idx)
        with QSignalBlocker(self.v_align_combo):
            idx = self.v_align_combo.findData(align.get("vertical", "bottom"))
            if idx >= 0:
                self.v_align_combo.setCurrentIndex(idx)
        with QSignalBlocker(self.indent_spin):
            self.indent_spin.setValue(int(align.get("indent", 0)))
        with QSignalBlocker(self.wrap_text_chk):
            self.wrap_text_chk.setChecked(bool(align.get("wrap_text", False)))
        with QSignalBlocker(self.shrink_chk):
            self.shrink_chk.setChecked(bool(align.get("shrink_to_fit", False)))
        with QSignalBlocker(self.merge_cells_chk):
            self.merge_cells_chk.setChecked(self._initial_merged)
        rot = int(align.get("text_rotation", 0))
        with QSignalBlocker(self.vertical_text_chk):
            self.vertical_text_chk.setChecked(rot == 255)
        with QSignalBlocker(self.rotation_spin):
            self.rotation_spin.setValue(0 if rot == 255 else rot)
            self.rotation_spin.setEnabled(rot != 255)

        font = self._initial_style["font"]
        with QSignalBlocker(self.font_name_combo):
            self.font_name_combo.setCurrentText(str(font.get("name", "Calibri")))
        with QSignalBlocker(self.font_size_spin):
            self.font_size_spin.setValue(max(6, min(72, round(float(font.get("size", 11.0))))))
        with QSignalBlocker(self.bold_chk):
            self.bold_chk.setChecked(bool(font.get("bold", False)))
        with QSignalBlocker(self.italic_chk):
            self.italic_chk.setChecked(bool(font.get("italic", False)))
        with QSignalBlocker(self.strikethrough_chk):
            self.strikethrough_chk.setChecked(bool(font.get("strikethrough", False)))
        vert_align = str(font.get("vert_align", "none") or "none").lower()
        with QSignalBlocker(self.superscript_chk):
            self.superscript_chk.setChecked(vert_align == "superscript")
        with QSignalBlocker(self.subscript_chk):
            self.subscript_chk.setChecked(vert_align == "subscript")
        with QSignalBlocker(self.underline_combo):
            idx = self.underline_combo.findData(font.get("underline", "none"))
            if idx >= 0:
                self.underline_combo.setCurrentIndex(idx)
        self.set_font_color(font.get("color_rgb"))
        self._update_font_preview()

        fill = self._initial_style["fill"]
        with QSignalBlocker(self.fill_pattern_combo):
            idx = self.fill_pattern_combo.findData(fill.get("pattern", "none"))
            if idx >= 0:
                self.fill_pattern_combo.setCurrentIndex(idx)
        self._fill_fg_rgb = fill.get("fg_rgb")
        self._fill_bg_rgb = fill.get("bg_rgb")
        self._fill_grad_degree = int(fill.get("gradient_degree", 0) or 0) % 360
        with QSignalBlocker(self.gradient_dir_combo):
            didx = self.gradient_dir_combo.findData(self._fill_grad_degree)
            if didx >= 0:
                self.gradient_dir_combo.setCurrentIndex(didx)
        self._sync_fill_pattern_controls()
        self._update_fill_preview()
        self._sync_edge_buttons()

        with QSignalBlocker(self.locked_chk):
            self.locked_chk.setChecked(bool(self._initial_protection.get("locked", True)))
        with QSignalBlocker(self.hidden_chk):
            self.hidden_chk.setChecked(bool(self._initial_protection.get("hidden", False)))

    def _populate_presets_for_category(self, cat: str) -> None:
        with QSignalBlocker(self.format_preset_list):
            self.format_preset_list.clear()
            for pat in _PRESET_FORMATS_BY_CAT.get(cat, ["General"]):
                self.format_preset_list.addItem(pat)

    def _sync_number_category_controls(self, cat: str) -> None:
        show_dec = cat in ("Number", "Currency", "Accounting", "Percentage", "Scientific")
        show_thousands = cat == "Number"
        show_sym = cat in ("Currency", "Accounting")
        show_neg = cat in ("Number", "Currency")
        show_code = cat == "Custom"
        show_presets = cat in ("Date", "Time", "Fraction", "Custom")

        self.decimal_places_lbl.setVisible(show_dec)
        self.decimal_places_spin.setVisible(show_dec)
        self.thousands_chk.setVisible(show_thousands)
        self.currency_lbl.setVisible(show_sym)
        self.currency_combo.setVisible(show_sym)
        self.neg_format_lbl.setVisible(show_neg)
        self.neg_format_combo.setVisible(show_neg)
        self.custom_format_lbl.setVisible(show_code)
        self.custom_format_edit.setVisible(show_code)
        self.presets_lbl.setVisible(show_presets)
        self.format_preset_list.setVisible(show_presets)

        hints = {
            "General": "General format cells have no specific number format.",
            "Number": "Used for general display of numbers.",
            "Currency": "Used for general monetary values. Use Accounting to align currency symbols and decimal points.",
            "Accounting": "Accounting formats line up currency symbols and decimal points in a column.",
            "Date": "Display date and time serial numbers as date values.",
            "Time": "Display date and time serial numbers as time values.",
            "Percentage": "Multiplies the cell value by 100 and displays the result with a percent symbol.",
            "Fraction": "Displays numeric values as fractions according to selected denominator precision.",
            "Scientific": "Displays a number in exponential (E) notation.",
            "Text": "Text format cells are treated as text even when a number is in the cell.",
            "Custom": "Type the number format code, using one of the existing codes as a starting point.",
        }
        self.number_hint_lbl.setText(hints.get(cat, ""))

    def _on_category_changed(self, cat: str) -> None:
        if not cat:
            return
        self._populate_presets_for_category(cat)
        self._sync_number_category_controls(cat)
        default_pat = dict(_NUMBER_CATEGORIES).get(cat, "General")
        if cat in ("Number", "Currency", "Accounting", "Percentage", "Scientific"):
            self._on_number_option_changed()
        elif cat != "Custom":
            self.custom_format_edit.setText(default_pat)

    def _on_preset_selected(self, text: str) -> None:
        if text:
            self.custom_format_edit.setText(text)

    def _on_number_option_changed(self) -> None:
        item = self.category_list.currentItem()
        cat = item.text() if item is not None else ""
        dec = self.decimal_places_spin.value()
        if cat == "Number":
            pat = _build_numeric_pattern(
                dec,
                self.thousands_chk.isChecked(),
                int(self.neg_format_combo.currentData() or 0),
            )
            self.custom_format_edit.setText(pat)
        elif cat == "Currency":
            sym = str(self.currency_combo.currentData() or "$")
            pat = _build_numeric_pattern(
                dec,
                True,
                int(self.neg_format_combo.currentData() or 0),
                sym,
            )
            self.custom_format_edit.setText(pat)
        elif cat == "Accounting":
            sym = str(self.currency_combo.currentData() or "$")
            frac = ("." + "0" * dec) if dec > 0 else ""
            self.custom_format_edit.setText(
                f'_({sym}* #,##0{frac}_);_({sym}* (#,##0{frac});_({sym}* "-"??_);_(@_)'
            )
        elif cat == "Percentage":
            frac = ("." + "0" * dec) if dec > 0 else ""
            self.custom_format_edit.setText(f"0{frac}%")
        elif cat == "Scientific":
            frac = ("." + "0" * dec) if dec > 0 else ""
            self.custom_format_edit.setText(f"0{frac}E+00")

    def _update_number_preview(self) -> None:
        pat = self.custom_format_edit.text().strip() or "General"
        try:
            text, color_rgb = self._bridge.format_preview(self._sample_value, pat)
            self.preview_label.setText(text)
            color_hex = _rgb_to_hex(color_rgb) if color_rgb is not None else CELL_TEXT_COLOR
            self.preview_label.setStyleSheet(f"color: {color_hex}; font-weight: 600;")
            self.format_error_label.setText("")
        except ValueError as exc:
            self.preview_label.setText("#FORMAT!")
            self.preview_label.setStyleSheet("color: #C42B1C;")
            self.format_error_label.setText(str(exc))

    def set_font_color(self, rgb: int | None) -> None:
        self._font_color_rgb = None if rgb is None else (int(rgb) & 0xFFFFFF)
        if self._font_color_rgb is None:
            self.font_color_btn.setText("Automatic")
            self.font_color_btn.setStyleSheet("")
        else:
            hex_c = _rgb_to_hex(self._font_color_rgb)
            self.font_color_btn.setText(hex_c)
            self.font_color_btn.setStyleSheet(f"border-left: 12px solid {hex_c};")
        self._update_font_preview()

    def _pick_font_color(self) -> None:
        initial = QColor(_rgb_to_hex(self._font_color_rgb))
        chosen = QColorDialog.getColor(initial, self, "Font Color")
        if chosen.isValid():
            self.set_font_color(chosen.rgb() & 0xFFFFFF)

    def _on_superscript_toggled(self, checked: bool) -> None:
        if checked and self.subscript_chk.isChecked():
            with QSignalBlocker(self.subscript_chk):
                self.subscript_chk.setChecked(False)
        self._update_font_preview()

    def _on_subscript_toggled(self, checked: bool) -> None:
        if checked and self.superscript_chk.isChecked():
            with QSignalBlocker(self.superscript_chk):
                self.superscript_chk.setChecked(False)
        self._update_font_preview()

    def _update_font_preview(self) -> None:
        fam = self.font_name_combo.currentText().strip() or "Calibri"
        f = QFont(fam, min(20, max(8, self.font_size_spin.value())))
        f.setBold(self.bold_chk.isChecked())
        f.setItalic(self.italic_chk.isChecked())
        f.setStrikeOut(self.strikethrough_chk.isChecked())
        f.setUnderline(str(self.underline_combo.currentData() or "none") != "none")
        self.font_preview_label.setFont(f)
        rgb = self._font_color_rgb
        bg_css = "background: transparent;"
        if rgb is not None:
            luma = 0.299 * ((rgb >> 16) & 0xFF) + 0.587 * ((rgb >> 8) & 0xFF) + 0.114 * (rgb & 0xFF)
            if luma > 205:
                bg_css = "background-color: #2B2B2B; border-radius: 3px; padding: 2px 8px;"
        self.font_preview_label.setStyleSheet(
            f"color: {_rgb_to_hex(rgb)}; {bg_css}"
        )
        sample = html.escape("AaBbCcYyZz 123")
        if self.superscript_chk.isChecked():
            self.font_preview_label.setText(f"<span>x<sup>{sample}</sup></span>")
        elif self.subscript_chk.isChecked():
            self.font_preview_label.setText(f"<span>x<sub>{sample}</sub></span>")
        else:
            self.font_preview_label.setText("AaBbCcYyZz 123")

    def _sync_fill_pattern_controls(self) -> None:
        pat = str(self.fill_pattern_combo.currentData() or "none")
        is_lin = pat == "linear_gradient"
        is_grad = pat in ("linear_gradient", "rectangular_gradient")
        self.gradient_dir_lbl.setVisible(is_lin)
        self.gradient_dir_combo.setVisible(is_lin)
        self.fill_bg_lbl.setText("Color 2:" if is_grad else "Pattern Background:")

    def _on_fill_pattern_changed(self) -> None:
        pat = str(self.fill_pattern_combo.currentData() or "none")
        if pat in ("linear_gradient", "rectangular_gradient"):
            if self._fill_fg_rgb is None:
                self._fill_fg_rgb = 0xFFFFFF
            if self._fill_bg_rgb is None:
                self._fill_bg_rgb = 0xD9E1F2
        self._sync_fill_pattern_controls()
        self._update_fill_preview()

    def _on_gradient_dir_changed(self) -> None:
        deg = self.gradient_dir_combo.currentData()
        if isinstance(deg, int):
            self._fill_grad_degree = deg % 360
        self._update_fill_preview()

    def _open_fill_effects_dialog(self) -> None:
        pat = str(self.fill_pattern_combo.currentData() or "none")
        fg = self._fill_fg_rgb if self._fill_fg_rgb is not None else 0xFFFFFF
        bg = self._fill_bg_rgb if self._fill_bg_rgb is not None else 0x107C41
        dlg = _FillEffectsDialog(
            fg_rgb=fg,
            bg_rgb=bg,
            pattern=pat,
            degree=self._fill_grad_degree,
            parent=self,
        )
        if dlg.exec() == QDialog.DialogCode.Accepted:
            res = dlg.result_fill()
            self._fill_fg_rgb = res["fg_rgb"]
            self._fill_bg_rgb = res["bg_rgb"]
            self._fill_grad_degree = int(res.get("gradient_degree", 0) or 0) % 360
            with QSignalBlocker(self.fill_pattern_combo):
                idx = self.fill_pattern_combo.findData(res["pattern"])
                if idx >= 0:
                    self.fill_pattern_combo.setCurrentIndex(idx)
            with QSignalBlocker(self.gradient_dir_combo):
                didx = self.gradient_dir_combo.findData(self._fill_grad_degree)
                if didx >= 0:
                    self.gradient_dir_combo.setCurrentIndex(didx)
            self._sync_fill_pattern_controls()
            self._update_fill_preview()

    def set_fill_color(self, rgb: int | None) -> None:
        if rgb is None:
            self._fill_fg_rgb = None
            self._fill_bg_rgb = None
            self._fill_grad_degree = 0
            with QSignalBlocker(self.fill_pattern_combo):
                idx = self.fill_pattern_combo.findData("none")
                if idx >= 0:
                    self.fill_pattern_combo.setCurrentIndex(idx)
        else:
            self._fill_fg_rgb = int(rgb) & 0xFFFFFF
            if str(self.fill_pattern_combo.currentData() or "none") == "none":
                with QSignalBlocker(self.fill_pattern_combo):
                    idx = self.fill_pattern_combo.findData("solid")
                    if idx >= 0:
                        self.fill_pattern_combo.setCurrentIndex(idx)
        self._sync_fill_pattern_controls()
        self._update_fill_preview()

    def _pick_fill_color(self) -> None:
        initial = QColor(_rgb_to_hex(self._fill_fg_rgb or 0xFFFFFF))
        chosen = QColorDialog.getColor(initial, self, "Fill Color")
        if chosen.isValid():
            self.set_fill_color(chosen.rgb() & 0xFFFFFF)

    def _pick_fill_bg_color(self) -> None:
        initial = QColor(_rgb_to_hex(self._fill_bg_rgb or 0xFFFFFF))
        chosen = QColorDialog.getColor(initial, self, "Pattern Background Color")
        if chosen.isValid():
            self._fill_bg_rgb = chosen.rgb() & 0xFFFFFF
            self._update_fill_preview()

    def _update_fill_preview(self) -> None:
        pat = str(self.fill_pattern_combo.currentData() or "none")
        self.fill_preview_frame.set_fill_spec(
            {
                "pattern": pat,
                "fg_rgb": self._fill_fg_rgb,
                "bg_rgb": self._fill_bg_rgb,
                "gradient_degree": self._fill_grad_degree,
            }
        )
        if self._fill_bg_rgb is None:
            self.fill_bg_btn.setText("Automatic")
        else:
            self.fill_bg_btn.setText(_rgb_to_hex(self._fill_bg_rgb))

    def set_border_color(self, rgb: int | None) -> None:
        self._border_color_rgb = None if rgb is None else (int(rgb) & 0xFFFFFF)
        hex_c = _rgb_to_hex(self._border_color_rgb)
        self.border_color_btn.setText(f"Color: {hex_c}")

    def _pick_border_color(self) -> None:
        initial = QColor(_rgb_to_hex(self._border_color_rgb))
        chosen = QColorDialog.getColor(initial, self, "Border Color")
        if chosen.isValid():
            self.set_border_color(chosen.rgb() & 0xFFFFFF)

    def _current_border_pen(self) -> dict[str, Any]:
        item = self.border_style_list.currentItem()
        ls = str(item.data(Qt.ItemDataRole.UserRole)) if item is not None else "continuous"
        if ls == "none":
            ls = "continuous"
            with QSignalBlocker(self.border_style_list):
                self.border_style_list.setCurrentRow(1)
        w = str(self.border_weight_combo.currentData() or "thin")
        return {"line_style": ls, "weight": w, "color_rgb": self._border_color_rgb}

    def _sync_edge_buttons(self) -> None:
        for key, btn in self._edge_buttons.items():
            with QSignalBlocker(btn):
                btn.setChecked(self._edges[key].get("line_style", "none") != "none")

    def _apply_border_none(self) -> None:
        for key in self._edges:
            self._edges[key] = {"line_style": "none", "weight": "thin", "color_rgb": None}
            self._touched_edges.add(key)
        self._sync_edge_buttons()

    def _apply_border_outline(self) -> None:
        pen = self._current_border_pen()
        for key in ("left", "right", "top", "bottom"):
            self._edges[key] = dict(pen)
            self._touched_edges.add(key)
        self._sync_edge_buttons()

    def _apply_border_inside(self) -> None:
        pen = self._current_border_pen()
        for key in ("inside_h", "inside_v"):
            self._edges[key] = dict(pen)
            self._touched_edges.add(key)
        self._sync_edge_buttons()

    def _on_edge_toggled(self, key: str, checked: bool) -> None:
        self._touched_edges.add(key)
        if checked:
            self._edges[key] = self._current_border_pen()
        else:
            self._edges[key] = {"line_style": "none", "weight": "thin", "color_rgb": None}
        self._sync_edge_buttons()

    # ---- Patch construction & application ----

    def build_style_patch(self) -> dict[str, Any]:
        """Build a minimal partial ``StylePatch`` dict from modified fields."""
        patch: dict[str, Any] = {}

        init_fmt = self._initial_style.get("num_format", "General")
        cur_fmt = self.custom_format_edit.text().strip() or "General"
        if cur_fmt != init_fmt:
            patch["num_format"] = cur_fmt

        init_font = self._initial_style["font"]
        font_patch: dict[str, Any] = {}
        cur_fam = self.font_name_combo.currentText().strip() or "Calibri"
        if cur_fam != init_font.get("name"):
            font_patch["name"] = cur_fam
        cur_size = float(self.font_size_spin.value())
        if abs(cur_size - float(init_font.get("size", 11.0))) > 1e-6:
            font_patch["size"] = cur_size
        if self.bold_chk.isChecked() != bool(init_font.get("bold", False)):
            font_patch["bold"] = self.bold_chk.isChecked()
        if self.italic_chk.isChecked() != bool(init_font.get("italic", False)):
            font_patch["italic"] = self.italic_chk.isChecked()
        if self.strikethrough_chk.isChecked() != bool(init_font.get("strikethrough", False)):
            font_patch["strikethrough"] = self.strikethrough_chk.isChecked()
        cur_va = (
            "superscript"
            if self.superscript_chk.isChecked()
            else ("subscript" if self.subscript_chk.isChecked() else "none")
        )
        if cur_va != str(init_font.get("vert_align", "none") or "none").lower():
            font_patch["vert_align"] = cur_va
        cur_ul = str(self.underline_combo.currentData() or "none")
        if cur_ul != init_font.get("underline", "none"):
            font_patch["underline"] = cur_ul
        if self._font_color_rgb != init_font.get("color_rgb"):
            font_patch["color_rgb"] = self._font_color_rgb
        if font_patch:
            patch["font"] = font_patch

        init_fill = self._initial_style["fill"]
        cur_pat = str(self.fill_pattern_combo.currentData() or "none")
        cur_deg = self._fill_grad_degree if cur_pat == "linear_gradient" else 0
        if (
            cur_pat != init_fill.get("pattern", "none")
            or self._fill_fg_rgb != init_fill.get("fg_rgb")
            or self._fill_bg_rgb != init_fill.get("bg_rgb")
            or cur_deg != int(init_fill.get("gradient_degree", 0) or 0)
        ):
            patch["fill"] = {
                "pattern": cur_pat,
                "fg_rgb": self._fill_fg_rgb,
                "bg_rgb": self._fill_bg_rgb,
                "gradient_degree": cur_deg,
            }

        init_align = self._initial_style["alignment"]
        align_patch: dict[str, Any] = {}
        cur_h = str(self.h_align_combo.currentData() or "general")
        if cur_h != init_align.get("horizontal", "general"):
            align_patch["horizontal"] = cur_h
        cur_v = str(self.v_align_combo.currentData() or "bottom")
        if cur_v != init_align.get("vertical", "bottom"):
            align_patch["vertical"] = cur_v
        if self.indent_spin.value() != int(init_align.get("indent", 0)):
            align_patch["indent"] = int(self.indent_spin.value())
        if self.wrap_text_chk.isChecked() != bool(init_align.get("wrap_text", False)):
            align_patch["wrap_text"] = self.wrap_text_chk.isChecked()
        if self.shrink_chk.isChecked() != bool(init_align.get("shrink_to_fit", False)):
            align_patch["shrink_to_fit"] = self.shrink_chk.isChecked()
        cur_rot = 255 if self.vertical_text_chk.isChecked() else int(self.rotation_spin.value())
        if cur_rot != int(init_align.get("text_rotation", 0)):
            align_patch["text_rotation"] = cur_rot
        if align_patch:
            patch["alignment"] = align_patch

        borders_patch: dict[str, Any] = {}
        for key in ("left", "right", "top", "bottom", "diagonal_down", "diagonal_up"):
            if key in self._touched_edges or self._edges[key] != self._initial_edges[key]:
                borders_patch[key] = dict(self._edges[key])
        if borders_patch:
            patch["borders"] = borders_patch

        cur_locked = self.locked_chk.isChecked()
        cur_hidden = self.hidden_chk.isChecked()
        if (
            cur_locked != bool(self._initial_protection.get("locked", True))
            or cur_hidden != bool(self._initial_protection.get("hidden", False))
        ):
            patch["protection"] = {"locked": cur_locked, "hidden": cur_hidden}

        return patch

    def apply_to_bridge(self) -> bool:
        """Apply style changes (and merge/unmerge if toggled) atomically via ``WorkbookBridge``."""
        pat = self.custom_format_edit.text().strip() or "General"
        try:
            self._bridge.format_preview(self._sample_value, pat)
        except ValueError as exc:
            self.format_error_label.setText(str(exc))
            self.status_label.setText(str(exc))
            return False

        patch = self.build_style_patch()
        ranges = self._initial_ranges or [
            (
                self._initial_cell[0],
                self._initial_cell[1],
                self._initial_cell[0],
                self._initial_cell[1],
            )
        ]

        base_patch = dict(patch)
        borders_patch = base_patch.pop("borders", {})
        inside_h_changed = (
            "inside_h" in self._touched_edges
            or self._edges["inside_h"] != self._initial_edges["inside_h"]
        )
        inside_v_changed = (
            "inside_v" in self._touched_edges
            or self._edges["inside_v"] != self._initial_edges["inside_v"]
        )
        inside_h = self._edges["inside_h"]
        inside_v = self._edges["inside_v"]

        with self._bridge.undo_group("Format Cells"):
            if base_patch:
                self._bridge.apply_style_ranges(ranges, base_patch)

            if borders_patch or inside_h_changed or inside_v_changed:
                for r0, c0, r1, c1 in ranges:
                    if r0 == r1 and c0 == c1:
                        if borders_patch:
                            self._bridge.apply_style_range(
                                r0, c0, r1, c1, {"borders": borders_patch}
                            )
                        continue

                    is_full_col = r0 == 0 and r1 == MAX_ROWS - 1
                    is_full_row = c0 == 0 and c1 == MAX_COLS - 1
                    use_full_h = (
                        inside_h_changed
                        and r1 > r0
                        and (is_full_col or (is_full_row and (r1 - r0 + 1) > 128))
                    )
                    use_full_v = (
                        inside_v_changed
                        and c1 > c0
                        and (is_full_row or (is_full_col and (c1 - c0 + 1) > 128))
                    )

                    outer_edges: dict[str, dict[str, Any]] = {}
                    if "top" in borders_patch:
                        outer_edges["top"] = borders_patch["top"]
                    elif use_full_h:
                        outer_edges["top"] = self._bridge.get_cell_style(r0, c0)["borders"]["top"]

                    if "bottom" in borders_patch:
                        outer_edges["bottom"] = borders_patch["bottom"]
                    elif use_full_h:
                        outer_edges["bottom"] = self._bridge.get_cell_style(r1, c0)["borders"]["bottom"]

                    if "left" in borders_patch:
                        outer_edges["left"] = borders_patch["left"]
                    elif use_full_v:
                        outer_edges["left"] = self._bridge.get_cell_style(r0, c0)["borders"]["left"]

                    if "right" in borders_patch:
                        outer_edges["right"] = borders_patch["right"]
                    elif use_full_v:
                        outer_edges["right"] = self._bridge.get_cell_style(r0, c1)["borders"]["right"]

                    diag_patch = {
                        k: v
                        for k, v in borders_patch.items()
                        if k in ("diagonal_down", "diagonal_up")
                    }
                    if diag_patch:
                        self._bridge.apply_style_range(
                            r0, c0, r1, c1, {"borders": diag_patch}
                        )

                    full_inside_borders: dict[str, Any] = {}
                    if use_full_h:
                        full_inside_borders["top"] = inside_h
                        full_inside_borders["bottom"] = inside_h
                    if use_full_v:
                        full_inside_borders["left"] = inside_v
                        full_inside_borders["right"] = inside_v
                    if full_inside_borders:
                        self._bridge.apply_style_range(
                            r0, c0, r1, c1, {"borders": full_inside_borders}
                        )

                    if inside_h_changed and r1 > r0 and not use_full_h:
                        self._bridge.apply_style_range(
                            r0, c0, r1 - 1, c1, {"borders": {"bottom": inside_h}}
                        )
                        self._bridge.apply_style_range(
                            r0 + 1, c0, r1, c1, {"borders": {"top": inside_h}}
                        )

                    if inside_v_changed and c1 > c0 and not use_full_v:
                        self._bridge.apply_style_range(
                            r0, c0, r1, c1 - 1, {"borders": {"right": inside_v}}
                        )
                        self._bridge.apply_style_range(
                            r0, c0 + 1, r1, c1, {"borders": {"left": inside_v}}
                        )

                    for side, sub_rng in (
                        ("top", (r0, c0, r0, c1)),
                        ("bottom", (r1, c0, r1, c1)),
                        ("left", (r0, c0, r1, c0)),
                        ("right", (r0, c1, r1, c1)),
                    ):
                        if side in outer_edges:
                            sr0, sc0, sr1, sc1 = sub_rng
                            if (
                                side in ("left", "right")
                                and use_full_v
                                and not is_full_col
                                and (sr1 - sr0 + 1) > 1_000_000
                            ):
                                chunk = 500_000
                                cur = sr0
                                while cur <= sr1:
                                    end_r = min(sr1, cur + chunk - 1)
                                    self._bridge.apply_style_range(
                                        cur, sc0, end_r, sc1, {"borders": {side: outer_edges[side]}}
                                    )
                                    cur = end_r + 1
                            else:
                                self._bridge.apply_style_range(
                                    sr0, sc0, sr1, sc1, {"borders": {side: outer_edges[side]}}
                                )

            merge_checked = self.merge_cells_chk.isChecked()
            if merge_checked != self._initial_merged:
                r0, c0, r1, c1 = ranges[-1]
                if merge_checked:
                    self._bridge.merge_cells(r0, c0, r1, c1)
                else:
                    self._bridge.unmerge_cells(r0, c0, r1, c1)

        self.style_applied.emit()
        return True

    def _on_ok_clicked(self) -> None:
        self.status_label.clear()
        try:
            ok = self.apply_to_bridge()
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return
        if ok:
            self.accept()
