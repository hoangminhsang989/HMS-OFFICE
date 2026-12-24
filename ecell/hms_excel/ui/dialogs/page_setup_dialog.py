"""Excel-compatible 4-tab Page Setup dialog (Page, Margins, Header/Footer, Sheet)."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import MAX_COLS, MAX_ROWS, parse_header_footer_sections_py

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.ui.theme import EXCEL_GREEN, UI_FONT_FAMILY, UI_FONT_PT


def parse_hf_three_sections(raw: str) -> tuple[str, str, str]:
    """Split an Excel header/footer string into ``(left, center, right)`` sections via Rust parser."""
    return tuple(parse_header_footer_sections_py(raw))


def compose_hf_three_sections(left: str, center: str, right: str) -> str:
    """Compose non-empty ``&L`` / ``&C`` / ``&R`` sections back into OOXML format."""
    parts: list[str] = []
    if left:
        parts.append(f"&L{left}")
    if center:
        parts.append(f"&C{center}")
    if right:
        parts.append(f"&R{right}")
    return "".join(parts)


class PageSetupDialog(QDialog):
    """Four-tab Page Setup dialog aligned with Excel ``PageSetup``."""

    print_preview_requested = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        sheet: str | None = None,
        parent: QWidget | None = None,
        show_preview_btn: bool = True,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._sheet = sheet or bridge.active_sheet()
        self.setWindowTitle(f"Page Setup - {self._sheet}")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(560, 500)

        root = QVBoxLayout(self)
        root.setSpacing(8)
        self.tabs = QTabWidget(self)
        root.addWidget(self.tabs, 1)

        self._build_page_tab()
        self._build_margins_tab()
        self._build_header_footer_tab()
        self._build_sheet_tab()

        btn_row = QHBoxLayout()
        self.preview_btn = QPushButton("Print Preview...", self)
        self.preview_btn.setVisible(bool(show_preview_btn))
        self.preview_btn.clicked.connect(self._on_preview_clicked)
        btn_row.addWidget(self.preview_btn)
        btn_row.addStretch(1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        ok_btn = buttons.button(QDialogButtonBox.StandardButton.Ok)
        if ok_btn is not None:
            ok_btn.setStyleSheet(f"background-color: {EXCEL_GREEN}; color: white; font-weight: 600;")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        btn_row.addWidget(buttons)
        root.addLayout(btn_row)

        self._load_from_bridge()

    def _build_page_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QFormLayout(tab)
        lay.setSpacing(10)

        self.orientation_combo = QComboBox(tab)
        self.orientation_combo.addItem("Portrait", "portrait")
        self.orientation_combo.addItem("Landscape", "landscape")
        lay.addRow("Orientation:", self.orientation_combo)

        self.paper_size_combo = QComboBox(tab)
        for pinfo in self._bridge.list_paper_sizes():
            self.paper_size_combo.addItem(
                f"{pinfo['display_name']} ({pinfo['width_in']:.2f}\" × {pinfo['height_in']:.2f}\")",
                pinfo["name"],
            )
        lay.addRow("Paper Size:", self.paper_size_combo)

        scale_box = QGroupBox("Scaling", tab)
        sb_lay = QGridLayout(scale_box)
        self.adjust_scale_radio = QRadioButton("Adjust to:", scale_box)
        self.scale_spin = QSpinBox(scale_box)
        self.scale_spin.setRange(10, 400)
        self.scale_spin.setSuffix("% normal size")
        self.fit_to_radio = QRadioButton("Fit to:", scale_box)
        self.fit_width_spin = QSpinBox(scale_box)
        self.fit_width_spin.setRange(0, 999)
        self.fit_width_spin.setSpecialValueText("Auto")
        self.fit_height_spin = QSpinBox(scale_box)
        self.fit_height_spin.setRange(0, 999)
        self.fit_height_spin.setSpecialValueText("Auto")

        sb_lay.addWidget(self.adjust_scale_radio, 0, 0)
        sb_lay.addWidget(self.scale_spin, 0, 1, 1, 3)
        sb_lay.addWidget(self.fit_to_radio, 1, 0)
        sb_lay.addWidget(self.fit_width_spin, 1, 1)
        sb_lay.addWidget(QLabel("page(s) wide by", scale_box), 1, 2)
        sb_lay.addWidget(self.fit_height_spin, 1, 3)
        sb_lay.addWidget(QLabel("tall", scale_box), 1, 4)
        lay.addRow(scale_box)

        self.first_page_edit = QLineEdit(tab)
        self.first_page_edit.setPlaceholderText("Auto")
        lay.addRow("First Page Number:", self.first_page_edit)

        self.dpi_combo = QComboBox(tab)
        self.dpi_combo.addItem("Default (Printer / 150 dpi PDF)", None)
        for dpi_val in (300, 600, 1200):
            self.dpi_combo.addItem(f"{dpi_val} dpi", dpi_val)
        lay.addRow("Print Quality:", self.dpi_combo)

        self.tabs.addTab(tab, "Page")

    def _build_margins_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)
        form = QFormLayout()

        def _spin(default: float) -> QDoubleSpinBox:
            sp = QDoubleSpinBox(tab)
            sp.setRange(0.0, 20.0)
            sp.setSingleStep(0.05)
            sp.setDecimals(2)
            sp.setSuffix(" in")
            sp.setValue(default)
            return sp

        self.margin_top_spin = _spin(0.75)
        self.margin_bottom_spin = _spin(0.75)
        self.margin_left_spin = _spin(0.70)
        self.margin_right_spin = _spin(0.70)
        self.margin_header_spin = _spin(0.30)
        self.margin_footer_spin = _spin(0.30)

        form.addRow("Top:", self.margin_top_spin)
        form.addRow("Bottom:", self.margin_bottom_spin)
        form.addRow("Left:", self.margin_left_spin)
        form.addRow("Right:", self.margin_right_spin)
        form.addRow("Header:", self.margin_header_spin)
        form.addRow("Footer:", self.margin_footer_spin)
        lay.addLayout(form)

        center_box = QGroupBox("Center on Page", tab)
        cb_lay = QHBoxLayout(center_box)
        self.center_h_chk = QCheckBox("Horizontally", center_box)
        self.center_v_chk = QCheckBox("Vertically", center_box)
        cb_lay.addWidget(self.center_h_chk)
        cb_lay.addWidget(self.center_v_chk)
        cb_lay.addStretch(1)
        lay.addWidget(center_box)
        lay.addStretch(1)
        self.tabs.addTab(tab, "Margins")

    _HF_PRESETS: tuple[tuple[str, str], ...] = (
        ("(Custom / Keep Current)", "__keep__"),
        ("(none)", ""),
        ("Page 1", "&CPage &P"),
        ("Page 1 of ?", "&CPage &P of &N"),
        ("Sheet Name", "&C&A"),
        ("File Name", "&C&F"),
        ("Confidential | Date | Page", "&LConfidential&C&D&RPage &P"),
    )

    def _build_header_footer_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)
        lay.setSpacing(6)

        presets_row = QHBoxLayout()
        presets_row.addWidget(QLabel("Header Preset:", tab))
        self.header_preset_combo = QComboBox(tab)
        for lbl, tok in self._HF_PRESETS:
            self.header_preset_combo.addItem(lbl, tok)
        self.header_preset_combo.currentIndexChanged.connect(
            lambda _i: self._apply_hf_preset(is_footer=False)
        )
        presets_row.addWidget(self.header_preset_combo, 1)
        presets_row.addWidget(QLabel("Footer Preset:", tab))
        self.footer_preset_combo = QComboBox(tab)
        for lbl, tok in self._HF_PRESETS:
            self.footer_preset_combo.addItem(lbl, tok)
        self.footer_preset_combo.currentIndexChanged.connect(
            lambda _i: self._apply_hf_preset(is_footer=True)
        )
        presets_row.addWidget(self.footer_preset_combo, 1)
        lay.addLayout(presets_row)

        tok_row = QHBoxLayout()
        tok_row.addWidget(QLabel("Insert Token:", tab))
        self._last_hf_edit: QLineEdit | None = None
        for lbl, tok in (
            ("Page (&P)", "&P"),
            ("Pages (&N)", "&N"),
            ("Date (&D)", "&D"),
            ("Time (&T)", "&T"),
            ("Sheet (&A)", "&A"),
            ("File (&F)", "&F"),
            ("Path (&Z)", "&Z"),
        ):
            btn = QPushButton(lbl, tab)
            btn.clicked.connect(lambda _=False, t=tok: self._insert_hf_token(t))
            tok_row.addWidget(btn)
        tok_row.addStretch(1)
        lay.addLayout(tok_row)

        def _make_edit(box_parent: QWidget) -> QLineEdit:
            ed = QLineEdit(box_parent)
            ed.selectionChanged.connect(lambda e=ed: setattr(self, "_last_hf_edit", e))
            ed.textEdited.connect(lambda _t, e=ed: setattr(self, "_last_hf_edit", e))
            return ed

        def _build_scope_page(
            prefix: str, title_prefix: str
        ) -> tuple[QWidget, tuple[QLineEdit, QLineEdit, QLineEdit, QLineEdit, QLineEdit, QLineEdit]]:
            pg = QWidget(self.hf_scope_tabs)
            pg_lay = QVBoxLayout(pg)
            pg_lay.setContentsMargins(6, 6, 6, 6)
            pg_lay.setSpacing(6)
            hdr_box = QGroupBox(f"{title_prefix} Header", pg)
            hl = QFormLayout(hdr_box)
            hl_e, hc_e, hr_e = _make_edit(hdr_box), _make_edit(hdr_box), _make_edit(hdr_box)
            hl.addRow("Left (&L):", hl_e)
            hl.addRow("Center (&C):", hc_e)
            hl.addRow("Right (&R):", hr_e)
            pg_lay.addWidget(hdr_box)

            ftr_box = QGroupBox(f"{title_prefix} Footer", pg)
            fl = QFormLayout(ftr_box)
            fl_e, fc_e, fr_e = _make_edit(ftr_box), _make_edit(ftr_box), _make_edit(ftr_box)
            fl.addRow("Left (&L):", fl_e)
            fl.addRow("Center (&C):", fc_e)
            fl.addRow("Right (&R):", fr_e)
            pg_lay.addWidget(ftr_box)
            return pg, (hl_e, hc_e, hr_e, fl_e, fc_e, fr_e)

        self.hf_scope_tabs = QTabWidget(tab)
        odd_pg, odd_edits = _build_scope_page("odd", "Odd / Default")
        (
            self.odd_header_left_edit,
            self.odd_header_center_edit,
            self.odd_header_right_edit,
            self.odd_footer_left_edit,
            self.odd_footer_center_edit,
            self.odd_footer_right_edit,
        ) = odd_edits
        even_pg, even_edits = _build_scope_page("even", "Even Pages")
        (
            self.even_header_left_edit,
            self.even_header_center_edit,
            self.even_header_right_edit,
            self.even_footer_left_edit,
            self.even_footer_center_edit,
            self.even_footer_right_edit,
        ) = even_edits
        first_pg, first_edits = _build_scope_page("first", "First Page")
        (
            self.first_header_left_edit,
            self.first_header_center_edit,
            self.first_header_right_edit,
            self.first_footer_left_edit,
            self.first_footer_center_edit,
            self.first_footer_right_edit,
        ) = first_edits
        self.hf_scope_tabs.addTab(odd_pg, "Odd / Default Pages")
        self.hf_scope_tabs.addTab(even_pg, "Even Pages")
        self.hf_scope_tabs.addTab(first_pg, "First Page")
        lay.addWidget(self.hf_scope_tabs, 1)

        opts_row = QHBoxLayout()
        self.different_odd_even_chk = QCheckBox("Different odd and even pages", tab)
        self.different_first_chk = QCheckBox("Different first page", tab)
        self.different_odd_even_chk.toggled.connect(self._sync_hf_scope_tabs)
        self.different_first_chk.toggled.connect(self._sync_hf_scope_tabs)
        opts_row.addWidget(self.different_odd_even_chk)
        opts_row.addWidget(self.different_first_chk)
        opts_row.addStretch(1)
        lay.addLayout(opts_row)

        opts_row2 = QHBoxLayout()
        self.scale_with_doc_chk = QCheckBox("Scale with document", tab)
        self.scale_with_doc_chk.setChecked(True)
        self.align_with_margins_chk = QCheckBox("Align with page margins", tab)
        self.align_with_margins_chk.setChecked(True)
        opts_row2.addWidget(self.scale_with_doc_chk)
        opts_row2.addWidget(self.align_with_margins_chk)
        opts_row2.addStretch(1)
        lay.addLayout(opts_row2)

        self.tabs.addTab(tab, "Header/Footer")

    def _sync_hf_scope_tabs(self) -> None:
        self.hf_scope_tabs.setTabEnabled(1, bool(self.different_odd_even_chk.isChecked()))
        self.hf_scope_tabs.setTabEnabled(2, bool(self.different_first_chk.isChecked()))

    def _apply_hf_preset(self, *, is_footer: bool) -> None:
        combo = self.footer_preset_combo if is_footer else self.header_preset_combo
        raw = combo.currentData()
        if not isinstance(raw, str) or raw == "__keep__":
            return
        l_t, c_t, r_t = parse_hf_three_sections(raw) if raw else ("", "", "")
        cur_tab = self.hf_scope_tabs.currentIndex()
        if cur_tab == 1 and self.different_odd_even_chk.isChecked():
            edits = (
                (self.even_footer_left_edit, self.even_footer_center_edit, self.even_footer_right_edit)
                if is_footer
                else (self.even_header_left_edit, self.even_header_center_edit, self.even_header_right_edit)
            )
        elif cur_tab == 2 and self.different_first_chk.isChecked():
            edits = (
                (self.first_footer_left_edit, self.first_footer_center_edit, self.first_footer_right_edit)
                if is_footer
                else (self.first_header_left_edit, self.first_header_center_edit, self.first_header_right_edit)
            )
        else:
            edits = (
                (self.odd_footer_left_edit, self.odd_footer_center_edit, self.odd_footer_right_edit)
                if is_footer
                else (self.odd_header_left_edit, self.odd_header_center_edit, self.odd_header_right_edit)
            )
        edits[0].setText(l_t)
        edits[1].setText(c_t)
        edits[2].setText(r_t)

    def _insert_hf_token(self, token: str) -> None:
        target = self._last_hf_edit or self.odd_header_center_edit
        target.insert(token)
        target.setFocus()

    def _build_sheet_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QFormLayout(tab)
        lay.setSpacing(8)

        self.print_area_edit = QLineEdit(tab)
        self.print_area_edit.setPlaceholderText("e.g. A1:F40 (blank = entire used area)")
        lay.addRow("Print Area:", self.print_area_edit)

        self.print_rows_edit = QLineEdit(tab)
        self.print_rows_edit.setPlaceholderText("e.g. $1:$2")
        lay.addRow("Rows to repeat at top:", self.print_rows_edit)

        self.print_cols_edit = QLineEdit(tab)
        self.print_cols_edit.setPlaceholderText("e.g. $A:$B")
        lay.addRow("Columns to repeat at left:", self.print_cols_edit)

        self.print_gridlines_chk = QCheckBox("Gridlines", tab)
        self.print_headings_chk = QCheckBox("Row and column headings", tab)
        self.bw_chk = QCheckBox("Black and white", tab)
        self.draft_chk = QCheckBox("Draft quality", tab)
        lay.addRow("Print:", self.print_gridlines_chk)
        lay.addRow("", self.print_headings_chk)
        lay.addRow("", self.bw_chk)
        lay.addRow("", self.draft_chk)

        self.order_combo = QComboBox(tab)
        self.order_combo.addItem("Down, then over", "down_then_over")
        self.order_combo.addItem("Over, then down", "over_then_down")
        lay.addRow("Page Order:", self.order_combo)

        self.comments_combo = QComboBox(tab)
        self.comments_combo.addItem("(None)", "none")
        self.comments_combo.addItem("At end of sheet", "at_end")
        self.comments_combo.addItem("As displayed on sheet", "in_place")
        lay.addRow("Comments & Notes:", self.comments_combo)

        self.errors_combo = QComboBox(tab)
        self.errors_combo.addItem("displayed", "displayed")
        self.errors_combo.addItem("<blank>", "blank")
        self.errors_combo.addItem("--", "dash")
        self.errors_combo.addItem("#N/A", "na")
        lay.addRow("Cell errors as:", self.errors_combo)

        self.tabs.addTab(tab, "Sheet")

    def _load_from_bridge(self) -> None:
        ps = self._bridge.get_page_setup(self._sheet)
        idx = self.orientation_combo.findData(ps.get("orientation", "portrait"))
        if idx >= 0:
            self.orientation_combo.setCurrentIndex(idx)
        idx = self.paper_size_combo.findData(ps.get("paper_size", "letter"))
        if idx >= 0:
            self.paper_size_combo.setCurrentIndex(idx)

        self.scale_spin.setValue(int(ps.get("scale", 100)))
        self.fit_width_spin.setValue(int(ps.get("fit_to_width", 1)))
        self.fit_height_spin.setValue(int(ps.get("fit_to_height", 1)))
        if ps.get("fit_to_page", False):
            self.fit_to_radio.setChecked(True)
        else:
            self.adjust_scale_radio.setChecked(True)
        fpn = ps.get("first_page_number")
        self.first_page_edit.setText("" if fpn is None else str(fpn))
        hdpi = ps.get("horizontal_dpi")
        dpi_idx = self.dpi_combo.findData(int(hdpi) if hdpi is not None else None)
        self.dpi_combo.setCurrentIndex(dpi_idx if dpi_idx >= 0 else 0)

        m = ps.get("margins", {})
        self.margin_top_spin.setValue(float(m.get("top", 0.75)))
        self.margin_bottom_spin.setValue(float(m.get("bottom", 0.75)))
        self.margin_left_spin.setValue(float(m.get("left", 0.70)))
        self.margin_right_spin.setValue(float(m.get("right", 0.70)))
        self.margin_header_spin.setValue(float(m.get("header", 0.30)))
        self.margin_footer_spin.setValue(float(m.get("footer", 0.30)))

        o = ps.get("options", {})
        self.center_h_chk.setChecked(bool(o.get("horizontal_centered", False)))
        self.center_v_chk.setChecked(bool(o.get("vertical_centered", False)))
        self.print_gridlines_chk.setChecked(bool(o.get("gridlines", False)))
        self.print_headings_chk.setChecked(bool(o.get("headings", False)))

        hf = ps.get("header_footer", {})
        hl, hc, hr = parse_hf_three_sections(str(hf.get("odd_header", "")))
        fl, fc, fr = parse_hf_three_sections(str(hf.get("odd_footer", "")))
        self.odd_header_left_edit.setText(hl)
        self.odd_header_center_edit.setText(hc)
        self.odd_header_right_edit.setText(hr)
        self.odd_footer_left_edit.setText(fl)
        self.odd_footer_center_edit.setText(fc)
        self.odd_footer_right_edit.setText(fr)

        ehl, ehc, ehr = parse_hf_three_sections(str(hf.get("even_header", "")))
        efl, efc, efr = parse_hf_three_sections(str(hf.get("even_footer", "")))
        self.even_header_left_edit.setText(ehl)
        self.even_header_center_edit.setText(ehc)
        self.even_header_right_edit.setText(ehr)
        self.even_footer_left_edit.setText(efl)
        self.even_footer_center_edit.setText(efc)
        self.even_footer_right_edit.setText(efr)

        fhl, fhc, fhr = parse_hf_three_sections(str(hf.get("first_header", "")))
        ffl, ffc, ffr = parse_hf_three_sections(str(hf.get("first_footer", "")))
        self.first_header_left_edit.setText(fhl)
        self.first_header_center_edit.setText(fhc)
        self.first_header_right_edit.setText(fhr)
        self.first_footer_left_edit.setText(ffl)
        self.first_footer_center_edit.setText(ffc)
        self.first_footer_right_edit.setText(ffr)

        self.different_odd_even_chk.setChecked(bool(hf.get("different_odd_even", False)))
        self.different_first_chk.setChecked(bool(hf.get("different_first", False)))
        self.scale_with_doc_chk.setChecked(bool(hf.get("scale_with_doc", True)))
        self.align_with_margins_chk.setChecked(bool(hf.get("align_with_margins", True)))
        self._sync_hf_scope_tabs()

        self.bw_chk.setChecked(bool(ps.get("black_and_white", False)))
        self.draft_chk.setChecked(bool(ps.get("draft", False)))
        idx = self.order_combo.findData(ps.get("page_order", "down_then_over"))
        if idx >= 0:
            self.order_combo.setCurrentIndex(idx)
        idx = self.comments_combo.findData(ps.get("print_comments", "none"))
        if idx >= 0:
            self.comments_combo.setCurrentIndex(idx)
        idx = self.errors_combo.findData(ps.get("print_errors", "displayed"))
        if idx >= 0:
            self.errors_combo.setCurrentIndex(idx)

        pa = self._bridge.get_print_area(self._sheet)
        if pa:
            self.print_area_edit.setText(
                ", ".join(f"{coord_to_a1(r0, c0)}:{coord_to_a1(r1, c1)}" for r0, c0, r1, c1 in pa)
            )
        pt = self._bridge.get_print_titles(self._sheet)
        if pt.get("row_range") is not None:
            rr = pt["row_range"]
            self.print_rows_edit.setText(f"${rr[0] + 1}:${rr[1] + 1}")
        if pt.get("col_range") is not None:
            from hms_excel.bridge import col_to_letters

            cr = pt["col_range"]
            self.print_cols_edit.setText(f"${col_to_letters(cr[0])}:${col_to_letters(cr[1])}")

    @staticmethod
    def _parse_row_band(text: str) -> tuple[int, int] | None:
        raw = text.strip().replace("$", "")
        if not raw:
            return None
        parts = [p.strip() for p in raw.split(":")]
        if len(parts) == 1:
            r = int(parts[0]) - 1
            if r < 0 or r >= MAX_ROWS:
                raise ValueError(f"Row repeat index out of bounds (1..{MAX_ROWS}): {text}")
            return (r, r)
        if len(parts) == 2:
            r0, r1 = int(parts[0]) - 1, int(parts[1]) - 1
            if r0 < 0 or r1 < 0 or r0 >= MAX_ROWS or r1 >= MAX_ROWS:
                raise ValueError(f"Row repeat index out of bounds (1..{MAX_ROWS}): {text}")
            return (min(r0, r1), max(r0, r1))
        raise ValueError(f"Invalid row repeat specification: {text}")

    @staticmethod
    def _parse_col_band(text: str) -> tuple[int, int] | None:
        raw = text.strip().replace("$", "").upper()
        if not raw:
            return None

        def _col_idx(letters: str) -> int:
            if not letters.isalpha():
                raise ValueError(f"Invalid column label: {letters}")
            acc = 0
            for ch in letters:
                acc = acc * 26 + (ord(ch) - ord("A") + 1)
            idx = acc - 1
            if idx < 0 or idx >= MAX_COLS:
                raise ValueError(f"Column label out of bounds: {letters}")
            return idx

        parts = [p.strip() for p in raw.split(":")]
        if len(parts) == 1:
            c = _col_idx(parts[0])
            return (c, c)
        if len(parts) == 2:
            c0, c1 = _col_idx(parts[0]), _col_idx(parts[1])
            return (min(c0, c1), max(c0, c1))
        raise ValueError(f"Invalid column repeat specification: {text}")

    def apply_to_bridge(self) -> bool:
        try:
            fpn_txt = self.first_page_edit.text().strip()
            first_page_val: int | None = int(fpn_txt) if fpn_txt else None
            if first_page_val is not None and first_page_val < 0:
                raise ValueError("First Page Number must be >= 0.")

            dpi_choice = self.dpi_combo.currentData()
            dpi_val = int(dpi_choice) if dpi_choice is not None else None

            patch: dict[str, Any] = {
                "orientation": self.orientation_combo.currentData(),
                "paper_size": self.paper_size_combo.currentData(),
                "scale": int(self.scale_spin.value()),
                "fit_to_page": bool(self.fit_to_radio.isChecked()),
                "fit_to_width": int(self.fit_width_spin.value()),
                "fit_to_height": int(self.fit_height_spin.value()),
                "first_page_number": first_page_val,
                "use_first_page_number": first_page_val is not None,
                "horizontal_dpi": dpi_val,
                "vertical_dpi": dpi_val,
                "black_and_white": bool(self.bw_chk.isChecked()),
                "draft": bool(self.draft_chk.isChecked()),
                "page_order": self.order_combo.currentData(),
                "print_comments": self.comments_combo.currentData(),
                "print_errors": self.errors_combo.currentData(),
                "margins": {
                    "top": float(self.margin_top_spin.value()),
                    "bottom": float(self.margin_bottom_spin.value()),
                    "left": float(self.margin_left_spin.value()),
                    "right": float(self.margin_right_spin.value()),
                    "header": float(self.margin_header_spin.value()),
                    "footer": float(self.margin_footer_spin.value()),
                },
                "options": {
                    "gridlines": bool(self.print_gridlines_chk.isChecked()),
                    "headings": bool(self.print_headings_chk.isChecked()),
                    "horizontal_centered": bool(self.center_h_chk.isChecked()),
                    "vertical_centered": bool(self.center_v_chk.isChecked()),
                },
                "header_footer": {
                    "odd_header": compose_hf_three_sections(
                        self.odd_header_left_edit.text(),
                        self.odd_header_center_edit.text(),
                        self.odd_header_right_edit.text(),
                    ),
                    "odd_footer": compose_hf_three_sections(
                        self.odd_footer_left_edit.text(),
                        self.odd_footer_center_edit.text(),
                        self.odd_footer_right_edit.text(),
                    ),
                    "even_header": compose_hf_three_sections(
                        self.even_header_left_edit.text(),
                        self.even_header_center_edit.text(),
                        self.even_header_right_edit.text(),
                    ),
                    "even_footer": compose_hf_three_sections(
                        self.even_footer_left_edit.text(),
                        self.even_footer_center_edit.text(),
                        self.even_footer_right_edit.text(),
                    ),
                    "first_header": compose_hf_three_sections(
                        self.first_header_left_edit.text(),
                        self.first_header_center_edit.text(),
                        self.first_header_right_edit.text(),
                    ),
                    "first_footer": compose_hf_three_sections(
                        self.first_footer_left_edit.text(),
                        self.first_footer_center_edit.text(),
                        self.first_footer_right_edit.text(),
                    ),
                    "different_odd_even": bool(self.different_odd_even_chk.isChecked()),
                    "different_first": bool(self.different_first_chk.isChecked()),
                    "scale_with_doc": bool(self.scale_with_doc_chk.isChecked()),
                    "align_with_margins": bool(self.align_with_margins_chk.isChecked()),
                },
            }

            row_band = self._parse_row_band(self.print_rows_edit.text())
            col_band = self._parse_col_band(self.print_cols_edit.text())
            pa_txt = self.print_area_edit.text().strip()
            with self._bridge.undo_group("Page Setup"):
                self._bridge.set_page_setup(patch, sheet=self._sheet)
                self._bridge.set_print_area(pa_txt if pa_txt else None, sheet=self._sheet)
                self._bridge.set_print_titles(
                    row_range=row_band, col_range=col_band, sheet=self._sheet
                )
        except (ValueError, OverflowError) as exc:
            if QApplication.platformName() != "offscreen":
                QMessageBox.warning(self, "Page Setup Error", str(exc))
            return False
        return True

    def _on_preview_clicked(self) -> None:
        if self.apply_to_bridge():
            self.print_preview_requested.emit()

    def accept(self) -> None:
        if self.apply_to_bridge():
            super().accept()
