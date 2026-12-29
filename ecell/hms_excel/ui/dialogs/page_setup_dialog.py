"""Excel-compatible 4-tab Page Setup dialog (Page, Margins, Header/Footer, Sheet)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QFocusEvent, QFont, QImage
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFontDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from hms_excel_core import MAX_COLS, MAX_ROWS, parse_header_footer_sections_py

from hms_excel.bridge import WorkbookBridge, coord_to_a1
from hms_excel.i18n import normalize_language, tr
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


_DEFAULT_MARGINS = {"top": 0.75, "bottom": 0.75, "left": 0.70, "right": 0.70, "header": 0.30, "footer": 0.30}


def _font_args(normal: tuple[str, float]) -> tuple[str, int]:
    return normal[0], max(1, round(normal[1]))


def _picture_kind(data: bytes) -> str:
    return "jpg" if data[:2] == b"\xff\xd8" else ("gif" if data[:3] == b"GIF" else ("bmp" if data[:2] == b"BM" else "png"))


class SectionEdit(QPlainTextEdit):
    """One of the three parts of a header or footer; it may have several lines."""

    entered = Signal()

    def __init__(self, slot: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.slot = slot
        self.setTabChangesFocus(True)
        self.setFixedHeight(58)

    def text(self) -> str:
        return self.toPlainText()

    def setText(self, text: str) -> None:
        self.setPlainText(text.replace("\r\n", "\n"))

    def insert(self, text: str) -> None:
        self.insertPlainText(text)

    def focusInEvent(self, event: QFocusEvent) -> None:
        super().focusInEvent(event)
        self.entered.emit()


class PageSetupDialog(QDialog):
    """Four-tab Page Setup dialog aligned with Excel ``PageSetup``."""

    print_preview_requested = Signal()
    print_requested = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge,
        *,
        sheet: str | None = None,
        parent: QWidget | None = None,
        show_preview_btn: bool = True,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._lang = normalize_language(lang) if lang is not None else "en"
        # Lengths are kept in inches; people who measure in centimetres read and write centimetres.
        self._per_inch = 1.0 if self._lang == "en" else 2.54
        self._loaded_margins: dict[str, tuple[float, float]] = {}
        self._pictures: dict[str, dict[str, Any] | None] = {}
        self._bridge = bridge
        self._sheet = sheet or bridge.active_sheet()
        self.setWindowTitle(self._t("Thiết lập trang", "Page Setup", "페이지 설정") + f" - {self._sheet}")
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(680, 560)

        root = QVBoxLayout(self)
        root.setSpacing(8)
        self.tabs = QTabWidget(self)
        root.addWidget(self.tabs, 1)

        self._build_page_tab()
        self._build_margins_tab()
        self._build_header_footer_tab()
        self._build_sheet_tab()

        btn_row = QHBoxLayout()
        self.preview_btn = QPushButton(self._t("Xem trước khi in", "Print Preview...", "인쇄 미리 보기..."), self)
        self.preview_btn.setVisible(bool(show_preview_btn))
        self.preview_btn.clicked.connect(self._on_preview_clicked)
        self.print_btn = QPushButton(self._t("In...", "Print...", "인쇄..."), self)
        self.print_btn.setVisible(bool(show_preview_btn))
        self.print_btn.clicked.connect(self._on_print_clicked)
        btn_row.addWidget(self.print_btn)
        btn_row.addWidget(self.preview_btn)
        btn_row.addStretch(1)

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel,
            self,
        )
        ok_btn = buttons.button(QDialogButtonBox.StandardButton.Ok)
        if ok_btn is not None:
            ok_btn.setText(self._t("Đồng ý", "OK", "확인"))
            ok_btn.setStyleSheet(f"background-color: {EXCEL_GREEN}; color: white; font-weight: 600;")
        cancel_btn = buttons.button(QDialogButtonBox.StandardButton.Cancel)
        if cancel_btn is not None:
            cancel_btn.setText(self._t("Hủy", "Cancel", "취소"))
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        btn_row.addWidget(buttons)
        root.addLayout(btn_row)

        self._load_from_bridge()

    def _t(self, vi: str, en: str, ko: str) -> str:
        return tr(vi, en, ko, lang=self._lang)

    def _build_page_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QFormLayout(tab)
        lay.setSpacing(10)

        self.orientation_combo = QComboBox(tab)
        self.orientation_combo.addItem(self._t("Dọc", "Portrait", "세로"), "portrait")
        self.orientation_combo.addItem(self._t("Ngang", "Landscape", "가로"), "landscape")
        lay.addRow(self._t("Hướng giấy:", "Orientation:", "용지 방향:"), self.orientation_combo)

        self.paper_size_combo = QComboBox(tab)
        for pinfo in self._bridge.list_paper_sizes():
            self.paper_size_combo.addItem(
                f"{pinfo['display_name']} ("
                + (
                    f"{pinfo['width_in']:.2f}\" × {pinfo['height_in']:.2f}\")"
                    if self._per_inch == 1.0
                    else f"{pinfo['width_in'] * 25.4:.0f} × {pinfo['height_in'] * 25.4:.0f} mm)"
                ),
                pinfo["name"],
            )
        lay.addRow(self._t("Khổ giấy:", "Paper Size:", "용지 크기:"), self.paper_size_combo)

        scale_box = QGroupBox(self._t("Tỷ lệ", "Scaling", "배율"), tab)
        sb_lay = QGridLayout(scale_box)
        self.adjust_scale_radio = QRadioButton(self._t("Đặt tỷ lệ:", "Adjust to:", "확대/축소 배율:"), scale_box)
        self.scale_spin = QSpinBox(scale_box)
        self.scale_spin.setRange(10, 400)
        self.scale_spin.setSuffix("%")
        self.fit_to_radio = QRadioButton(self._t("Thu vừa:", "Fit to:", "자동 맞춤:"), scale_box)
        self.fit_width_spin = QSpinBox(scale_box)
        self.fit_width_spin.setRange(0, 999)
        self.fit_width_spin.setSpecialValueText(self._t("Tự động", "Auto", "자동"))
        self.fit_height_spin = QSpinBox(scale_box)
        self.fit_height_spin.setRange(0, 999)
        self.fit_height_spin.setSpecialValueText(self._t("Tự động", "Auto", "자동"))

        sb_lay.addWidget(self.adjust_scale_radio, 0, 0)
        sb_lay.addWidget(self.scale_spin, 0, 1, 1, 3)
        sb_lay.addWidget(self.fit_to_radio, 1, 0)
        sb_lay.addWidget(self.fit_width_spin, 1, 1)
        sb_lay.addWidget(QLabel(self._t("trang ngang ×", "page(s) wide by", "페이지 너비 ×"), scale_box), 1, 2)
        sb_lay.addWidget(self.fit_height_spin, 1, 3)
        sb_lay.addWidget(QLabel(self._t("trang dọc", "tall", "페이지 높이"), scale_box), 1, 4)
        lay.addRow(scale_box)

        self.first_page_edit = QLineEdit(tab)
        self.first_page_edit.setPlaceholderText(self._t("Tự động", "Auto", "자동"))
        lay.addRow(self._t("Số trang đầu:", "First Page Number:", "시작 페이지 번호:"), self.first_page_edit)

        self.dpi_combo = QComboBox(tab)
        self.dpi_combo.addItem(self._t("Theo máy in", "Default (as the printer is set)", "프린터 기본값"), None)
        for dpi_val in (300, 600, 1200):
            self.dpi_combo.addItem(f"{dpi_val} dpi", dpi_val)
        lay.addRow(self._t("Chất lượng in:", "Print Quality:", "인쇄 품질:"), self.dpi_combo)

        self.tabs.addTab(tab, self._t("Trang", "Page", "페이지"))

    def _build_margins_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)
        form = QFormLayout()

        def _spin(default: float) -> QDoubleSpinBox:
            sp = QDoubleSpinBox(tab)
            sp.setRange(0.0, 20.0 * self._per_inch)
            sp.setSingleStep(0.05 if self._per_inch == 1.0 else 0.1)
            sp.setDecimals(2)
            sp.setSuffix(" in" if self._per_inch == 1.0 else " cm")
            sp.setValue(default * self._per_inch)
            return sp

        self.margin_top_spin = _spin(0.75)
        self.margin_bottom_spin = _spin(0.75)
        self.margin_left_spin = _spin(0.70)
        self.margin_right_spin = _spin(0.70)
        self.margin_header_spin = _spin(0.30)
        self.margin_footer_spin = _spin(0.30)

        form.addRow(self._t("Trên:", "Top:", "위쪽:"), self.margin_top_spin)
        form.addRow(self._t("Dưới:", "Bottom:", "아래쪽:"), self.margin_bottom_spin)
        form.addRow(self._t("Trái:", "Left:", "왼쪽:"), self.margin_left_spin)
        form.addRow(self._t("Phải:", "Right:", "오른쪽:"), self.margin_right_spin)
        form.addRow(self._t("Đầu trang:", "Header:", "머리글:"), self.margin_header_spin)
        form.addRow(self._t("Chân trang:", "Footer:", "바닥글:"), self.margin_footer_spin)
        lay.addLayout(form)

        center_box = QGroupBox(self._t("Canh giữa trang", "Center on Page", "페이지 가운데 맞춤"), tab)
        cb_lay = QHBoxLayout(center_box)
        self.center_h_chk = QCheckBox(self._t("Theo chiều ngang", "Horizontally", "가로"), center_box)
        self.center_v_chk = QCheckBox(self._t("Theo chiều dọc", "Vertically", "세로"), center_box)
        cb_lay.addWidget(self.center_h_chk)
        cb_lay.addWidget(self.center_v_chk)
        cb_lay.addStretch(1)
        lay.addWidget(center_box)
        lay.addStretch(1)
        self.tabs.addTab(tab, self._t("Lề", "Margins", "여백"))

    def _margin_spins(self) -> dict[str, QDoubleSpinBox]:
        return {
            "top": self.margin_top_spin,
            "bottom": self.margin_bottom_spin,
            "left": self.margin_left_spin,
            "right": self.margin_right_spin,
            "header": self.margin_header_spin,
            "footer": self.margin_footer_spin,
        }

    def _margin_inches(self, side: str, value: float) -> float:
        """The length in inches; one that was not touched keeps the digits the box does not show."""
        shown, inches = self._loaded_margins.get(side, (None, 0.0))
        return inches if value == shown else float(value) / self._per_inch

    _HF_PRESETS: tuple[tuple[tuple[str, str, str], str], ...] = (
        (("(giữ như hiện tại)", "(keep current)", "(현재 설정 유지)"), "__keep__"),
        (("(không có)", "(none)", "(없음)"), ""),
        (("Trang 1", "Page 1", "1 페이지"), "&C{page} &P"),
        (("Trang 1 / ?", "Page 1 of ?", "1/? 페이지"), "&C{page} &P / &N"),
        (("Tên trang tính", "Sheet name", "시트 이름"), "&C&A"),
        (("Tên trang tính; Trang 1", "Sheet name; Page 1", "시트 이름; 1 페이지"), "&C&A&R{page} &P"),
        (("Tên tệp", "File name", "파일 이름"), "&C&F"),
        (("Tên tệp; Trang 1", "File name; Page 1", "파일 이름; 1 페이지"), "&C&F&R{page} &P"),
        (("Đường dẫn và tên tệp", "Path and file name", "경로 및 파일 이름"), "&C&Z&F"),
        (("Mật; ngày; Trang 1", "Confidential; date; Page 1", "기밀; 날짜; 1 페이지"), "&L{secret}&C&D&R{page} &P"),
        (("Ngày; giờ", "Date; time", "날짜; 시간"), "&L&D&R&T"),
    )

    def _build_header_footer_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QVBoxLayout(tab)
        lay.setSpacing(6)

        presets_row = QHBoxLayout()
        presets_row.addWidget(QLabel(self._t("Đầu trang mẫu:", "Header:", "머리글:"), tab))
        self.header_preset_combo = QComboBox(tab)
        words = {"page": self._t("Trang", "Page", "페이지"), "secret": self._t("Mật", "Confidential", "기밀")}
        presets = [(self._t(*names), tok.format(**words)) for names, tok in self._HF_PRESETS]
        for lbl, tok in presets:
            self.header_preset_combo.addItem(lbl, tok)
        self.header_preset_combo.currentIndexChanged.connect(
            lambda _i: self._apply_hf_preset(is_footer=False)
        )
        presets_row.addWidget(self.header_preset_combo, 1)
        presets_row.addWidget(QLabel(self._t("Chân trang mẫu:", "Footer:", "바닥글:"), tab))
        self.footer_preset_combo = QComboBox(tab)
        for lbl, tok in presets:
            self.footer_preset_combo.addItem(lbl, tok)
        self.footer_preset_combo.currentIndexChanged.connect(
            lambda _i: self._apply_hf_preset(is_footer=True)
        )
        presets_row.addWidget(self.footer_preset_combo, 1)
        lay.addLayout(presets_row)

        tok_row = QHBoxLayout()
        self._last_hf_edit: SectionEdit | None = None
        for names, tok in (
            (("Số trang", "Page", "페이지"), "&P"),
            (("Tổng số trang", "Pages", "전체 페이지"), "&N"),
            (("Ngày", "Date", "날짜"), "&D"),
            (("Giờ", "Time", "시간"), "&T"),
            (("Trang tính", "Sheet", "시트"), "&A"),
            (("Tên tệp", "File", "파일"), "&F"),
            (("Đường dẫn", "Path", "경로"), "&Z"),
        ):
            btn = QPushButton(self._t(*names), tab)
            btn.setToolTip(tok)
            btn.setStyleSheet("QPushButton { padding: 3px 7px; }")
            btn.clicked.connect(lambda _=False, t=tok: self._insert_hf_token(t))
            tok_row.addWidget(btn)
        tok_row.addStretch(1)
        lay.addLayout(tok_row)
        look_row = QHBoxLayout()
        self.hf_font_btn = QPushButton(self._t("Định dạng chữ...", "Format Text...", "텍스트 서식..."), tab)
        self.hf_font_btn.clicked.connect(self._on_hf_font)
        self.hf_picture_btn = QPushButton(self._t("Chèn hình...", "Insert Picture...", "그림 삽입..."), tab)
        self.hf_picture_btn.clicked.connect(self._on_hf_picture)
        self.hf_picture_size_btn = QPushButton(self._t("Cỡ hình...", "Picture Size...", "그림 크기..."), tab)
        self.hf_picture_size_btn.clicked.connect(self._on_hf_picture_size)
        for btn in (self.hf_font_btn, self.hf_picture_btn, self.hf_picture_size_btn):
            look_row.addWidget(btn)
        look_row.addStretch(1)
        lay.addLayout(look_row)

        def _make_edit(box_parent: QWidget, slot: str) -> SectionEdit:
            ed = SectionEdit(slot, box_parent)
            ed.entered.connect(lambda e=ed: self._on_hf_section_entered(e))
            return ed

        def _build_scope_page() -> tuple[QWidget, tuple[SectionEdit, ...]]:
            pg = QWidget(self.hf_scope_tabs)
            pg_lay = QVBoxLayout(pg)
            pg_lay.setContentsMargins(6, 6, 6, 6)
            pg_lay.setSpacing(6)
            made: list[SectionEdit] = []
            for band, names in (("H", ("Đầu trang", "Header", "머리글")), ("F", ("Chân trang", "Footer", "바닥글"))):
                box = QGroupBox(self._t(*names), pg)
                grid = QGridLayout(box)
                for col, (side, side_names) in enumerate(
                    (("L", ("Bên trái", "Left", "왼쪽")), ("C", ("Ở giữa", "Center", "가운데")), ("R", ("Bên phải", "Right", "오른쪽")))
                ):
                    grid.addWidget(QLabel(self._t(*side_names), box), 0, col)
                    made.append(_make_edit(box, side + band))
                    grid.addWidget(made[-1], 1, col)
                pg_lay.addWidget(box)
            return pg, tuple(made)

        self.hf_scope_tabs = QTabWidget(tab)
        odd_pg, odd_edits = _build_scope_page()
        (
            self.odd_header_left_edit,
            self.odd_header_center_edit,
            self.odd_header_right_edit,
            self.odd_footer_left_edit,
            self.odd_footer_center_edit,
            self.odd_footer_right_edit,
        ) = odd_edits
        even_pg, even_edits = _build_scope_page()
        (
            self.even_header_left_edit,
            self.even_header_center_edit,
            self.even_header_right_edit,
            self.even_footer_left_edit,
            self.even_footer_center_edit,
            self.even_footer_right_edit,
        ) = even_edits
        first_pg, first_edits = _build_scope_page()
        (
            self.first_header_left_edit,
            self.first_header_center_edit,
            self.first_header_right_edit,
            self.first_footer_left_edit,
            self.first_footer_center_edit,
            self.first_footer_right_edit,
        ) = first_edits
        self.hf_scope_tabs.addTab(odd_pg, self._t("Mọi trang (trang lẻ)", "All Pages (Odd)", "모든(홀수) 페이지"))
        self.hf_scope_tabs.addTab(even_pg, self._t("Trang chẵn", "Even Pages", "짝수 페이지"))
        self.hf_scope_tabs.addTab(first_pg, self._t("Trang đầu", "First Page", "첫 페이지"))
        lay.addWidget(self.hf_scope_tabs, 1)

        opts_row = QHBoxLayout()
        self.different_odd_even_chk = QCheckBox(self._t("Trang chẵn và lẻ khác nhau", "Different odd and even pages", "짝수와 홀수 페이지를 다르게 지정"), tab)
        self.different_first_chk = QCheckBox(self._t("Trang đầu khác", "Different first page", "첫 페이지를 다르게 지정"), tab)
        self.different_odd_even_chk.toggled.connect(self._sync_hf_scope_tabs)
        self.different_first_chk.toggled.connect(self._sync_hf_scope_tabs)
        opts_row.addWidget(self.different_odd_even_chk)
        opts_row.addWidget(self.different_first_chk)
        opts_row.addStretch(1)
        lay.addLayout(opts_row)

        opts_row2 = QHBoxLayout()
        self.scale_with_doc_chk = QCheckBox(self._t("Co giãn theo tài liệu", "Scale with document", "문서에 맞게 배율 조정"), tab)
        self.scale_with_doc_chk.setChecked(True)
        self.align_with_margins_chk = QCheckBox(self._t("Canh theo lề trang", "Align with page margins", "페이지 여백에 맞추기"), tab)
        self.align_with_margins_chk.setChecked(True)
        opts_row2.addWidget(self.scale_with_doc_chk)
        opts_row2.addWidget(self.align_with_margins_chk)
        opts_row2.addStretch(1)
        lay.addLayout(opts_row2)

        self.tabs.addTab(tab, self._t("Đầu/chân trang", "Header/Footer", "머리글/바닥글"))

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

    def _on_hf_section_entered(self, edit: SectionEdit) -> None:
        self._last_hf_edit = edit
        self.hf_picture_size_btn.setEnabled(self._picture(edit.slot) is not None)

    def _picture(self, slot: str) -> dict[str, Any] | None:
        if slot not in self._pictures:
            self._pictures[slot] = self._bridge.get_header_footer_picture(slot, sheet=self._sheet)
        return self._pictures[slot]

    def _on_hf_font(self) -> None:
        ok, font = QFontDialog.getFont(QFont(*_font_args(self._bridge.normal_font(self._sheet))), self)
        if ok:
            self.format_hf_text(font)

    def format_hf_text(self, font: QFont) -> None:
        """Put the codes of ``font`` before the marked text (or at the cursor) of the section in use."""
        target = self._last_hf_edit or self.odd_header_center_edit
        style = " ".join(w for w, on in (("Bold", font.bold()), ("Italic", font.italic())) if on) or "Regular"
        code = f'&"{font.family()},{style}"&{max(1, round(font.pointSizeF()))}'
        code += "&U" if font.underline() else ""
        code += "&S" if font.strikeOut() else ""
        marked = target.textCursor().selectedText().replace("\u2029", "\n")
        # A digit right after the size would be read as part of it.
        target.insert(code + (" " if marked[:1].isdigit() else "") + marked)
        target.setFocus()

    def _on_hf_picture(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            self._t("Chọn hình", "Insert Picture", "그림 삽입"),
            "",
            self._t("Tệp hình", "Pictures", "그림") + " (*.png *.jpg *.jpeg *.bmp *.gif)",
        )
        if path and not self.insert_hf_picture(path):
            QMessageBox.warning(
                self,
                self._t("Chèn hình", "Insert Picture", "그림 삽입"),
                self._t("Không đọc được tệp hình này.", "This picture cannot be read.", "이 그림을 읽을 수 없습니다."),
            )

    def insert_hf_picture(self, path: str) -> bool:
        """Give the section in use the picture in ``path``; False if it is not a picture."""
        target = self._last_hf_edit or self.odd_header_center_edit
        data = Path(path).read_bytes()
        img = QImage.fromData(data)
        if img.isNull():
            return False
        dots = img.dotsPerMeterX() * 0.0254
        dpi = dots if 30.0 <= dots <= 1200.0 else 96.0
        self._pictures[target.slot] = {
            "bytes": data,
            "title": Path(path).stem,
            "extension": Path(path).suffix.lstrip(".").lower() or "png",
            "width_pt": img.width() * 72.0 / dpi,
            "height_pt": img.height() * 72.0 / dpi,
            "changed": True,
        }
        if "&G" not in target.text():
            target.insert("&G")
        self.hf_picture_size_btn.setEnabled(True)
        target.setFocus()
        return True

    def _on_hf_picture_size(self) -> None:
        target = self._last_hf_edit or self.odd_header_center_edit
        pic = self._picture(target.slot)
        if pic is None:
            return
        height, ok = QInputDialog.getDouble(
            self,
            self._t("Cỡ hình", "Picture Size", "그림 크기"),
            self._t("Chiều cao (cm); chiều rộng đổi theo:", "Height (in); the width follows:", "높이(cm), 너비는 자동:"),
            float(pic["height_pt"]) / 72.0 * self._per_inch,
            0.1,
            50.0,
            2,
        )
        if ok:
            self.resize_hf_picture(target.slot, height / self._per_inch * 72.0)

    def resize_hf_picture(self, slot: str, height_pt: float) -> None:
        pic = self._picture(slot)
        if pic is not None:
            factor = height_pt / float(pic["height_pt"])
            self._pictures[slot] = {**pic, "width_pt": float(pic["width_pt"]) * factor, "height_pt": height_pt, "changed": True}

    def _save_pictures(self) -> None:
        for slot, pic in self._pictures.items():
            if pic is not None and pic.get("changed"):
                self._bridge.set_header_footer_picture(
                    slot,
                    pic["bytes"],
                    width_pt=pic["width_pt"],
                    height_pt=pic["height_pt"],
                    extension=pic.get("extension") or _picture_kind(pic["bytes"]),
                    title=pic.get("title"),
                    sheet=self._sheet,
                )

    def _build_sheet_tab(self) -> None:
        tab = QWidget(self.tabs)
        lay = QFormLayout(tab)
        lay.setSpacing(8)

        self.print_area_edit = QLineEdit(tab)
        self.print_area_edit.setPlaceholderText(self._t("ví dụ A1:F40 (để trống = toàn bộ dữ liệu)", "e.g. A1:F40 (blank = entire used area)", "예: A1:F40 (비워 두면 전체)"))
        lay.addRow(self._t("Vùng in:", "Print Area:", "인쇄 영역:"), self.print_area_edit)

        self.print_rows_edit = QLineEdit(tab)
        self.print_rows_edit.setPlaceholderText("e.g. $1:$2")
        lay.addRow(self._t("Hàng lặp lại ở đầu trang:", "Rows to repeat at top:", "반복할 행:"), self.print_rows_edit)

        self.print_cols_edit = QLineEdit(tab)
        self.print_cols_edit.setPlaceholderText("e.g. $A:$B")
        lay.addRow(self._t("Cột lặp lại ở bên trái:", "Columns to repeat at left:", "반복할 열:"), self.print_cols_edit)

        self.print_gridlines_chk = QCheckBox(self._t("Đường lưới", "Gridlines", "눈금선"), tab)
        self.print_headings_chk = QCheckBox(self._t("Tiêu đề hàng và cột", "Row and column headings", "행/열 머리글"), tab)
        self.bw_chk = QCheckBox(self._t("Đen trắng", "Black and white", "흑백으로"), tab)
        self.draft_chk = QCheckBox(self._t("In nháp", "Draft quality", "간단하게 인쇄"), tab)
        lay.addRow(self._t("In kèm:", "Print:", "인쇄:"), self.print_gridlines_chk)
        lay.addRow("", self.print_headings_chk)
        lay.addRow("", self.bw_chk)
        lay.addRow("", self.draft_chk)

        self.order_combo = QComboBox(tab)
        self.order_combo.addItem(self._t("Xuống trước, rồi sang phải", "Down, then over", "행 우선"), "down_then_over")
        self.order_combo.addItem(self._t("Sang phải trước, rồi xuống", "Over, then down", "열 우선"), "over_then_down")
        lay.addRow(self._t("Thứ tự trang:", "Page Order:", "페이지 순서:"), self.order_combo)

        self.comments_combo = QComboBox(tab)
        self.comments_combo.addItem(self._t("(Không in)", "(None)", "(없음)"), "none")
        self.comments_combo.addItem(self._t("Ở cuối trang tính", "At end of sheet", "시트 끝"), "at_end")
        self.comments_combo.addItem(self._t("Như đang hiện trên trang tính", "As displayed on sheet", "시트에 표시된 대로"), "in_place")
        lay.addRow(self._t("Chú thích và ghi chú:", "Comments && Notes:", "메모 및 노트:"), self.comments_combo)

        self.errors_combo = QComboBox(tab)
        self.errors_combo.addItem(self._t("như đang hiện", "displayed", "표시된 대로"), "displayed")
        self.errors_combo.addItem(self._t("<để trống>", "<blank>", "<공백>"), "blank")
        self.errors_combo.addItem("--", "dash")
        self.errors_combo.addItem("#N/A", "na")
        lay.addRow(self._t("In ô lỗi thành:", "Cell errors as:", "셀 오류 표시:"), self.errors_combo)

        self.tabs.addTab(tab, self._t("Trang tính", "Sheet", "시트"))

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
        for side, spin in self._margin_spins().items():
            inches = float(m.get(side, _DEFAULT_MARGINS[side]))
            spin.setValue(inches * self._per_inch)
            self._loaded_margins[side] = (spin.value(), inches)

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
                    side: self._margin_inches(side, spin.value()) for side, spin in self._margin_spins().items()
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
                self._save_pictures()
                self._bridge.set_page_setup(patch, sheet=self._sheet)
                self._bridge.set_print_area(pa_txt if pa_txt else None, sheet=self._sheet)
                self._bridge.set_print_titles(
                    row_range=row_band, col_range=col_band, sheet=self._sheet
                )
        except (ValueError, OverflowError) as exc:
            if QApplication.platformName() != "offscreen":
                QMessageBox.warning(self, self._t("Thiết lập trang", "Page Setup", "페이지 설정"), str(exc))
            return False
        return True

    def _on_preview_clicked(self) -> None:
        if self.apply_to_bridge():
            self.print_preview_requested.emit()

    def _on_print_clicked(self) -> None:
        if self.apply_to_bridge():
            super().accept()
            self.print_requested.emit()

    def accept(self) -> None:
        if self.apply_to_bridge():
            super().accept()
