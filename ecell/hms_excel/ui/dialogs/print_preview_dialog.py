"""Print Preview widget and dialog backed by ``hms_excel.ui.print_engine``."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import Any

from PySide6.QtCore import QLineF, QPointF, QRectF, QSignalBlocker, Qt, Signal
from PySide6.QtGui import QColor, QFont, QImage, QMouseEvent, QPageLayout, QPainter, QPen, QPixmap
from PySide6.QtPrintSupport import QAbstractPrintDialog, QPrintDialog, QPrinter, QPrinterInfo
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QProgressDialog,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import WorkbookBridge
from hms_excel.i18n import normalize_language, tr
from hms_excel.ui.print_engine import (
    build_print_job_pages,
    export_workbook_pdf,
    page_layout_for_setup,
    render_print_job_to_printer,
    render_print_page_image,
)
from hms_excel.ui.theme import EXCEL_GREEN, EXCEL_GREEN_DARK, UI_FONT_FAMILY, UI_FONT_PT


class _PreviewCanvas(QLabel):
    """High-DPI-preserving canvas so Qt6 ``QLabel`` does not downsample 2x ``QImage`` previews on 100% displays."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._hi_image: QImage | None = None
        self._margins: dict[str, float] | None = None
        self._paper = (8.5, 11.0)
        self._dragged: str | None = None

    margin_dragged = Signal(str, float)

    def set_margins(self, margins: dict[str, float] | None, paper: tuple[float, float]) -> None:
        """Show the margins (in inches on a sheet of ``paper`` inches) as lines to drag; None takes them away."""
        self._margins = dict(margins) if margins else None
        self._paper = paper
        self.setMouseTracking(self._margins is not None)
        if self._margins is None:
            self.unsetCursor()
        self.update()

    def _picture_rect(self) -> QRectF:
        if self._hi_image is None or self._hi_image.isNull():
            return QRectF()
        dpr = max(1.0, float(self._hi_image.devicePixelRatio()))
        w, h = self._hi_image.width() / dpr, self._hi_image.height() / dpr
        rect = self.contentsRect()
        return QRectF(rect.x() + max(0.0, (rect.width() - w) / 2.0), rect.y() + max(0.0, (rect.height() - h) / 2.0), w, h)

    def margin_lines(self) -> dict[str, QLineF]:
        """Where the line of each margin is drawn."""
        page = self._picture_rect()
        if self._margins is None or page.isEmpty():
            return {}
        per_in_x, per_in_y = page.width() / self._paper[0], page.height() / self._paper[1]
        lines: dict[str, QLineF] = {}
        for side, inches in self._margins.items():
            if side in ("left", "right"):
                x = page.left() + inches * per_in_x if side == "left" else page.right() - inches * per_in_x
                lines[side] = QLineF(x, page.top(), x, page.bottom())
            else:
                y = page.top() + inches * per_in_y if side in ("top", "header") else page.bottom() - inches * per_in_y
                lines[side] = QLineF(page.left(), y, page.right(), y)
        return lines

    def _side_at(self, pos: QPointF) -> str | None:
        def away(line: QLineF) -> float:
            return abs(pos.x() - line.x1()) if line.x1() == line.x2() else abs(pos.y() - line.y1())

        near = {side: away(line) for side, line in self.margin_lines().items()}
        side = min(near, key=near.__getitem__, default=None)
        return side if side is not None and near[side] <= 5.0 and self._picture_rect().contains(pos) else None

    def mousePressEvent(self, event: QMouseEvent) -> None:
        self._dragged = self._side_at(event.position()) if event.button() == Qt.MouseButton.LeftButton else None

    def mouseMoveEvent(self, event: QMouseEvent) -> None:
        side = self._dragged or self._side_at(event.position())
        if side is None:
            self.unsetCursor()
            return
        flat = side in ("left", "right")
        self.setCursor(Qt.CursorShape.SplitHCursor if flat else Qt.CursorShape.SplitVCursor)
        if self._dragged is None or self._margins is None:
            return
        page, pos = self._picture_rect(), event.position()
        if flat:
            inches = (pos.x() - page.left() if side == "left" else page.right() - pos.x()) / page.width() * self._paper[0]
        else:
            inches = (pos.y() - page.top() if side in ("top", "header") else page.bottom() - pos.y()) / page.height() * self._paper[1]
        # Something of the sheet must stay between two margins that face each other.
        facing = {"left": "right", "right": "left", "top": "bottom", "bottom": "top"}.get(side)
        limit = self._paper[0 if flat else 1] - (self._margins[facing] if facing else 0.0) - 0.5
        self._margins[side] = round(max(0.0, min(limit, inches)), 2)
        self.update()

    def mouseReleaseEvent(self, _event: QMouseEvent) -> None:
        side, self._dragged = self._dragged, None
        if side is not None and self._margins is not None:
            self.margin_dragged.emit(side, self._margins[side])

    def set_preview_image(self, img: QImage) -> None:
        self._hi_image = img
        self.setPixmap(QPixmap.fromImage(img))
        self.update()

    def paintEvent(self, event: Any) -> None:
        if self._hi_image is None or self._hi_image.isNull():
            super().paintEvent(event)
            return
        painter = QPainter(self)
        try:
            painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
            painter.drawImage(self._picture_rect(), self._hi_image)
            painter.setPen(QPen(QColor("#6B7280"), 1.0, Qt.PenStyle.DashLine))
            for line in self.margin_lines().values():
                painter.drawLine(line)
        finally:
            if painter.isActive():
                painter.end()


_DUPLEX = {
    "one": QPrinter.DuplexMode.DuplexNone,
    "long": QPrinter.DuplexMode.DuplexLongSide,
    "short": QPrinter.DuplexMode.DuplexShortSide,
}


class PrintPreviewWidget(QWidget):
    """Reusable WYSIWYG paginated print preview widget with multi-sheet/selection & printer support."""

    page_setup_requested = Signal()
    print_options_changed = Signal()

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        sheet: str | None = None,
        embedded_backstage: bool = False,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self._sheet = sheet
        self._embedded_backstage = bool(embedded_backstage)
        self._lang: str = normalize_language(lang) if lang is not None else "en"
        self._current_page = 1
        self._total_pages = 1
        self._zoom_pct = 100
        self._zoom_mode: str = "percent"  # "percent" | "fit_page" | "fit_width"
        self._print_what: str = "active"  # "active" | "workbook" | "selection" | "table" | "chart"
        self._ignore_print_area = False
        self._chart_id: int | None = None
        self._selection_ranges: list[tuple[int, int, int, int]] | None = None
        self._from_page: int | None = None
        self._to_page: int | None = None
        self._job_pages: list[dict[str, Any]] = []
        self._has_printable_content: bool = True

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(6)

        nav_bar = QWidget(self)
        nav_bar.setObjectName("preview_nav_bar")
        nav_bar.setStyleSheet(
            "#preview_nav_bar QPushButton { padding: 3px 6px; min-height: 24px; }"
            f"#preview_nav_bar QPushButton:checked {{ background: {EXCEL_GREEN}; color: #FFFFFF; }}"
            "#preview_nav_bar QSpinBox { min-height: 24px; min-width: 48px; padding: 1px 4px; }"
            "#preview_nav_bar QComboBox { min-height: 24px; min-width: 104px; padding: 2px 6px; }"
        )
        bar = QHBoxLayout(nav_bar)
        bar.setContentsMargins(0, 0, 0, 0)
        bar.setSpacing(4)
        self.first_btn = QPushButton("|<", nav_bar)
        self.first_btn.setFixedWidth(34)
        self.prev_btn = QPushButton("", nav_bar)
        self.prev_btn.setMinimumWidth(64)
        self.page_spin = QSpinBox(nav_bar)
        self.page_spin.setRange(1, 1)
        self.page_spin.setFixedWidth(84)
        self.page_status_label = QLabel("", nav_bar)
        self.next_btn = QPushButton("", nav_bar)
        self.next_btn.setMinimumWidth(64)
        self.last_btn = QPushButton(">|", nav_bar)
        self.last_btn.setFixedWidth(34)

        self.zoom_combo = QComboBox(nav_bar)
        self.zoom_combo.addItem("Fit Page", "fit_page")
        self.zoom_combo.addItem("Fit Width", "fit_width")
        for pct in (50, 75, 100, 125, 150, 200):
            self.zoom_combo.addItem(f"{pct}%", pct)
        self.zoom_combo.setCurrentIndex(
            self.zoom_combo.findData("fit_page" if self._embedded_backstage else 100)
        )
        if self._embedded_backstage:
            self._zoom_mode = "fit_page"

        self.margins_btn = QPushButton("", nav_bar)
        self.margins_btn.setCheckable(True)
        self.margins_btn.toggled.connect(self.set_margins_shown)
        self.page_setup_btn = QPushButton("", nav_bar)
        self.export_pdf_btn = QPushButton("", nav_bar)
        self.print_btn = QPushButton("", nav_bar)
        self.print_btn.setStyleSheet(
            f"QPushButton {{ background-color: {EXCEL_GREEN}; color: #FFFFFF; font-weight: 600; "
            f"border: 1px solid {EXCEL_GREEN_DARK}; border-radius: 3px; padding: 4px 12px; }}"
        )

        self.zoom_title_label = QLabel("", nav_bar)
        bar.addWidget(self.first_btn)
        bar.addWidget(self.prev_btn)
        bar.addWidget(self.page_spin)
        bar.addWidget(self.page_status_label)
        bar.addWidget(self.next_btn)
        bar.addWidget(self.last_btn)
        bar.addSpacing(10)
        bar.addWidget(self.zoom_title_label)
        bar.addWidget(self.zoom_combo)
        bar.addWidget(self.margins_btn)
        bar.addStretch(1)
        bar.addWidget(self.page_setup_btn)
        bar.addWidget(self.export_pdf_btn)
        bar.addWidget(self.print_btn)

        if self._embedded_backstage:
            self.page_setup_btn.hide()
            self.export_pdf_btn.hide()
            self.print_btn.hide()

        self.scroll_area = QScrollArea(self)
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.scroll_area.setStyleSheet("QScrollArea { background-color: #E5E7EB; border: 1px solid #D1D5DB; }")
        self.canvas_label = _PreviewCanvas(self.scroll_area)
        self.canvas_label.margin_dragged.connect(self._on_margin_dragged)
        self.canvas_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.canvas_label.setStyleSheet("QLabel { background-color: transparent; padding: 12px; }")
        self.scroll_area.setWidget(self.canvas_label)

        if self._embedded_backstage:
            root.addWidget(self.scroll_area, 1)
            root.addWidget(nav_bar)
        else:
            root.addWidget(nav_bar)
            root.addWidget(self.scroll_area, 1)

        self.first_btn.clicked.connect(lambda: self.set_current_page(1))
        self.prev_btn.clicked.connect(lambda: self.set_current_page(self._current_page - 1))
        self.next_btn.clicked.connect(lambda: self.set_current_page(self._current_page + 1))
        self.last_btn.clicked.connect(lambda: self.set_current_page(self._total_pages))
        self.page_spin.valueChanged.connect(self.set_current_page)
        self.zoom_combo.currentIndexChanged.connect(self._on_zoom_combo_changed)
        self.page_setup_btn.clicked.connect(self._on_page_setup_clicked)
        self.export_pdf_btn.clicked.connect(self._on_export_pdf_clicked)
        self.print_btn.clicked.connect(self._on_print_clicked)

        self._bridge.page_setup_changed.connect(self._on_bridge_updated)
        self._bridge.sheet_group_changed.connect(self.refresh)
        self._bridge.sheet_changed.connect(self._on_bridge_updated)
        self._bridge.workbook_reset.connect(self._on_bridge_reset)

        self.set_language(self._lang)
        self.refresh()

    def _active_sheet(self) -> str:
        return self._sheet or self._bridge.active_sheet()

    def total_pages(self) -> int:
        return self._total_pages

    def current_page(self) -> int:
        return self._current_page

    def has_printable_content(self) -> bool:
        return self._has_printable_content

    def zoom_percent(self) -> int:
        return self._zoom_pct

    def zoom_mode(self) -> str:
        return self._zoom_mode

    def print_what(self) -> str:
        return self._print_what

    def set_print_what(
        self,
        mode: str,
        *,
        selection_ranges: list[tuple[int, int, int, int]] | None = None,
    ) -> None:
        norm = str(mode or "active").strip().lower()
        if norm not in ("active", "workbook", "selection", "table", "chart"):
            norm = "active"
        self._print_what = norm
        self._selection_ranges = selection_ranges
        self.refresh()
        self.print_options_changed.emit()

    def set_ignore_print_area(self, ignore: bool) -> None:
        """Print whole sheets for this once, although they have a print area."""
        self._ignore_print_area = bool(ignore)
        self.refresh()
        self.print_options_changed.emit()

    def set_chart(self, chart_id: int | None) -> None:
        """The chart that ``print_what="chart"`` prints."""
        self._chart_id = chart_id

    def set_margins_shown(self, shown: bool) -> None:
        with QSignalBlocker(self.margins_btn):
            self.margins_btn.setChecked(bool(shown))
        self._render_current_page()

    def _on_margin_dragged(self, side: str, inches: float) -> None:
        sheet = str(self._current_entry()["sheet"]) if self._job_pages else self._active_sheet()
        margins = {**self._bridge.get_page_setup(sheet)["margins"], side: inches}
        self._bridge.set_page_setup({"margins": margins}, sheet=sheet)

    def _current_entry(self) -> dict[str, Any]:
        return self._job_pages[min(len(self._job_pages) - 1, max(0, self._current_page - 1))]

    def set_page_range(self, from_page: int | None, to_page: int | None) -> None:
        self._from_page = from_page if (from_page is not None and from_page > 0) else None
        self._to_page = to_page if (to_page is not None and to_page > 0) else None
        self.refresh()
        self.print_options_changed.emit()

    def set_zoom_mode(self, mode: str) -> None:
        norm = str(mode or "percent").strip().lower()
        if norm in ("fit_page", "fit_width"):
            self._zoom_mode = norm
            idx = self.zoom_combo.findData(norm)
            with QSignalBlocker(self.zoom_combo):
                if idx >= 0:
                    self.zoom_combo.setCurrentIndex(idx)
            self._render_current_page()
            return
        self.set_zoom_percent(self._zoom_pct)

    def set_zoom_percent(self, percent: int) -> None:
        pct = max(25, min(400, int(percent)))
        self._zoom_mode = "percent"
        self._zoom_pct = pct
        idx = self.zoom_combo.findData(pct)
        with QSignalBlocker(self.zoom_combo):
            if idx >= 0:
                self.zoom_combo.setCurrentIndex(idx)
        self._render_current_page()

    def set_current_page(self, page: int) -> None:
        target = max(1, min(self._total_pages, int(page)))
        if target != self._current_page:
            self._current_page = target
        self._update_nav_controls()
        self._render_current_page()

    def _effective_selection(self) -> list[tuple[int, int, int, int]] | None:
        if self._print_what != "selection":
            return None
        if self._selection_ranges is not None:
            return self._selection_ranges
        return list(self._bridge.selection_ranges())

    def _build_current_job(self) -> list[dict[str, Any]]:
        sheets = [self._sheet] if (self._sheet is not None and self._print_what == "active") else None
        return build_print_job_pages(
            self._bridge,
            print_what=self._print_what,
            selection_ranges=self._effective_selection(),
            sheets=sheets,
            ignore_print_area=self._ignore_print_area,
            chart_id=self._chart_id,
        )

    def refresh(self) -> None:
        self._job_pages = self._build_current_job()
        self._total_pages = max(1, len(self._job_pages))
        self._has_printable_content = any(
            bool(e.get("pagination", {}).get("has_content", True)) or bool(e.get("page_info", {}).get("kind") == "comments_end")
            for e in self._job_pages
        )
        self._current_page = max(1, min(self._current_page, self._total_pages))
        self._update_nav_controls()
        self._render_current_page()

    def export_pdf(self, path: str | Path, *, all_sheets: bool | None = None) -> int:
        if all_sheets is True:
            scope = "workbook"
            sheets = None
            sel = None
        elif all_sheets is False:
            scope = "active"
            sheets = [self._active_sheet()]
            sel = None
        else:
            scope = self._print_what
            sheets = [self._sheet] if (self._sheet is not None and scope == "active") else None
            sel = self._effective_selection()
        return export_workbook_pdf(
            self._bridge,
            path,
            sheets=sheets,
            print_what=scope,
            selection_ranges=sel,
            from_page=self._from_page,
            to_page=self._to_page,
            ignore_print_area=self._ignore_print_area,
            chart_id=self._chart_id,
        )

    def set_language(self, lang: str) -> None:
        self._lang = normalize_language(lang)
        l = self._lang
        self.first_btn.setToolTip(tr("Trang đầu", "First Page", "첫 페이지", lang=l))
        self.prev_btn.setText(tr("< Trước", "< Prev", "< 이전", lang=l))
        self.next_btn.setText(tr("Tiếp >", "Next >", "다음 >", lang=l))
        self.last_btn.setToolTip(tr("Trang cuối", "Last Page", "마지막 페이지", lang=l))
        self.zoom_title_label.setText(tr("Thu phóng:", "Zoom:", "확대/축소:", lang=l))
        self.margins_btn.setText(tr("Hiện lề", "Show Margins", "여백 표시", lang=l))
        self.margins_btn.setToolTip(tr("Hiện các đường lề; kéo để đổi lề", "Show the margins; drag them to change them", "여백을 표시하고 끌어서 변경합니다", lang=l))
        self.page_setup_btn.setText(tr("Thiết lập trang...", "Page Setup...", "페이지 설정...", lang=l))
        self.export_pdf_btn.setText(tr("Xuất PDF...", "Export PDF...", "PDF 내보내기...", lang=l))
        self.print_btn.setText(tr("In...", "Print...", "인쇄...", lang=l))
        cur_data = self.zoom_combo.currentData()
        with QSignalBlocker(self.zoom_combo):
            self.zoom_combo.clear()
            self.zoom_combo.addItem(tr("Vừa trang", "Fit Page", "페이지에 맞추기", lang=l), "fit_page")
            self.zoom_combo.addItem(tr("Vừa chiều rộng", "Fit Width", "너비에 맞추기", lang=l), "fit_width")
            for pct in (50, 75, 100, 125, 150, 200):
                self.zoom_combo.addItem(f"{pct}%", pct)
            idx = self.zoom_combo.findData(cur_data)
            if idx < 0:
                idx = self.zoom_combo.findData("fit_page" if self._embedded_backstage else 100)
            if idx >= 0:
                self.zoom_combo.setCurrentIndex(idx)
        self._update_nav_controls()

    def _update_nav_controls(self) -> None:
        blank_tag = (
            ""
            if self._has_printable_content
            else tr(" (trống)", " (empty)", " (비어 있음)", lang=self._lang)
        )
        self.page_status_label.setText(
            tr(
                f"Trang {self._current_page} / {self._total_pages}{blank_tag}",
                f"Page {self._current_page} of {self._total_pages}{blank_tag}",
                f"{self._current_page} / {self._total_pages} 페이지{blank_tag}",
                lang=self._lang,
            )
        )
        with QSignalBlocker(self.page_spin):
            self.page_spin.setRange(1, self._total_pages)
            self.page_spin.setValue(self._current_page)
        self.first_btn.setEnabled(self._current_page > 1)
        self.prev_btn.setEnabled(self._current_page > 1)
        self.next_btn.setEnabled(self._current_page < self._total_pages)
        self.last_btn.setEnabled(self._current_page < self._total_pages)

    def _compute_preview_width_px(self, w_in: float, h_in: float) -> int:
        if self._zoom_mode in ("fit_page", "fit_width"):
            vp = self.scroll_area.viewport()
            avail_w = max(240, vp.width() - 32)
            avail_h = max(240, vp.height() - 32)
            if self._zoom_mode == "fit_width":
                self._zoom_pct = max(25, min(400, int(round((avail_w / (w_in * 72.0)) * 100.0))))
                return avail_w
            w_by_h = int(round(avail_h * (w_in / h_in)))
            target_w = min(avail_w, max(120, w_by_h))
            self._zoom_pct = max(25, min(400, int(round((target_w / (w_in * 72.0)) * 100.0))))
            return target_w
        base_dpi = 72.0 * (self._zoom_pct / 100.0)
        return max(120, int(round(w_in * base_dpi)))

    def _render_current_page(self) -> None:
        entry = self._current_entry() if self._job_pages else None
        sheet = str(entry["sheet"]) if entry is not None else self._active_sheet()
        ps = (entry or {}).get("setup") or self._bridge.get_page_setup(sheet)
        w_in = max(1.0, float(ps.get("paper_width_in", 8.5)))
        h_in = max(1.0, float(ps.get("paper_height_in", 11.0)))
        w_px = self._compute_preview_width_px(w_in, h_in)
        dpr = max(2.0, float(self.devicePixelRatioF()))
        img = render_print_page_image(
            self._bridge,
            sheet,
            self._current_page,
            width_px=w_px,
            print_areas=self._effective_selection(),
            page_entry=entry,
            dpr=dpr,
        )
        self._preview_image = img
        self.canvas_label.set_preview_image(img)
        self.canvas_label.set_margins(ps.get("margins") if self.margins_btn.isChecked() else None, (w_in, h_in))

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        if self._zoom_mode in ("fit_page", "fit_width"):
            self._render_current_page()

    def _on_zoom_combo_changed(self, _idx: int) -> None:
        val = self.zoom_combo.currentData()
        if isinstance(val, str) and val in ("fit_page", "fit_width"):
            self.set_zoom_mode(val)
        elif val is not None:
            self.set_zoom_percent(int(val))

    def open_page_setup(self) -> bool:
        """Open a single modal Page Setup dialog for the active preview sheet."""
        from hms_excel.ui.dialogs.page_setup_dialog import PageSetupDialog

        dlg = PageSetupDialog(
            self._bridge,
            sheet=self._active_sheet(),
            parent=self,
            show_preview_btn=False,
            lang=self._lang,
        )
        if dlg.exec():
            self.refresh()
            return True
        return False

    def _on_page_setup_clicked(self) -> None:
        self.open_page_setup()

    def _on_export_pdf_clicked(self) -> None:
        default_name = f"{Path(self._bridge.current_file_path or 'Book1').stem}.pdf"
        path, _ = QFileDialog.getSaveFileName(
            self,
            tr("Xuất vùng in ra PDF", "Export Print Area as PDF", "인쇄 영역을 PDF로 내보내기", lang=self._lang),
            default_name,
            "PDF Files (*.pdf)",
        )
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path = f"{path}.pdf"
        pages = self.export_pdf(path, all_sheets=None)
        if QApplication.platformName() != "offscreen":
            QMessageBox.information(
                self,
                tr("Đã xuất PDF", "PDF Exported", "PDF 내보내기 완료", lang=self._lang),
                tr(f"Đã xuất {pages} trang ra tệp:\n{path}", f"Exported {pages} page(s) to:\n{path}", f"{pages}페이지를 내보냈습니다:\n{path}", lang=self._lang),
            )

    def print_to_printer_instance(
        self,
        printer: QPrinter,
        *,
        respect_printer_layout: bool = False,
    ) -> int:
        waiting = QProgressDialog(
            "", tr("Hủy", "Cancel", "취소", lang=self._lang), 0, max(1, self._total_pages), self
        )
        waiting.setWindowTitle(tr("Đang in", "Printing", "인쇄 중", lang=self._lang))
        waiting.setWindowModality(Qt.WindowModality.WindowModal)
        waiting.setMinimumDuration(700)

        def progress(done: int, total: int) -> bool:
            waiting.setMaximum(total)
            waiting.setLabelText(tr(f"Đang in trang {done} / {total}", f"Printing page {done} of {total}", f"{total}페이지 중 {done}페이지 인쇄 중", lang=self._lang))
            waiting.setValue(done - 1)
            return not waiting.wasCanceled()

        try:
            return self._send_job(printer, respect_printer_layout, progress)
        finally:
            waiting.close()
            waiting.deleteLater()

    def _send_job(self, printer: QPrinter, respect_printer_layout: bool, progress: Callable[[int, int], bool]) -> int:
        return render_print_job_to_printer(
            printer,
            self._bridge,
            print_what=self._print_what,
            selection_ranges=self._effective_selection(),
            sheets=[self._sheet] if (self._sheet is not None and self._print_what == "active") else None,
            from_page=self._from_page,
            to_page=self._to_page,
            respect_printer_layout=respect_printer_layout,
            ignore_print_area=self._ignore_print_area,
            chart_id=self._chart_id,
            progress=progress,
        )

    def print_to_named_printer(
        self,
        printer_name: str | None = None,
        *,
        copies: int = 1,
        collate: bool = True,
        sides: str = "printer",
        from_page: int | None = None,
        to_page: int | None = None,
    ) -> int:
        """Print directly to ``printer_name`` (or default printer) honoring copies, collate, and range."""
        pinfo = (
            QPrinterInfo.printerInfo(printer_name)
            if printer_name
            else QPrinterInfo.defaultPrinter()
        )
        printer = (
            QPrinter(pinfo, QPrinter.PrinterMode.HighResolution)
            if not pinfo.isNull()
            else QPrinter(QPrinter.PrinterMode.HighResolution)
        )
        sheet = self._active_sheet()
        printer.setFullPage(True)
        printer.setPageLayout(page_layout_for_setup(self._bridge.get_page_setup(sheet)))
        printer.setFullPage(True)
        printer.setCopyCount(max(1, int(copies)))
        printer.setCollateCopies(bool(collate))
        if sides in _DUPLEX:
            printer.setDuplex(_DUPLEX[sides])
        eff_from = from_page if from_page is not None else self._from_page
        eff_to = to_page if to_page is not None else self._to_page
        if eff_from is not None or eff_to is not None:
            printer.setPrintRange(QPrinter.PrintRange.PageRange)
            printer.setFromTo(
                max(1, int(eff_from or 1)),
                max(1, int(eff_to or self._total_pages)),
            )
        return self.print_to_printer_instance(printer, respect_printer_layout=False)

    def _on_print_clicked(self) -> None:
        sheet = self._active_sheet()
        ps = self._bridge.get_page_setup(sheet)
        printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        init_layout = page_layout_for_setup(ps)
        printer.setFullPage(True)
        printer.setPageLayout(init_layout)
        printer.setFullPage(True)

        if self._from_page is not None or self._to_page is not None:
            printer.setPrintRange(QPrinter.PrintRange.PageRange)
            printer.setFromTo(
                max(1, int(self._from_page or 1)),
                max(1, int(self._to_page or self._total_pages)),
            )

        dlg = QPrintDialog(printer, self)
        dlg.setMinMax(1, self._total_pages)
        dlg.setOption(QAbstractPrintDialog.PrintDialogOption.PrintPageRange, True)
        dlg.setOption(QAbstractPrintDialog.PrintDialogOption.PrintCollateCopies, True)
        dlg.setOption(QAbstractPrintDialog.PrintDialogOption.PrintShowPageSize, True)
        if not dlg.exec():
            return

        after_layout = printer.pageLayout()
        user_changed_layout = (
            after_layout.orientation() != init_layout.orientation()
            or abs(after_layout.fullRectPoints().width() - init_layout.fullRectPoints().width()) > 2.0
            or abs(after_layout.fullRectPoints().height() - init_layout.fullRectPoints().height()) > 2.0
        )
        try:
            self.print_to_printer_instance(printer, respect_printer_layout=user_changed_layout)
        except OSError:
            self.report_printer_failure()

    def report_printer_failure(self) -> None:
        if not QPrinterInfo.availablePrinterNames():
            QMessageBox.warning(
                self,
                tr("CHƯA IN ĐƯỢC", "NOT PRINTED", "인쇄하지 못했습니다", lang=self._lang),
                tr(
                    "Máy tính này chưa có máy in nào. Hãy thêm máy in trong phần Cài đặt của Windows, hoặc bấm Xuất PDF.",
                    "This computer has no printer. Add one in the Settings of Windows, or use Export PDF.",
                    "이 컴퓨터에 프린터가 없습니다. Windows 설정에서 프린터를 추가하거나 PDF 내보내기를 사용하십시오.",
                    lang=self._lang,
                ),
            )
            return
        QMessageBox.warning(
            self,
            tr("CHƯA IN ĐƯỢC", "NOT PRINTED", "인쇄하지 못했습니다", lang=self._lang),
            tr("Máy in không nhận lệnh in.", "The printer did not accept the print job.", "프린터가 인쇄 작업을 받지 않았습니다.", lang=self._lang),
        )

    def _on_bridge_updated(self, _sheet: str) -> None:
        self.refresh()

    def _on_bridge_reset(self) -> None:
        self.refresh()


class PrintPreviewDialog(QDialog):
    """Standalone Print Preview modal dialog."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        parent: QWidget | None = None,
        *,
        sheet: str | None = None,
        lang: str | None = None,
    ) -> None:
        super().__init__(parent)
        self._lang: str = normalize_language(lang) if lang is not None else "en"
        self.setWindowTitle(tr("Xem trước khi in", "Print Preview", "인쇄 미리 보기", lang=self._lang))
        self.setFont(QFont(UI_FONT_FAMILY, UI_FONT_PT))
        self.resize(920, 700)

        layout = QVBoxLayout(self)
        self.preview_widget = PrintPreviewWidget(bridge, self, sheet=sheet, lang=self._lang)
        layout.addWidget(self.preview_widget, 1)

        bottom = QHBoxLayout()
        bottom.addStretch(1)
        self.close_btn = QPushButton(tr("Đóng", "Close", "닫기", lang=self._lang), self)
        self.close_btn.clicked.connect(self.accept)
        bottom.addWidget(self.close_btn)
        layout.addLayout(bottom)

    def set_language(self, lang: str) -> None:
        self._lang = normalize_language(lang)
        self.setWindowTitle(tr("Xem trước khi in", "Print Preview", "인쇄 미리 보기", lang=self._lang))
        self.close_btn.setText(tr("Đóng", "Close", "닫기", lang=self._lang))
        self.preview_widget.set_language(self._lang)

    def total_pages(self) -> int:
        return self.preview_widget.total_pages()

    def current_page(self) -> int:
        return self.preview_widget.current_page()

    def set_current_page(self, page: int) -> None:
        self.preview_widget.set_current_page(page)

    def zoom_percent(self) -> int:
        return self.preview_widget.zoom_percent()

    def set_zoom_percent(self, percent: int) -> None:
        self.preview_widget.set_zoom_percent(percent)

    def export_pdf(self, path: str | Path, *, all_sheets: bool | None = None) -> int:
        return self.preview_widget.export_pdf(path, all_sheets=all_sheets)
