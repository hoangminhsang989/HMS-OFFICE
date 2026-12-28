"""The print page of the File view: the printer, the settings and the real pages as they will be printed."""

from __future__ import annotations

from collections.abc import Sequence
from typing import Any

from PySide6.QtCore import QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import QPixmap, QWheelEvent
from PySide6.QtWidgets import (
    QComboBox,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from hms_office.common.i18n import t, tr
from hms_office.common.printing import PAPERS, PER_SHEET, PrintJob, PrintOptions, paper_key
from hms_office.common.theme import ui_font

_T3 = tuple[str, str, str]
_LABELS: dict[str, _T3] = {
    "printer": ("Máy in:", "Printer:", "프린터:"),
    "scope": ("Nội dung in:", "Print what:", "인쇄 대상:"),
    "pages": ("Trang:", "Pages:", "페이지:"),
    "sides": ("Mặt giấy:", "Sides:", "인쇄 면:"),
    "per_sheet": ("Trang trên một tờ:", "Pages per sheet:", "용지당 페이지:"),
    "scaling": ("Cỡ in:", "Size:", "크기:"),
    "color": ("Màu:", "Colour:", "색:"),
}
_SIDES: tuple[tuple[str, _T3], ...] = (
    ("printer", ("Theo máy in", "As the printer is set", "프린터 설정대로")),
    ("one", ("Một mặt", "One side", "단면")),
    ("long", ("Hai mặt, lật cạnh dài", "Both sides, long edge", "양면, 긴 쪽")),
    ("short", ("Hai mặt, lật cạnh ngắn", "Both sides, short edge", "양면, 짧은 쪽")),
)
_COLORS: tuple[tuple[str, _T3], ...] = (
    ("color", ("Theo tài liệu", "As in the document", "문서와 동일")),
    ("gray", ("Đen trắng", "Black and white", "흑백")),
)
_SCALINGS: tuple[tuple[str, _T3], ...] = (
    ("fit", ("Vừa khổ giấy", "Fit to paper", "용지에 맞춤")),
    ("real", ("Cỡ thật (100%)", "Actual size (100%)", "실제 크기 (100%)")),
)


class _Preview(QScrollArea):
    """Shows a sheet as large as there is room, or enlarged."""

    turned = Signal(int)
    resized = Signal()

    def __init__(self, parent: QWidget) -> None:
        super().__init__(parent)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setWidgetResizable(True)
        self.setMinimumSize(240, 260)
        self.setStyleSheet("QScrollArea { background: transparent; }")
        self.viewport().setAutoFillBackground(False)

    def sizeHint(self) -> QSize:
        return QSize(520, 560)

    def resizeEvent(self, event: Any) -> None:
        super().resizeEvent(event)
        self.resized.emit()

    def wheelEvent(self, event: QWheelEvent) -> None:
        bar = self.verticalScrollBar()
        down = event.angleDelta().y() < 0
        if bar.maximum() > 0 and not bar.value() == (bar.maximum() if down else 0):
            super().wheelEvent(event)
        elif event.angleDelta().y():
            self.turned.emit(1 if down else -1)
        event.accept()


class PrintPage(QWidget):
    print_now = Signal()
    print_dialog = Signal()
    export_pdf = Signal()
    #: The pages have to be made again
    changed = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._lang: str | None = None
        self._job: PrintJob | None = None
        self._sheet = 0
        self._message = ""
        self._scopes: Sequence[tuple[str, _T3]] = ()
        self._labels: dict[str, QLabel] = {}

        outer = QVBoxLayout(self)
        outer.setContentsMargins(24, 20, 24, 20)
        outer.setSpacing(12)
        self.heading = QLabel(t("bs.print_h"))
        self.heading.setFont(ui_font(13, bold=True))
        outer.addWidget(self.heading)
        split = QHBoxLayout()
        split.setSpacing(18)
        outer.addLayout(split, 1)

        side = QScrollArea(self)
        side.setFrameShape(QFrame.Shape.NoFrame)
        side.setWidgetResizable(True)
        side.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        side.setFixedWidth(372)
        side.setStyleSheet("QScrollArea { background: transparent; }")
        panel = QWidget(side)
        side.setWidget(panel)
        side.viewport().setAutoFillBackground(False)
        panel.setAutoFillBackground(False)
        split.addWidget(side)
        left = QVBoxLayout(panel)
        left.setContentsMargins(0, 0, 8, 0)
        left.setSpacing(10)

        top = QHBoxLayout()
        top.setSpacing(10)
        self.now_btn = QPushButton(t("bs.print_now"), panel)
        self.now_btn.setObjectName("BsPrimaryBtn")
        self.now_btn.setProperty("accent", True)
        self.now_btn.setFixedSize(118, 46)
        self.now_btn.clicked.connect(self.print_now)
        top.addWidget(self.now_btn)
        copies = QVBoxLayout()
        copies.setSpacing(2)
        self.copies_lbl = QLabel(t("bs.print_copies"), panel)
        self.copies_spin = QSpinBox(panel)
        self.copies_spin.setRange(1, 999)
        self.copies_spin.setFixedHeight(28)
        copies.addWidget(self.copies_lbl)
        copies.addWidget(self.copies_spin)
        top.addLayout(copies, 1)
        left.addLayout(top)

        row = QHBoxLayout()
        row.setSpacing(8)
        self.dialog_btn = QPushButton(t("bs.print_b"), panel)
        self.dialog_btn.clicked.connect(self.print_dialog)
        self.pdf_btn = QPushButton(t("bs.pdf_b"), panel)
        self.pdf_btn.clicked.connect(self.export_pdf)
        row.addWidget(self.dialog_btn, 1)
        row.addWidget(self.pdf_btn, 1)
        left.addLayout(row)

        card = QFrame(panel)
        card.setObjectName("BsCard")
        self._form = QFormLayout(card)
        self._form.setContentsMargins(12, 12, 12, 12)
        self._form.setSpacing(8)
        self._form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.ExpandingFieldsGrow)
        left.addWidget(card)
        left.addStretch(1)

        self.printer_combo = self._combo(card, "printer")
        self.scope_combo = self._combo(card, "scope")
        self.pages_edit = QLineEdit(card)
        self.pages_edit.setFixedHeight(26)
        self._add("pages", self.pages_edit)
        self.paper_lbl, self.paper_combo = QLabel(t("bs.print_paper"), card), self._combo(card)
        for key, (_size, name, _w, _h) in PAPERS.items():
            self.paper_combo.addItem(name, key)
        self._form.addRow(self.paper_lbl, self.paper_combo)
        self.orient_lbl, self.orient_combo = QLabel(t("bs.print_orient"), card), self._combo(card)
        self.orient_combo.addItem(t("bs.print_portrait"), "portrait")
        self.orient_combo.addItem(t("bs.print_landscape"), "landscape")
        self._form.addRow(self.orient_lbl, self.orient_combo)
        self.margins_lbl, self.margins_combo = QLabel(t("bs.print_margins"), card), self._combo(card)
        self._own_margins = False
        for key in ("normal", "narrow", "wide"):
            self.margins_combo.addItem("", key)
        self._form.addRow(self.margins_lbl, self.margins_combo)
        self.scaling_combo = self._combo(card, "scaling")
        self.per_sheet_combo = self._combo(card, "per_sheet")
        for n in PER_SHEET:
            self.per_sheet_combo.addItem(str(n), n)
        self.sides_combo = self._combo(card, "sides")
        self.color_combo = self._combo(card, "color")

        host = QFrame(self)
        host.setObjectName("BsPreviewHost")
        right = QVBoxLayout(host)
        right.setContentsMargins(14, 14, 14, 12)
        right.setSpacing(8)
        self.view = _Preview(host)
        self.preview_label = QLabel(t("bs.print_preview"), self.view)
        self.preview_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview_label.setWordWrap(True)
        self.view.setWidget(self.preview_label)
        self.view.turned.connect(lambda step: self.show_sheet(self._sheet + step))
        self.view.resized.connect(self._draw)
        right.addWidget(self.view, 1)
        nav = QHBoxLayout()
        nav.addStretch(1)
        self.back_btn, self.next_btn = QToolButton(host), QToolButton(host)
        self.back_btn.setText("◀")
        self.next_btn.setText("▶")
        self.back_btn.clicked.connect(lambda: self.show_sheet(self._sheet - 1))
        self.next_btn.clicked.connect(lambda: self.show_sheet(self._sheet + 1))
        self.caption = QLabel(t("bs.print_preview"), host)
        self.caption.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.caption.setMinimumWidth(130)
        self.zoom_btn = QToolButton(host)
        self.zoom_btn.setCheckable(True)
        self.zoom_btn.toggled.connect(self._draw)
        for w in (self.back_btn, self.caption, self.next_btn, self.zoom_btn):
            nav.addWidget(w)
        nav.addStretch(1)
        right.addLayout(nav)
        split.addWidget(host, 1)

        self._translate_lists()
        self.set_choices()
        for box in (self.scope_combo, self.paper_combo, self.orient_combo, self.margins_combo, self.scaling_combo, self.per_sheet_combo, self.color_combo):
            box.currentIndexChanged.connect(lambda _i: self.changed.emit())
        self.pages_edit.textChanged.connect(lambda _s: self.changed.emit())

    def _combo(self, parent: QWidget, label: str = "") -> QComboBox:
        box = QComboBox(parent)
        box.setMinimumWidth(195)
        box.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        box.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon)
        if label:
            self._add(label, box)
        return box

    def _add(self, key: str, field: QWidget) -> None:
        self._labels[key] = QLabel(tr(*_LABELS[key]), field.parentWidget())
        self._form.addRow(self._labels[key], field)

    # ---- what the program offers

    def set_choices(self, *, margins: bool = True, own_margins: bool = False, scaling: bool = False, scopes: Sequence[tuple[str, _T3]] = ()) -> None:
        """``own_margins``: the document has margins of its own, which are the first choice."""
        self._own_margins = own_margins
        self._scopes = scopes
        self._form.setRowVisible(self.margins_combo, margins)
        self._form.setRowVisible(self.scaling_combo, scaling)
        self._form.setRowVisible(self.scope_combo, bool(scopes))
        self._translate_lists()

    def set_language(self, lang: str) -> None:
        self._lang = lang
        self.heading.setText(t("bs.print_h", lang=lang))
        self.now_btn.setText(t("bs.print_now", lang=lang))
        self.copies_lbl.setText(t("bs.print_copies", lang=lang))
        self.dialog_btn.setText(t("bs.print_b", lang=lang))
        self.pdf_btn.setText(t("bs.pdf_b", lang=lang))
        self.paper_lbl.setText(t("bs.print_paper", lang=lang))
        self.orient_lbl.setText(t("bs.print_orient", lang=lang))
        self.margins_lbl.setText(t("bs.print_margins", lang=lang))
        for key, label in self._labels.items():
            label.setText(tr(*_LABELS[key], lang=lang))
        self._translate_lists()
        self._draw()

    def _translate_lists(self) -> None:
        lang = self._lang
        first = tr("Theo tài liệu", "As in the document", "문서와 동일", lang=lang) if self._own_margins else t("bs.print_margin_normal", lang=lang)
        self._fill(self.margins_combo, [("normal", first), ("narrow", t("bs.print_margin_narrow", lang=lang)), ("wide", t("bs.print_margin_wide", lang=lang))])
        self._fill(self.orient_combo, [("portrait", t("bs.print_portrait", lang=lang)), ("landscape", t("bs.print_landscape", lang=lang))])
        for box, items in ((self.sides_combo, _SIDES), (self.color_combo, _COLORS), (self.scaling_combo, _SCALINGS), (self.scope_combo, self._scopes)):
            self._fill(box, [(key, tr(*names, lang=lang)) for key, names in items])
        self.pages_edit.setPlaceholderText(tr("Tất cả, hoặc ví dụ 1-3, 5", "All, or for example 1-3, 5", "모두 또는 예: 1-3, 5", lang=lang))
        self.zoom_btn.setText(tr("Phóng to", "Enlarge", "확대", lang=lang))

    @staticmethod
    def _fill(box: QComboBox, items: Sequence[tuple[str, str]]) -> None:
        chosen = box.currentData()
        with QSignalBlocker(box):
            box.clear()
            for key, name in items:
                box.addItem(name, key)
            box.setCurrentIndex(max(0, box.findData(chosen)) if items else -1)

    # ---- choices of the user

    def load_printers(self) -> None:
        from PySide6.QtPrintSupport import QPrinterInfo

        names, default = QPrinterInfo.availablePrinterNames(), QPrinterInfo.defaultPrinterName()
        chosen = self.printer_combo.currentData() or default
        with QSignalBlocker(self.printer_combo):
            self.printer_combo.clear()
            for name in names:
                mark = tr(" (mặc định)", " (default)", " (기본값)", lang=self._lang) if name == default else ""
                self.printer_combo.addItem(name + mark, name)
            if not names:
                self.printer_combo.addItem(tr("Máy này chưa có máy in", "This computer has no printer", "프린터가 없습니다", lang=self._lang), "")
            self.printer_combo.setCurrentIndex(max(0, self.printer_combo.findData(chosen)))
        self._enable()

    def settings(self) -> dict[str, object]:
        return {
            "copies": int(self.copies_spin.value()),
            "paper": str(self.paper_combo.currentData() or "a4"),
            "orientation": str(self.orient_combo.currentData() or "portrait"),
            "margins": str(self.margins_combo.currentData() or "normal"),
            "printer": str(self.printer_combo.currentData() or ""),
            "pages": self.pages_edit.text().strip(),
            "per_sheet": int(self.per_sheet_combo.currentData() or 1),
            "sides": str(self.sides_combo.currentData() or "printer"),
            "gray": self.color_combo.currentData() == "gray",
            "scaling": str(self.scaling_combo.currentData() or "fit"),
            "scope": str(self.scope_combo.currentData() or ""),
        }

    @staticmethod
    def options(settings: dict[str, Any]) -> PrintOptions:
        return PrintOptions(
            copies=int(settings.get("copies", 1)),
            pages=str(settings.get("pages", "")),
            per_sheet=int(settings.get("per_sheet", 1)),
            sides=str(settings.get("sides", "printer")),
            gray=bool(settings.get("gray", False)),
        )

    def set_document_paper(self, width_mm: float, height_mm: float, *, lang: str | None = None) -> None:
        """Start with the paper of the document."""
        with QSignalBlocker(self.paper_combo), QSignalBlocker(self.orient_combo):
            old = self.paper_combo.findData("document")
            if old >= 0:
                self.paper_combo.removeItem(old)
            key = paper_key(width_mm, height_mm)
            if key == "document":
                short, long = sorted((width_mm, height_mm))
                name = tr("Theo tài liệu", "As in the document", "문서와 동일", lang=lang) + f" ({short:.0f} × {long:.0f} mm)"
                self.paper_combo.addItem(name, key)
            self.paper_combo.setCurrentIndex(self.paper_combo.findData(key))
            self.orient_combo.setCurrentIndex(self.orient_combo.findData("landscape" if width_mm > height_mm else "portrait"))

    # ---- preview

    def set_job(self, job: PrintJob | None, message: str = "") -> None:
        """The sheets to show, or what keeps the document from being printed."""
        self._job, self._message = job if job else None, message
        self._sheet = max(0, min(self._sheet, len(job) - 1)) if job else 0
        self._draw()
        self._enable()

    def show_sheet(self, number: int) -> None:
        if self._job is not None and 0 <= number < len(self._job) and number != self._sheet:
            self._sheet = number
            self._draw()
            self.view.verticalScrollBar().setValue(0)

    def _enable(self) -> None:
        ready = self._job is not None
        self.now_btn.setEnabled(ready and bool(self.printer_combo.currentData()))
        self.dialog_btn.setEnabled(ready)
        self.pdf_btn.setEnabled(ready)

    def _draw(self, *_: object) -> None:
        job = self._job
        self.back_btn.setEnabled(job is not None and self._sheet > 0)
        self.next_btn.setEnabled(job is not None and self._sheet + 1 < len(job))
        self.zoom_btn.setEnabled(job is not None)
        if job is None:
            self.preview_label.setPixmap(QPixmap())
            self.preview_label.setText(self._message or tr("Không có gì để in.", "There is nothing to print.", "인쇄할 내용이 없습니다.", lang=self._lang))
            self.caption.setText("")
            return
        ratio = self.devicePixelRatioF()
        room = self.view.maximumViewportSize() - QSize(6, 6)
        if self.zoom_btn.isChecked():
            room = QSize(max(room.width() - 20, 1100), 20000)
        picture = job.picture(self._sheet, max(60, round(room.width() * ratio)), max(60, round(room.height() * ratio)))
        shown = QPixmap.fromImage(picture)
        shown.setDevicePixelRatio(ratio)
        self.preview_label.setPixmap(shown)
        n = len(job)
        self.caption.setText(tr(f"Tờ {self._sheet + 1} / {n}", f"Sheet {self._sheet + 1} of {n}", f"{self._sheet + 1} / {n}장", lang=self._lang))
