"""Printing for every program of the suite: the preview and the printer get the same drawing.

A program describes its document as `PrintPages`. This module puts these pages on sheets, for the
preview, for a printer and for a PDF file, with the choices of the user (`PrintOptions`).
"""

from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass
import heapq
import re
from typing import Any

from PySide6.QtCore import QMarginsF, QPointF, QRectF, QSizeF, Qt
from PySide6.QtGui import (
    QAbstractTextDocumentLayout,
    QColor,
    QFont,
    QFontMetricsF,
    QImage,
    QPageLayout,
    QPagedPaintDevice,
    QPageSize,
    QPainter,
    QPen,
    QTextDocument,
    QTextLayout,
    QTextOption,
)
from PySide6.QtPrintSupport import QPrinter

from hms_office.common.i18n import tr
from hms_office.common.safe_files import UserFileError

_Size = QPageSize.PageSizeId
#: key: Qt size, name for the list, width and height in mm
PAPERS: dict[str, tuple[QPageSize.PageSizeId, str, float, float]] = {
    "a4": (_Size.A4, "A4 (210 × 297 mm)", 210.0, 297.0),
    "a3": (_Size.A3, "A3 (297 × 420 mm)", 297.0, 420.0),
    "a5": (_Size.A5, "A5 (148 × 210 mm)", 148.0, 210.0),
    "a6": (_Size.A6, "A6 (105 × 148 mm)", 105.0, 148.0),
    "b4": (_Size.JisB4, "B4 (257 × 364 mm)", 257.0, 364.0),
    "b5": (_Size.JisB5, "B5 (182 × 257 mm)", 182.0, 257.0),
    "letter": (_Size.Letter, "Letter (8.5 × 11 in)", 215.9, 279.4),
    "legal": (_Size.Legal, "Legal (8.5 × 14 in)", 215.9, 355.6),
    "tabloid": (_Size.Tabloid, "Tabloid (11 × 17 in)", 279.4, 431.8),
    "a2": (_Size.A2, "A2 (420 × 594 mm)", 420.0, 594.0),
    "a1": (_Size.A1, "A1 (594 × 841 mm)", 594.0, 841.0),
    "a0": (_Size.A0, "A0 (841 × 1189 mm)", 841.0, 1189.0),
}
MARGINS = {
    "normal": QMarginsF(20.0, 20.0, 20.0, 20.0),
    "narrow": QMarginsF(10.0, 10.0, 10.0, 10.0),
    "wide": QMarginsF(32.0, 24.0, 32.0, 24.0),
}
#: Pages on one sheet: across and down when the pages stand upright
_GRIDS = {1: (1, 1), 2: (2, 1), 4: (2, 2), 6: (3, 2), 9: (3, 3)}
PER_SHEET = tuple(_GRIDS)
#: Lengths of text documents are counted in this many units to the inch
_UNIT = 96.0


def paper_key(width_mm: float, height_mm: float) -> str:
    """The name of a paper in `PAPERS`, however it lies, or `document`."""
    short, long = sorted((width_mm, height_mm))
    return next((k for k, (_i, _n, w, h) in PAPERS.items() if abs(w - short) < 2 and abs(h - long) < 2), "document")


def sheet_layout(paper: str, landscape: bool, margins: str = "normal", own: tuple[float, float] | None = None) -> QPageLayout:
    """``own``: size in mm of the paper called `document`."""
    if paper == "document" and own is not None:
        size = QPageSize(QSizeF(*sorted(own)), QPageSize.Unit.Millimeter, "", QPageSize.SizeMatchPolicy.FuzzyMatch)
    else:
        size = QPageSize(PAPERS.get(paper, PAPERS["a4"])[0])
    turned = QPageLayout.Orientation.Landscape if landscape else QPageLayout.Orientation.Portrait
    return QPageLayout(size, turned, MARGINS.get(margins, MARGINS["normal"]), QPageLayout.Unit.Millimeter)


def without_margins(layout: QPageLayout) -> QPageLayout:
    """The same paper for a drawing that uses all of it."""
    out = QPageLayout(layout.pageSize(), layout.orientation(), QMarginsF(0, 0, 0, 0))
    out.setMode(QPageLayout.Mode.FullPageMode)
    return out


def parse_page_range(text: str, count: int) -> list[int]:
    """`2-4, 7` as indexes from 0, each page once and in the order given. Empty means all pages."""
    pages: list[int] = []
    for part in re.split(r"[,;]", text):
        part = part.strip()
        if not part:
            continue
        found = re.fullmatch(r"(\d*)\s*(?:([-–—])\s*(\d*))?", part)
        if found is None or not (found[1] or found[3]):
            raise ValueError(part)
        first = int(found[1] or 1)
        last = int(found[3] or count) if found[2] else first
        if not 1 <= first <= count or last < first:
            raise ValueError(part)
        pages += range(first - 1, min(last, count))
    if not pages and text.strip(" ,;"):
        raise ValueError(text)
    return list(dict.fromkeys(pages)) or list(range(count))


class PrintPages:
    """The pages of a document. ``paint`` draws a page with its whole paper, margins included, on ``sheet``."""

    def __init__(self, layout: QPageLayout, count: int) -> None:
        self._layout = layout
        self.count = count

    def layout(self, _index: int) -> QPageLayout:
        return self._layout

    def paint(self, painter: QPainter, index: int, sheet: QRectF) -> None:
        raise NotImplementedError


class DrawnPages(PrintPages):
    """Pages that a function draws."""

    def __init__(self, layout: QPageLayout, count: int, draw: Callable[[QPainter, int, QRectF], None]) -> None:
        super().__init__(layout, count)
        self._draw = draw

    def paint(self, painter: QPainter, index: int, sheet: QRectF) -> None:
        self._draw(painter, index, sheet)


def inside_margins(layout: QPageLayout, sheet: QRectF) -> QRectF:
    """The part of ``sheet`` between the margins of ``layout``."""
    full, area = layout.fullRect(QPageLayout.Unit.Point), layout.paintRect(QPageLayout.Unit.Point)
    if layout.mode() == QPageLayout.Mode.FullPageMode:
        m = layout.margins(QPageLayout.Unit.Point)
        area = full.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
    k = sheet.width() / full.width()
    return QRectF(sheet.left() + area.left() * k, sheet.top() + area.top() * k, area.width() * k, area.height() * k)


def text_area(layout: QPageLayout) -> QSizeF:
    """The room between the margins in the units of a text document, 1/96 inch."""
    area = inside_margins(layout, layout.fullRect(QPageLayout.Unit.Point))
    return QSizeF(area.width() * _UNIT / 72, area.height() * _UNIT / 72)


class TextPages(PrintPages):
    """A text document as pages, black on white, with the page numbers at the bottom."""

    def __init__(self, layout: QPageLayout, doc: QTextDocument) -> None:
        self._doc = doc
        # Measured without a screen, so that lines break at the same place everywhere
        self._device = QImage(1, 1, QImage.Format.Format_RGB32)
        self._device.setDotsPerMeterX(round(_UNIT / 0.0254))
        self._device.setDotsPerMeterY(round(_UNIT / 0.0254))
        doc.setUndoRedoEnabled(False)
        doc.setUseDesignMetrics(True)
        doc.setDocumentMargin(0)
        doc.documentLayout().setPaintDevice(self._device)
        doc.setPageSize(text_area(layout))
        super().__init__(layout, max(1, doc.pageCount()))

    def paint(self, painter: QPainter, index: int, sheet: QRectF) -> None:
        area = inside_margins(self._layout, sheet)
        size = self._doc.pageSize()
        k = area.width() / size.width()
        part = QRectF(0, index * size.height(), size.width(), size.height())
        painter.save()
        painter.translate(area.topLeft())
        painter.scale(k, k)
        painter.save()
        painter.translate(0, -part.top())
        painter.setClipRect(part, Qt.ClipOperation.IntersectClip)
        context = QAbstractTextDocumentLayout.PaintContext()
        context.clip = part
        context.palette.setColor(context.palette.ColorRole.Text, QColor("#000000"))
        self._doc.documentLayout().draw(painter, context)
        painter.restore()
        paint_page_number(painter, size, (sheet.bottom() - area.bottom()) / k, index, self.count)
        painter.restore()


class TablePages(PrintPages):
    """A table with a title. Its heading comes back on every page; long texts go on in further lines.

    Not a `QTextDocument`: that needs many seconds for some thousand rows.
    """

    def __init__(
        self,
        layout: QPageLayout,
        title: str,
        columns: Sequence[str],
        rows: Sequence[Sequence[Any]],
        *,
        note: str = "",
        shown: Callable[[Any], str] = str,
    ) -> None:
        self._title, self._note = title, note
        self._size = text_area(layout)
        self._columns = [str(c) for c in columns]
        # Measured without a screen, so that lines break at the same place everywhere
        self._device = QImage(1, 1, QImage.Format.Format_RGB32)
        self._device.setDotsPerMeterX(round(_UNIT / 0.0254))
        self._device.setDotsPerMeterY(round(_UNIT / 0.0254))
        self._right = [bool(rows) and all(isinstance(r[c], (int, float, type(None))) for r in rows if c < len(r)) for c in range(len(columns))]
        texts = [["" if v is None else shown(v) for v in row] for row in rows]
        for size in (13, 12, 11, 10, 9, 8):  # smaller letters for many columns
            self._fonts(size)
            wanted = self._wanted_widths(texts)
            # Long texts take several lines instead of making all letters small
            if sum(min(w, self._size.width() * 0.35) for w in wanted) <= self._size.width():
                break
        self._widths = self._share(wanted)
        self._head = self._wrap(self._columns, self._bold)
        self._head_height = self._height(self._head)
        self._top = 58.0 if title or note else 0.0
        self._pages: list[list[tuple[int, list[list[str]]]]] = [[]]
        self._fill(texts)
        super().__init__(layout, len(self._pages))

    def _fonts(self, size: int) -> None:
        self._font = QFont("Segoe UI")
        self._font.setPixelSize(size)
        self._font.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
        self._bold = QFont(self._font)
        self._bold.setBold(True)
        self._metrics = QFontMetricsF(self._font, self._device)
        self._bold_metrics = QFontMetricsF(self._bold, self._device)
        self._line = self._metrics.height()
        self._pad = size * 0.45

    def _wanted_widths(self, texts: list[list[str]]) -> list[float]:
        wanted = []
        for c, name in enumerate(self._columns):
            # The longest texts of the column say how wide it is
            cells = heapq.nlargest(20, {r[c] for r in texts if c < len(r)}, key=len)
            widths = [self._metrics.horizontalAdvance(line) for cell in cells for line in cell.split("\n")[:50]]
            wanted.append(max([self._bold_metrics.horizontalAdvance(name), *widths]) + 2 * self._pad + 1)
        return wanted

    def _share(self, wanted: list[float]) -> list[float]:
        """The room of the page for the columns; only the wide ones have to give something away."""
        room = self._size.width()
        if sum(wanted) <= room:
            return [w * room / sum(wanted) for w in wanted]
        widths, left, open_ = [0.0] * len(wanted), room, sorted(range(len(wanted)), key=wanted.__getitem__)
        while open_:
            fair = left / len(open_)
            c = open_.pop(0)
            widths[c] = min(wanted[c], fair)
            left -= widths[c]
        return widths

    def _wrap(self, row: Sequence[str], font: QFont | None = None) -> list[list[str]]:
        metrics = self._metrics if font is None else self._bold_metrics
        cells = []
        for text, width in zip(row, self._widths):
            room = max(1.0, width - 2 * self._pad)
            if "\n" not in text and metrics.horizontalAdvance(text) <= room:
                cells.append([text])
                continue
            lines: list[str] = []
            for part in text.splitlines() or [""]:
                block = QTextLayout(part, font or self._font, self._device)
                option = QTextOption()
                option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
                block.setTextOption(option)
                block.beginLayout()
                raw = part.encode("utf-16-le")  # Qt counts in units of UTF-16
                while (line := block.createLine()).isValid():
                    line.setLineWidth(room)
                    start = line.textStart() * 2
                    lines.append(raw[start : start + line.textLength() * 2].decode("utf-16-le", "replace").rstrip())
                block.endLayout()
                if not part:
                    lines.append("")
            cells.append(lines or [""])
        return cells

    def _height(self, cells: list[list[str]]) -> float:
        return max((len(c) for c in cells), default=1) * self._line + 2 * self._pad

    def _fill(self, texts: list[list[str]]) -> None:
        full = self._size.height() - self._head_height
        most = max(1, int((full - 2 * self._pad) / self._line))  # lines that a page can hold
        left = full - self._top
        for number, row in enumerate(texts):
            cells = self._wrap(row)
            lines = max((len(c) for c in cells), default=1)
            for start in range(0, lines, most):  # a row longer than a page goes on on the next one
                piece = [c[start : start + most] for c in cells] if lines > most else cells
                height = self._height(piece)
                if height > left and self._pages[-1]:
                    self._pages.append([])
                    left = full
                self._pages[-1].append((number, piece))
                left -= height

    def paint(self, painter: QPainter, index: int, sheet: QRectF) -> None:
        area = inside_margins(self._layout, sheet)
        k = area.width() / self._size.width()
        painter.save()
        painter.translate(area.topLeft())
        painter.scale(k, k)
        y = 0.0
        if index == 0 and self._top:
            big = QFont(self._bold)
            big.setPixelSize(20)
            painter.setFont(big)
            painter.setPen(QColor("#000000"))
            left = Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
            title = QFontMetricsF(big, self._device).elidedText(self._title, Qt.TextElideMode.ElideRight, self._size.width())
            painter.drawText(QRectF(0, 0, self._size.width(), 28), left, title)
            painter.setFont(self._font)
            painter.setPen(QColor("#605E5C"))
            painter.drawText(QRectF(0, 28, self._size.width(), 20), left, self._note)
            y = self._top
        y = self._paint_row(painter, y, self._head_height, self._head, self._bold, QColor("#EDEBE9"))
        for number, cells in self._pages[index]:
            y = self._paint_row(painter, y, self._height(cells), cells, self._font, QColor("#F8F7F6") if number % 2 else None)
        painter.setFont(self._font)
        paint_page_number(painter, self._size, (sheet.bottom() - area.bottom()) / k, index, self.count)
        painter.restore()

    def _paint_row(self, painter: QPainter, y: float, height: float, cells: list[list[str]], font: QFont, fill: QColor | None) -> float:
        if fill is not None:
            painter.fillRect(QRectF(0, y, sum(self._widths), height), fill)
        painter.setFont(font)
        metrics = self._metrics if font is self._font else self._bold_metrics
        x = 0.0
        for c, width in enumerate(self._widths):
            painter.setPen(QPen(QColor("#A0A0A0"), 0.7))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(QRectF(x, y, width, height))
            painter.setPen(QColor("#000000"))
            for n, line in enumerate(cells[c] if c < len(cells) else ()):
                start = x + self._pad
                if self._right[c]:
                    start = x + width - self._pad - metrics.horizontalAdvance(line)
                painter.drawText(QPointF(start, y + self._pad + n * self._line + metrics.ascent()), line)
            x += width
        return y + height


def paint_page_number(painter: QPainter, size: QSizeF, below: float, index: int, count: int) -> None:
    """In the margin under the text, if there is room."""
    if below <= 24:
        return
    font = QFont("Segoe UI")
    font.setPixelSize(12)
    painter.setFont(font)
    painter.setPen(QColor("#605E5C"))
    painter.drawText(QRectF(0, size.height() + below / 2 - 10, size.width(), 20), Qt.AlignmentFlag.AlignCenter, f"{index + 1} / {count}")


@dataclass
class PrintOptions:
    copies: int = 1
    collate: bool = True
    pages: str = ""
    per_sheet: int = 1
    #: ``printer``: as the printer is set up, or ``one``, ``long``, ``short``
    sides: str = "printer"
    gray: bool = False


_DUPLEX = {
    "one": QPrinter.DuplexMode.DuplexNone,
    "long": QPrinter.DuplexMode.DuplexLongSide,
    "short": QPrinter.DuplexMode.DuplexShortSide,
}


class PrintJob:
    """Pages on sheets."""

    def __init__(self, pages: PrintPages, options: PrintOptions | None = None) -> None:
        self.pages = pages
        self.options = options or PrintOptions()
        numbers = parse_page_range(self.options.pages, pages.count) if pages.count else []
        n = self.options.per_sheet if self.options.per_sheet in _GRIDS else 1
        self._n = n
        self.sheets: list[list[int]] = [numbers[i : i + n] for i in range(0, len(numbers), n)]

    def __len__(self) -> int:
        return len(self.sheets)

    def layout(self, number: int) -> QPageLayout:
        """The paper of a sheet."""
        own = self.pages.layout(self.sheets[number][0])
        across, down = _GRIDS[self._n]
        if self._n == 1:
            return own
        out = without_margins(own)
        if across != down:
            upright = own.orientation() == QPageLayout.Orientation.Portrait
            out.setOrientation(QPageLayout.Orientation.Landscape if upright else QPageLayout.Orientation.Portrait)
        return out

    def paint(self, painter: QPainter, number: int, sheet: QRectF) -> None:
        """Draw a sheet on ``sheet``, which has the proportions of its paper."""
        numbers = self.sheets[number]
        if self._n == 1:
            self._paint_page(painter, numbers[0], sheet)
            return
        across, down = _GRIDS[self._n]
        if self.pages.layout(numbers[0]).orientation() == QPageLayout.Orientation.Landscape:
            across, down = down, across
        mm = sheet.width() / self.layout(number).fullRect(QPageLayout.Unit.Millimeter).width()
        edge, gap = 6 * mm, 4 * mm
        w = (sheet.width() - 2 * edge - (across - 1) * gap) / across
        h = (sheet.height() - 2 * edge - (down - 1) * gap) / down
        for place, index in enumerate(numbers):
            cell = QRectF(sheet.left() + edge + place % across * (w + gap), sheet.top() + edge + place // across * (h + gap), w, h)
            own = self.pages.layout(index).fullRect(QPageLayout.Unit.Point).size()
            target = _centred(own, cell, cell.width())
            self._paint_page(painter, index, target)
            painter.setPen(QPen(QColor("#A0A0A0"), 0.2 * mm))
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.drawRect(target)

    def _paint_page(self, painter: QPainter, index: int, target: QRectF) -> None:
        painter.save()
        painter.setClipRect(target, Qt.ClipOperation.IntersectClip)
        self.pages.paint(painter, index, target)
        painter.restore()

    def picture(self, number: int, width: int, height: int) -> QImage:
        """The sheet as large as fits into ``width`` × ``height`` pixels."""
        size = self.layout(number).fullRect(QPageLayout.Unit.Point).size()
        k = min(width / size.width(), height / size.height())
        out = QImage(max(1, round(size.width() * k)), max(1, round(size.height() * k)), QImage.Format.Format_RGB32)
        out.fill(QColor("#FFFFFF"))
        painter = QPainter(out)
        painter.setRenderHints(
            QPainter.RenderHint.Antialiasing | QPainter.RenderHint.TextAntialiasing | QPainter.RenderHint.SmoothPixmapTransform
        )
        self.paint(painter, number, QRectF(out.rect()))
        painter.end()
        return out.convertToFormat(QImage.Format.Format_Grayscale8) if self.options.gray else out

    def _order(self, device: QPagedPaintDevice) -> list[int]:
        """The sheets in the order they go to ``device``; -1 is an empty side."""
        order = list(range(len(self.sheets)))
        if not isinstance(device, QPrinter):
            return order
        if device.pageOrder() == QPrinter.PageOrder.LastPageFirst:
            order.reverse()
        copies = max(1, device.copyCount())
        if copies == 1 or device.supportsMultipleCopies():  # the printer makes them itself
            return order
        if not device.collateCopies():
            return [n for n in order for _ in range(copies)]
        both = device.duplex() in (QPrinter.DuplexMode.DuplexLongSide, QPrinter.DuplexMode.DuplexShortSide)
        if both and len(order) % 2:  # the next copy starts on a sheet of its own
            return ((order + [-1]) * copies)[:-1]
        return order * copies

    def set_up(self, printer: QPrinter) -> None:
        """Give the choices of the user to ``printer``."""
        printer.setCopyCount(max(1, self.options.copies))
        printer.setCollateCopies(self.options.collate)
        if self.options.sides in _DUPLEX:
            printer.setDuplex(_DUPLEX[self.options.sides])
        if self.options.gray:
            printer.setColorMode(QPrinter.ColorMode.GrayScale)
        if self.sheets:
            printer.setPageLayout(self.layout(0))

    def send(self, device: QPagedPaintDevice, progress: Callable[[int, int], bool] | None = None) -> int:
        """Print, and return the number of sides, or 0 if ``progress`` told to stop by returning ``False``."""
        order = self._order(device)
        if not order:
            return 0
        painter = QPainter()
        now: QPageLayout | None = None
        try:
            for done, number in enumerate(order):
                if progress is not None and not progress(done, len(order)):
                    painter.end()
                    if isinstance(device, QPrinter):
                        device.abort()
                    return 0
                if number >= 0:
                    wanted = without_margins(self.layout(number))
                    if now is None or not wanted.isEquivalentTo(now):
                        device.setPageLayout(wanted)
                        now = wanted
                if isinstance(device, QPrinter):
                    device.setFullPage(True)
                if not done:
                    if not painter.begin(device):
                        raise UserFileError(
                            tr("Máy in không nhận lệnh in.", "The printer did not accept the print job.", "프린터가 인쇄 작업을 받지 않았습니다.")
                        )
                elif not device.newPage():
                    raise UserFileError(tr("Máy in dừng giữa chừng.", "The printer stopped half way.", "프린터가 도중에 멈췄습니다."))
                if number < 0:
                    continue
                paper = QRectF(device.pageLayout().fullRectPixels(device.logicalDpiX()))
                paper.moveTo(0, 0)
                size = wanted.fullRect(QPageLayout.Unit.Point).size()
                painter.save()
                painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
                if (paper.width() > paper.height()) != (size.width() > size.height()):
                    # Windows keeps the direction of the first page for the whole job: turn the drawing instead
                    painter.translate(paper.width(), 0)
                    painter.rotate(90)
                    paper = QRectF(0, 0, paper.height(), paper.width())
                # The real size, or smaller if the printer has only smaller paper
                self.paint(painter, number, _centred(size, paper, size.width() * device.logicalDpiX() / 72))
                painter.restore()
        finally:
            if painter.isActive():
                painter.end()
        return len(order)


def _centred(size: QSizeF, area: QRectF, widest: float) -> QRectF:
    """A page of ``size`` in the middle of ``area``, no wider than ``widest``."""
    k = min(area.width() / size.width(), area.height() / size.height(), widest / size.width())
    w, h = size.width() * k, size.height() * k
    return QRectF(area.left() + (area.width() - w) / 2, area.top() + (area.height() - h) / 2, w, h)
