"""What a page shows beside the letters: borders of paragraphs, leaders of tabs, line numbers and big first letters.

Qt lays the text out and knows none of these.  The editor and the printed pages paint them with the same functions.
"""

from __future__ import annotations

from collections.abc import Iterator
from dataclasses import dataclass
import json
import math
from typing import Any

from PySide6.QtCore import QPointF, QRectF, Qt, QUrl
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetricsF,
    QImage,
    QPainter,
    QPen,
    QTextBlock,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFrameFormat,
    QTextImageFormat,
    QTextLine,
)

_BORDER, _BOTTOM_ONLY, _BORDER_STYLE = 0x100000 + 3, 0x100000 + 8, 0x100000 + 27
_RIGHT_TAB, _RIGHT_LEADER, _TABS = 0x100000 + 10, 0x100000 + 11, 0x100000 + 95
_CAP_LINES, NO_NUMBER, _HIDDEN = 0x100000 + 16, 0x100000 + 46, 0x100000 + 31
_LEADERS = {"dot": ".", "hyphen": "-", "underscore": "_", "heavy": "_", "middleDot": "·"}
_PENS = {"dashed": Qt.PenStyle.DashLine, "dotted": Qt.PenStyle.DotLine}


def text_lines(block: QTextBlock) -> Iterator[QTextLine]:
    layout = block.layout()
    for index in range(layout.lineCount()):
        yield layout.lineAt(index)


def fragments(block: QTextBlock) -> list[Any]:
    out = []
    it = block.begin()
    while not it.atEnd():
        out.append(it.fragment())
        it += 1
    return out


def _in_pixels(font: QFont, points: float, doc: QTextDocument, p: QPainter) -> QFont:
    """A printer has another number of dots per inch than the layout that the painter shows."""
    device = doc.documentLayout().paintDevice() or p.device()
    out = QFont(font)
    out.setPixelSize(max(1, round(points * device.logicalDpiY() / 72)))
    return out


def shown_text(block: QTextBlock) -> str:
    """The text with blanks in place of hidden letters."""
    text = block.text()
    for piece in fragments(block):
        if piece.charFormat().property(_HIDDEN):
            at = piece.position() - block.position()
            text = text[:at] + " " * piece.length() + text[at + piece.length() :]
    return text


class Marked:
    """The paragraphs of a document that need more than their letters, found once for all its pages."""

    def __init__(self, doc: QTextDocument) -> None:
        self.bordered: list[QTextBlock] = []
        self.tabbed: list[QTextBlock] = []
        block = doc.begin()
        while block.isValid():
            form = block.blockFormat()
            if form.property(_BORDER):
                self.bordered.append(block)
            if (form.property(_TABS) or form.property(_RIGHT_LEADER)) and "\t" in block.text():
                self.tabbed.append(block)
            block = block.next()


# Borders


def border_room(block: QTextBlock) -> tuple[float, float]:
    """The points that the border takes above and below the paragraph."""
    key = _border_key(block)
    if key is None:
        return 0.0, 0.0
    first = _border_key(block.previous()) != key if block.previous().isValid() else True
    last = _border_key(block.next()) != key if block.next().isValid() else True
    thick = 4.6 if key[2] == "double" else 1.6
    return thick if first and not key[1] else 0.0, thick if last else 0.0


@dataclass
class _Box:
    key: tuple[Any, ...]
    left: float
    right: float
    top: float
    bottom: float


def _border_key(block: QTextBlock) -> tuple[Any, ...] | None:
    form = block.blockFormat()
    color = str(form.property(_BORDER) or "").strip()
    if not color:
        return None
    return (color, bool(form.property(_BOTTOM_ONLY)), str(form.property(_BORDER_STYLE) or "single").lower())


def _boxes(doc: QTextDocument, blocks: list[QTextBlock], clip: QRectF) -> list[_Box]:
    """Neighbours with the same border and the same indents share one box, on each page."""
    layout, height = doc.documentLayout(), doc.pageSize().height()
    boxes: list[_Box] = []
    before: tuple[int, int] | None = None  # block and page of the last box
    for block in blocks:
        key = _border_key(block)
        if key is not None and layout.blockBoundingRect(block).intersects(clip.adjusted(-1e4, -200, 1e4, 200)):
            origin = layout.blockBoundingRect(block).topLeft()
            table = QTextCursor(block).currentTable()
            for line in text_lines(block):
                top = origin.y() + line.y()
                page = int((top + 1) // height) if height > 0 else 0
                left, right = origin.x() + line.x(), origin.x() + line.x() + line.width()
                last = boxes[-1] if boxes else None
                near = before is not None and before[1] == page and before[0] in (block.blockNumber(), block.blockNumber() - 1)
                same = last is not None and last.key[:3] == key and last.key[3] == (table.firstPosition() if table else -1)
                if near and same and (before[0] == block.blockNumber() or (abs(last.right - right) < 2 and abs(last.left - left) < 2)):
                    last.left, last.right = min(last.left, left), max(last.right, right)
                    last.bottom = top + line.height()
                else:
                    boxes.append(_Box((*key, table.firstPosition() if table else -1), left, right, top, top + line.height()))
                before = (block.blockNumber(), page)
    return boxes


def paint_borders(p: QPainter, doc: QTextDocument, found: Marked, clip: QRectF, unit: float = 1.0) -> None:
    """``unit`` is the size of a pixel of 1/96 inch in the measure of the document."""
    for box in _boxes(doc, found.bordered, clip):
        color, bottom_only, style, _table = box.key
        double = style == "double"
        pen = QPen(QColor(color), (0.9 if double else 1.3) * unit, _PENS.get(style, Qt.PenStyle.SolidLine))
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        rings = (1.5, 4.0) if double else (1.5,)
        for away in rings:
            gap = away * unit
            if bottom_only:
                p.drawLine(QPointF(box.left, box.bottom + gap), QPointF(box.right, box.bottom + gap))
            else:
                frame = QRectF(box.left, box.top, box.right - box.left, box.bottom - box.top).adjusted(-gap - 3 * unit, -gap, gap + 3 * unit, gap)
                frame.setRight(min(frame.right(), clip.right() - (5.5 - away) * unit))  # The editor ends where the text ends
                p.drawRect(frame)


# Tabs


def _stops(block: QTextBlock) -> list[tuple[float, str]]:
    form = block.blockFormat()
    raw = form.property(_TABS)
    if isinstance(raw, str) and raw.strip():
        return sorted((float(t["pos_twips"]) / 15.0, str(t.get("leader") or "")) for t in json.loads(raw))
    at = int(form.property(_RIGHT_TAB) or 0)
    return [(max(80.0, min(620.0, at / 15.0)), str(form.property(_RIGHT_LEADER) or ""))] if at else []


def paint_leaders(p: QPainter, doc: QTextDocument, found: Marked, clip: QRectF, unit: float = 1.0) -> None:
    layout = doc.documentLayout()
    for block in found.tabbed:
        text, stops = block.text(), _stops(block)
        if any(leader in _LEADERS for _at, leader in stops):
            origin = layout.blockBoundingRect(block).topLeft()
            for line in text_lines(block):
                y = origin.y() + line.y()
                if y > clip.bottom() or y + line.height() < clip.top():
                    continue
                for index in range(line.textStart(), line.textStart() + line.textLength()):
                    if text[index] != "\t":
                        continue
                    x0, x1 = line.cursorToX(index)[0], line.cursorToX(index + 1)[0]
                    sign = _LEADERS.get(next((leader for at, leader in stops if at * unit > x0 + 0.5), ""), "")
                    if not sign:
                        continue
                    here = QTextCursor(block)
                    here.setPosition(block.position() + index + 1)
                    font = _in_pixels(QFont(here.charFormat().font()), here.charFormat().fontPointSize() or doc.defaultFont().pointSizeF(), doc, p)
                    step = QFontMetricsF(font).horizontalAdvance(sign)
                    first = math.ceil((x0 + step / 2) / step)  # signs of one line stand below those of another
                    count = int((x1 - step / 2) / step) - first
                    if count > 0:
                        p.setFont(font)
                        p.setPen(here.charFormat().foreground().color() if here.charFormat().hasProperty(QTextCharFormat.Property.ForegroundBrush) else QColor("#000000"))
                        p.drawText(QPointF(origin.x() + first * step, y + line.ascent()), sign * count)


# Hidden text


def paint_hidden(p: QPainter, doc: QTextDocument, block: QTextBlock, clip: QRectF) -> None:
    """Dots below the letters that will not be printed, from ``block`` to the bottom of ``clip``."""
    p.setPen(QPen(QColor("#64748B"), 1.2, Qt.PenStyle.DotLine))
    while block.isValid():
        origin = doc.documentLayout().blockBoundingRect(block).topLeft()
        if origin.y() > clip.bottom():
            break
        for piece in fragments(block):
            if not piece.charFormat().property(_HIDDEN):
                continue
            first = piece.position() - block.position()
            last = first + piece.length()
            for line in text_lines(block):
                a, b = max(first, line.textStart()), min(last, line.textStart() + line.textLength())
                if a < b:
                    y = origin.y() + line.y() + line.ascent() + 2.5
                    p.drawLine(QPointF(origin.x() + line.cursorToX(a)[0], y), QPointF(origin.x() + line.cursorToX(b)[0], y))
        block = block.next()


# Line numbers


def lines_by_page(doc: QTextDocument) -> dict[int, list[tuple[float, float]]]:
    """Where the numbered lines of each page are: top of the line and its base line."""
    layout, height = doc.documentLayout(), doc.pageSize().height()
    found: dict[int, list[tuple[float, float]]] = {}
    block = doc.begin()
    while block.isValid():
        if QTextCursor(block).currentTable() is None and not block.blockFormat().property(NO_NUMBER):
            top = layout.blockBoundingRect(block).top()
            for line in text_lines(block):
                y = top + line.y()
                found.setdefault(int((y + 1) // height) if height > 0 else 0, []).append((y, y + line.ascent()))
        block = block.next()
    return found


# Big first letters


@dataclass
class BigLetter:
    letter: str
    font: QFont
    color: QColor
    lines: int


def make_big_letters(doc: QTextDocument) -> dict[int, BigLetter]:
    """Take the first letter out of the paragraphs that have a drop cap, and keep its room free with an empty picture."""
    found: dict[int, BigLetter] = {}
    block = doc.begin()
    while block.isValid():
        lines = int(block.blockFormat().property(_CAP_LINES) or 0)
        text = block.text()
        if lines >= 2 and text and text[0].isalnum() and QTextCursor(block).currentTable() is None:
            cursor = QTextCursor(block)
            cursor.setPosition(block.position() + 1, QTextCursor.MoveMode.KeepAnchor)
            form = cursor.charFormat()
            size = form.fontPointSize() or doc.defaultFont().pointSizeF()
            font = QFont(form.font())
            font.setPointSizeF(size)
            small = QFontMetricsF(font)
            spacing = block.blockFormat().lineHeight() / 100 if block.blockFormat().lineHeightType() == 1 else 1.0
            step = small.height() * max(0.8, spacing)
            font.setPointSizeF(size * ((lines - 1) * step + small.capHeight()) / max(1.0, small.capHeight()))
            brush = form.foreground()
            found[block.position()] = BigLetter(text[0], font, brush.color() if brush.style() != Qt.BrushStyle.NoBrush else QColor("#000000"), lines)
            cursor.removeSelectedText()
            room = QImage(1, 1, QImage.Format.Format_ARGB32)
            room.fill(0)
            doc.addResource(QTextDocument.ResourceType.ImageResource, QUrl("hms:room"), room)
            picture = QTextImageFormat()
            picture.setName("hms:room")
            picture.setWidth(QFontMetricsF(font).horizontalAdvance(text[0]) + size * 0.2)
            picture.setHeight(step * (lines - 0.4))
            cursor.insertImage(picture, QTextFrameFormat.Position.FloatLeft)
        block = block.next()
    return found


def paint_big_letters(p: QPainter, doc: QTextDocument, letters: dict[int, BigLetter], clip: QRectF) -> None:
    for position, big in letters.items():
        block = doc.findBlock(position)
        lines = list(text_lines(block))
        if not lines:
            continue
        origin = doc.documentLayout().blockBoundingRect(block).topLeft()
        first = lines[0]
        beside = lines[min(big.lines, len(lines)) - 1]
        base = beside.y() + beside.ascent()
        if len(lines) < big.lines:
            base += (big.lines - len(lines)) * first.height()
        if clip.top() <= origin.y() + first.y() + first.height() / 2 <= clip.bottom():
            p.setFont(_in_pixels(big.font, big.font.pointSizeF(), doc, p))
            p.setPen(big.color)
            p.drawText(QPointF(origin.x() + block.blockFormat().leftMargin(), origin.y() + base), big.letter)
