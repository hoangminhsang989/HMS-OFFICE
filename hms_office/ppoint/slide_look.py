"""What a slide gets from the design of its presentation, and the signs in front of list items."""

from __future__ import annotations

import base64
import json
import math
from functools import lru_cache
from typing import Any, NamedTuple

import hms_office_core
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QFontDatabase,
    QFontMetricsF,
    QGradient,
    QImage,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPixmap,
    QRadialGradient,
    QTextLayout,
    QTextOption,
)


class Looks(dict):
    """The looks of a presentation. Nothing changes them, so that every undo step can share them."""

    def __deepcopy__(self, memo: dict[int, Any]) -> Looks:
        return self


def share_looks(deck: dict[str, Any]) -> None:
    deck["looks"] = Looks(deck.get("looks") or {})


def slide_look(slide: dict[str, Any], looks: dict[str, Any] | None) -> dict[str, Any] | None:
    """The look of the layout that the file gets for ``slide``."""
    if not looks:
        return None
    source = str(slide.get("source_layout") or "")
    kind = str(slide.get("layout_type") or "")
    if source in looks and kind == str(slide.get("source_layout_type") or ""):
        return looks.get(str(slide.get("source_look") or "")) or looks[source]
    # The file has the layouts in this order
    names = sorted((n for n in looks if looks[n].get("layout_type")), key=lambda n: (len(n), n))
    for wanted in (kind, "blank"):
        for name in names:
            if looks[name]["layout_type"] == wanted:
                return looks[name]
    return looks.get(source) or (looks[names[0]] if names else None)


def _flat_fill(slide: dict[str, Any]) -> list[Any]:
    angle = slide.get("bg_gradient_angle_deg")
    return [
        str(slide.get("bg_color") or "#FFFFFF").lower(),
        str(slide.get("bg_gradient_end") or ""),
        90.0 if angle is None else float(angle),
        str(slide.get("bg_pattern") or ""),
        str(slide.get("bg_image_name") or ""),
    ]


def paint_backdrop(
    p: QPainter,
    slide: dict[str, Any],
    look: dict[str, Any] | None,
    width: float,
    height: float,
    media: dict[str, str],
) -> bool:
    """Paint the background from the file. ``False`` if the slide has another one by now."""
    if slide.get("backdrop_for") != _flat_fill(slide):
        return False
    if slide.get("source_bg_key"):
        fill = (look or {}).get("backdrop")
    else:
        fill = slide.get("backdrop")
    if not fill:
        return False
    area = QRectF(0, 0, width, height)
    if fill.get("image_name"):
        picture = tinted_picture(media.get(fill["image_name"], ""), tuple(fill.get("duotone") or ()))
        if picture.isNull():
            return False
        p.fillRect(area, QColor("white"))
        p.save()
        p.setOpacity(p.opacity() * float(fill.get("image_alpha", 1.0)))
        if fill.get("tile"):
            # Pictures without a resolution have 96 dots per inch
            dots = picture.dotsPerMeterX() * 0.0254 or 96.0
            sx, sy = (max(0.01, s) * 72.0 / dots for s in fill["tile"])
            brush = QBrush(QPixmap.fromImage(picture))
            brush.setTransform(brush.transform().fromScale(sx, sy))
            p.fillRect(area, brush)
        else:
            left, top, right, bottom = fill.get("inset") or (0, 0, 0, 0)
            p.setClipRect(area, Qt.ClipOperation.IntersectClip)
            p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
            place = area.adjusted(left * width, top * height, -right * width, -bottom * height)
            p.drawImage(place, picture)
        p.restore()
        return True
    stops = fill.get("stops") or []
    if not stops:
        return False
    p.fillRect(area, QColor("white"))
    p.fillRect(area, fill_brush(fill, area))
    return True


def fill_brush(fill: dict[str, Any], area: QRectF) -> QBrush:
    """The brush for a plain colour or a gradient from the file."""
    stops = fill["stops"]

    def color(stop: Any) -> QColor:
        c = QColor(stop[1])
        c.setAlphaF(max(0.0, min(1.0, float(stop[2]))))
        return c

    if len(stops) == 1:
        return QBrush(color(stops[0]))
    width, height = area.width(), area.height()
    gradient: QGradient
    if fill.get("gradient") == "linear":
        angle = math.radians(float(fill.get("angle_deg") or 0.0))
        dx, dy = math.cos(angle), math.sin(angle)
        if fill.get("scaled"):
            dx, dy = dx * height, dy * width
            size = math.hypot(dx, dy) or 1.0
            dx, dy = dx / size, dy / size
        # The first and the last colour are in the corners
        half = (abs(dx) * width + abs(dy) * height) / 2.0
        step = QPointF(dx * half, dy * half)
        gradient = QLinearGradient(area.center() - step, area.center() + step)
    else:
        left, top, right, bottom = fill.get("focus") or (0.5, 0.5, 0.5, 0.5)
        cx = width * (left + max(left, 1.0 - right)) / 2.0
        cy = height * (top + max(top, 1.0 - bottom)) / 2.0
        # A circle that reaches the farthest corner
        far = math.hypot(max(cx, width - cx), max(cy, height - cy)) or 1.0
        gradient = QRadialGradient(area.topLeft() + QPointF(cx, cy), far)
    for stop in stops:
        gradient.setColorAt(max(0.0, min(1.0, float(stop[0]))), color(stop))
    return QBrush(gradient)


def own_paint(el: dict[str, Any]) -> dict[str, Any] | None:
    """The exact fill of a shape from the file, until the user gives it another one."""
    names = ("fill_color", "fill_gradient_end", "fill_image_name", "fill_pattern")
    now = [str(el.get(name) or "") for name in names]
    return el.get("paint") if el.get("paint") and el.get("paint_for", now) == now else None


@lru_cache(maxsize=16)
def tinted_picture(data: str, duotone: tuple[str, ...]) -> QImage:
    try:
        picture = QImage.fromData(base64.b64decode(data))
    except ValueError:
        return QImage()
    if picture.isNull() or len(duotone) != 2:
        return picture
    dark, light = (QColor(c) for c in duotone)

    def between(a: int, b: int, i: int) -> int:
        return round(a + (b - a) * i / 255.0)

    table = [
        QColor(
            between(dark.red(), light.red(), i),
            between(dark.green(), light.green(), i),
            between(dark.blue(), light.blue(), i),
        ).rgb()
        for i in range(256)
    ]
    gray = picture.convertToFormat(QImage.Format.Format_Grayscale8)
    # The picture below only borrows these bytes
    data_kept = bytes(gray.constBits())
    toned = QImage(
        data_kept, gray.width(), gray.height(), gray.bytesPerLine(), QImage.Format.Format_Indexed8
    )
    toned.setColorTable(table)
    return toned.convertToFormat(QImage.Format.Format_RGB32)


def custom_path(commands: list[dict[str, Any]], rect: QRectF) -> QPainterPath:
    """The outline of a freeform shape. Its points are from 0 to 1 in ``rect``."""
    path = QPainterPath()

    def at(point: list[float]) -> QPointF:
        return QPointF(rect.left() + point[0] * rect.width(), rect.top() + point[1] * rect.height())

    for command in commands:
        op, points = command.get("op"), command.get("pts") or []
        if op == "Z":
            path.closeSubpath()
        elif op == "M" and points:
            path.moveTo(at(points[0]))
        elif op == "C" and len(points) >= 3:
            path.cubicTo(*(at(q) for q in points[:3]))
        elif op == "Q" and len(points) >= 2:
            path.quadTo(*(at(q) for q in points[:2]))
        elif op == "A" and len(points) >= 2:
            rx, ry = abs(points[0][0]) * rect.width(), abs(points[0][1]) * rect.height()
            start, sweep = points[1]
            center = path.currentPosition() - QPointF(
                rx * math.cos(math.radians(start)), ry * math.sin(math.radians(start))
            )
            path.arcTo(QRectF(center.x() - rx, center.y() - ry, 2 * rx, 2 * ry), -start, -sweep)
        elif points:
            path.lineTo(at(points[0]))
    return path


# Signs of the symbol fonts, for computers without these fonts and for text in another font
_SIGNS = {
    "wingdings": {
        0x6C: "●", 0x6D: "❍", 0x6E: "■", 0x6F: "□", 0x70: "❐", 0x71: "❑", 0x72: "❒", 0x73: "⬧", 0x74: "⧫",
        0x75: "◆", 0x76: "❖", 0x77: "⬥", 0x9F: "•", 0xA0: "▪", 0xA1: "○", 0xA7: "▪", 0xA8: "◻", 0xAB: "★",
        0xD8: "➢", 0xE0: "→", 0xE8: "➔", 0xF0: "⇨", 0xFB: "✗", 0xFC: "✓", 0xFD: "☒", 0xFE: "☑",
    },
    "wingdings 2": {0x50: "✓", 0x4F: "✗", 0x52: "☑", 0x97: "●", 0xA1: "■", 0xA3: "□", 0xAE: "◆"},
    "wingdings 3": {
        0x67: "◀", 0x70: "▲", 0x71: "▼", 0x74: "◀", 0x75: "▶", 0x7D: "▶", 0x84: "◥", 0xAD: "⯈", 0xB4: "⯈",
    },
    "webdings": {0x34: "▶", 0x3D: "■", 0x61: "✓", 0x6E: "●", 0x72: "✗"},
    "symbol": {0xA7: "♣", 0xA8: "♦", 0xAE: "→", 0xB7: "•", 0xD7: "⋅"},
}  # fmt: skip


def plain_sign(sign: str, family: str) -> str:
    """The sign as a character that every text font has or can borrow."""
    signs = _SIGNS.get(family.strip().lower())
    if signs is None:
        return sign
    return "".join(c if c.isspace() else signs.get(ord(c) & 0xFF, "•") for c in sign)


@lru_cache(maxsize=32)
def _installed(family: str) -> bool:
    return QFontDatabase.hasFamily(family)


def bullet_sign(sign: str, family: str, font: QFont) -> tuple[str, QFont]:
    """The characters and the font that show the bullet ``sign`` in text with ``font``."""
    family = family.strip() or "Arial"
    if family.startswith("+"):
        return sign, font
    own = QFont(font)
    if family.lower() in _SIGNS:
        if not _installed(family):
            return plain_sign(sign, family), own
        # These fonts have their signs in a private range
        sign = "".join(c if c.isspace() else chr(0xF000 | (ord(c) & 0xFF)) for c in sign)
        own.setBold(False)
        own.setItalic(False)
        own.setStyleStrategy(QFont.StyleStrategy.NoFontMerging)
    own.setFamily(family)
    own.setUnderline(False)
    own.setStrikeOut(False)
    own.setCapitalization(QFont.Capitalization.MixedCase)
    own.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, 0.0)
    return sign, own


class Run(NamedTuple):
    """Text with one format."""

    text: str
    font: QFont
    #: Size of the letters in points of the slide
    size: float
    #: Colour and decoration, where they are not those of the element
    color: QColor | None = None
    highlight: QColor | None = None
    underline: str = ""
    double_strike: bool = False
    #: Points that the text is above the line
    raised: float = 0.0


class Paragraph(NamedTuple):
    runs: list[Run]
    left: float = 0.0
    #: Where the first line starts, from ``left``
    first: float = 0.0
    right: float = 0.0
    #: Width of the bullet, 0 for none
    sign: float = 0.0
    spacing: float = 1.0
    before: float = 0.0
    after: float = 0.0
    align: str = ""
    rtl: bool = False


class Piece(NamedTuple):
    #: From the start of the line
    x: float
    width: float
    text: str
    run: Run


class TextLine(NamedTuple):
    top: float
    width: float
    height: float
    #: From the top to the line on which the letters stand
    base: float
    pieces: list[Piece]
    #: Space on the side where the line starts
    indent: float
    #: Number of the paragraph
    number: int
    #: Whether this is the first line of the paragraph
    opening: bool


def _cut(data: bytes, start: int, end: int) -> str:
    """Part of a text in UTF-16, in which Qt counts."""
    return data[2 * start : 2 * end].decode("utf-16-le", "ignore")


def wrap_paragraphs(paragraphs: list[Paragraph], width: float, *, wrap: bool = True) -> tuple[list[TextLine], float]:
    """Break paragraphs into lines, and return these and their height.

    After a bullet, the text goes on at ``left``. Lines are as high as in PowerPoint: 1.2 times the
    size of the largest letters, whatever the font is.
    """
    option = QTextOption()
    option.setWrapMode(
        QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere if wrap else QTextOption.WrapMode.NoWrap
    )
    lines: list[TextLine] = []
    y = bottom = 0.0
    for number, para in enumerate(paragraphs):
        if number:
            y += para.before
        start = max(0.0, para.left + para.first)
        if para.sign:
            start = max(para.left, start + para.sign)
        ranges: list[tuple[int, int, Run]] = []
        formats: list[QTextLayout.FormatRange] = []
        end = 0
        for run in para.runs:
            begin, end = end, end + len(run.text.encode("utf-16-le")) // 2
            ranges.append((begin, end, run))
            part = QTextLayout.FormatRange()
            part.start, part.length = begin, end - begin
            part.format.setFont(run.font)
            formats.append(part)
        text = "".join(run.text for run in para.runs)
        data = text.encode("utf-16-le")
        layout = QTextLayout(text, para.runs[0].font)
        layout.setTextOption(option)
        if len(formats) > 1:
            layout.setFormats(formats)
        layout.beginLayout()
        opening = True
        while (line := layout.createLine()).isValid():
            indent = start if opening else max(0.0, para.left)
            room = max(10.0, width - indent - para.right) if wrap else 1e6
            line.setLineWidth(room)
            begin, end = line.textStart(), line.textStart() + line.textLength()
            shown = begin + len(_cut(data, begin, end).rstrip().encode("utf-16-le")) // 2
            pieces: list[Piece] = []
            here: list[Run] = []
            for a, b, run in ranges:
                if a < end and b > begin:
                    here.append(run)
                a, b = max(a, begin), min(b, shown)
                if a < b:
                    if len(ranges) == 1:
                        pieces.append(Piece(0.0, min(room, line.naturalTextWidth()), _cut(data, a, b), run))
                        continue
                    x1, x2 = line.cursorToX(a)[0], line.cursorToX(b)[0]
                    pieces.append(Piece(min(x1, x2), abs(x2 - x1), _cut(data, a, b), run))
            offset = min((piece.x for piece in pieces), default=0.0)
            pieces = [piece._replace(x=piece.x - offset) for piece in pieces]
            large = max(here or para.runs[-1:], key=lambda run: run.size)
            metrics = QFontMetricsF(large.font)
            single = large.size * 1.2
            base = single * metrics.ascent() / max(0.01, metrics.ascent() + metrics.descent())
            below = single - base
            pitch = single * para.spacing
            base = base + pitch - single if para.spacing <= 1.0 else pitch * 0.75
            natural = min(room, line.naturalTextWidth())
            lines.append(TextLine(y, natural, pitch, base, pieces, indent, number, opening))
            # Wide spacing adds nothing below the last line
            bottom = y + base + below
            y += pitch
            opening = False
        layout.endLayout()
        y += para.after
    return lines, bottom


def sign_width(sign: str, font: QFont) -> float:
    return QFontMetricsF(font).horizontalAdvance(sign) if sign else 0.0


#: What does not matter for the format of the text
_PLACE = {"x_pt": 0.0, "y_pt": 0.0, "w_pt": 0.0, "h_pt": 0.0, "rotation_deg": 0.0, "source_shape": ""}


@lru_cache(maxsize=256)
def _rich_text(element: str) -> dict[str, Any] | None:
    try:
        found = hms_office_core.ppt_rich_text_json(element)
    except ValueError:
        return None
    return json.loads(found) if found else None


def rich_text(el: dict[str, Any]) -> dict[str, Any] | None:
    """The ``paragraphs`` with the formats that the file gets, or None if the text of ``el`` has only one."""
    if not el.get("source_text"):
        return None
    return _rich_text(json.dumps({**el, **_PLACE}, ensure_ascii=False))


def list_numbers(paragraphs: list[dict[str, Any]]) -> list[int]:
    """The number in front of each paragraph, 0 for none. Every level counts on its own."""
    numbers: list[int] = []
    counts: dict[int, tuple[str, int, int]] = {}
    for para in paragraphs:
        number = 0
        if any(run["text"].strip() for run in para["runs"]):
            level, kind, start = para["level"], para["number"], para["number_start"]
            counts = {k: v for k, v in counts.items() if k <= level}
            old = counts.pop(level, None)
            if kind:
                number = old[2] + 1 if old and old[:2] == (kind, start) else start
                counts[level] = (kind, start, number)
        numbers.append(number)
    return numbers
