"""Outlines of DrawingML shapes: the ready-made ones and those drawn freely (``a:custGeom``)."""

from __future__ import annotations

import math
from collections.abc import Callable
from dataclasses import dataclass, field

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QPainterPath, QPolygonF, QTransform

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


@dataclass
class Outline:
    """A path in the box (0, 0, w, h); ``shade`` darkens (<0) or lightens (>0) its fill."""

    path: QPainterPath
    fill: bool = True
    stroke: bool = True
    shade: float = 0.0


@dataclass
class Geometry:
    outlines: list[Outline]
    text: QRectF
    #: Points a connector sticks to, in the box.
    sites: list[QPointF] = field(default_factory=list)


def _poly(points: list[tuple[float, float]], closed: bool = True) -> QPainterPath:
    path = QPainterPath()
    path.addPolygon(QPolygonF([QPointF(x, y) for x, y in points]))
    if closed:
        path.closeSubpath()
    return path


def _one(path: QPainterPath, w: float, h: float, text: QRectF | None = None) -> Geometry:
    return Geometry([Outline(path)], text if text is not None else QRectF(0, 0, w, h))


def _star(points: int, inner: float) -> Callable[..., Geometry]:
    def make(w: float, h: float, adj: Callable[[str, float], float]) -> Geometry:
        ratio = min(50000.0, max(0.0, adj("adj", inner))) / 50000.0
        ring = []
        for i in range(points * 2):
            a = -math.pi / 2 + math.pi * i / points
            r = 1.0 if i % 2 == 0 else ratio
            ring.append((w / 2 + w / 2 * r * math.cos(a), h / 2 + h / 2 * r * math.sin(a)))
        d = 0.7071 * max(ratio, 0.4)
        return _one(_poly(ring), w, h, QRectF(w / 2 * (1 - d), h / 2 * (1 - d), w * d, h * d))

    return make


def _regular(n: int, turn: float = 0.0) -> Callable[..., Geometry]:
    """A polygon of ``n`` corners that fills its box."""
    ring = [(math.cos(-math.pi / 2 + turn + 2 * math.pi * i / n), math.sin(-math.pi / 2 + turn + 2 * math.pi * i / n)) for i in range(n)]
    x0, x1 = min(x for x, _ in ring), max(x for x, _ in ring)
    y0, y1 = min(y for _, y in ring), max(y for _, y in ring)

    def make(w: float, h: float, adj: Callable[[str, float], float]) -> Geometry:
        pts = [((x - x0) / (x1 - x0) * w, (y - y0) / (y1 - y0) * h) for x, y in ring]
        return _one(_poly(pts), w, h, QRectF(w * 0.15, h * 0.18, w * 0.7, h * 0.68))

    return make


def _rect(w, h, adj):
    return _one(_poly([(0, 0), (w, 0), (w, h), (0, h)]), w, h)


def _round_rect(w, h, adj):
    r = min(w, h) * min(50000.0, max(0.0, adj("adj", 16667))) / 100000.0
    path = QPainterPath()
    path.addRoundedRect(QRectF(0, 0, w, h), r, r)
    d = r * 0.29289
    return _one(path, w, h, QRectF(d, d, w - 2 * d, h - 2 * d))


def _corners(kinds: str, adjs: tuple[tuple[str, float], ...], which: tuple[int, int, int, int]):
    """Box with cut (``s``) or round (``r``) corners: top left, top right, bottom right, bottom left."""

    def make(w, h, adj):
        m = min(w, h)
        size = [min(50000.0, max(0.0, adj(*adjs[i]))) * m / 100000.0 if i >= 0 else 0.0 for i in which]
        path = QPainterPath()
        tl, tr, br, bl = size
        path.moveTo(tl, 0)
        path.lineTo(w - tr, 0)
        if tr:
            path.arcTo(QRectF(w - 2 * tr, 0, 2 * tr, 2 * tr), 90, -90) if kinds[1] == "r" else path.lineTo(w, tr)
        path.lineTo(w, h - br)
        if br:
            path.arcTo(QRectF(w - 2 * br, h - 2 * br, 2 * br, 2 * br), 0, -90) if kinds[2] == "r" else path.lineTo(w - br, h)
        path.lineTo(bl, h)
        if bl:
            path.arcTo(QRectF(0, h - 2 * bl, 2 * bl, 2 * bl), 270, -90) if kinds[3] == "r" else path.lineTo(0, h - bl)
        path.lineTo(0, tl)
        if tl:
            path.arcTo(QRectF(0, 0, 2 * tl, 2 * tl), 180, -90) if kinds[0] == "r" else path.lineTo(tl, 0)
        path.closeSubpath()
        d = max(size) * 0.3
        return _one(path, w, h, QRectF(d, d, w - 2 * d, h - 2 * d))

    return make


def _ellipse(w, h, adj):
    path = QPainterPath()
    path.addEllipse(QRectF(0, 0, w, h))
    dx, dy = w * 0.14645, h * 0.14645
    geo = _one(path, w, h, QRectF(dx, dy, w - 2 * dx, h - 2 * dy))
    geo.sites = [
        QPointF(w / 2 + w / 2 * math.cos(a), h / 2 + h / 2 * math.sin(a))
        for a in (-math.pi / 2 - math.pi / 4 * i for i in range(8))
    ]
    return geo


def _triangle(w, h, adj):
    x = w * min(100000.0, max(0.0, adj("adj", 50000))) / 100000.0
    geo = _one(_poly([(x, 0), (w, h), (0, h)]), w, h, QRectF(x / 2, h / 2, w / 2, h / 2))
    geo.sites = [QPointF(x, 0), QPointF(x / 2, h / 2), QPointF(0, h), QPointF(x, h), QPointF(w, h), QPointF((x + w) / 2, h / 2)]
    return geo


def _rt_triangle(w, h, adj):
    return _one(_poly([(0, 0), (w, h), (0, h)]), w, h, QRectF(w / 12, h * 7 / 12, w / 2, h / 3))


def _diamond(w, h, adj):
    return _one(_poly([(w / 2, 0), (w, h / 2), (w / 2, h), (0, h / 2)]), w, h, QRectF(w / 4, h / 4, w / 2, h / 2))


def _parallelogram(w, h, adj):
    x = min(w, min(w, h) * max(0.0, adj("adj", 25000)) / 100000.0)
    return _one(_poly([(x, 0), (w, 0), (w - x, h), (0, h)]), w, h, QRectF(x / 2 + w * 0.05, h * 0.1, w - x - w * 0.1, h * 0.8))


def _trapezoid(w, h, adj):
    x = min(w / 2, min(w, h) * max(0.0, adj("adj", 25000)) / 100000.0)
    return _one(_poly([(x, 0), (w - x, 0), (w, h), (0, h)]), w, h, QRectF(x * 0.67, h / 6, w - x * 1.34, h * 5 / 6))


def _hexagon(w, h, adj):
    x = min(w / 2, min(w, h) * max(0.0, adj("adj", 25000)) / 100000.0)
    return _one(_poly([(x, 0), (w - x, 0), (w, h / 2), (w - x, h), (x, h), (0, h / 2)]), w, h, QRectF(x * 0.7, h * 0.12, w - 1.4 * x, h * 0.76))


def _octagon(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj", 29289))) / 100000.0
    return _one(_poly([(0, d), (d, 0), (w - d, 0), (w, d), (w, h - d), (w - d, h), (d, h), (0, h - d)]), w, h, QRectF(d / 2, d / 2, w - d, h - d))


def _plus(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj", 25000))) / 100000.0
    pts = [(0, d), (d, d), (d, 0), (w - d, 0), (w - d, d), (w, d), (w, h - d), (w - d, h - d), (w - d, h), (d, h), (d, h - d), (0, h - d)]
    return _one(_poly(pts), w, h, QRectF(0, d, w, h - 2 * d) if w > h else QRectF(d, 0, w - 2 * d, h))


def _arrow_points(length: float, across: float, adj) -> tuple[list[tuple[float, float]], float, float]:
    """An arrow to the right in a box of ``length`` x ``across``."""
    m = min(length, across)
    body = across * min(100000.0, max(0.0, adj("adj1", 50000))) / 100000.0
    head = min(length, m * max(0.0, adj("adj2", 50000)) / 100000.0)
    y0, y1, x = (across - body) / 2, (across + body) / 2, length - head
    return [(0, y0), (x, y0), (x, 0), (length, across / 2), (x, across), (x, y1), (0, y1)], y0, x


def _arrow(turn: int) -> Callable[..., Geometry]:
    def make(w, h, adj):
        length, across = (w, h) if turn % 2 == 0 else (h, w)
        pts, y0, x = _arrow_points(length, across, adj)
        box = (0.0, y0, x + (length - x) * y0 / max(1e-9, across / 2), across - 2 * y0)
        if turn == 0:
            return _one(_poly(pts), w, h, QRectF(*box))
        if turn == 2:
            return _one(_poly([(w - a, b) for a, b in pts]), w, h, QRectF(w - box[2], box[1], box[2], box[3]))
        if turn == 1:
            return _one(_poly([(w - b, a) for a, b in pts]), w, h, QRectF(box[1], 0, box[3], box[2]))
        return _one(_poly([(b, h - a) for a, b in pts]), w, h, QRectF(box[1], h - box[2], box[3], box[2]))

    return make


def _double_arrow(upright: bool) -> Callable[..., Geometry]:
    def make(w, h, adj):
        length, across = (h, w) if upright else (w, h)
        m = min(length, across)
        body = across * min(100000.0, max(0.0, adj("adj1", 50000))) / 100000.0
        head = min(length / 2, m * max(0.0, adj("adj2", 50000)) / 100000.0)
        y0, y1 = (across - body) / 2, (across + body) / 2
        pts = [(0, across / 2), (head, 0), (head, y0), (length - head, y0), (length - head, 0), (length, across / 2),
               (length - head, across), (length - head, y1), (head, y1), (head, across)]
        if upright:
            return _one(_poly([(b, a) for a, b in pts]), w, h, QRectF(y0, head / 2, body, h - head))
        return _one(_poly(pts), w, h, QRectF(head / 2, y0, w - head, body))

    return make


def _home_plate(w, h, adj):
    x = w - min(w, min(w, h) * max(0.0, adj("adj", 50000)) / 100000.0)
    return _one(_poly([(0, 0), (x, 0), (w, h / 2), (x, h), (0, h)]), w, h, QRectF(0, 0, (x + w) / 2, h))


def _chevron(w, h, adj):
    d = min(w, min(w, h) * max(0.0, adj("adj", 50000)) / 100000.0)
    return _one(_poly([(0, 0), (w - d, 0), (w, h / 2), (w - d, h), (0, h), (d, h / 2)]), w, h, QRectF(d, 0, max(1.0, w - 2 * d), h))


def _donut(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj", 25000))) / 100000.0
    path = QPainterPath()
    path.addEllipse(QRectF(0, 0, w, h))
    path.addEllipse(QRectF(d, d, w - 2 * d, h - 2 * d))
    return _one(path, w, h, QRectF(w * 0.146, h * 0.146, w * 0.707, h * 0.707))


def _frame(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj1", 12500))) / 100000.0
    path = QPainterPath()
    path.addRect(QRectF(0, 0, w, h))
    path.addRect(QRectF(d, d, w - 2 * d, h - 2 * d))
    return _one(path, w, h, QRectF(d, d, w - 2 * d, h - 2 * d))


def _pie_like(kind: str, start: float, end: float) -> Callable[..., Geometry]:
    def make(w, h, adj):
        a0 = adj("adj1", start) / 60000.0
        a1 = adj("adj2", end) / 60000.0
        sweep = (a1 - a0) % 360.0 or 360.0
        box = QRectF(0, 0, w, h)
        rim = QPainterPath()
        rim.arcMoveTo(box, -a0)
        rim.arcTo(box, -a0, -sweep)
        if kind == "arc":
            whole = QPainterPath(rim)
            whole.lineTo(w / 2, h / 2)
            whole.closeSubpath()
            return Geometry([Outline(whole, stroke=False), Outline(rim, fill=False)], box)
        if kind == "pie":
            rim.lineTo(w / 2, h / 2)
        rim.closeSubpath()
        return _one(rim, w, h, QRectF(w * 0.146, h * 0.146, w * 0.707, h * 0.707))

    return make


def _block_arc(w, h, adj):
    a0 = adj("adj1", 10800000) / 60000.0
    a1 = adj("adj2", 0) / 60000.0
    d = min(w, h) * min(50000.0, max(0.0, adj("adj3", 25000))) / 100000.0
    sweep = (a1 - a0) % 360.0
    outer, inner = QRectF(0, 0, w, h), QRectF(d, d, w - 2 * d, h - 2 * d)
    path = QPainterPath()
    path.arcMoveTo(outer, -a0)
    path.arcTo(outer, -a0, -sweep)
    path.arcTo(inner, -(a0 + sweep), sweep)
    path.closeSubpath()
    return _one(path, w, h)


def _can(w, h, adj):
    y = min(h, min(w, h) * min(50000.0 * max(1.0, h / max(1e-9, min(w, h))), max(0.0, adj("adj", 25000))) / 100000.0) / 2
    body = QPainterPath()
    body.moveTo(0, y)
    body.arcTo(QRectF(0, 0, w, 2 * y), 180, 180)
    body.lineTo(w, h - y)
    body.arcTo(QRectF(0, h - 2 * y, w, 2 * y), 0, -180)
    body.closeSubpath()
    lid = QPainterPath()
    lid.addEllipse(QRectF(0, 0, w, 2 * y))
    return Geometry([Outline(body), Outline(lid, shade=0.4)], QRectF(0, 2 * y, w, h - 3 * y))


def _cube(w, h, adj):
    d = min(w, h) * min(100000.0, max(0.0, adj("adj", 25000))) / 100000.0
    return Geometry(
        [
            Outline(_poly([(0, d), (w - d, d), (w - d, h), (0, h)])),
            Outline(_poly([(0, d), (d, 0), (w, 0), (w - d, d)]), shade=0.2),
            Outline(_poly([(w - d, d), (w, 0), (w, h - d), (w - d, h)]), shade=-0.2),
        ],
        QRectF(0, d, w - d, h - d),
    )


def _bevel(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj", 12500))) / 100000.0
    return Geometry(
        [
            Outline(_poly([(d, d), (w - d, d), (w - d, h - d), (d, h - d)])),
            Outline(_poly([(0, 0), (w, 0), (w - d, d), (d, d)]), shade=0.2),
            Outline(_poly([(0, h), (d, h - d), (w - d, h - d), (w, h)]), shade=-0.2),
            Outline(_poly([(0, 0), (d, d), (d, h - d), (0, h)]), shade=0.4),
            Outline(_poly([(w, 0), (w, h), (w - d, h - d), (w - d, d)]), shade=-0.4),
        ],
        QRectF(d, d, w - 2 * d, h - 2 * d),
    )


def _folded(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj", 16667))) / 100000.0
    return Geometry(
        [
            Outline(_poly([(0, 0), (w, 0), (w, h - d), (w - d, h), (0, h)])),
            Outline(_poly([(w - d, h), (w - d * 0.8, h - d * 0.8), (w, h - d)]), shade=-0.2),
        ],
        QRectF(0, 0, w, h - d),
    )


def _callout(shape: str) -> Callable[..., Geometry]:
    def make(w, h, adj):
        tip = QPointF(w / 2 + w * adj("adj1", -20833) / 100000.0, h / 2 + h * adj("adj2", 62500) / 100000.0)
        body = QPainterPath()
        if shape == "ellipse":
            body.addEllipse(QRectF(0, 0, w, h))
        elif shape == "round":
            r = min(w, h) * adj("adj3", 16667) / 100000.0
            body.addRoundedRect(QRectF(0, 0, w, h), r, r)
        else:
            body.addRect(QRectF(0, 0, w, h))
        dx, dy = tip.x() - w / 2, tip.y() - h / 2
        if shape == "ellipse":
            a = math.atan2(dy * w, dx * h) if (dx or dy) else 0.0
            foot = [QPointF(w / 2 + w / 2 * math.cos(b), h / 2 + h / 2 * math.sin(b)) for b in (a - 0.19, a + 0.19)]
        elif abs(dy) * w >= abs(dx) * h:
            y = 0.0 if dy < 0 else h
            x = w * (7 if dx > 0 else 2) / 12
            foot = [QPointF(x, y), QPointF(x + w * 3 / 12, y)]
        else:
            x = 0.0 if dx < 0 else w
            y = h * (7 if dy > 0 else 2) / 12
            foot = [QPointF(x, y), QPointF(x, y + h * 3 / 12)]
        # The foot starts a little inside, so that the two outlines join.
        inner = [QPointF(p.x() + (w / 2 - p.x()) * 0.02, p.y() + (h / 2 - p.y()) * 0.02) for p in foot]
        tail = QPainterPath()
        tail.addPolygon(QPolygonF([inner[0], foot[0], tip, foot[1], inner[1]]))
        tail.closeSubpath()
        d = 0.14645 if shape == "ellipse" else 0.0
        return _one(body.united(tail).simplified(), w, h, QRectF(w * d, h * d, w * (1 - 2 * d), h * (1 - 2 * d)))

    return make


def _heart(w, h, adj):
    path = QPainterPath()
    path.moveTo(w / 2, h / 4)
    path.cubicTo(w * 0.7083, -h / 3, w * 1.5208, h / 4, w / 2, h)
    path.cubicTo(-w * 0.5208, h / 4, w * 0.2917, -h / 3, w / 2, h / 4)
    return _one(path, w, h, QRectF(w / 6, h / 4, w * 2 / 3, h * 5 / 12))


def _lightning(w, h, adj):
    pts = [(8472, 0), (12860, 6080), (11050, 6797), (16577, 12007), (14767, 12877), (21600, 21600), (10012, 14915), (12222, 13987), (5022, 9705), (7602, 8382), (0, 3890)]
    return _one(_poly([(x * w / 21600, y * h / 21600) for x, y in pts]), w, h, QRectF(w * 0.39, h * 0.31, w * 0.3, h * 0.35))


def _moon(w, h, adj):
    d = w * min(87500.0, max(0.0, adj("adj", 50000))) / 100000.0
    path = QPainterPath()
    path.moveTo(w, 0)
    path.arcTo(QRectF(0, 0, 2 * w, h), 90, 180)
    path.cubicTo(d * 1.05, h * 0.8, d * 1.05, h * 0.2, w, 0)
    path.closeSubpath()
    return _one(path, w, h, QRectF(w * 0.15, h * 0.2, max(1.0, d - w * 0.15), h * 0.6))


def _sun(w, h, adj):
    r = 0.5 - min(46875.0, max(12500.0, adj("adj", 25000))) / 100000.0
    path = QPainterPath()
    path.addEllipse(QRectF(w * (0.5 - r), h * (0.5 - r), 2 * r * w, 2 * r * h))
    for i in range(8):
        a = math.pi / 4 * i
        base = r + 0.03
        ray = [(0.5 * math.cos(a), 0.5 * math.sin(a))]
        ray += [(base * math.cos(a + s), base * math.sin(a + s)) for s in (-0.22, 0.22)]
        path.addPath(_poly([(w / 2 + w * x, h / 2 + h * y) for x, y in ray]))
    d = r * 0.7071
    return _one(path, w, h, QRectF(w * (0.5 - d), h * (0.5 - d), 2 * d * w, 2 * d * h))


def _smiley(w, h, adj):
    face = QPainterPath()
    face.addEllipse(QRectF(0, 0, w, h))
    eyes = QPainterPath()
    for x in (0.2884, 0.6074):
        eyes.addEllipse(QRectF(w * x, h * 0.2954, w * 0.1042, h * 0.1042))
    smile = QPainterPath()
    bend = h * adj("adj", 4653) / 100000.0
    y = h * 0.7 - bend
    smile.moveTo(w * 0.23, y)
    smile.quadTo(w / 2, y + 4 * bend, w * 0.77, y)
    return Geometry([Outline(face), Outline(eyes, shade=-0.2), Outline(smile, fill=False)], QRectF(w * 0.146, h * 0.146, w * 0.707, h * 0.707))


def _cloud(w, h, adj):
    path = QPainterPath()
    path.setFillRule(Qt.FillRule.WindingFill)
    for x, y, a, b in ((0.0, 0.32, 0.3, 0.36), (0.08, 0.1, 0.36, 0.42), (0.3, 0.02, 0.3, 0.4), (0.5, 0.0, 0.24, 0.36), (0.66, 0.02, 0.26, 0.38),
                       (0.74, 0.26, 0.26, 0.36), (0.66, 0.48, 0.28, 0.36), (0.42, 0.58, 0.3, 0.42), (0.18, 0.56, 0.3, 0.38), (0.04, 0.5, 0.22, 0.28), (0.2, 0.2, 0.6, 0.56)):
        one = QPainterPath()
        one.addEllipse(QRectF(w * x, h * y, w * a, h * b))
        path = path.united(one)
    return _one(path.simplified(), w, h, QRectF(w * 0.14, h * 0.15, w * 0.65, h * 0.65))


def _no_smoking(w, h, adj):
    d = min(w, h) * min(50000.0, max(0.0, adj("adj", 18750))) / 100000.0
    ring = QPainterPath()
    ring.addEllipse(QRectF(0, 0, w, h))
    inner = QPainterPath()
    inner.addEllipse(QRectF(d, d, w - 2 * d, h - 2 * d))
    bar = QPainterPath()
    bar.addRect(QRectF(-max(w, h), -d / 2, 2 * max(w, h), d))
    turn = QTransform().translate(w / 2, h / 2)
    turn.rotate(math.degrees(math.atan2(h, w)))
    return _one(ring.subtracted(inner.subtracted(turn.map(bar))), w, h)


def _teardrop(w, h, adj):
    path = QPainterPath()
    path.moveTo(0, h / 2)
    path.arcTo(QRectF(0, 0, w, h), 180, -90)
    t = min(200000.0, max(0.0, adj("adj", 100000))) / 100000.0
    path.quadTo(w / 2 + w / 4 * (1 + t) * 0.5, 0, w / 2 + w / 2 * t, h / 2 - h / 2 * t)
    path.quadTo(w, h / 2 - h / 4 * (1 + t) * 0.5, w, h / 2)
    path.arcTo(QRectF(0, 0, w, h), 0, -180)
    path.closeSubpath()
    return _one(path, w, h, QRectF(w * 0.146, h * 0.146, w * 0.707, h * 0.707))


def _wave(w, h, adj):
    d = h * min(20000.0, max(0.0, adj("adj1", 12500))) / 100000.0
    path = QPainterPath()
    path.moveTo(0, d)
    path.cubicTo(w / 3, d - d * 10 / 3, w * 2 / 3, d + d * 10 / 3, w, d)
    path.lineTo(w, h - d)
    path.cubicTo(w * 2 / 3, h - d + d * 10 / 3, w / 3, h - d - d * 10 / 3, 0, h - d)
    path.closeSubpath()
    return _one(path, w, h, QRectF(0, 2 * d, w, h - 4 * d))


def _bracket(sides: str, brace: bool) -> Callable[..., Geometry]:
    """Brackets and braces: ``l``, ``r`` or both; only a pair has an inside to fill."""

    def make(w, h, adj):
        pair = len(sides) == 2
        m = min(w, h)
        r = m * min(50000.0, max(0.0, adj("adj" if pair or not brace else "adj1", 16667 if pair and not brace else 8333))) / 100000.0
        mid = h * (0.5 if pair else min(100000.0, max(0.0, adj("adj2", 50000))) / 100000.0)
        line = QPainterPath()
        for side in sides:
            part = QPainterPath()
            if brace:
                x = 2 * r if pair else w
                c = x / 2
                part.moveTo(x, 0)
                part.quadTo(c, 0, c, min(r, mid / 2))
                part.lineTo(c, mid - min(r, mid / 2))
                part.quadTo(c, mid, 0, mid)
                part.quadTo(c, mid, c, mid + min(r, (h - mid) / 2))
                part.lineTo(c, h - min(r, (h - mid) / 2))
                part.quadTo(c, h, x, h)
            else:
                x = r if pair else w
                part.moveTo(x, 0)
                part.quadTo(0, 0, 0, r)
                part.lineTo(0, h - r)
                part.quadTo(0, h, x, h)
            if side == "r":
                part = QTransform(-1, 0, 0, 1, w, 0).map(part)
            line.addPath(part)
        out = [Outline(line, fill=False)]
        if pair:
            body = QPainterPath()
            body.addRoundedRect(QRectF(r if brace else 0, 0, w - (2 * r if brace else 0), h), r, r)
            out.insert(0, Outline(body, stroke=False))
        return Geometry(out, QRectF(r, r * 0.3, w - 2 * r, h - r * 0.6))

    return make


def _line(w, h, adj):
    geo = Geometry([Outline(_poly([(0, 0), (w, h)], False), fill=False)], QRectF(0, 0, w, h))
    geo.sites = [QPointF(0, 0), QPointF(w, h)]
    return geo


def _bent(n: int, curved: bool) -> Callable[..., Geometry]:
    """Connectors with corners (``bentConnectorN``) and their curved kin."""

    def make(w, h, adj):
        a = [adj(f"adj{i}", 50000) / 100000.0 for i in (1, 2, 3)]
        if n == 2:
            pts = [(0, 0), (w, 0), (w, h)]
        elif n == 3:
            pts = [(0, 0), (w * a[0], 0), (w * a[0], h), (w, h)]
        elif n == 4:
            pts = [(0, 0), (w * a[0], 0), (w * a[0], h * a[1]), (w, h * a[1]), (w, h)]
        else:
            pts = [(0, 0), (w * a[0], 0), (w * a[0], h * a[1]), (w * a[2], h * a[1]), (w * a[2], h), (w, h)]
        if curved:
            path = QPainterPath(QPointF(0, 0))
            if n == 2:
                path.cubicTo(w / 2, 0, w, h / 2, w, h)
            else:
                stops = [pts[0]] + [((p[0] + q[0]) / 2, (p[1] + q[1]) / 2) for p, q in zip(pts[1:-2], pts[2:-1])] + [pts[-1]]
                for corner, stop in zip(pts[1:-1], stops[1:]):
                    path.quadTo(QPointF(*corner), QPointF(*stop))
        else:
            path = _poly(pts, False)
        geo = Geometry([Outline(path, fill=False)], QRectF(0, 0, w, h))
        geo.sites = [QPointF(0, 0), QPointF(w, h)]
        return geo

    return make


def _with_lines(base, lines: Callable[[float, float], list[list[tuple[float, float]]]], text=None):
    def make(w, h, adj):
        geo = base(w, h, adj)
        for pts in lines(w, h):
            geo.outlines.append(Outline(_poly(pts, False), fill=False))
        if text is not None:
            geo.text = QRectF(w * text[0], h * text[1], w * text[2], h * text[3])
        return geo

    return make


def _document(w, h, adj):
    path = QPainterPath()
    path.lineTo(w, 0)
    path.lineTo(w, h * 0.802)
    path.cubicTo(w / 2, h * 0.802, w / 2, h * 1.1056, 0, h * 0.934)
    path.closeSubpath()
    return _one(path, w, h, QRectF(0, 0, w, h * 0.8))


def _delay(w, h, adj):
    path = QPainterPath()
    path.lineTo(w / 2, 0)
    path.arcTo(QRectF(0, 0, w, h), 90, -180)
    path.lineTo(0, h)
    path.closeSubpath()
    return _one(path, w, h, QRectF(0, h * 0.146, w * 0.85, h * 0.707))


def _display(w, h, adj):
    path = QPainterPath()
    path.moveTo(0, h / 2)
    path.lineTo(w / 6, 0)
    path.lineTo(w * 5 / 6, 0)
    path.arcTo(QRectF(w * 2 / 3, 0, w / 3, h), 90, -180)
    path.lineTo(w / 6, h)
    path.closeSubpath()
    return _one(path, w, h, QRectF(w / 6, 0, w * 2 / 3, h))


def _terminator(w, h, adj):
    path = QPainterPath()
    r = w * 3475 / 21600
    path.moveTo(r, 0)
    path.lineTo(w - r, 0)
    path.arcTo(QRectF(w - 2 * r, 0, 2 * r, h), 90, -180)
    path.lineTo(r, h)
    path.arcTo(QRectF(0, 0, 2 * r, h), 270, -180)
    path.closeSubpath()
    return _one(path, w, h, QRectF(w * 0.047, h * 0.147, w * 0.906, h * 0.706))


def _stored(w, h, adj):
    path = QPainterPath()
    path.moveTo(w / 6, 0)
    path.lineTo(w, 0)
    path.arcTo(QRectF(w * 5 / 6, 0, w / 3, h), 90, 180)
    path.lineTo(w / 6, h)
    path.arcTo(QRectF(0, 0, w / 3, h), 270, -180)
    path.closeSubpath()
    return _one(path, w, h, QRectF(w / 6, 0, w * 2 / 3, h))


def _drum(w, h, adj):
    path = QPainterPath()
    path.moveTo(w / 6, 0)
    path.lineTo(w * 5 / 6, 0)
    path.arcTo(QRectF(w * 2 / 3, 0, w / 3, h), 90, -180)
    path.lineTo(w / 6, h)
    path.arcTo(QRectF(0, 0, w / 3, h), 270, -180)
    path.closeSubpath()
    back = QPainterPath()
    back.moveTo(w * 5 / 6, 0)
    back.arcTo(QRectF(w * 2 / 3, 0, w / 3, h), 90, 180)
    return Geometry([Outline(path), Outline(back, fill=False)], QRectF(w / 6, 0, w / 2, h))


def _punched_tape(w, h, adj):
    path = QPainterPath()
    path.moveTo(0, h / 10)
    path.arcTo(QRectF(0, 0, w / 2, h / 5), 180, 180)
    path.arcTo(QRectF(w / 2, 0, w / 2, h / 5), 180, -180)
    path.lineTo(w, h * 0.9)
    path.arcTo(QRectF(w / 2, h * 0.8, w / 2, h / 5), 0, 180)
    path.arcTo(QRectF(0, h * 0.8, w / 2, h / 5), 0, -180)
    path.closeSubpath()
    return _one(path, w, h, QRectF(0, h / 5, w, h * 3 / 5))


def _bent_arrow(w, h, adj):
    m = min(w, h)
    body = m * adj("adj1", 25000) / 100000.0
    half = m * adj("adj2", 25000) / 100000.0
    head = m * adj("adj3", 25000) / 100000.0
    r = min(m * adj("adj4", 43750) / 100000.0, w - head, h - (half - body / 2))
    top = half - body / 2
    path = QPainterPath()
    path.moveTo(0, h)
    path.lineTo(0, top + r)
    path.arcTo(QRectF(0, top, 2 * r, 2 * r), 180, -90)
    path.lineTo(w - head, top)
    path.lineTo(w - head, 0)
    path.lineTo(w, half)
    path.lineTo(w - head, 2 * half)
    path.lineTo(w - head, top + body)
    inner = max(0.0, r - body)
    path.lineTo(body + inner, top + body)
    if inner:
        path.arcTo(QRectF(body, top + body, 2 * inner, 2 * inner), 90, 90)
    path.lineTo(body, h)
    path.closeSubpath()
    return _one(path, w, h)


def _math(kind: str) -> Callable[..., Geometry]:
    def make(w, h, adj):
        m = min(w, h)
        d = m * adj("adj1", 23520) / 100000.0 / 2
        cx, cy, half = w / 2, h / 2, 0.36745
        bars = QPainterPath()
        bars.setFillRule(Qt.FillRule.WindingFill)
        if kind in ("mathPlus", "mathMinus"):
            bars.addRect(QRectF(cx - w * half, cy - d, 2 * w * half, 2 * d))
        if kind == "mathPlus":
            up = QPainterPath()
            up.addRect(QRectF(cx - d, cy - h * half, 2 * d, 2 * h * half))
            bars = bars.united(up)
        elif kind == "mathMultiply":
            for sign in (1, -1):
                bar = QPainterPath()
                bar.addRect(QRectF(-m * 0.37, -d, m * 0.74, 2 * d))
                bars = bars.united(QTransform().translate(cx, cy).rotate(45 * sign).map(bar))
        elif kind == "mathEqual":
            gap = h * adj("adj2", 11760) / 100000.0 / 2
            for y in (cy - gap - 2 * d, cy + gap):
                bars.addRect(QRectF(cx - w * half, y, 2 * w * half, 2 * d))
        elif kind == "mathDivide":
            bars.addRect(QRectF(cx - w * half, cy - d, 2 * w * half, 2 * d))
            r = h * 0.1176
            for y in (cy - d - h * 0.0588 - 2 * r, cy + d + h * 0.0588):
                bars.addEllipse(QRectF(cx - r, y, 2 * r, 2 * r))
        return _one(bars.simplified(), w, h)

    return make


def _l_shape(w, h, adj):
    m = min(w, h)
    y = m * adj("adj1", 50000) / 100000.0
    x = m * adj("adj2", 50000) / 100000.0
    return _one(_poly([(0, 0), (x, 0), (x, h - y), (w, h - y), (w, h), (0, h)]), w, h, QRectF(0, h - y, w, y))


def _half_frame(w, h, adj):
    m = min(w, h)
    y = m * adj("adj1", 33333) / 100000.0
    x = m * adj("adj2", 33333) / 100000.0
    return _one(_poly([(0, 0), (w, 0), (w - y * w / h, y), (x, y), (x, h - x * h / w), (0, h)]), w, h)


def _diag_stripe(w, h, adj):
    t = adj("adj", 50000) / 100000.0
    return _one(_poly([(0, h * t), (w * t, 0), (w, 0), (0, h)]), w, h)


def _share(adj, name: str, default: float, most: float = 100000.0) -> float:
    return min(most, max(0.0, adj(name, default))) / 100000.0


def _quad_arrow(w, h, adj):
    m = min(w, h)
    head = m * _share(adj, "adj2", 22500, 50000)
    bar = min(m * _share(adj, "adj1", 22500) / 2, head)
    tip = m * _share(adj, "adj3", 22500, 50000)
    x, y = w / 2, h / 2
    quarter = [(-bar, -y + tip), (-head, -y + tip), (0, -y), (head, -y + tip), (bar, -y + tip), (bar, -bar)]
    right = [(x - tip, -bar), (x - tip, -head), (x, 0), (x - tip, head), (x - tip, bar), (bar, bar)]
    ring = quarter + right + [(-a, -b) for a, b in quarter] + [(-a, -b) for a, b in right]
    return _one(_poly([(x + a, y + b) for a, b in ring]), w, h, QRectF(tip / 2, y - bar, w - tip, 2 * bar))


def _uturn_arrow(w, h, adj):
    m = min(w, h)
    head = m * _share(adj, "adj2", 25000, 25000)
    bar = min(m * _share(adj, "adj1", 25000), 2 * head)
    tall = m * _share(adj, "adj3", 25000)
    bottom = h * _share(adj, "adj5", 75000)
    right = w - head + bar / 2
    turn = min(m * _share(adj, "adj4", 43750), right / 2, max(0.0, bottom - tall))
    inner = max(0.0, turn - bar)
    path = QPainterPath(QPointF(0, h))
    path.lineTo(0, turn)
    path.arcTo(QRectF(0, 0, 2 * turn, 2 * turn), 180, -90)
    path.lineTo(right - turn, 0)
    path.arcTo(QRectF(right - 2 * turn, 0, 2 * turn, 2 * turn), 90, -90)
    for x, y in ((right, bottom - tall), (w, bottom - tall), (w - head, bottom), (w - 2 * head, bottom - tall), (right - bar, bottom - tall), (right - bar, bar + inner)):
        path.lineTo(x, y)
    path.arcTo(QRectF(right - bar - 2 * inner, bar, 2 * inner, 2 * inner), 0, 90)
    path.lineTo(bar + inner, bar)
    path.arcTo(QRectF(bar, bar, 2 * inner, 2 * inner), 90, 90)
    path.lineTo(bar, h)
    path.closeSubpath()
    return _one(path, w, h)


def _bent_up_arrow(w, h, adj):
    m = min(w, h)
    head = m * _share(adj, "adj2", 25000, 50000)
    bar = min(m * _share(adj, "adj1", 25000), 2 * head)
    tall = m * _share(adj, "adj3", 25000, 50000)
    x = w - head
    return _one(
        _poly([(0, h - bar), (x - bar / 2, h - bar), (x - bar / 2, tall), (w - 2 * head, tall), (x, 0), (w, tall), (x + bar / 2, tall), (x + bar / 2, h), (0, h)]),
        w, h, QRectF(0, h - bar, x + bar / 2, bar),
    )


def _corner_arrow(three: bool) -> Callable[..., Geometry]:
    """Arrows to the left and up, and for ``three`` also to the right."""

    def make(w, h, adj):
        m = min(w, h)
        head = m * _share(adj, "adj2", 25000, 50000)
        bar = min(m * _share(adj, "adj1", 25000) / 2, head)
        tip = m * _share(adj, "adj3", 25000, 50000)
        x, y = (w / 2 if three else w - head), h - head
        ring = [(0, y), (tip, y - head), (tip, y - bar), (x - bar, y - bar), (x - bar, tip), (x - head, tip), (x, 0), (x + head, tip), (x + bar, tip)]
        if three:
            ring += [(x + bar, y - bar), (w - tip, y - bar), (w - tip, y - head), (w, y), (w - tip, h), (w - tip, y + bar)]
        else:
            ring += [(x + bar, y + bar)]
        return _one(_poly(ring + [(tip, y + bar), (tip, h)]), w, h, QRectF(tip / 2, y - bar, x + bar - tip / 2, 2 * bar))

    return make


def _tailed_arrow(kind: str) -> Callable[..., Geometry]:
    def make(w, h, adj):
        bar = h * _share(adj, "adj1", 50000) / 2
        m = min(w, h)
        tip = min(w, m * max(0.0, adj("adj2", 50000)) / 100000.0)
        y = h / 2
        head = [(w - tip, y - bar), (w - tip, 0), (w, y), (w - tip, h), (w - tip, y + bar)]
        if kind == "notched":
            notch = tip * bar / y if y else 0.0
            return _one(_poly([(0, y - bar), *head, (0, y + bar), (notch, y)]), w, h, QRectF(notch, y - bar, w - notch, 2 * bar))
        path = _poly([(m * 5 / 32, y - bar), *head, (m * 5 / 32, y + bar)])
        for x0, x1 in ((0.0, m / 32), (m / 16, m / 8)):
            path.addRect(QRectF(x0, y - bar, x1 - x0, 2 * bar))
        return _one(path, w, h, QRectF(m * 5 / 32, y - bar, max(0.0, w - m * 5 / 32 - tip / 2), 2 * bar))

    return make


def _ribbon(up: bool) -> Callable[..., Geometry]:
    """A band with folded ends; the middle lies higher (``up``) or lower than the ends."""

    def make(w, h, adj):
        drop_ = h * _share(adj, "adj1", 16667, 33333)
        half = w * min(0.75, max(0.25, adj("adj2", 50000) / 100000.0)) / 2
        left, right, fold, notch = w / 2 - half, w / 2 + half, w / 32, w / 8
        ends = _poly([(0, drop_), (left + 4 * fold, drop_), (left + 4 * fold, h), (0, h), (notch, (h + drop_) / 2)])
        ends.addPath(_poly([(w, drop_), (right - 4 * fold, drop_), (right - 4 * fold, h), (w, h), (w - notch, (h + drop_) / 2)]))
        folds = _poly([(left, h - drop_), (left + 4 * fold, h - drop_), (left + 4 * fold, h)])
        folds.addPath(_poly([(right, h - drop_), (right - 4 * fold, h - drop_), (right - 4 * fold, h)]))
        middle = _poly([(left, 0), (right, 0), (right, h - drop_), (left, h - drop_)])
        turn = QTransform() if up else QTransform(1, 0, 0, -1, 0, h)
        area = turn.mapRect(QRectF(left, 0, right - left, h - drop_))
        return Geometry([Outline(turn.map(ends)), Outline(turn.map(folds), shade=-0.2), Outline(turn.map(middle))], area)

    return make


def _scroll(level: bool) -> Callable[..., Geometry]:
    def make(w, h, adj):
        if not level:
            made = _scroll(True)(h, w, adj)
            turn = QTransform(0, 1, 1, 0, 0, 0)
            return Geometry([Outline(turn.map(o.path), o.fill, o.stroke, o.shade) for o in made.outlines], turn.mapRect(made.text))
        roll = min(w, h) * _share(adj, "adj", 12500, 25000)
        r = roll / 2
        sheet = QPainterPath(QPointF(0, roll + r))
        sheet.arcTo(QRectF(0, roll, roll, roll), 180, -90)
        sheet.lineTo(w - roll, roll)
        sheet.lineTo(w - roll, r)
        sheet.arcTo(QRectF(w - roll, 0, roll, roll), 180, -180)
        sheet.lineTo(w, h - roll - r)
        sheet.arcTo(QRectF(w - roll, h - 2 * roll, roll, roll), 0, -90)
        sheet.lineTo(roll, h - roll)
        sheet.lineTo(roll, h - r)
        sheet.arcTo(QRectF(0, h - roll, roll, roll), 0, -180)
        sheet.closeSubpath()
        curls = QPainterPath(QPointF(w - roll, roll))
        curls.lineTo(w - r, roll)
        curls.arcTo(QRectF(w - roll, 0, roll, roll), 270, 90)
        curls.moveTo(roll, h - roll)
        curls.lineTo(roll, roll + r)
        curls.arcTo(QRectF(0, roll, roll, roll), 0, 180)
        return Geometry([Outline(sheet), Outline(curls, fill=False)], QRectF(roll, roll, max(0.0, w - 2 * roll), max(0.0, h - 2 * roll)))

    return make


def _line_callout(points: int, border: bool, accent: bool) -> Callable[..., Geometry]:
    """A box with a line of ``points`` corners to what it explains."""
    first = {
        2: (18750, -8333, 112500, -38333), 3: (18750, -8333, 18750, -16667, 112500, -46667),
        4: (18750, -8333, 18750, -16667, 100000, -16667, 112963, -8333),
    }[points]

    def make(w, h, adj):
        got = [adj(f"adj{i + 1}", v) / 100000.0 for i, v in enumerate(first)]
        line = [(got[i + 1] * w, got[i] * h) for i in range(0, len(got), 2)]
        lead = _poly(line, False)
        if accent:
            lead.moveTo(line[0][0], 0)
            lead.lineTo(line[0][0], h)
        box = _poly([(0, 0), (w, 0), (w, h), (0, h)])
        return Geometry([Outline(box, stroke=border), Outline(lead, fill=False)], QRectF(0, 0, w, h))

    return make


_SITES_4 = ((0.5, 0.0), (0.0, 0.5), (0.5, 1.0), (1.0, 0.5))

PRESETS: dict[str, Callable[..., Geometry]] = {
    "rect": _rect, "roundRect": _round_rect, "ellipse": _ellipse, "triangle": _triangle, "rtTriangle": _rt_triangle,
    "diamond": _diamond, "parallelogram": _parallelogram, "trapezoid": _trapezoid, "hexagon": _hexagon, "octagon": _octagon,
    "pentagon": _regular(5), "heptagon": _regular(7), "decagon": _regular(10, math.pi / 10), "dodecagon": _regular(12, math.pi / 12),
    "plus": _plus, "rightArrow": _arrow(0), "downArrow": _arrow(1), "leftArrow": _arrow(2), "upArrow": _arrow(3),
    "leftRightArrow": _double_arrow(False), "upDownArrow": _double_arrow(True), "homePlate": _home_plate, "chevron": _chevron,
    "donut": _donut, "frame": _frame, "arc": _pie_like("arc", 16200000, 0), "pie": _pie_like("pie", 0, 16200000),
    "chord": _pie_like("chord", 2700000, 16200000), "blockArc": _block_arc, "can": _can, "cube": _cube, "bevel": _bevel,
    "foldedCorner": _folded, "wedgeRectCallout": _callout("rect"), "wedgeRoundRectCallout": _callout("round"),
    "wedgeEllipseCallout": _callout("ellipse"), "cloudCallout": _cloud, "heart": _heart, "lightningBolt": _lightning, "moon": _moon,
    "sun": _sun, "smileyFace": _smiley, "cloud": _cloud, "noSmoking": _no_smoking, "teardrop": _teardrop, "wave": _wave,
    "doubleWave": _wave, "bentArrow": _bent_arrow, "corner": _l_shape, "halfFrame": _half_frame, "diagStripe": _diag_stripe,
    "leftBracket": _bracket("l", False), "rightBracket": _bracket("r", False), "bracketPair": _bracket("lr", False),
    "leftBrace": _bracket("l", True), "rightBrace": _bracket("r", True), "bracePair": _bracket("lr", True),
    "line": _line, "straightConnector1": _line, "lineInv": lambda w, h, adj: Geometry([Outline(_poly([(0, h), (w, 0)], False), fill=False)], QRectF(0, 0, w, h)),
    "star4": _star(4, 12500), "star5": _star(5, 19098), "star6": _star(6, 28868), "star7": _star(7, 34601), "star8": _star(8, 37500),
    "star10": _star(10, 42533), "star12": _star(12, 37500), "star16": _star(16, 37500), "star24": _star(24, 37500), "star32": _star(32, 37500),
    "irregularSeal1": _star(12, 30000), "irregularSeal2": _star(14, 30000),
    "snip1Rect": _corners("ssss", (("adj", 16667),), (-1, 0, -1, -1)),
    "snip2SameRect": _corners("ssss", (("adj1", 16667), ("adj2", 0)), (0, 0, 1, 1)),
    "snip2DiagRect": _corners("ssss", (("adj1", 0), ("adj2", 16667)), (0, 1, 0, 1)),
    "snipRoundRect": _corners("rsss", (("adj1", 16667), ("adj2", 16667)), (0, 1, -1, -1)),
    "round1Rect": _corners("rrrr", (("adj", 16667),), (-1, 0, -1, -1)),
    "round2SameRect": _corners("rrrr", (("adj1", 16667), ("adj2", 0)), (0, 0, 1, 1)),
    "round2DiagRect": _corners("rrrr", (("adj1", 16667), ("adj2", 0)), (0, 1, 0, 1)),
    "flowChartProcess": _rect, "flowChartAlternateProcess": _round_rect, "flowChartDecision": _diamond, "flowChartConnector": _ellipse,
    "flowChartTerminator": _terminator, "flowChartDocument": _document, "flowChartMultidocument": _document, "flowChartDelay": _delay,
    "flowChartDisplay": _display, "flowChartOnlineStorage": _stored, "flowChartMagneticDisk": lambda w, h, adj: _can(w, h, lambda n, d: 33333 * h / max(1e-9, min(w, h))),
    "flowChartMagneticDrum": _drum, "flowChartPunchedTape": _punched_tape,
    "flowChartInputOutput": lambda w, h, adj: _one(_poly([(w / 5, 0), (w, 0), (w * 4 / 5, h), (0, h)]), w, h, QRectF(w / 5, 0, w * 3 / 5, h)),
    "flowChartPreparation": lambda w, h, adj: _one(_poly([(w / 5, 0), (w * 4 / 5, 0), (w, h / 2), (w * 4 / 5, h), (w / 5, h), (0, h / 2)]), w, h, QRectF(w / 5, 0, w * 3 / 5, h)),
    "flowChartManualInput": lambda w, h, adj: _one(_poly([(0, h / 5), (w, 0), (w, h), (0, h)]), w, h, QRectF(0, h / 5, w, h * 4 / 5)),
    "flowChartManualOperation": lambda w, h, adj: _one(_poly([(0, 0), (w, 0), (w * 4 / 5, h), (w / 5, h)]), w, h, QRectF(w / 5, 0, w * 3 / 5, h)),
    "flowChartOffpageConnector": lambda w, h, adj: _one(_poly([(0, 0), (w, 0), (w, h * 4 / 5), (w / 2, h), (0, h * 4 / 5)]), w, h, QRectF(0, 0, w, h * 4 / 5)),
    "flowChartPunchedCard": lambda w, h, adj: _one(_poly([(0, h / 5), (w / 5, 0), (w, 0), (w, h), (0, h)]), w, h, QRectF(0, h / 5, w, h * 4 / 5)),
    "flowChartExtract": lambda w, h, adj: _one(_poly([(w / 2, 0), (w, h), (0, h)]), w, h, QRectF(w / 4, h / 2, w / 2, h / 2)),
    "flowChartMerge": lambda w, h, adj: _one(_poly([(0, 0), (w, 0), (w / 2, h)]), w, h, QRectF(w / 4, 0, w / 2, h / 2)),
    "flowChartCollate": lambda w, h, adj: _one(_poly([(0, 0), (w, 0), (0, h), (w, h)]), w, h, QRectF(w / 4, h / 4, w / 2, h / 2)),
    "flowChartSort": _with_lines(_diamond, lambda w, h: [[(0, h / 2), (w, h / 2)]]),
    "flowChartSummingJunction": _with_lines(_ellipse, lambda w, h: [[(w * 0.146, h * 0.146), (w * 0.854, h * 0.854)], [(w * 0.854, h * 0.146), (w * 0.146, h * 0.854)]]),
    "flowChartOr": _with_lines(_ellipse, lambda w, h: [[(w / 2, 0), (w / 2, h)], [(0, h / 2), (w, h / 2)]]),
    "flowChartPredefinedProcess": _with_lines(_rect, lambda w, h: [[(w / 8, 0), (w / 8, h)], [(w * 7 / 8, 0), (w * 7 / 8, h)]], (0.125, 0, 0.75, 1)),
    "flowChartInternalStorage": _with_lines(_rect, lambda w, h: [[(w / 8, 0), (w / 8, h)], [(0, h / 8), (w, h / 8)]], (0.125, 0.125, 0.875, 0.875)),
}
PRESETS |= {
    "quadArrow": _quad_arrow, "uturnArrow": _uturn_arrow, "bentUpArrow": _bent_up_arrow, "leftUpArrow": _corner_arrow(False),
    "leftRightUpArrow": _corner_arrow(True), "notchedRightArrow": _tailed_arrow("notched"), "stripedRightArrow": _tailed_arrow("striped"),
    "ribbon2": _ribbon(True), "ribbon": _ribbon(False), "horizontalScroll": _scroll(True), "verticalScroll": _scroll(False),
}
for _n in (1, 2, 3):
    for _name, _b, _a in (("callout", False, False), ("borderCallout", True, False), ("accentCallout", False, True), ("accentBorderCallout", True, True)):
        PRESETS[f"{_name}{_n}"] = _line_callout(_n + 1, _b, _a)
for _n in (2, 3, 4, 5):
    PRESETS[f"bentConnector{_n}"] = _bent(_n, False)
    PRESETS[f"curvedConnector{_n}"] = _bent(_n, True)
for _k in ("mathPlus", "mathMinus", "mathMultiply", "mathEqual", "mathDivide"):
    PRESETS[_k] = _math(_k)


def _guide_values(geom, w: float, h: float) -> Callable[[str], float]:
    """Values of the names in the formulas of a free shape."""
    known = {
        "w": w, "h": h, "l": 0.0, "t": 0.0, "r": w, "b": h, "hc": w / 2, "vc": h / 2, "ss": min(w, h), "ls": max(w, h),
        "cd2": 10800000.0, "cd4": 5400000.0, "cd8": 2700000.0, "3cd4": 16200000.0, "3cd8": 8100000.0, "5cd8": 13500000.0, "7cd8": 18900000.0,
    }
    for d in (2, 3, 4, 5, 6, 8, 10, 12, 16, 32):
        known[f"wd{d}"], known[f"hd{d}"], known[f"ssd{d}"] = w / d, h / d, min(w, h) / d

    def value(token: str | None) -> float:
        if token in known:
            return known[token]
        try:
            return float(token or 0)
        except ValueError:
            return 0.0

    def rad(v: float) -> float:
        return math.radians(v / 60000.0)

    ops: dict[str, Callable[..., float]] = {
        "*/": lambda x, y, z: x * y / z if z else 0.0,
        "+-": lambda x, y, z: x + y - z,
        "+/": lambda x, y, z: (x + y) / z if z else 0.0,
        "?:": lambda x, y, z: y if x > 0 else z,
        "abs": abs,
        "at2": lambda x, y: math.degrees(math.atan2(y, x)) * 60000.0,
        "cat2": lambda x, y, z: x * math.cos(math.atan2(z, y)),
        "sat2": lambda x, y, z: x * math.sin(math.atan2(z, y)),
        "cos": lambda x, y: x * math.cos(rad(y)),
        "sin": lambda x, y: x * math.sin(rad(y)),
        "tan": lambda x, y: x * math.tan(rad(y)),
        "max": max,
        "min": min,
        "mod": lambda x, y, z: math.sqrt(x * x + y * y + z * z),
        "pin": lambda x, y, z: max(x, min(y, z)),
        "sqrt": lambda x: math.sqrt(max(0.0, x)),
        "val": lambda x: x,
    }
    for listed in ("avLst", "gdLst"):
        for gd in geom.findall(f"{A}{listed}/{A}gd"):
            parts = (gd.get("fmla") or "").split()
            if len(parts) > 1 and parts[0] in ops:
                try:
                    known[gd.get("name") or ""] = float(ops[parts[0]](*(value(p) for p in parts[1:])))
                except (TypeError, ValueError, OverflowError):
                    known[gd.get("name") or ""] = 0.0
    return value


def _free(geom, w: float, h: float) -> Geometry:
    value = _guide_values(geom, w, h)
    outlines: list[Outline] = []
    for node in geom.findall(f"{A}pathLst/{A}path"):
        pw, ph = float(node.get("w") or 0), float(node.get("h") or 0)
        sx, sy = (w / pw if pw else 1.0), (h / ph if ph else 1.0)

        def at(pt) -> QPointF:
            return QPointF(value(pt.get("x")) * sx, value(pt.get("y")) * sy)

        path = QPainterPath()
        for step in node:
            tag = step.tag.rsplit("}", 1)[-1]
            pts = [at(p) for p in step.findall(f"{A}pt")]
            if tag == "moveTo" and pts:
                path.moveTo(pts[0])
            elif tag == "lnTo" and pts:
                path.lineTo(pts[0])
            elif tag == "cubicBezTo" and len(pts) == 3:
                path.cubicTo(*pts)
            elif tag == "quadBezTo" and len(pts) == 2:
                path.quadTo(*pts)
            elif tag == "arcTo":
                rx, ry = value(step.get("wR")) * sx, value(step.get("hR")) * sy
                a0, sweep = value(step.get("stAng")) / 60000.0, value(step.get("swAng")) / 60000.0
                p = path.currentPosition()
                box = QRectF(p.x() - rx * math.cos(math.radians(a0)) - rx, p.y() - ry * math.sin(math.radians(a0)) - ry, 2 * rx, 2 * ry)
                path.arcTo(box, -a0, -sweep)
            elif tag == "close":
                path.closeSubpath()
        shade = {"lighten": 0.4, "lightenLess": 0.2, "darken": -0.4, "darkenLess": -0.2}.get(node.get("fill") or "", 0.0)
        outlines.append(Outline(path, node.get("fill") != "none", node.get("stroke") not in ("0", "false"), shade))
    box = geom.find(f"{A}rect")
    text = QRectF(0, 0, w, h)
    if box is not None:
        text = QRectF(QPointF(value(box.get("l")), value(box.get("t"))), QPointF(value(box.get("r")), value(box.get("b"))))
    sites = [QPointF(value(p.get("x")), value(p.get("y"))) for p in geom.findall(f"{A}cxnLst/{A}cxn/{A}pos")]
    return Geometry(outlines, text, sites)


def preset_geometry(name: str, w: float, h: float, adjust: dict[str, float] | None = None) -> Geometry:
    """Outline of a ready-made shape; one that is not known is a box."""
    given = adjust or {}
    geo = PRESETS.get(name, _rect)(w, h, lambda key, default: given.get(key, default))
    if not geo.sites:
        geo.sites = [QPointF(w * x, h * y) for x, y in _SITES_4]
    return geo


def geometry_of(sp_pr, w: float, h: float) -> Geometry:
    """Outline of a shape from its ``spPr`` element, in the box (0, 0, w, h)."""
    free = sp_pr.find(f"{A}custGeom") if sp_pr is not None else None
    if free is not None:
        return _free(free, w, h)
    ready = sp_pr.find(f"{A}prstGeom") if sp_pr is not None else None
    if ready is None:
        return preset_geometry("rect", w, h)
    adjust: dict[str, float] = {}
    for gd in ready.findall(f"{A}avLst/{A}gd"):
        try:
            adjust[gd.get("name") or ""] = float((gd.get("fmla") or "val 0").split()[-1])
        except ValueError:
            continue
    return preset_geometry(ready.get("prst") or "rect", w, h, adjust)
