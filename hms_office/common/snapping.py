"""Guides that catch an object while it is moved or resized, the same in every program.

Rectangles are ``(x, y, width, height)`` in the units of the page; the caller says how many of
them the pull reaches (``tol``), so that it feels the same at every zoom.
"""

from __future__ import annotations

import math
from collections.abc import Iterable, Sequence
from dataclasses import dataclass

Rect = tuple[float, float, float, float]
Point = tuple[float, float]


@dataclass(frozen=True)
class Guide:
    """A line to show: upright (``v``) at ``pos`` from ``start`` to ``end``, or level (``h``)."""

    orient: str
    pos: float
    start: float
    end: float
    kind: str = "edge"  # edge, center, page, line, gap, size


@dataclass(frozen=True)
class Page:
    """What does not move: the page, lines inside it (margins, columns) and lines set by hand."""

    rect: Rect | None = None
    lines_x: Sequence[float] = ()
    lines_y: Sequence[float] = ()


@dataclass(frozen=True)
class _Hit:
    delta: float
    pos: float
    kind: str
    span: tuple[float, float] | None = None  # across the axis: the object that gave the line
    gaps: tuple[tuple[float, float], ...] = ()


def _axis(rect: Rect, axis: int) -> tuple[float, float]:
    return rect[axis], rect[axis] + rect[axis + 2]


def _fixed_lines(page: Page | None, axis: int) -> list[tuple[float, str, str]]:
    """Lines as ``(position, kind, parts that stick)``; parts: ``e`` edges, ``c`` centre."""
    if page is None:
        return []
    out: list[tuple[float, str, str]] = [(p, "line", "ec") for p in (page.lines_y if axis else page.lines_x)]
    if page.rect is not None:
        low, high = _axis(page.rect, axis)
        out += [(low, "page", "e"), (high, "page", "e"), ((low + high) / 2.0, "page", "c")]
    return out


def _hits(rect: Rect, others: Sequence[Rect], page: Page | None, axis: int, tol: float, parts: str) -> list[_Hit]:
    """All lines near the ``parts`` of the rectangle: ``l`` low edge, ``h`` high edge, ``c`` centre."""
    low, high = _axis(rect, axis)
    places = {"l": low, "h": high, "c": (low + high) / 2.0}
    out: list[_Hit] = []
    for part in parts:
        at = places[part]
        for pos, kind, sticks in _fixed_lines(page, axis):
            if ("c" if part == "c" else "e") in sticks and abs(pos - at) <= tol:
                out.append(_Hit(pos - at, pos, kind))
        for other in others:
            o_low, o_high = _axis(other, axis)
            lines = [((o_low + o_high) / 2.0, "center")] if part == "c" else [(o_low, "edge"), (o_high, "edge")]
            for pos, kind in lines:
                if abs(pos - at) <= tol:
                    out.append(_Hit(pos - at, pos, kind, _axis(other, 1 - axis)))
    return out


def _gap_hits(rect: Rect, others: Sequence[Rect], axis: int, tol: float) -> list[_Hit]:
    """Places where the gaps to the neighbours in the same row or column become equal."""
    low, high = _axis(rect, axis)
    size = high - low
    a_low, a_high = _axis(rect, 1 - axis)
    row = sorted(
        (_axis(o, axis) for o in others if _axis(o, 1 - axis)[0] < a_high and _axis(o, 1 - axis)[1] > a_low),
        key=lambda s: s[0],
    )
    out: list[_Hit] = []
    for i, first in enumerate(row):
        for second in row[i + 1 :]:
            gap = second[0] - first[1]
            if gap <= 0:
                continue
            for new_low, gaps in (
                ((first[1] + second[0] - size) / 2.0, None),
                (second[1] + gap, ((first[1], second[0]), (second[1], second[1] + gap))),
                (first[0] - gap - size, ((first[0] - gap, first[0]), (first[1], second[0]))),
            ):
                if gaps is None:
                    if gap <= size:
                        continue
                    gaps = ((first[1], new_low), (new_low + size, second[0]))
                if abs(new_low - low) <= tol:
                    out.append(_Hit(new_low - low, new_low, "gap", None, gaps))
            break
    return out


def _guides(hits: Iterable[_Hit], rect: Rect, page: Page | None, axis: int) -> list[Guide]:
    orient = "h" if axis else "v"
    across = "v" if axis else "h"
    a_low, a_high = _axis(rect, 1 - axis)
    found: dict[tuple[float, str], Guide] = {}
    for hit in hits:
        if hit.kind == "gap":
            middle = (a_low + a_high) / 2.0
            for start, end in hit.gaps:
                found[(start, "gap")] = Guide(across, middle, start, end, "gap")
            continue
        start, end = a_low, a_high
        if hit.span is not None:
            start, end = min(start, hit.span[0]), max(end, hit.span[1])
        elif page is not None and page.rect is not None:
            low, high = _axis(page.rect, 1 - axis)
            start, end = min(start, low), max(end, high)
        key = (round(hit.pos, 3), "line")
        if key in found:
            old = found[key]
            start, end = min(start, old.start), max(end, old.end)
        found[key] = Guide(orient, hit.pos, start, end, hit.kind)
    return list(found.values())


def _nearest(hits: Sequence[_Hit]) -> float | None:
    """The shift of the closest line; a line of an object or the page goes before equal gaps."""
    if not hits:
        return None
    return min(hits, key=lambda h: (abs(h.delta) + (1e-6 if h.kind == "gap" else 0.0))).delta


def snap_move(rect: Rect, others: Sequence[Rect], *, tol: float, page: Page | None = None) -> tuple[Rect, list[Guide]]:
    """The moved rectangle pulled to the closest lines, and the guides to show."""
    place = [rect[0], rect[1]]
    kept: list[tuple[int, list[_Hit]]] = []
    for axis in (0, 1):
        hits = _hits(rect, others, page, axis, tol, "lhc") + _gap_hits(rect, others, axis, tol)
        shift = _nearest(hits)
        if shift is not None:
            place[axis] += shift
            kept.append((axis, [h for h in hits if abs(h.delta - shift) < 1e-6]))
    out = (place[0], place[1], rect[2], rect[3])
    return out, [g for axis, hits in kept for g in _guides(hits, out, page, axis)]


def snap_resize(
    rect: Rect,
    handle: str,
    others: Sequence[Rect],
    *,
    tol: float,
    page: Page | None = None,
    ratio: float | None = None,
    min_size: float = 1.0,
) -> tuple[Rect, list[Guide]]:
    """The dragged edges pulled to the closest lines or to the size of another object.

    ``handle`` holds the edges that move as letters of ``n s e w``. With ``ratio`` (width by
    height) only the closest of the two edges is pulled and the other side follows.
    """
    x, y, w, h = rect
    edges = [x, y, x + w, y + h]
    pulls: list[tuple[float, int, int, list[_Hit]]] = []
    for axis, low_key, high_key in ((0, "w", "e"), (1, "n", "s")):
        part = "l" if low_key in handle else "h" if high_key in handle else ""
        if not part:
            continue
        hits = _hits(rect, others, page, axis, tol, part)
        size = edges[axis + 2] - edges[axis]
        for other in others:
            change = other[axis + 2] - size
            if abs(change) <= tol:
                delta = -change if part == "l" else change
                hits.append(_Hit(delta, edges[axis if part == "l" else axis + 2] + delta, "size"))
        lines = [hit for hit in hits if hit.kind != "size"]
        shift = _nearest(lines or hits)
        if shift is None:
            continue
        side = axis if part == "l" else axis + 2
        if (size - shift if part == "l" else size + shift) < min_size:
            continue
        pulls.append((shift, axis, side, [hit for hit in hits if abs(hit.delta - shift) < 1e-6]))
    if ratio and ratio > 0 and pulls:
        pulls = [min(pulls, key=lambda p: abs(p[0]))]
    for shift, _axis_no, side, _hits_kept in pulls:
        edges[side] += shift
    if ratio and ratio > 0 and pulls and len(handle) == 2:
        if pulls[0][1] == 0:
            size = (edges[2] - edges[0]) / ratio
            edges[1 if "n" in handle else 3] = edges[3] - size if "n" in handle else edges[1] + size
        else:
            size = (edges[3] - edges[1]) * ratio
            edges[0 if "w" in handle else 2] = edges[2] - size if "w" in handle else edges[0] + size
    out = (edges[0], edges[1], edges[2] - edges[0], edges[3] - edges[1])
    guides: list[Guide] = []
    for _shift, axis, _side, hits in pulls:
        guides += _guides([hit for hit in hits if hit.kind != "size"], out, page, axis)
        if any(hit.kind == "size" for hit in hits):
            low, high = _axis(out, axis)
            same = [o for o in others if abs(o[axis + 2] - (high - low)) < 1e-6]
            for box in [out, *same[:3]]:
                b_low, b_high = _axis(box, axis)
                guides.append(Guide("v" if axis else "h", sum(_axis(box, 1 - axis)) / 2.0, b_low, b_high, "size"))
    return out, guides


def resized(
    start: Rect,
    handle: str,
    dx: float,
    dy: float,
    *,
    min_w: float = 1.0,
    min_h: float = 1.0,
    keep_ratio: bool = False,
    from_center: bool = False,
) -> Rect:
    """``start`` with the edges of ``handle`` dragged by ``dx``, ``dy``."""
    x, y, w, h = start
    k = 2.0 if from_center else 1.0
    nw = w + k * (dx if "e" in handle else -dx if "w" in handle else 0.0)
    nh = h + k * (dy if "s" in handle else -dy if "n" in handle else 0.0)
    if keep_ratio and len(handle) == 2 and w > 0 and h > 0:
        # Along the diagonal, so that neither direction of the mouse is lost.
        grow = max((nw * w + nh * h) / (w * w + h * h), min_w / w, min_h / h)
        nw, nh = w * grow, h * grow
    nw, nh = max(min_w, nw) if w or "e" in handle or "w" in handle else nw, max(min_h, nh) if h or "s" in handle or "n" in handle else nh
    if from_center:
        return x + (w - nw) / 2.0, y + (h - nh) / 2.0, nw, nh
    return x + w - nw if "w" in handle else x, y + h - nh if "n" in handle else y, nw, nh


def along_axis(dx: float, dy: float) -> Point:
    """The larger of two moves: with Shift an object stays on its row or column."""
    return (dx, 0.0) if abs(dx) >= abs(dy) else (0.0, dy)


def nearest_line(value: float, lines: Iterable[float], tol: float) -> float | None:
    """The line closest to ``value`` within ``tol``."""
    best = min(lines, key=lambda p: abs(p - value), default=None)
    return best if best is not None and abs(best - value) <= tol else None


# --- connection points --------------------------------------------------------------------------


def side_points(rect: Rect, rotation_deg: float = 0.0) -> list[Point]:
    """The four points a connector holds on to: top, left, bottom, right."""
    x, y, w, h = rect
    points = [(x + w / 2, y), (x, y + h / 2), (x + w / 2, y + h), (x + w, y + h / 2)]
    if not rotation_deg:
        return points
    cx, cy, angle = x + w / 2, y + h / 2, math.radians(rotation_deg)
    cos, sin = math.cos(angle), math.sin(angle)
    return [(cx + (px - cx) * cos - (py - cy) * sin, cy + (px - cx) * sin + (py - cy) * cos) for px, py in points]


def nearest_point(at: Point, groups: Iterable[tuple[object, Sequence[Point]]], tol: float) -> tuple[object, int, Point] | None:
    """The closest connection point as ``(owner, index, point)``."""
    best: tuple[float, object, int, Point] | None = None
    for owner, points in groups:
        for i, (px, py) in enumerate(points):
            far = math.hypot(px - at[0], py - at[1])
            if far <= tol and (best is None or far < best[0]):
                best = (far, owner, i, (px, py))
    return best[1:] if best is not None else None


# --- painting ----------------------------------------------------------------------------------

GUIDE_COLOR = "#E0457B"


def paint_guides(painter, guides: Iterable[Guide], to_screen) -> None:
    """Draws the guides; ``to_screen(x, y)`` gives the ``QPointF`` of a place on the page."""
    from PySide6.QtCore import QPointF, Qt
    from PySide6.QtGui import QColor, QPainter, QPen

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, False)
    for g in guides:
        upright = g.orient == "v"
        a = to_screen(g.pos, g.start) if upright else to_screen(g.start, g.pos)
        b = to_screen(g.pos, g.end) if upright else to_screen(g.end, g.pos)
        arrows = g.kind in ("gap", "size")
        pen = QPen(QColor(GUIDE_COLOR), 1.0, Qt.PenStyle.SolidLine if arrows else Qt.PenStyle.DashLine)
        pen.setCosmetic(True)
        painter.setPen(pen)
        if not arrows:
            over = QPointF(0.0, 8.0) if upright else QPointF(8.0, 0.0)
            painter.drawLine(a - over, b + over)
            continue
        painter.drawLine(a, b)
        side = QPointF(4.0, 0.0) if upright else QPointF(0.0, 4.0)
        for end, inward in ((a, 1.0), (b, -1.0)):
            painter.drawLine(end - side, end + side)
            tip = QPointF(0.0, 4.0 * inward) if upright else QPointF(4.0 * inward, 0.0)
            painter.drawLine(end, end + tip + side)
            painter.drawLine(end, end + tip - side)
    painter.restore()


def paint_points(painter, points: Iterable[tuple[float, float]], to_screen, *, active: tuple[float, float] | None = None) -> None:
    """Draws connection points; the one that would be taken is filled."""
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QColor, QPainter, QPen

    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setPen(QPen(QColor("#FFFFFF"), 1.0))
    for point in points:
        taken = active is not None and math.hypot(point[0] - active[0], point[1] - active[1]) < 1e-6
        painter.setBrush(QColor(GUIDE_COLOR if taken else "#6B7280"))
        at = to_screen(*point)
        size = 5.0 if taken else 3.5
        painter.drawEllipse(at, size, size)
    painter.setBrush(Qt.BrushStyle.NoBrush)
    painter.restore()
