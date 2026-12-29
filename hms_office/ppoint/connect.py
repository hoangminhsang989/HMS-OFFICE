"""Lines of a slide: their two ends, the points of shapes they hold on to, and how they follow."""

from __future__ import annotations

import math
from collections.abc import Iterable
from typing import Any

from hms_office.common.box_drag import middle_of, turned
from hms_office.common.snapping import Point, Rect

CONNECTORS = ("connector_elbow", "bentConnector3", "connector_curved", "curvedConnector3", "connector_straight", "straightConnector1")
_STRAIGHT = ("line", "connector_straight", "straightConnector1")

_D = 0.5 - math.sqrt(0.125)
# In the order of the file format, which counts them against the clock from the top
_SITES: dict[str, tuple[Point, ...]] = {
    "ellipse": ((0.5, 0), (_D, _D), (0, 0.5), (_D, 1 - _D), (0.5, 1), (1 - _D, 1 - _D), (1, 0.5), (1 - _D, _D)),
    "triangle": ((0.5, 0), (0.25, 0.5), (0, 1), (0.5, 1), (1, 1), (0.75, 0.5)),
    "star5": ((0.5, 0), (0, 0.382), (0.191, 1), (0.809, 1), (1, 0.382)),
}
_FOUR: tuple[Point, ...] = ((0.5, 0), (0, 0.5), (0.5, 1), (1, 0.5))


def is_line(el: dict[str, Any] | None) -> bool:
    return bool(el) and (el.get("kind") == "line" or el.get("kind") in CONNECTORS)


def rect_of(el: dict[str, Any]) -> Rect:
    return float(el.get("x_pt", 0.0)), float(el.get("y_pt", 0.0)), float(el.get("w_pt", 100.0)), float(el.get("h_pt", 50.0))


def turn_of(el: dict[str, Any]) -> float:
    return float(el.get("rotation_deg", 0.0) or 0.0)


def _from_box(fx: float, fy: float, el: dict[str, Any]) -> Point:
    x, y, w, h = rect = rect_of(el)
    fx = 1 - fx if el.get("flip_h") else fx
    fy = 1 - fy if el.get("flip_v") else fy
    return turned((x + fx * w, y + fy * h), middle_of(rect), turn_of(el))


def ends_of(el: dict[str, Any]) -> tuple[Point, Point]:
    return _from_box(0.0, 0.0, el), _from_box(1.0, 1.0, el)


def sites_of(el: dict[str, Any]) -> list[Point]:
    """Where a connector may hold on to this object."""
    return [_from_box(fx, fy, el) for fx, fy in _SITES.get(str(el.get("kind")), _FOUR)]


def set_ends(el: dict[str, Any], a: Point, b: Point) -> None:
    """Puts the line from ``a`` to ``b``; a bent one keeps the way it leaves its first end."""
    turn = 0.0 if el.get("kind") in _STRAIGHT else turn_of(el)
    middle = ((a[0] + b[0]) / 2.0, (a[1] + b[1]) / 2.0)
    (ax, ay), (bx, by) = turned(a, middle, -turn), turned(b, middle, -turn)
    el.update(
        x_pt=round(min(ax, bx), 2), y_pt=round(min(ay, by), 2), w_pt=round(abs(bx - ax), 2), h_pt=round(abs(by - ay), 2),
        flip_h=bx < ax - 1e-6, flip_v=by < ay - 1e-6, rotation_deg=turn,
    )


def path_of(el: dict[str, Any]) -> list[Point]:
    """The line as straight pieces, to find it under the mouse."""
    if el.get("kind") in _STRAIGHT:
        return list(ends_of(el))
    if el.get("kind") in ("connector_elbow", "bentConnector3"):
        return [_from_box(fx, fy, el) for fx, fy in ((0, 0), (0.5, 0), (0.5, 1), (1, 1))]
    # Two bows that meet upright in the middle
    half = [(1.5 * t * (1 - t) ** 2 * 0.5 + 1.5 * t * t * (1 - t) + 0.5 * t**3, 0.75 * t * t * (1 - t) + 0.5 * t**3) for t in (i / 8.0 for i in range(9))]
    return [_from_box(fx, fy, el) for fx, fy in half + [(1 - fx, 1 - fy) for fx, fy in reversed(half[:-1])]]


def distance(at: Point, el: dict[str, Any]) -> float:
    path = path_of(el)
    best = math.inf
    for (ax, ay), (bx, by) in zip(path, path[1:]):
        dx, dy = bx - ax, by - ay
        long = dx * dx + dy * dy
        t = max(0.0, min(1.0, ((at[0] - ax) * dx + (at[1] - ay) * dy) / long)) if long else 0.0
        best = min(best, math.hypot(at[0] - ax - t * dx, at[1] - ay - t * dy))
    return best


def follow(elements: Iterable[dict[str, Any]], shape: dict[str, Any], before: tuple[Rect, float]) -> None:
    """Takes along the ends of the lines that hold on to ``shape``, which was ``before`` elsewhere."""
    name = str(shape.get("id") or "")
    was, was_turn = before
    now, now_turn = rect_of(shape), turn_of(shape)
    if not name or (was == now and was_turn == now_turn):
        return

    def moved(p: Point) -> Point:
        x, y = turned(p, middle_of(was), -was_turn)
        fx = (x - was[0]) / was[2] if was[2] else 0.5
        fy = (y - was[1]) / was[3] if was[3] else 0.5
        return turned((now[0] + fx * now[2], now[1] + fy * now[3]), middle_of(now), now_turn)

    for el in elements:
        if not is_line(el):
            continue
        at_start, at_end = str(el.get("start_conn_id") or "") == name, str(el.get("end_conn_id") or "") == name
        if at_start or at_end:
            a, b = ends_of(el)
            set_ends(el, moved(a) if at_start else a, moved(b) if at_end else b)
