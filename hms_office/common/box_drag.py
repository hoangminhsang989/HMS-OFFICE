"""Moving, sizing and turning a box with the mouse, with the lines of ``snapping`` that catch it."""

from __future__ import annotations

import math
from collections.abc import Sequence

from PySide6.QtCore import QPointF, Qt

from hms_office.common.snapping import Guide, Page, Point, Rect, along_axis, resized, snap_move, snap_resize

PULL_PX = 6.0  # how near, on the screen, a line catches a box
START_PX = 3.0  # a click often moves the mouse a little
TURN_GAP_PX = 22.0  # from the box up to its round turning handle

HANDLES = {"tl": (0, 0), "t": (0.5, 0), "tr": (1, 0), "r": (1, 0.5), "br": (1, 1), "b": (0.5, 1), "bl": (0, 1), "l": (0, 0.5)}
_SIDES = str.maketrans("tblr", "nswe")


def turned(point: Point, middle: Point, degrees: float) -> Point:
    if not degrees:
        return point
    a = math.radians(degrees)
    dx, dy = point[0] - middle[0], point[1] - middle[1]
    return middle[0] + dx * math.cos(a) - dy * math.sin(a), middle[1] + dx * math.sin(a) + dy * math.cos(a)


def middle_of(rect: Rect) -> Point:
    return rect[0] + rect[2] / 2.0, rect[1] + rect[3] / 2.0


def around(rect: Rect, degrees: float) -> Rect:
    """The upright box around a turned one."""
    if not degrees % 180.0:
        return rect
    cx, cy = middle_of(rect)
    a = math.radians(degrees)
    w = abs(rect[2] * math.cos(a)) + abs(rect[3] * math.sin(a))
    h = abs(rect[2] * math.sin(a)) + abs(rect[3] * math.cos(a))
    return cx - w / 2.0, cy - h / 2.0, w, h


def turn_handle(rect: Rect, degrees: float, gap: float) -> Point:
    return turned((rect[0] + rect[2] / 2.0, rect[1] - gap), middle_of(rect), degrees)


def cursor_of(handle: str, degrees: float = 0.0) -> Qt.CursorShape:
    if handle in ("move", ""):
        return Qt.CursorShape.SizeAllCursor if handle else Qt.CursorShape.ArrowCursor
    if handle not in HANDLES:
        return Qt.CursorShape.CrossCursor
    fx, fy = HANDLES[handle]
    angle = (math.degrees(math.atan2(fy - 0.5, fx - 0.5)) + degrees) % 180.0
    shapes = (Qt.CursorShape.SizeHorCursor, Qt.CursorShape.SizeFDiagCursor, Qt.CursorShape.SizeVerCursor, Qt.CursorShape.SizeBDiagCursor)
    return shapes[round(angle / 45.0) % 4]


class BoxDrag:
    """One drag from the press of the button on; ``handle`` is ``move``, ``turn`` or one of ``HANDLES``."""

    def __init__(
        self,
        rect: Rect,
        handle: str,
        at: QPointF,
        *,
        others: Sequence[Rect] = (),
        page: Page | None = None,
        turn: float = 0.0,
        min_size: tuple[float, float] = (1.0, 1.0),
        keep_ratio: bool = False,
    ) -> None:
        self.start, self.handle, self.turn = rect, handle, turn
        self.at = (at.x(), at.y())
        self.others, self.page = list(others), page
        self.min_size, self.keep_ratio = min_size, keep_ratio
        self.guides: list[Guide] = []

    def to(self, at: QPointF, pull: float, modifiers: Qt.KeyboardModifier = Qt.KeyboardModifier.NoModifier, *, grid: float = 0.0) -> tuple[Rect, float]:
        """The box and its angle with the mouse at ``at``; ``pull`` is the reach of a line.

        Shift keeps the direction, the proportions or steps of 15 degrees, Ctrl sizes around the
        middle and Alt lets go of the lines.
        """
        shift = bool(modifiers & Qt.KeyboardModifier.ShiftModifier)
        ctrl = bool(modifiers & Qt.KeyboardModifier.ControlModifier)
        if modifiers & Qt.KeyboardModifier.AltModifier:
            pull = grid = 0.0
        self.guides = []
        dx, dy = at.x() - self.at[0], at.y() - self.at[1]
        if self.handle == "turn":
            return self.start, self._angle(at, shift)
        if self.handle == "move":
            return self._moved(dx, dy, pull, shift, grid), self.turn
        return self._sized(dx, dy, pull, shift, ctrl, grid), self.turn

    def _angle(self, at: QPointF, steps: bool) -> float:
        cx, cy = middle_of(self.start)
        first = math.atan2(self.at[1] - cy, self.at[0] - cx)
        angle = (self.turn + math.degrees(math.atan2(at.y() - cy, at.x() - cx) - first)) % 360.0
        if steps:
            return round(angle / 15.0) * 15.0 % 360.0
        upright = round(angle / 90.0) * 90.0
        return upright % 360.0 if abs(angle - upright) < 3.0 else round(angle, 1)

    def _moved(self, dx: float, dy: float, pull: float, straight: bool, grid: float) -> Rect:
        x, y, w, h = self.start
        level = abs(dx) >= abs(dy)
        if straight:
            dx, dy = along_axis(dx, dy)
        if grid:
            return round((x + dx) / grid) * grid, round((y + dy) / grid) * grid, w, h
        if pull:
            box = around((x + dx, y + dy, w, h), self.turn)
            place, guides = snap_move(box, self.others, tol=pull, page=self.page)
            if not straight or level:
                dx += place[0] - box[0]
            if not straight or not level:
                dy += place[1] - box[1]
            self.guides = [g for g in guides if not straight or (g.orient == "v") == level] if straight else guides
        return x + dx, y + dy, w, h

    def _sized(self, dx: float, dy: float, pull: float, shift: bool, ctrl: bool, grid: float) -> Rect:
        sides = self.handle.translate(_SIDES)
        dx, dy = turned((dx, dy), (0.0, 0.0), -self.turn)
        ratio = (self.keep_ratio or shift) and len(sides) == 2 and self.start[2] > 0 and self.start[3] > 0
        rect = resized(self.start, sides, dx, dy, min_w=self.min_size[0], min_h=self.min_size[1], keep_ratio=ratio, from_center=ctrl)
        if self.turn % 360.0:
            # The side that does not move stays where it is on the page.
            was, now = middle_of(self.start), middle_of(rect)
            cx, cy = turned(now, was, self.turn)
            return cx - rect[2] / 2.0, cy - rect[3] / 2.0, rect[2], rect[3]
        if ctrl:
            return rect
        if grid and not ratio:
            low = [round(v / grid) * grid if side in sides else v for v, side in ((rect[0], "w"), (rect[1], "n"))]
            high = [round(v / grid) * grid if side in sides else v for v, side in ((rect[0] + rect[2], "e"), (rect[1] + rect[3], "s"))]
            return low[0], low[1], max(self.min_size[0], high[0] - low[0]), max(self.min_size[1], high[1] - low[1])
        if pull and not grid:
            kept = self.start[2] / self.start[3] if ratio else None
            rect, self.guides = snap_resize(rect, sides, self.others, tol=pull, page=self.page, ratio=kept, min_size=max(1.0, min(self.min_size)))
        return rect


def handle_at(at: QPointF, rect: Rect, degrees: float, reach: float, gap: float | None = None) -> str:
    """The handle under the mouse; with ``gap`` also the one that turns."""
    local = turned((at.x(), at.y()), middle_of(rect), -degrees)
    if gap is not None and math.hypot(local[0] - rect[0] - rect[2] / 2.0, local[1] - rect[1] + gap) <= reach:
        return "turn"
    for name, (fx, fy) in HANDLES.items():
        if abs(local[0] - rect[0] - fx * rect[2]) <= reach and abs(local[1] - rect[1] - fy * rect[3]) <= reach:
            return name
    return ""


def inside(at: QPointF, rect: Rect, degrees: float) -> bool:
    x, y = turned((at.x(), at.y()), middle_of(rect), -degrees)
    return rect[0] <= x <= rect[0] + rect[2] and rect[1] <= y <= rect[1] + rect[3]
