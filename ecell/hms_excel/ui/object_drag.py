"""Moving, sizing, turning and cropping the objects of a sheet with the mouse, with guides that catch."""

from __future__ import annotations

import math
from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QPen

from hms_excel.ui import connectors
from hms_excel.ui.dml_edit import crop_of, edit, new_shape, set_crop, xml_of

try:
    from hms_office.common import snapping
except ImportError:  # HMS-ECELL alone, without the rest of the suite
    snapping = None  # type: ignore[assignment]

if TYPE_CHECKING:
    from hms_excel.ui.grid_canvas import GridCanvas

Rect = tuple[float, float, float, float]

_PULL_PX = 6.0
_TURN_ARM_PX = 22.0
_HANDLE_PX = 8.0
_PLACES = {"nw": (0, 0), "n": (0.5, 0), "ne": (1, 0), "e": (1, 0.5), "se": (1, 1), "s": (0.5, 1), "sw": (0, 1), "w": (0, 0.5)}
_CURSORS = (Qt.CursorShape.SizeHorCursor, Qt.CursorShape.SizeFDiagCursor, Qt.CursorShape.SizeVerCursor, Qt.CursorShape.SizeBDiagCursor)
_DIRECTIONS = {"e": 0, "se": 1, "s": 2, "sw": 3, "w": 4, "nw": 5, "n": 6, "ne": 7}


class ObjectDrag:
    """What happens between pressing and releasing the mouse on an object."""

    def __init__(self, canvas: GridCanvas) -> None:
        self.canvas = canvas
        self.catch = True  # "Snap to Shape"
        self.catch_cells = False  # "Snap to Grid"
        self.crop_id: int | None = None
        self.pending: str | None = None  # shape of the gallery that the next drag draws
        self._reset()

    def _reset(self) -> None:
        self.drw: dict[str, Any] | None = None
        self.handle = ""
        self.start: Rect = (0.0, 0.0, 1.0, 1.0)
        self.rect: Rect | None = None
        self.deg = 0.0
        self.xml: str | None = None
        self.guides: list[Any] = []
        self.hold: dict[str, tuple[int, int] | None] = {}
        self.points: list[tuple[float, float]] = []
        self.first: tuple[int, int] | None = None
        self.taken: tuple[float, float] | None = None
        self.shapes: dict[int, dict[str, Any]] = {}
        self.others: list[Rect] = []
        self._sites: list[tuple[int, list[tuple[float, float]]]] | None = None
        self._cells: tuple[list[float], list[float]] | None = None

    # --- handles -------------------------------------------------------------------------------

    def handles(self, drw: dict[str, Any], rect: QRectF) -> dict[str, QRectF]:
        """Handles of a selected object, ``rect`` being its anchor on the screen."""
        centers = self._handle_points(drw, rect)
        half = _HANDLE_PX / 2.0
        return {k: QRectF(p.x() - half, p.y() - half, _HANDLE_PX, _HANDLE_PX) for k, p in centers.items()}

    def _handle_points(self, drw: dict[str, Any], rect: QRectF) -> dict[str, QPointF]:
        kind = drw.get("kind")
        if kind == "shape" and connectors.is_line(self.shown(drw)):
            now = self.shown(drw)
            start, end = connectors.ends_of(now, (rect.x(), rect.y(), rect.width(), rect.height()))
            if self.canvas._right_to_left:
                start, end = ((rect.left() + rect.right() - p[0], p[1]) for p in (start, end))
            return {"start": QPointF(*start), "end": QPointF(*end)}
        deg = self.angle(drw)
        x, y, w, h = connectors.upright((rect.x(), rect.y(), rect.width(), rect.height()), deg)
        center = (x + w / 2.0, y + h / 2.0)
        out = {k: QPointF(*connectors.turned((x + w * fx, y + h * fy), center, deg)) for k, (fx, fy) in _PLACES.items()}
        if kind in ("shape", "picture") and not self.cropping(drw):
            out["turn"] = QPointF(*connectors.turned((x + w / 2.0, y - _TURN_ARM_PX), center, deg))
        return out

    def angle(self, drw: dict[str, Any]) -> float:
        if self.drw is not None and int(drw["id"]) == int(self.drw["id"]):
            return self.deg
        return float(drw.get("rotation_deg") or 0.0)

    def shown(self, drw: dict[str, Any]) -> dict[str, Any]:
        """The object as it looks at this moment of the drag."""
        if self.drw is None or int(drw["id"]) != int(self.drw["id"]):
            return drw
        out = {**drw, "rotation_deg": self.deg}
        if self.xml is not None:
            if not drw.get("source") and drw.get("media_id") is not None:
                out["source_media"] = {"rId1": drw["media_id"]}
            out["source"] = self.xml
        return out

    def cropping(self, drw: dict[str, Any]) -> bool:
        return self.crop_id is not None and int(drw["id"]) == self.crop_id and drw.get("kind") == "picture"

    def paint_handles(self, painter: QPainter, drw: dict[str, Any], rect: QRectF, accent: QColor) -> None:
        points = self._handle_points(drw, rect)
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        crop = self.cropping(drw)
        if "nw" in points:
            painter.setPen(QPen(QColor("#111111") if crop else accent, 1.0))
            corners = [points[k] for k in ("nw", "ne", "se", "sw")]
            for a, b in zip(corners, corners[1:] + corners[:1]):
                painter.drawLine(a, b)
        if "turn" in points:
            painter.drawLine(points["n"], points["turn"])
        for key, at in points.items():
            painter.setPen(QPen(QColor("#111111") if crop else accent, 1.2))
            painter.setBrush(QColor("#111111") if crop else QColor("#FFFFFF"))
            if crop:
                size = QRectF(at.x() - 7, at.y() - 2, 14, 4) if key in ("n", "s") else QRectF(at.x() - 2, at.y() - 7, 4, 14)
                painter.drawRect(size if len(key) == 1 else QRectF(at.x() - 5, at.y() - 5, 10, 10))
            else:
                painter.drawEllipse(at, _HANDLE_PX / 2.0, _HANDLE_PX / 2.0)
            if key == "turn":
                painter.setPen(QPen(accent, 1.4))
                painter.setBrush(Qt.BrushStyle.NoBrush)
                painter.drawArc(QRectF(at.x() - 7, at.y() - 7, 14, 14), 30 * 16, 260 * 16)
        painter.restore()

    def cursor(self, drw: dict[str, Any], handle: str) -> Qt.CursorShape:
        if handle in ("start", "end"):
            return Qt.CursorShape.CrossCursor
        if handle == "turn":
            return Qt.CursorShape.OpenHandCursor
        step = _DIRECTIONS.get(handle, 0) + round(self.angle(drw) / 45.0)
        return _CURSORS[step % 4]

    # --- hits ----------------------------------------------------------------------------------

    def hit(self, drw: dict[str, Any], rect: QRectF, pos: QPointF) -> bool:
        """Whether the mouse is on the object itself, not only in the box around it."""
        if drw.get("kind") not in ("shape", "textbox", "picture"):
            return rect.contains(pos)
        reach = 5.0
        if not rect.adjusted(-reach, -reach, reach, reach).contains(pos) and not self.angle(drw):
            return False
        if connectors.is_line(drw):
            points = self._handle_points(drw, rect)
            return _distance(pos, points["start"], points["end"]) <= reach
        deg = self.angle(drw)
        x, y, w, h = connectors.upright((rect.x(), rect.y(), rect.width(), rect.height()), deg)
        px, py = connectors.turned((pos.x(), pos.y()), (x + w / 2.0, y + h / 2.0), -deg)
        box = QRectF(x, y, w, h)
        at = QPointF(px, py)
        if self._is_empty(drw):
            inner = box.adjusted(reach, reach, -reach, -reach)
            return box.adjusted(-reach, -reach, reach, reach).contains(at) and not inner.contains(at)
        return box.contains(at)

    @staticmethod
    def _is_empty(drw: dict[str, Any]) -> bool:
        """A frame without filling and text: the cells inside it can still be clicked."""
        source = str(drw.get("source") or "")
        if drw.get("kind") != "shape" or str(drw.get("text") or "").strip() or not source.startswith(("<xdr:sp ", "<xdr:sp>")):
            return False
        props = source.split("<a:ln", 1)[0]
        return "<a:noFill/>" in props and "<a:solidFill" not in props

    # --- dragging ------------------------------------------------------------------------------

    def begin(self, drw: dict[str, Any], handle: str, rect: Rect) -> None:
        self._reset()
        self.drw = drw
        self.handle = handle
        self.start = rect
        self.rect = rect
        self.deg = float(drw.get("rotation_deg") or 0.0)
        drawings = self.canvas._bridge.list_drawings()
        self.shapes = {int(d["id"]): d for d in drawings}
        mine = int(drw["id"])
        self.others = [tuple(d["rect"]) for d in drawings if int(d["id"]) != mine and not d.get("hidden") and not connectors.is_line(d)]

    def end(self) -> None:
        self._reset()

    def draw(self, at: tuple[float, float]) -> None:
        """Starts drawing the shape picked in the gallery at a point of the sheet."""
        preset, self.pending = self.pending or "rect", None
        known, text, style, xml = new_shape(preset)
        phantom = {
            "id": -1, "kind": "shape", "preset": known, "text": text, "style": style, "rotation_deg": 0.0,
            "source": xml, "rect": (*at, 0.0, 0.0), "new": preset,
        }
        line = connectors.is_line(phantom)
        self.begin(phantom, "end" if line else "se", (*at, 0.0, 0.0))
        if line and snapping is not None and self.catch:
            found = snapping.nearest_point(at, self._site_groups(), 2.0 * self._tol())
            if found is not None:
                owner, index, at = found
                self.start = self.rect = (*at, 0.0, 0.0)
                self.first = (int(owner), index)  # type: ignore[call-overload]
                phantom["rect"] = self.start

    def _insert(self) -> int:
        """Writes the drawn shape; a click alone gives it one inch, as in Excel."""
        drw, rect = self.drw or {}, self.rect or self.start
        bridge = self.canvas._bridge
        line = self.handle == "end"
        if max(rect[2], rect[3]) < 4.0:
            rect = (self.start[0], self.start[1], 96.0, 96.0)
            if line:
                ends = ((rect[0], rect[1]), (rect[0] + 96.0, rect[1] + 96.0))
                rect, self.deg, self.xml = connectors.line_between(drw, *ends, hold=self._held(None), shapes=self.shapes)
        with bridge.undo_group("Insert Shape"):
            made = bridge.insert_shape(str(drw["new"]), x=rect[0], y=rect[1], width=rect[2], height=rect[3])
            did = int(made["id"])
            if line and self.xml is not None:
                bridge.update_drawing(
                    did, x=rect[0], y=rect[1], width=rect[2], height=rect[3], rotation_deg=self.deg, source_xml=self.xml
                )
        return did

    def _held(self, end: tuple[int, int] | None) -> dict[str, tuple[int, int] | None]:
        return {"stCxn": self.first, "endCxn": end}

    def _site_groups(self) -> list[tuple[int, list[tuple[float, float]]]]:
        if self._sites is None:
            mine = int((self.drw or {"id": -1})["id"])
            self._sites = [
                (i, connectors.sites_of(d))
                for i, d in self.shapes.items()
                if i != mine and d.get("kind") in ("shape", "picture") and not d.get("hidden") and not connectors.is_line(d)
            ]
        return self._sites

    @property
    def active(self) -> bool:
        return self.drw is not None

    def _tol(self) -> float:
        return _PULL_PX / max(self.canvas._zoom, 0.1)

    def _reach(self, alt: bool) -> float:
        return self._tol() * (4.0 if alt or self.catch_cells else 1.0)

    def _cell_lines(self) -> tuple[list[float], list[float]]:
        """Edges of the cells in view, in pixels of the sheet."""
        if self._cells is None:
            canvas, bridge = self.canvas, self.canvas._bridge
            frozen_rows, rows, frozen_cols, cols, *_ = canvas._pane_geometry()
            xs, ys = set(), set()
            for c, _x, _w in (*frozen_cols, *cols):
                xs.update((bridge.sheet_scroll_offset(c, 0)[0], bridge.sheet_scroll_offset(c + 1, 0)[0]))
            for r, _y, _h in (*frozen_rows, *rows):
                ys.update((bridge.sheet_scroll_offset(0, r)[1], bridge.sheet_scroll_offset(0, r + 1)[1]))
            self._cells = (sorted(xs), sorted(ys))
        return self._cells

    def _snap(self, alt: bool) -> tuple[list[Rect], Any]:
        alt = alt or self.catch_cells
        """What pulls: the edges of the cells with Alt, as in Excel, else the other objects."""
        if alt:
            xs, ys = self._cell_lines()
            return [], snapping.Page(None, xs, ys)
        return (self.others if self.catch else []), None

    def move(self, dx: float, dy: float, *, shift: bool, ctrl: bool, alt: bool) -> Rect:
        """The new anchor box after the mouse went ``dx``, ``dy`` pixels of the sheet."""
        assert self.drw is not None
        self.guides, self.points, self.taken = [], [], None
        if self.handle == "move":
            self.rect = self._moved(dx, dy, shift, alt)
        elif self.handle in ("start", "end"):
            self._end_moved(dx, dy, shift)
        elif self.handle == "turn":
            self._turned(dx, dy, shift)
        elif self.cropping(self.drw):
            self._cropped(dx, dy)
        else:
            self._sized(dx, dy, shift, ctrl, alt)
        return self.rect or self.start

    def _moved(self, dx: float, dy: float, shift: bool, alt: bool) -> Rect:
        x, y, w, h = self.start
        if snapping is None:
            return max(0.0, x + dx), max(0.0, y + dy), w, h
        if shift:
            dx, dy = snapping.along_axis(dx, dy)
        rect = (max(0.0, x + dx), max(0.0, y + dy), w, h)
        others, page = self._snap(alt)
        rect, self.guides = snapping.snap_move(rect, others, tol=self._reach(alt), page=page)
        return max(0.0, rect[0]), max(0.0, rect[1]), w, h

    def _sized(self, dx: float, dy: float, shift: bool, ctrl: bool, alt: bool) -> None:
        drw = self.drw or {}
        # A picture keeps its shape at the corners; other objects do so with Shift.
        keep = len(self.handle) == 2 and (drw.get("kind") == "picture") != shift
        box = connectors.upright(self.start, self.deg)
        if snapping is None:
            self.rect = _plain_resize(self.start, self.handle, dx, dy)
            return
        if drw.get("new"):
            self._drawn(dx, dy, shift, alt)
            return
        lx, ly = connectors.turned((dx, dy), (0.0, 0.0), -self.deg)
        least = (24.0, 20.0) if drw.get("kind") in ("chart", "form_control") else (4.0, 4.0)
        new = snapping.resized(box, self.handle, lx, ly, min_w=least[0], min_h=least[1], keep_ratio=keep, from_center=ctrl)
        if not self.deg and not ctrl:
            others, page = self._snap(alt)
            ratio = box[2] / box[3] if keep and box[3] else None
            tol = self._reach(alt)
            new, self.guides = snapping.snap_resize(new, self.handle, others, tol=tol, page=page, ratio=ratio, min_size=4.0)
        if self.deg:
            # The box turns about its own centre, so the centre moves along the turned axes.
            old_c = (box[0] + box[2] / 2.0, box[1] + box[3] / 2.0)
            cx, cy = connectors.turned((new[0] + new[2] / 2.0, new[1] + new[3] / 2.0), old_c, self.deg)
            new = (cx - new[2] / 2.0, cy - new[3] / 2.0, new[2], new[3])
        x, y, w, h = connectors.upright(new, self.deg)
        if not self.deg and (x < 0 or y < 0):
            w, h, x, y = w + min(x, 0.0), h + min(y, 0.0), max(x, 0.0), max(y, 0.0)
        self.rect = (x, y, w, h)

    def _drawn(self, dx: float, dy: float, shift: bool, alt: bool) -> None:
        """A new shape from the point where the mouse went down, to any side; Shift makes it square."""
        if shift:
            dx, dy = (math.copysign(max(abs(dx), abs(dy)), d) for d in (dx, dy))
        x, y = self.start[:2]
        rect = (max(0.0, min(x, x + dx)), max(0.0, min(y, y + dy)), abs(dx), abs(dy))
        if not shift:
            others, page = self._snap(alt)
            handle = ("n" if dy < 0 else "s") + ("w" if dx < 0 else "e")
            rect, self.guides = snapping.snap_resize(rect, handle, others, tol=self._reach(alt), page=page, min_size=1.0)
        self.rect = rect

    def _turned(self, dx: float, dy: float, shift: bool) -> None:
        drw = self.drw or {}
        old = float(drw.get("rotation_deg") or 0.0)
        box = connectors.upright(self.start, old)
        center = (box[0] + box[2] / 2.0, box[1] + box[3] / 2.0)
        arm = _TURN_ARM_PX / max(self.canvas._zoom, 0.1)
        grip = connectors.turned((center[0], box[1] - arm), center, old)
        deg = math.degrees(math.atan2(grip[0] + dx - center[0], center[1] - grip[1] - dy)) % 360.0
        if shift:
            deg = round(deg / 15.0) * 15.0
        else:
            near = round(deg / 45.0) * 45.0
            deg = near if abs(deg - near) <= 2.0 else round(deg, 1)
        self.deg = deg % 360.0
        self.rect = connectors.upright(box, self.deg)

    def _end_moved(self, dx: float, dy: float, shift: bool) -> None:
        drw = self.drw or {}
        ends = list(connectors.ends_of(drw, self.start))
        which = 0 if self.handle == "start" else 1
        key = ("stCxn", "endCxn")[which]
        at = (max(0.0, ends[which][0] + dx), max(0.0, ends[which][1] + dy))
        self.hold = {key: None}
        if shift:
            fixed = ends[1 - which]
            far = math.hypot(at[0] - fixed[0], at[1] - fixed[1])
            angle = round(math.atan2(at[1] - fixed[1], at[0] - fixed[0]) / (math.pi / 4)) * (math.pi / 4)
            at = (fixed[0] + far * math.cos(angle), fixed[1] + far * math.sin(angle))
        elif snapping is not None and self.catch:
            groups = self._site_groups()
            reach = 3.0 * self._tol()
            self.points = [p for i, points in groups for p in points if _near(at, tuple(self.shapes[i]["rect"]), reach)]
            found = snapping.nearest_point(at, groups, 2.0 * self._tol())
            if found is not None:
                owner, index, at = found
                self.taken = at
                self.hold = {key: (int(owner), index)}  # type: ignore[call-overload]
        ends[which] = at
        if self.first is not None:
            self.hold["stCxn"] = self.first
        self.rect, self.deg, self.xml = connectors.line_between(drw, ends[0], ends[1], hold=self.hold, shapes=self.shapes)

    def _cropped(self, dx: float, dy: float) -> None:
        drw = self.drw or {}
        xml = xml_of(drw) or ""
        left, top, right, bottom = crop_of(xml)
        x, y, w, h = connectors.upright(self.start, self.deg)
        lx, ly = connectors.turned((dx, dy), (0.0, 0.0), -self.deg)
        full_w, full_h = w / max(0.01, 1.0 - left - right), h / max(0.01, 1.0 - top - bottom)
        x0, y0, x1, y1 = x, y, x + w, y + h
        whole = (x - left * full_w, y - top * full_h, x + w + right * full_w, y + h + bottom * full_h)
        if "w" in self.handle:
            x0 = min(max(whole[0], x0 + lx), x1 - 8.0)
        if "e" in self.handle:
            x1 = max(min(whole[2], x1 + lx), x0 + 8.0)
        if "n" in self.handle:
            y0 = min(max(whole[1], y0 + ly), y1 - 8.0)
        if "s" in self.handle:
            y1 = max(min(whole[3], y1 + ly), y0 + 8.0)
        cut = ((x0 - whole[0]) / full_w, (y0 - whole[1]) / full_h, (whole[2] - x1) / full_w, (whole[3] - y1) / full_h)
        self.xml = edit(xml, lambda root: set_crop(root, *(max(0.0, c) for c in cut)))
        center = (x + w / 2.0, y + h / 2.0)
        cx, cy = connectors.turned(((x0 + x1) / 2.0, (y0 + y1) / 2.0), center, self.deg)
        new = (cx - (x1 - x0) / 2.0, cy - (y1 - y0) / 2.0, x1 - x0, y1 - y0)
        self.rect = connectors.upright(new, self.deg)

    # --- showing and keeping -------------------------------------------------------------------

    def paint(self, painter: QPainter, clip: QRectF) -> None:
        """Guides and connection points over the sheet, while the mouse is down."""
        if snapping is None or self.drw is None:
            return
        if self.drw.get("new") and self.rect is not None:
            rect, _ = self.canvas._float_screen_rect_and_clip(self.drw, self.rect)
            self.canvas._paint_shape_or_textbox(painter, self.shown(self.drw), rect)
        if not (self.guides or self.points):
            return
        base, _ = self.canvas._float_screen_rect_and_clip(self.drw, self.start)
        zoom, rtl = self.canvas._zoom, self.canvas._right_to_left
        sx, sy = self.start[0], self.start[1]

        def to_screen(x: float, y: float) -> QPointF:
            return QPointF(base.right() - (x - sx) * zoom if rtl else base.left() + (x - sx) * zoom, base.top() + (y - sy) * zoom)

        painter.save()
        painter.setClipRect(clip)
        snapping.paint_guides(painter, self.guides, to_screen)
        snapping.paint_points(painter, self.points, to_screen, active=self.taken)
        painter.restore()

    def commit(self, *, copy: bool = False) -> int | None:
        """Writes the result into the workbook; the number of the object now selected."""
        drw, rect = self.drw, self.rect
        if drw is None or rect is None:
            return None
        if drw.get("new"):
            return self._insert()
        bridge, did = self.canvas._bridge, int(drw["id"])
        turned_by = abs(self.deg - float(drw.get("rotation_deg") or 0.0)) > 0.01
        far = max(abs(a - b) for a, b in zip(self.start, rect))
        if far <= 0.5 and not turned_by and self.xml is None:
            return None
        if copy and self.handle == "move" and drw.get("kind") in ("shape", "picture"):
            new = bridge.copy_drawing(did, dx=rect[0] - self.start[0], dy=rect[1] - self.start[1])
            return int(new["id"])
        with bridge.undo_group("Object"):
            changes: dict[str, Any] = {}
            if far > 0.01:
                changes.update(x=rect[0], y=rect[1], width=rect[2], height=rect[3])
            if turned_by:
                changes["rotation_deg"] = self.deg
            if self.xml is not None:
                changes["source_xml"] = self.xml
            bridge.update_drawing(did, **changes)
            connectors.follow(bridge, [did])
        return did


def _near(at: tuple[float, float], rect: Rect, reach: float) -> bool:
    x, y, w, h = rect
    return x - reach <= at[0] <= x + w + reach and y - reach <= at[1] <= y + h + reach


def _distance(p: QPointF, a: QPointF, b: QPointF) -> float:
    """From a point to a piece of a straight line."""
    d = b - a
    length = d.x() * d.x() + d.y() * d.y()
    t = 0.0 if length == 0 else max(0.0, min(1.0, ((p.x() - a.x()) * d.x() + (p.y() - a.y()) * d.y()) / length))
    return math.hypot(p.x() - a.x() - t * d.x(), p.y() - a.y() - t * d.y())


def _plain_resize(start: Rect, handle: str, dx: float, dy: float) -> Rect:
    x, y, w, h = start
    if "e" in handle:
        w = max(4.0, w + dx)
    if "s" in handle:
        h = max(4.0, h + dy)
    if "w" in handle:
        dx = min(dx, w - 4.0)
        x, w = x + dx, w - dx
    if "n" in handle:
        dy = min(dy, h - 4.0)
        y, h = y + dy, h - dy
    return x, y, w, h
