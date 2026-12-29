"""Lines and connectors on a sheet: their two ends, and the shapes the ends hold on to."""

from __future__ import annotations

import math
from collections.abc import Iterable
from typing import TYPE_CHECKING, Any
from xml.etree import ElementTree

from hms_excel.ui.dml_edit import A_NS, R_NS, XDR_NS, A, XDR, edit, shape_props, xml_of
from hms_excel.ui.dml_shape import lies_on_side, object_geometry, parse_xml

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

Rect = tuple[float, float, float, float]
Point = tuple[float, float]

_LINES = ("line", "straightConnector1", "bentConnector", "curvedConnector")


def _tag(node) -> str:
    return node.tag.rsplit("}", 1)[-1]


def _xfrm(root):
    props = shape_props(root)
    return next((c for c in props if _tag(c) == "xfrm"), None) if props is not None else None


def is_line(drw: dict[str, Any]) -> bool:
    """Whether an object is a line or connector, which has two ends rather than eight handles."""
    if drw.get("kind") != "shape":
        return False
    root = parse_xml(xml_of(drw) or "")
    if root is None or _tag(root) not in ("sp", "cxnSp"):
        return False
    shape = shape_props(root).find(f"{A}prstGeom")
    return shape is not None and str(shape.get("prst") or "").startswith(_LINES)


def upright(rect: Rect, deg: float) -> Rect:
    """The box before its turn, from the box the sheet holds; the same way back."""
    if not lies_on_side(deg):
        return rect
    x, y, w, h = rect
    return x + (w - h) / 2.0, y + (h - w) / 2.0, h, w


def turned(point: Point, center: Point, deg: float) -> Point:
    angle = math.radians(deg)
    dx, dy = point[0] - center[0], point[1] - center[1]
    return center[0] + dx * math.cos(angle) - dy * math.sin(angle), center[1] + dx * math.sin(angle) + dy * math.cos(angle)


def _look(drw: dict[str, Any]) -> tuple[bool, bool]:
    x = _xfrm(parse_xml(xml_of(drw) or "<x/>"))
    return (x is not None and x.get("flipH") in ("1", "true"), x is not None and x.get("flipV") in ("1", "true"))


def ends_of(drw: dict[str, Any], rect: Rect | None = None) -> tuple[Point, Point]:
    """Where a line starts and ends on the sheet."""
    deg = float(drw.get("rotation_deg") or 0.0)
    x, y, w, h = upright(rect or tuple(drw["rect"]), deg)
    flip_h, flip_v = _look(drw)
    center = (x + w / 2.0, y + h / 2.0)
    start = (x + w if flip_h else x, y + h if flip_v else y)
    end = (x if flip_h else x + w, y if flip_v else y + h)
    return turned(start, center, deg), turned(end, center, deg)


def sites_of(drw: dict[str, Any], rect: Rect | None = None) -> list[Point]:
    """The connection points of a shape or picture on the sheet."""
    deg = float(drw.get("rotation_deg") or 0.0)
    x, y, w, h = upright(rect or tuple(drw["rect"]), deg)
    geometry = object_geometry(xml_of(drw) or "", w, h) if drw.get("kind") in ("shape", "picture") else None
    points = [(p.x(), p.y()) for p in geometry.sites] if geometry is not None else []
    if not points:
        points = [(w / 2.0, 0.0), (0.0, h / 2.0), (w / 2.0, h), (w, h / 2.0)]
    flip_h, flip_v = _look(drw)
    center = (x + w / 2.0, y + h / 2.0)
    return [
        turned((x + (w - px if flip_h else px), y + (h - py if flip_v else py)), center, deg) for px, py in points
    ]


def _leaves_upright(drw: dict[str, Any] | None, site: int | None) -> bool:
    """Whether a connector leaves its shape through the top or bottom."""
    if drw is None or site is None:
        return False
    points = sites_of(drw)
    if site >= len(points):
        return False
    x, y, w, h = drw["rect"]
    px, py = points[site]
    return min(abs(py - y), abs(py - y - h)) < min(abs(px - x), abs(px - x - w))


def _as_connector(root):
    """``root`` as a ``cxnSp``: only such a line can hold on to shapes."""
    if _tag(root) == "cxnSp":
        return root
    out = ElementTree.Element(f"{XDR}cxnSp", {"macro": ""})
    names = ElementTree.SubElement(out, f"{XDR}nvCxnSpPr")
    for old in root.iter(f"{XDR}cNvPr"):
        names.append(old)
        break
    ElementTree.SubElement(names, f"{XDR}cNvCxnSpPr")
    out.append(shape_props(root))
    style = root.find(f"{XDR}style")
    if style is not None:
        out.append(style)
    return out


def line_between(
    drw: dict[str, Any],
    start: Point,
    end: Point,
    *,
    hold: dict[str, tuple[int, int] | None] | None = None,
    shapes: dict[int, dict[str, Any]] | None = None,
) -> tuple[Rect, float, str]:
    """Box, turn and XML of a line from ``start`` to ``end``.

    ``hold`` names the shape and point for ``stCxn`` and ``endCxn``; ``None`` lets go.
    """
    root = parse_xml(xml_of(drw) or "")
    glued = {key: (_int(node.get("id")), _int(node.get("idx"))) for key, node in _glue(root)}
    glued.update(hold or {})
    if any(glued.values()):
        root = _as_connector(root)
    prst = str(shape_props(root).find(f"{A}prstGeom").get("prst"))
    at = glued.get("stCxn")
    upright_start = prst.startswith(("bentConnector", "curvedConnector")) and _leaves_upright(
        (shapes or {}).get(at[0]) if at else None, at[1] if at else None
    )
    dx, dy = end[0] - start[0], end[1] - start[1]
    rect = (min(start[0], end[0]), min(start[1], end[1]), abs(dx), abs(dy))
    if upright_start:
        deg, flip_h, flip_v = 90.0, dy < 0, dx > 0
    else:
        deg, flip_h, flip_v = 0.0, dx < 0, dy < 0

    def change(node) -> None:
        x = _xfrm(node)
        for key, on in (("flipH", flip_h), ("flipV", flip_v)):
            x.attrib.pop(key, None)
            if on:
                x.set(key, "1")
        x.attrib.pop("rot", None)
        if deg:
            x.set("rot", str(round(deg * 60000)))
        w, h = (rect[3], rect[2]) if deg else (rect[2], rect[3])
        for part in x:
            if _tag(part) == "ext":
                part.set("cx", str(round(w * 9525)))
                part.set("cy", str(round(h * 9525)))
        holder = node.find(f".//{XDR}cNvCxnSpPr")
        if holder is None:
            return
        for old in [c for c in holder if _tag(c) in ("stCxn", "endCxn")]:
            holder.remove(old)
        place = 1 if len(holder) and _tag(holder[0]) == "cxnSpLocks" else 0
        for key in ("endCxn", "stCxn"):
            if glued.get(key):
                holder.insert(place, ElementTree.Element(f"{A}{key}", {"id": str(glued[key][0]), "idx": str(glued[key][1])}))

    for prefix, uri in (("xdr", XDR_NS), ("a", A_NS), ("r", R_NS)):
        ElementTree.register_namespace(prefix, uri)
    text = xml_of(drw) if _tag(parse_xml(xml_of(drw) or "")) == _tag(root) else ElementTree.tostring(root, encoding="unicode")
    return rect, deg, edit(str(text), change)


def _int(value: str | None) -> int:
    try:
        return int(value or 0)
    except ValueError:
        return 0


def _glue(root) -> Iterable[tuple[str, Any]]:
    return [(_tag(n), n) for n in root.iter() if _tag(n) in ("stCxn", "endCxn")] if root is not None else []


def follow(bridge: WorkbookBridge, moved: Iterable[int], *, sheet: str | None = None) -> int:
    """Moves the ends of connectors that hold on to the ``moved`` shapes; returns how many."""
    moved = {int(i) for i in moved}
    drawings = bridge.list_drawings(sheet)
    if not any(d.get("kind") == "shape" and "Cxn " in str(d.get("source") or "") for d in drawings):
        return 0
    shapes = {int(d["id"]): d for d in drawings}
    count = 0
    for drw in drawings:
        if drw.get("kind") != "shape" or not drw.get("source") or not is_line(drw):
            continue
        glued = {key: (_int(n.get("id")), _int(n.get("idx"))) for key, n in _glue(parse_xml(str(drw["source"])))}
        if not any(owner in moved for owner, _ in glued.values()):
            continue
        ends = dict(zip(("stCxn", "endCxn"), ends_of(drw)))
        before = dict(ends)
        for key, (owner, site) in glued.items():
            points = sites_of(shapes[owner]) if owner in shapes else []
            if site < len(points):
                ends[key] = points[site]
        if all(math.hypot(ends[k][0] - before[k][0], ends[k][1] - before[k][1]) < 0.5 for k in ends):
            continue
        rect, deg, xml = line_between(drw, ends["stCxn"], ends["endCxn"], shapes=shapes)
        bridge.update_drawing(
            int(drw["id"]), x=rect[0], y=rect[1], width=rect[2], height=rect[3], rotation_deg=deg, source_xml=xml, sheet=sheet
        )
        count += 1
    return count
