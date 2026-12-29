"""Paints shapes, pictures and groups from the XML of their file, on the screen and on paper."""

from __future__ import annotations

import math
from collections.abc import Callable
from dataclasses import dataclass, field, replace
from functools import lru_cache
from typing import Any
from xml.etree import ElementTree

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QImage,
    QLinearGradient,
    QPainter,
    QPainterPath,
    QPen,
    QPolygonF,
    QRadialGradient,
    QTextCharFormat,
    QTextLayout,
    QTextOption,
    QTransform,
)

from .dml_edit import media_of, xml_of
from .dml_geometry import A, Geometry, geometry_of

R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
EMU_PER_PT = 12700.0
_ROT = 60000.0

DEFAULT_THEME = {
    "dk1": "000000", "lt1": "FFFFFF", "dk2": "1F497D", "lt2": "EEECE1", "accent1": "4F81BD", "accent2": "C0504D", "accent3": "9BBB59",
    "accent4": "8064A2", "accent5": "4BACC6", "accent6": "F79646", "hlink": "0000FF", "folHlink": "800080",
}
_ALIAS = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
_NAMED = {"black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF", "yellow": "FFFF00", "gray": "808080"}


def _tag(node) -> str:
    return node.tag.rsplit("}", 1)[-1]


def _child(node, name: str):
    """First child of any name space called ``name``."""
    if node is not None:
        for c in node:
            if _tag(c) == name:
                return c
    return None


def _num(node, key: str, default: float = 0.0) -> float:
    try:
        return float(node.get(key, default)) if node is not None else default
    except (TypeError, ValueError):
        return default


def _on(node, key: str) -> bool:
    return node is not None and node.get(key) in ("1", "true")


@lru_cache(maxsize=512)
def parse_xml(xml: str):
    """The element tree of a kept piece, or ``None``. Not to be changed: it is shared."""
    try:
        return ElementTree.fromstring(xml)
    except ElementTree.ParseError:
        return None


@dataclass
class Theme:
    colors: dict[str, str]
    major: str = "Calibri"
    minor: str = "Calibri"
    major_ea: str = ""
    minor_ea: str = ""
    #: Fonts of the theme by script: ``{"major": {"Hang": …}, "minor": …}``.
    scripts: dict[str, dict[str, str]] = field(default_factory=dict)
    fills: tuple = ()
    lines: tuple = ()
    effects: tuple = ()

    def font(self, name: str, language: str = "") -> str:
        """The font a name such as ``+mj-ea`` stands for in a text of ``language``."""
        which = {"+mj-ea": "major", "+mn-ea": "minor"}.get(name)
        if which and not getattr(self, f"{which}_ea"):
            language = language.lower()
            script = {"ko": "Hang", "ja": "Jpan", "zh": "Hant" if language[3:] in ("tw", "hk", "mo", "hant") else "Hans"}.get(language[:2])
            return self.scripts.get(which, {}).get(script or "", "")
        return {"+mj-lt": self.major, "+mn-lt": self.minor, "+mj-ea": self.major_ea, "+mn-ea": self.minor_ea}.get(name, name)


@lru_cache(maxsize=16)
def read_theme(xml: str | None) -> Theme:
    root = parse_xml(xml) if xml else None
    theme = Theme(dict(DEFAULT_THEME))
    if root is None:
        return theme
    for slot in root.iterfind(f".//{A}clrScheme/*"):
        for c in slot:
            value = c.get("lastClr") or c.get("val")
            if value and len(value) == 6:
                theme.colors[_tag(slot)] = value
    for which in ("major", "minor"):
        font = root.find(f".//{A}{which}Font")
        if font is not None:
            setattr(theme, which, (font.find(f"{A}latin").get("typeface") if font.find(f"{A}latin") is not None else "") or "Calibri")
            ea = font.find(f"{A}ea")
            setattr(theme, f"{which}_ea", (ea.get("typeface") if ea is not None else "") or "")
            theme.scripts[which] = {f.get("script") or "": f.get("typeface") or "" for f in font.iterfind(f"{A}font")}
    scheme = root.find(f".//{A}fmtScheme")
    if scheme is not None:
        theme.fills = tuple(scheme.find(f"{A}fillStyleLst") or ())
        theme.lines = tuple(scheme.find(f"{A}lnStyleLst") or ())
        theme.effects = tuple(scheme.find(f"{A}effectStyleLst") or ())
    return theme


# --- colours -----------------------------------------------------------------------------------


def color_of(node, theme: Theme, placeholder: QColor | None = None) -> QColor | None:
    """The colour an element holds: ``node`` is the parent of ``srgbClr``, ``schemeClr`` and so on."""
    if node is None:
        return None
    for c in node:
        kind = _tag(c)
        value = c.get("val") or ""
        if kind == "srgbClr":
            color = QColor(f"#{value}")
        elif kind == "sysClr":
            color = QColor(f"#{c.get('lastClr') or ('FFFFFF' if value == 'window' else '000000')}")
        elif kind == "prstClr":
            color = QColor(f"#{_NAMED[value]}") if value in _NAMED else QColor(value.replace("dk", "dark", 1).replace("lt", "light", 1) if value[:2] in ("dk", "lt") else value)
        elif kind == "schemeClr":
            if value == "phClr":
                color = QColor(placeholder) if placeholder is not None else QColor(0, 0, 0)
            else:
                color = QColor(f"#{theme.colors.get(_ALIAS.get(value, value), '000000')}")
        elif kind == "scrgbClr":
            color = QColor.fromRgbF(*(min(1.0, max(0.0, _num(c, k) / 100000.0)) ** (1 / 2.2) for k in "rgb"))
        elif kind == "hslClr":
            color = QColor.fromHslF((_num(c, "hue") / 21600000.0) % 1.0, _num(c, "sat") / 100000.0, _num(c, "lum") / 100000.0)
        else:
            continue
        if not color.isValid():
            color = QColor(0, 0, 0)
        return _changed(color, c)
    return None


def _changed(color: QColor, node) -> QColor:
    alpha = color.alphaF()
    for op in node:
        name, v = _tag(op), _num(op, "val") / 100000.0
        if name == "alpha":
            alpha = v
        elif name == "alphaMod":
            alpha *= v
        elif name == "alphaOff":
            alpha += v
        elif name in ("lumMod", "lumOff", "lum", "satMod", "satOff", "sat", "hueMod", "hueOff"):
            h, s, l_, _ = color.getHslF()
            h = max(0.0, h)
            if name == "lumMod":
                l_ *= v
            elif name == "lumOff":
                l_ += v
            elif name == "lum":
                l_ = v
            elif name == "satMod":
                s *= v
            elif name == "satOff":
                s += v
            elif name == "sat":
                s = v
            elif name == "hueMod":
                h = (h * v) % 1.0
            else:
                h = (h + _num(op, "val") / 21600000.0) % 1.0
            color = QColor.fromHslF(min(1.0, h), min(1.0, max(0.0, s)), min(1.0, max(0.0, l_)))
        elif name in ("shade", "tint"):
            # Office mixes in linear light.
            parts = [c**2.2 for c in (color.redF(), color.greenF(), color.blueF())]
            parts = [p * v for p in parts] if name == "shade" else [p * v + (1.0 - v) for p in parts]
            color = QColor.fromRgbF(*(min(1.0, max(0.0, p)) ** (1 / 2.2) for p in parts))
        elif name == "gray":
            g = color.lightnessF()
            color = QColor.fromRgbF(g, g, g)
        elif name == "inv":
            color = QColor(255 - color.red(), 255 - color.green(), 255 - color.blue())
    color.setAlphaF(min(1.0, max(0.0, alpha)))
    return color


def _shaded(color: QColor, by: float) -> QColor:
    if not by:
        return color
    to = 255 if by > 0 else 0
    f = abs(by)
    out = QColor(*(round(c * (1 - f) + to * f) for c in (color.red(), color.green(), color.blue())))
    out.setAlpha(color.alpha())
    return out


# --- the painter -------------------------------------------------------------------------------


@dataclass
class Look:
    """What painting needs beside the XML."""

    #: Units of the painter in a point of the sheet.
    pt: float
    media: Callable[[str], QImage | None]
    theme: Theme
    bw: bool = False
    #: Paints all in one colour: the shape of a shadow or a glow.
    only: QColor | None = None
    #: A pen around the shape of a glow.
    grow: float = 0.0

    @property
    def emu(self) -> float:
        return self.pt / EMU_PER_PT


def lies_on_side(deg: float) -> bool:
    """Whether a turn lays the box on its side: the anchor of the sheet then holds the turned box."""
    return 45.0 <= deg % 180.0 < 135.0


def upright_box(rect: QRectF, deg: float) -> QRectF:
    """The box before its turn, from the box as it lies."""
    if not lies_on_side(deg):
        return QRectF(rect)
    c = rect.center()
    return QRectF(c.x() - rect.height() / 2, c.y() - rect.width() / 2, rect.height(), rect.width())


def _print_color(color: QColor, look: Look) -> QColor:
    if look.only is not None:
        out = QColor(look.only)
        out.setAlphaF(out.alphaF() * color.alphaF())
        return out
    if look.bw:
        g = round(0.299 * color.red() + 0.587 * color.green() + 0.114 * color.blue())
        return QColor(g, g, g, color.alpha())
    return color


def paint_object(
    painter: QPainter,
    xml: str,
    rect: QRectF,
    *,
    pt: float,
    media: Callable[[str], QImage | None],
    theme_xml: str | None = None,
    diagram: str | None = None,
    bw: bool = False,
) -> bool:
    """Paints the kept XML of an object in ``rect``, the place of its anchor. ``False``: not known."""
    root = parse_xml(xml)
    if root is None:
        return False
    look = Look(pt, media, read_theme(theme_xml), bw)
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
    try:
        return _paint_root(painter, root, rect, look, diagram)
    finally:
        painter.restore()


def paint_drawing(
    painter: QPainter,
    drw: dict[str, Any],
    rect: QRectF,
    *,
    pt: float,
    image: Callable[[int], QImage | None],
    theme_xml: str | None = None,
    bw: bool = False,
) -> bool:
    """Paints a shape or picture of the sheet; ``image`` gives a picture by its number."""
    xml = xml_of(drw)
    if xml is None:
        return False

    def media(rid: str) -> QImage | None:
        number = media_of(drw, rid)
        return image(number) if number is not None else None

    return paint_object(painter, xml, rect, pt=pt, media=media, theme_xml=theme_xml, diagram=drw.get("diagram"), bw=bw)


def _paint_root(painter: QPainter, root, rect: QRectF, look: Look, diagram: str | None) -> bool:
    tag = _tag(root)
    if tag == "AlternateContent":
        for option in root:
            for node in option:
                if _tag(node) in ("sp", "cxnSp", "pic", "grpSp"):
                    return _paint_root(painter, node, rect, look, diagram)
        return False
    if tag == "graphicFrame":
        tree = parse_xml(diagram) if diagram else None
        tree = _child(tree, "spTree")
        if tree is None:
            return False
        scale = look.emu
        for node in tree:
            box = _place(node)
            if box is not None:
                x, y, w, h = box
                _paint_node(painter, node, QRectF(rect.x() + x * scale, rect.y() + y * scale, w * scale, h * scale), look)
        return True
    if tag not in ("sp", "cxnSp", "pic", "grpSp"):
        return False
    _paint_node(painter, root, upright_box(rect, _num(_xfrm(root), "rot") / _ROT), look)
    return True


def _props(node):
    return _child(node, "grpSpPr") if _tag(node) == "grpSp" else _child(node, "spPr")


def _xfrm(node):
    return _child(_props(node), "xfrm")


def _place(node) -> tuple[float, float, float, float] | None:
    x = _xfrm(node)
    off, ext = _child(x, "off"), _child(x, "ext")
    if off is None or ext is None:
        return None
    return _num(off, "x"), _num(off, "y"), _num(ext, "cx"), _num(ext, "cy")


def _paint_node(painter: QPainter, node, box: QRectF, look: Look) -> None:
    """Paints a shape whose box before its turn is ``box``."""
    for part in node:
        if _tag(part).startswith("nv"):
            if _on(_child(part, "cNvPr"), "hidden"):
                return
            break
    x = _xfrm(node)
    painter.save()
    painter.translate(box.center())
    rot = _num(x, "rot") / _ROT
    if rot:
        painter.rotate(rot)
    flip_h, flip_v = _on(x, "flipH"), _on(x, "flipV")
    w, h = box.width(), box.height()
    if _tag(node) == "grpSp":
        if flip_h or flip_v:
            painter.scale(-1 if flip_h else 1, -1 if flip_v else 1)
        painter.translate(-w / 2, -h / 2)
        _paint_with_effects(painter, node, w, h, look, lambda p, k: _paint_children(p, node, w, h, k))
    elif _tag(node) in ("sp", "cxnSp", "pic"):
        painter.translate(-w / 2, -h / 2)
        flips = QTransform(-1 if flip_h else 1, 0, 0, -1 if flip_v else 1, w if flip_h else 0, h if flip_v else 0)
        _paint_with_effects(painter, node, w, h, look, lambda p, k: _paint_body(p, node, w, h, flips, k))
        text = _child(node, "txBody")
        if text is not None and look.only is None:
            geo = geometry_of(_props(node), w, h)
            area = flips.mapRect(geo.text)
            t_xfrm = _child(node, "txXfrm")
            if t_xfrm is not None and _place(node) is not None:
                nx, ny, _, _ = _place(node)
                off, ext = _child(t_xfrm, "off"), _child(t_xfrm, "ext")
                e = look.emu
                area = QRectF((_num(off, "x") - nx) * e, (_num(off, "y") - ny) * e, _num(ext, "cx") * e, _num(ext, "cy") * e)
            _paint_text(painter, node, text, area, QRectF(0, 0, w, h), rot + (180.0 if flip_v else 0.0), flip_v, look)
    painter.restore()


def _paint_children(painter: QPainter, group, w: float, h: float, look: Look) -> None:
    x = _xfrm(group)
    off, ext = _child(x, "chOff"), _child(x, "chExt")
    if off is None or ext is None:
        off, ext = _child(x, "off"), _child(x, "ext")
    sx = w / _num(ext, "cx") if _num(ext, "cx") else 1.0
    sy = h / _num(ext, "cy") if _num(ext, "cy") else 1.0
    for node in group:
        if _tag(node) == "AlternateContent":
            node = next((n for option in node for n in option if _tag(n) in ("sp", "cxnSp", "pic", "grpSp")), node)
        if _tag(node) not in ("sp", "cxnSp", "pic", "grpSp"):
            continue
        place = _place(node)
        if place is None:
            continue
        cx, cy, cw, ch = place
        mx, my = (cx + cw / 2 - _num(off, "x")) * sx, (cy + ch / 2 - _num(off, "y")) * sy
        if lies_on_side(_num(_xfrm(node), "rot") / _ROT):
            cw, ch = cw * sy, ch * sx
        else:
            cw, ch = cw * sx, ch * sy
        _paint_node(painter, node, QRectF(mx - cw / 2, my - ch / 2, cw, ch), look)


# --- fills and lines ---------------------------------------------------------------------------


def _style_ref(node, name: str, theme: Theme, styles: tuple) -> tuple[Any, QColor | None]:
    ref = _child(_child(node, "style"), name)
    if ref is None:
        return None, None
    idx = int(_num(ref, "idx"))
    color = color_of(ref, theme)
    return (styles[idx - 1] if 0 < idx <= len(styles) else None), color


_FILLS = ("solidFill", "gradFill", "blipFill", "pattFill", "noFill", "grpFill")


def _fill_node(props):
    return next((c for c in props if _tag(c) in _FILLS), None) if props is not None else None


def _gradient(node, box: QRectF, look: Look, ph: QColor | None) -> QBrush | None:
    stops = sorted(
        ((_num(gs, "pos") / 100000.0, color_of(gs, look.theme, ph) or QColor(0, 0, 0)) for gs in node.findall(f"{A}gsLst/{A}gs")),
        key=lambda s: s[0],
    )
    if not stops:
        return None
    lin, path = node.find(f"{A}lin"), node.find(f"{A}path")
    if path is not None and lin is None:
        to = path.find(f"{A}fillToRect")
        cx = box.x() + box.width() * (_num(to, "l", 50000) + 100000 - _num(to, "r", 50000)) / 200000.0
        cy = box.y() + box.height() * (_num(to, "t", 50000) + 100000 - _num(to, "b", 50000)) / 200000.0
        far = max(math.hypot(cx - x, cy - y) for x in (box.left(), box.right()) for y in (box.top(), box.bottom()))
        grad: Any = QRadialGradient(QPointF(cx, cy), max(1e-6, far))
    else:
        a = math.radians(_num(lin, "ang") / _ROT)
        if _on(lin, "scaled") and box.width() and box.height():
            a = math.atan2(math.sin(a) * box.height(), math.cos(a) * box.width())
        dx, dy = math.cos(a), math.sin(a)
        reach = (abs(dx) * box.width() + abs(dy) * box.height()) / 2
        c = box.center()
        grad = QLinearGradient(QPointF(c.x() - dx * reach, c.y() - dy * reach), QPointF(c.x() + dx * reach, c.y() + dy * reach))
    for pos, color in stops:
        grad.setColorAt(min(1.0, max(0.0, pos)), _print_color(color, look))
    return QBrush(grad)


_PATTERNS = {
    "pct5": Qt.BrushStyle.Dense7Pattern, "pct10": Qt.BrushStyle.Dense7Pattern, "pct20": Qt.BrushStyle.Dense6Pattern, "pct25": Qt.BrushStyle.Dense6Pattern,
    "pct30": Qt.BrushStyle.Dense5Pattern, "pct40": Qt.BrushStyle.Dense5Pattern, "pct50": Qt.BrushStyle.Dense4Pattern, "pct60": Qt.BrushStyle.Dense4Pattern,
    "pct70": Qt.BrushStyle.Dense3Pattern, "pct75": Qt.BrushStyle.Dense3Pattern, "pct80": Qt.BrushStyle.Dense2Pattern, "pct90": Qt.BrushStyle.Dense1Pattern,
    "cross": Qt.BrushStyle.CrossPattern, "smGrid": Qt.BrushStyle.CrossPattern, "lgGrid": Qt.BrushStyle.CrossPattern, "dotGrid": Qt.BrushStyle.CrossPattern,
    "diagCross": Qt.BrushStyle.DiagCrossPattern, "openDmnd": Qt.BrushStyle.DiagCrossPattern, "trellis": Qt.BrushStyle.DiagCrossPattern,
}


def _pattern(node, look: Look, ph: QColor | None) -> tuple[QBrush, QColor]:
    name = node.get("prst") or "pct50"
    if name in _PATTERNS:
        style = _PATTERNS[name]
    elif "Horz" in name or name in ("horz",):
        style = Qt.BrushStyle.HorPattern
    elif "Vert" in name or name in ("vert",):
        style = Qt.BrushStyle.VerPattern
    elif "UpDiag" in name:
        style = Qt.BrushStyle.BDiagPattern
    elif "DnDiag" in name:
        style = Qt.BrushStyle.FDiagPattern
    else:
        style = Qt.BrushStyle.Dense4Pattern
    ink = color_of(node.find(f"{A}fgClr"), look.theme, ph) or QColor(0, 0, 0)
    back = color_of(node.find(f"{A}bgClr"), look.theme, ph) or QColor(255, 255, 255)
    brush = QBrush(_print_color(ink, look), style)
    brush.setTransform(QTransform.fromScale(look.pt * 0.75, look.pt * 0.75))
    return brush, _print_color(back, look)


def _fill_path(painter: QPainter, path: QPainterPath, fill, box: QRectF, look: Look, ph: QColor | None, shade: float = 0.0) -> None:
    kind = _tag(fill) if fill is not None else "noFill"
    if kind == "noFill":
        return
    if look.only is not None and kind != "solidFill":
        painter.fillPath(path, look.only)
        return
    if kind == "solidFill":
        color = color_of(fill, look.theme, ph)
        if color is not None:
            painter.fillPath(path, _print_color(_shaded(color, shade), look))
    elif kind == "gradFill":
        brush = _gradient(fill, box, look, ph)
        if brush is not None:
            painter.fillPath(path, brush)
    elif kind == "pattFill":
        brush, back = _pattern(fill, look, ph)
        painter.fillPath(path, back)
        painter.fillPath(path, brush)
    elif kind == "blipFill":
        painter.save()
        painter.setClipPath(path, Qt.ClipOperation.IntersectClip)
        _paint_blip(painter, fill, box, look)
        painter.restore()


_DASHES = {
    "dot": (1, 3), "sysDot": (1, 1), "dash": (4, 3), "sysDash": (3, 1), "lgDash": (8, 3), "dashDot": (4, 3, 1, 3), "sysDashDot": (3, 1, 1, 1),
    "lgDashDot": (8, 3, 1, 3), "lgDashDotDot": (8, 3, 1, 3, 1, 3), "sysDashDotDot": (3, 1, 1, 1, 1, 1),
}
_CAPS = {"rnd": Qt.PenCapStyle.RoundCap, "sq": Qt.PenCapStyle.SquareCap}


@dataclass
class _Line:
    pen: QPen
    head: Any = None
    tail: Any = None


def _line_of(node, props, look: Look) -> _Line | None:
    own = _child(props, "ln")
    base, ph = _style_ref(node, "lnRef", look.theme, look.theme.lines)
    if own is None and base is None:
        return None
    fill = _fill_node(own)
    if fill is None:
        fill = _fill_node(base)
        if fill is None and ph is None:
            return None
    if fill is not None and _tag(fill) == "noFill":
        return None
    color = color_of(fill, look.theme, ph) if fill is not None and _tag(fill) == "solidFill" else None
    if color is None and fill is not None and _tag(fill) == "gradFill":
        color = color_of(fill.find(f"{A}gsLst/{A}gs"), look.theme, ph)
    if color is None:
        color = ph if ph is not None else QColor(0, 0, 0)

    def first(name: str):
        found = _child(own, name)
        return found if found is not None else _child(base, name)

    width = _num(own, "w", _num(base, "w", 9525.0)) * look.emu
    pen = QPen(_print_color(color, look), max(width, 0.0) + look.grow)
    if pen.widthF() <= 0.0:
        pen.setWidthF(0.5 * look.pt)
    cap = (own.get("cap") if own is not None else None) or (base.get("cap") if base is not None else None)
    pen.setCapStyle(_CAPS.get(cap or "", Qt.PenCapStyle.FlatCap))
    pen.setJoinStyle(Qt.PenJoinStyle.MiterJoin if first("miter") is not None else Qt.PenJoinStyle.BevelJoin if first("bevel") is not None else Qt.PenJoinStyle.RoundJoin)
    pen.setMiterLimit(8.0)
    dash = first("prstDash")
    pattern = _DASHES.get(dash.get("val") or "") if dash is not None else None
    custom = first("custDash")
    if custom is not None:
        pattern = tuple(max(0.1, _num(d, k) / 100000.0) for d in custom for k in ("d", "sp")) or None
    if pattern:
        # Caps would fill the gaps: they are part of the dash here.
        extra = 0.0 if pen.capStyle() == Qt.PenCapStyle.FlatCap else 1.0
        pen.setDashPattern([max(0.05, v - extra) if i % 2 == 0 else v + extra for i, v in enumerate(pattern)])
    return _Line(pen, first("headEnd"), first("tailEnd"))


_SIZES = {"sm": 2.0, "med": 3.0, "lg": 5.0}


def _arrow_head(painter: QPainter, end, tip: QPointF, angle: float, pen: QPen, look: Look) -> float:
    """Paints the end of a line that runs towards ``angle``; gives how much shorter the line gets."""
    kind = (end.get("type") if end is not None else None) or "none"
    if kind == "none":
        return 0.0
    unit = max(pen.widthF(), 2.0 * look.pt)
    length, width = _SIZES.get(end.get("len") or "med", 3.0) * unit, _SIZES.get(end.get("w") or "med", 3.0) * unit
    painter.save()
    painter.translate(tip)
    painter.rotate(angle)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(pen.color())
    cut = 0.0
    if kind == "oval":
        painter.drawEllipse(QRectF(-length / 2, -width / 2, length, width))
    elif kind == "diamond":
        painter.drawPolygon(QPolygonF([QPointF(length / 2, 0), QPointF(0, width / 2), QPointF(-length / 2, 0), QPointF(0, -width / 2)]))
    elif kind == "arrow":
        line = QPen(pen.color(), pen.widthF())
        line.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(line)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawPolyline(QPolygonF([QPointF(-length, -width / 2), QPointF(0, 0), QPointF(-length, width / 2)]))
        cut = pen.widthF() / 2
    elif kind == "stealth":
        painter.drawPolygon(QPolygonF([QPointF(0, 0), QPointF(-length, width / 2), QPointF(-length * 0.6, 0), QPointF(-length, -width / 2)]))
        cut = length * 0.6
    else:
        painter.drawPolygon(QPolygonF([QPointF(0, 0), QPointF(-length, width / 2), QPointF(-length, -width / 2)]))
        cut = length * 0.95
    painter.restore()
    return cut


def _shorter(path: QPainterPath, at_start: float, at_end: float) -> QPainterPath:
    """The path without the ends that arrow heads cover."""
    total = path.length()
    if (at_start <= 0 and at_end <= 0) or total <= 0:
        return path
    if at_start + at_end >= total:
        return QPainterPath()
    out = QPainterPath(path)
    if at_start > 0:
        p = path.pointAtPercent(path.percentAtLength(at_start))
        out.setElementPositionAt(0, p.x(), p.y())
    if at_end > 0:
        p = path.pointAtPercent(path.percentAtLength(total - at_end))
        out.setElementPositionAt(out.elementCount() - 1, p.x(), p.y())
    return out


def _is_open(path: QPainterPath) -> bool:
    n = path.elementCount()
    if n < 2:
        return False
    a, b = path.elementAt(0), path.elementAt(n - 1)
    return n == 2 or abs(a.x - b.x) > 1e-6 or abs(a.y - b.y) > 1e-6


def _stroke(painter: QPainter, path: QPainterPath, line: _Line, look: Look) -> None:
    if _is_open(path):
        n = path.elementCount()

        def angle(tip: int, back: int) -> float:
            t = path.elementAt(tip)
            for i in (back, back + (1 if back > tip else -1)):
                if 0 <= i < n:
                    b = path.elementAt(i)
                    if abs(t.x - b.x) > 1e-9 or abs(t.y - b.y) > 1e-9:
                        return math.degrees(math.atan2(t.y - b.y, t.x - b.x))
            return 0.0

        first, last = path.elementAt(0), path.elementAt(n - 1)
        a = _arrow_head(painter, line.head, QPointF(first.x, first.y), angle(0, 1), line.pen, look)
        b = _arrow_head(painter, line.tail, QPointF(last.x, last.y), angle(n - 1, n - 2), line.pen, look)
        path = _shorter(path, a, b)
    painter.strokePath(path, line.pen)


def _paint_body(painter: QPainter, node, w: float, h: float, flips: QTransform, look: Look) -> None:
    props = _props(node)
    geo = geometry_of(props, w, h)
    box = QRectF(0, 0, w, h)
    if _tag(node) == "pic":
        clip = QPainterPath()
        clip.setFillRule(Qt.FillRule.WindingFill)
        for o in geo.outlines:
            clip.addPath(flips.map(o.path))
        blip = _child(node, "blipFill")
        fill = _fill_node(props)
        if fill is not None:
            _fill_path(painter, clip, fill, box, look, None)
        painter.save()
        ready = _child(props, "prstGeom")
        if ready is not None and ready.get("prst") != "rect" or _child(props, "custGeom") is not None:
            painter.setClipPath(clip, Qt.ClipOperation.IntersectClip)
        painter.setTransform(flips, True)
        _paint_blip(painter, blip, box, look)
        painter.restore()
        line = _line_of(node, props, look)
        if line is not None:
            painter.strokePath(clip, line.pen)
        return
    fill = _fill_node(props)
    ph = None
    if fill is None:
        fill, ph = _style_ref(node, "fillRef", look.theme, look.theme.fills)
        if fill is None and ph is not None and int(_num(_child(_child(node, "style"), "fillRef"), "idx")) > 0:
            fill = _solid(ph)
    line = _line_of(node, props, look)
    for o in geo.outlines:
        path = flips.map(o.path)
        if o.fill and fill is not None:
            _fill_path(painter, path, fill, box, look, ph, o.shade)
        if o.stroke and line is not None:
            _stroke(painter, path, line, look)


def _solid(color: QColor):
    node = ElementTree.Element(f"{A}solidFill")
    ElementTree.SubElement(node, f"{A}srgbClr", {"val": color.name()[1:]})
    return node


# --- pictures ----------------------------------------------------------------------------------


def _recolored(image: QImage, blip, theme: Theme) -> QImage:
    """The picture with the colour changes of its ``blip`` element."""
    for op in blip:
        name = _tag(op)
        if name in ("grayscl", "biLevel", "duotone"):
            alpha = image.convertToFormat(QImage.Format.Format_Alpha8) if image.hasAlphaChannel() else None
            gray = image.convertToFormat(QImage.Format.Format_Grayscale8)
            if name == "grayscl":
                table = [(i, i, i) for i in range(256)]
            elif name == "biLevel":
                at = _num(op, "thresh", 50000) * 255 / 100000.0
                table = [(255,) * 3 if i >= at else (0,) * 3 for i in range(256)]
            else:
                pair = []
                for c in op:
                    holder = ElementTree.Element("x")
                    holder.append(c)
                    pair.append(color_of(holder, theme) or QColor(0, 0, 0))
                a, b = (pair + [QColor(0, 0, 0), QColor(255, 255, 255)])[:2] if len(pair) >= 2 else (QColor(0, 0, 0), QColor(255, 255, 255))
                table = [tuple(round(x + (y - x) * i / 255) for x, y in ((a.red(), b.red()), (a.green(), b.green()), (a.blue(), b.blue()))) for i in range(256)]
            data = bytes(gray.constBits())
            indexed = QImage(data, gray.width(), gray.height(), gray.bytesPerLine(), QImage.Format.Format_Indexed8)
            indexed.setColorTable([QColor(*t).rgb() for t in table])
            image = indexed.convertToFormat(QImage.Format.Format_ARGB32)
            if alpha is not None:
                image.setAlphaChannel(alpha)
        elif name == "lum":
            bright, contrast = _num(op, "bright") / 100000.0, _num(op, "contrast") / 100000.0
            image = with_light(image, bright, contrast)
        elif name == "alphaModFix":
            amount = _num(op, "amt", 100000) / 100000.0
            faded = QImage(image.size(), QImage.Format.Format_ARGB32_Premultiplied)
            faded.fill(0)
            p = QPainter(faded)
            p.setOpacity(amount)
            p.drawImage(0, 0, image)
            p.end()
            image = faded
        elif name == "clrChange":
            source = color_of(op.find(f"{A}clrFrom"), theme)
            target = color_of(op.find(f"{A}clrTo"), theme)
            if source is not None and target is not None:
                image = image.convertToFormat(QImage.Format.Format_ARGB32)
                keep = image.createMaskFromColor(source.rgb(), Qt.MaskMode.MaskOutColor)
                kept = QImage(image)
                kept.setAlphaChannel(keep.convertToFormat(QImage.Format.Format_Grayscale8))
                out = QImage(image.size(), QImage.Format.Format_ARGB32_Premultiplied)
                out.fill(target)
                p = QPainter(out)
                p.drawImage(0, 0, kept)
                p.end()
                image = out
    return image


def with_light(image: QImage, bright: float, contrast: float) -> QImage:
    """Brightness and contrast (-1..1 each) as Office changes them."""
    slope = 1.0 + contrast if contrast <= 0 else 1.0 / max(1e-3, 1.0 - contrast)
    table = bytes(min(255, max(0, round(((i / 255 - 0.5) * slope + 0.5 + bright) * 255))) for i in range(256))
    alpha = image.convertToFormat(QImage.Format.Format_Alpha8) if image.hasAlphaChannel() else None
    rgb = image.convertToFormat(QImage.Format.Format_RGB888)
    data = bytes(rgb.constBits()).translate(table)
    out = QImage(data, rgb.width(), rgb.height(), rgb.bytesPerLine(), QImage.Format.Format_RGB888).convertToFormat(QImage.Format.Format_ARGB32)
    if alpha is not None:
        out.setAlphaChannel(alpha)
    return out


_ready_pictures: dict[tuple, QImage] = {}


def _blip_image(blip, look: Look) -> QImage | None:
    rid = blip.get(f"{R}embed") if blip is not None else None
    image = look.media(rid) if rid else None
    if image is None or image.isNull():
        return None
    if not any(_tag(c) in ("grayscl", "biLevel", "duotone", "lum", "alphaModFix", "clrChange") for c in blip):
        return image
    key = (image.cacheKey(), ElementTree.tostring(blip), tuple(sorted(look.theme.colors.items())))
    done = _ready_pictures.get(key)
    if done is None:
        if len(_ready_pictures) >= 32:
            _ready_pictures.clear()
        done = _ready_pictures[key] = _recolored(image, blip, look.theme)
    return done


def _paint_blip(painter: QPainter, fill, box: QRectF, look: Look) -> None:
    image = _blip_image(_child(fill, "blip"), look)
    if image is None:
        if look.only is None:
            painter.setPen(QPen(QColor("#9CA3AF"), 0.75 * look.pt, Qt.PenStyle.DashLine))
            painter.setBrush(QColor("#F3F4F6"))
            painter.drawRect(box)
        return
    if look.only is not None:
        shape = QImage(image.size(), QImage.Format.Format_ARGB32_Premultiplied)
        shape.fill(look.only)
        if image.hasAlphaChannel():
            p = QPainter(shape)
            p.setCompositionMode(QPainter.CompositionMode.CompositionMode_DestinationIn)
            p.drawImage(0, 0, image)
            p.end()
        image = shape
    elif look.bw:
        gray = image.convertToFormat(QImage.Format.Format_ARGB32).convertToFormat(QImage.Format.Format_Grayscale8)
        if image.hasAlphaChannel():
            gray = gray.convertToFormat(QImage.Format.Format_ARGB32)
            gray.setAlphaChannel(image.convertToFormat(QImage.Format.Format_Alpha8))
        image = gray
    crop = _child(fill, "srcRect")
    left, top, right, bottom = (_num(crop, k) / 100000.0 for k in ("l", "t", "r", "b"))
    iw, ih = float(image.width()), float(image.height())
    tile = _child(fill, "tile")
    if tile is not None:
        dpi = image.dotsPerMeterX() * 0.0254 or 96.0
        sx, sy = _num(tile, "sx", 100000) / 100000.0, _num(tile, "sy", 100000) / 100000.0
        brush = QBrush(image)
        brush.setTransform(QTransform.fromScale(look.pt * 72.0 / dpi * sx, look.pt * 72.0 / dpi * sy) * QTransform.fromTranslate(box.x() + _num(tile, "tx") * look.emu, box.y() + _num(tile, "ty") * look.emu))
        painter.fillRect(box, brush)
        return
    to = _child(_child(fill, "stretch"), "fillRect")
    if to is not None:
        box = box.adjusted(*(s * d for s, d in ((_num(to, "l") / 1e5, box.width()), (_num(to, "t") / 1e5, box.height()), (-_num(to, "r") / 1e5, box.width()), (-_num(to, "b") / 1e5, box.height()))))
    # A crop below zero leaves a margin around the picture.
    shown_w, shown_h = 1.0 - left - right, 1.0 - top - bottom
    if shown_w <= 0 or shown_h <= 0:
        return
    l2, t2, r2, b2 = (max(0.0, v) for v in (left, top, right, bottom))
    target = QRectF(
        box.x() + box.width() * (l2 - left) / shown_w,
        box.y() + box.height() * (t2 - top) / shown_h,
        box.width() * (1 - l2 - r2) / shown_w,
        box.height() * (1 - t2 - b2) / shown_h,
    )
    part = QRectF(l2 * iw, t2 * ih, (1 - l2 - r2) * iw, (1 - t2 - b2) * ih)
    dev = painter.device()
    # Shrunk a lot, a picture painted in one go loses its thin lines.
    if dev is not None and dev.devType() in (1, 2, 3):
        zoom = painter.deviceTransform()
        px = math.hypot(zoom.m11(), zoom.m12()) * target.width()
        if part.width() > 0 and 1 < px < part.width() / 2:
            factor = px * 1.0 / part.width()
            small = _scaled(image, factor)
            fx, fy = small.width() / iw, small.height() / ih
            image, part = small, QRectF(part.x() * fx, part.y() * fy, part.width() * fx, part.height() * fy)
    painter.drawImage(target, image, part)


_scaled_pictures: dict[tuple[int, int], QImage] = {}


def _scaled(image: QImage, factor: float) -> QImage:
    width = max(1, round(image.width() * factor))
    key = (image.cacheKey(), width)
    done = _scaled_pictures.get(key)
    if done is None:
        if len(_scaled_pictures) >= 64:
            _scaled_pictures.clear()
        done = _scaled_pictures[key] = image.scaled(width, max(1, round(image.height() * factor)), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
    return done


# --- effects -----------------------------------------------------------------------------------


def _blurred(image: QImage, radius: float) -> QImage:
    """A soft copy of ``image``: made small and large again, which is quick for any radius."""
    if radius < 0.75:
        return image
    out = image
    for part in (0.6, 0.4):
        step = max(1.0, radius * part)
        small = out.scaled(max(1, round(image.width() / step)), max(1, round(image.height() / step)), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
        out = small.scaled(image.size(), Qt.AspectRatioMode.IgnoreAspectRatio, Qt.TransformationMode.SmoothTransformation)
    return out


def _layer(painter: QPainter, box: QRectF, draw: Callable[[QPainter], None], density: float) -> tuple[QImage, float]:
    """What ``draw`` paints within ``box``, as a picture of ``density`` dots per unit."""
    longest = max(box.width(), box.height(), 1e-6)
    density = min(density, 2400.0 / longest)
    image = QImage(max(1, math.ceil(box.width() * density)), max(1, math.ceil(box.height() * density)), QImage.Format.Format_ARGB32_Premultiplied)
    image.fill(0)
    p = QPainter(image)
    p.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.SmoothPixmapTransform, True)
    p.scale(density, density)
    p.translate(-box.x(), -box.y())
    draw(p)
    p.end()
    return image, density


def _density(painter: QPainter, look: Look) -> float:
    """Dots of the device in a unit; a printer gets 200 dots per inch at least."""
    t = painter.deviceTransform()
    screen = max(1e-6, math.hypot(t.m11(), t.m12()))
    dev = painter.device()
    if dev is not None and dev.devType() in (1, 2, 3):
        return screen
    return max(200.0 / 72.0 / look.pt, min(screen, 300.0 / 72.0 / look.pt))


def _effects_of(node, look: Look) -> tuple[Any, QColor | None]:
    own = _child(_props(node), "effectLst")
    if own is not None:
        return own, None
    base, ph = _style_ref(node, "effectRef", look.theme, look.theme.effects)
    return _child(base, "effectLst"), ph


_ALIGN = {"tl": (0, 0), "t": (0.5, 0), "tr": (1, 0), "l": (0, 0.5), "ctr": (0.5, 0.5), "r": (1, 0.5), "bl": (0, 1), "b": (0.5, 1), "br": (1, 1)}


def _paint_with_effects(painter: QPainter, node, w: float, h: float, look: Look, body: Callable[[QPainter, Look], None]) -> None:
    effects, ph = _effects_of(node, look)
    if effects is None or len(effects) == 0 or look.only is not None:
        body(painter, look)
        return
    e = look.emu
    by_name = {_tag(c): c for c in effects}
    density = _density(painter, look)

    shadow = by_name.get("outerShdw")
    if shadow is None and "prstShdw" in by_name:
        shadow = by_name["prstShdw"]
    if shadow is not None:
        color = color_of(shadow, look.theme, ph) or QColor(0, 0, 0)
        if look.bw:
            color = _print_color(color, look)
        a = math.radians(_num(shadow, "dir") / _ROT)
        turned = shadow.get("rotWithShape") in ("0", "false")
        if turned:
            # The light keeps its side when the shape turns.
            a -= math.radians(_num(_xfrm(node), "rot") / _ROT)
        dist = _num(shadow, "dist") * e
        sx, sy = _num(shadow, "sx", 100000) / 1e5, _num(shadow, "sy", 100000) / 1e5
        ax, ay = _ALIGN.get(shadow.get("algn") or "b", (0.5, 1))
        kx, ky = math.tan(math.radians(_num(shadow, "kx") / _ROT)), math.tan(math.radians(_num(shadow, "ky") / _ROT))
        blur = _num(shadow, "blurRad") * e
        only = replace(look, only=color)

        def shape(p: QPainter) -> None:
            p.translate(dist * math.cos(a), dist * math.sin(a))
            p.translate(w * ax, h * ay)
            p.setTransform(QTransform(sx, ky, kx, sy, 0, 0), True)
            p.translate(-w * ax, -h * ay)
            body(p, only)

        painter.save()
        if blur * density < 1.0:
            shape(painter)
        else:
            m = blur * 1.5 + 6 * look.pt
            area = QRectF(-m - dist - abs(kx) * h, -m - dist - abs(ky) * w, (w + abs(kx) * h * 2) * max(1.0, sx) + 2 * (m + dist), (h + abs(ky) * w * 2) * max(1.0, sy) + 2 * (m + dist))
            image, d = _layer(painter, area, shape, density)
            painter.drawImage(area, _blurred(image, blur * d))
        painter.restore()

    glow = by_name.get("glow")
    if glow is not None:
        rad = _num(glow, "rad") * e
        color = color_of(glow, look.theme, ph) or QColor(255, 255, 0)
        solid = QColor(color)
        solid.setAlpha(255)
        area = QRectF(0, 0, w, h).adjusted(-2 * rad, -2 * rad, 2 * rad, 2 * rad)
        stroked = replace(look, only=solid)

        def halo(p: QPainter) -> None:
            for i in range(12):
                b = math.pi * i / 6
                p.save()
                p.translate(rad * 0.6 * math.cos(b), rad * 0.6 * math.sin(b))
                body(p, stroked)
                p.restore()
            body(p, stroked)

        image, d = _layer(painter, area, halo, density)
        painter.save()
        painter.setOpacity(painter.opacity() * color.alphaF())
        painter.drawImage(area, _blurred(image, rad * 0.8 * d))
        painter.restore()

    soft = by_name.get("softEdge")
    if soft is not None:
        rad = _num(soft, "rad") * e
        area = QRectF(0, 0, w, h)
        image, d = _layer(painter, area, lambda p: body(p, look), density)
        # What is kept fades from the edge inwards.
        mask = QImage(image.size(), QImage.Format.Format_ARGB32_Premultiplied)
        mask.fill(0)
        inset = rad * d
        p = QPainter(mask)
        inner = QRectF(0, 0, image.width(), image.height()).adjusted(inset, inset, -inset, -inset)
        if inner.isValid():
            outline = QPainterPath()
            for o in geometry_of(_props(node), inner.width(), inner.height()).outlines:
                outline.addPath(o.path)
            p.translate(inner.topLeft())
            p.fillPath(outline, QColor(0, 0, 0))
        p.end()
        mask = _blurred(mask, inset * 1.2)
        p = QPainter(image)
        p.setCompositionMode(QPainter.CompositionMode.CompositionMode_DestinationIn)
        p.drawImage(0, 0, mask)
        p.end()
        painter.drawImage(area, image)
    else:
        body(painter, look)

    inner_shadow = by_name.get("innerShdw")
    if inner_shadow is not None:
        color = color_of(inner_shadow, look.theme, ph) or QColor(0, 0, 0)
        a = math.radians(_num(inner_shadow, "dir") / _ROT)
        dist, blur = _num(inner_shadow, "dist") * e, _num(inner_shadow, "blurRad") * e
        outline = QPainterPath()
        for o in geometry_of(_props(node), w, h).outlines:
            outline.addPath(o.path)
        m = blur * 2 + dist + 2 * look.pt
        area = QRectF(0, 0, w, h).adjusted(-m, -m, m, m)

        def hollow(p: QPainter) -> None:
            around = QPainterPath()
            around.addRect(area.adjusted(-m, -m, m, m))
            p.translate(dist * math.cos(a), dist * math.sin(a))
            p.fillPath(around.subtracted(outline), color)

        image, d = _layer(painter, area, hollow, density)
        painter.save()
        painter.setClipPath(outline, Qt.ClipOperation.IntersectClip)
        painter.drawImage(area, _blurred(image, blur * d))
        painter.restore()

    mirror = by_name.get("reflection")
    if mirror is not None:
        area = QRectF(0, 0, w, h)
        image, d = _layer(painter, area, lambda p: body(p, look), density)
        image = image.transformed(QTransform.fromScale(1, -1))
        fade = QLinearGradient(0, 0, 0, image.height())
        start, end = _num(mirror, "stA", 100000) / 1e5, _num(mirror, "endA", 0) / 1e5
        size = _num(mirror, "endPos", 100000) / 1e5
        fade.setColorAt(min(1.0, _num(mirror, "stPos") / 1e5), QColor.fromRgbF(0, 0, 0, min(1.0, start)))
        fade.setColorAt(min(1.0, max(0.001, size)), QColor.fromRgbF(0, 0, 0, min(1.0, end)))
        if size < 0.999:
            fade.setColorAt(min(1.0, size + 0.001), QColor(0, 0, 0, 0))
        p = QPainter(image)
        p.setCompositionMode(QPainter.CompositionMode.CompositionMode_DestinationIn)
        p.fillRect(image.rect(), fade)
        p.end()
        gap = _num(mirror, "dist") * e
        painter.drawImage(area.translated(0, h + gap), _blurred(image, _num(mirror, "blurRad") * e * d))


# --- text --------------------------------------------------------------------------------------


@dataclass
class _Run:
    size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: str = "none"
    strike: str = "noStrike"
    latin: str = "+mn-lt"
    ea: str = "+mn-ea"
    language: str = ""
    color: QColor | None = None
    baseline: float = 0.0
    caps: str = "none"
    spacing: float = 0.0


def _with(run: _Run, props, theme: Theme) -> _Run:
    """``run`` changed by an ``rPr`` or ``defRPr`` element."""
    if props is None:
        return run
    out = replace(run)
    if props.get("sz"):
        out.size = _num(props, "sz") / 100.0
    if props.get("b") is not None:
        out.bold = _on(props, "b")
    if props.get("i") is not None:
        out.italic = _on(props, "i")
    out.language = props.get("altLang") if (props.get("altLang") or "")[:2] in ("ko", "ja", "zh") else props.get("lang") or out.language
    out.underline = props.get("u") or out.underline
    out.strike = props.get("strike") or out.strike
    out.caps = props.get("cap") or out.caps
    if props.get("baseline"):
        out.baseline = _num(props, "baseline") / 100000.0
    if props.get("spc"):
        out.spacing = _num(props, "spc") / 100.0
    for key, name in (("latin", "latin"), ("ea", "ea")):
        font = _child(props, name)
        if font is not None and font.get("typeface"):
            setattr(out, key, font.get("typeface"))
    fill = _fill_node(props)
    if fill is not None:
        if _tag(fill) == "gradFill":
            out.color = color_of(fill.find(f"{A}gsLst/{A}gs"), theme)
        else:
            out.color = color_of(fill, theme) or out.color
    return out


def _font(run: _Run, look: Look, painter: QPainter, shrink: float) -> QFont:
    names = [n for n in (look.theme.font(run.latin, run.language), look.theme.font(run.ea, run.language)) if n]
    font = QFont()
    font.setFamilies(names or ["Calibri"])
    dev = painter.device()
    dpi = float(dev.logicalDpiY()) if dev is not None else 96.0
    size = run.size * shrink * (0.66 if run.baseline else 1.0)
    font.setPointSizeF(max(0.5, size * look.pt * 72.0 / dpi))
    font.setBold(run.bold)
    font.setItalic(run.italic)
    font.setUnderline(run.underline != "none")
    font.setStrikeOut(run.strike not in ("noStrike", ""))
    if run.caps == "all":
        font.setCapitalization(QFont.Capitalization.AllUppercase)
    elif run.caps == "small":
        font.setCapitalization(QFont.Capitalization.SmallCaps)
    if run.spacing:
        font.setLetterSpacing(QFont.SpacingType.AbsoluteSpacing, run.spacing * look.pt)
    font.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
    return font


def _utf16(text: str) -> int:
    return len(text.encode("utf-16-le")) // 2


@dataclass
class _Paragraph:
    layout: QTextLayout
    before: float
    after: float
    height: float
    #: Shift of each line down, and the mark in front of the paragraph.
    tops: list[float]
    mark: tuple[QTextLayout, float] | None = None


_BULLETS = {"\u00a7": "\u25aa", "\u00fc": "\u2714", "\u00d8": "\u27a2", "\u0076": "\u2756", "\u0071": "\u2751", "\u00b7": "\u2022"}


def _number(kind: str, n: int) -> str:
    if kind.startswith("alpha"):
        s = ""
        k = n
        while k > 0:
            k, r = divmod(k - 1, 26)
            s = chr(97 + r) + s
        s = s.upper() if "Uc" in kind else s
    elif kind.startswith("roman"):
        s, k = "", n
        for v, t in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
            while k >= v:
                s, k = s + t, k - v
        s = s.upper() if "Uc" in kind else s
    else:
        s = str(n)
    return f"({s})" if kind.endswith("ParenBoth") else f"{s})" if kind.endswith("ParenR") else f"{s}." if kind.endswith("Period") else s


def _paragraphs(painter: QPainter, node, body, width: float, wrap: bool, look: Look) -> list[_Paragraph]:
    theme = look.theme
    base = _Run()
    ref = _child(_child(node, "style"), "fontRef")
    if ref is not None:
        base.color = color_of(ref, theme)
        if ref.get("idx") == "major":
            base.latin, base.ea = "+mj-lt", "+mj-ea"
    lists = _child(body, "lstStyle")
    fit = _child(_child(body, "bodyPr"), "normAutofit")
    shrink = _num(fit, "fontScale", 100000) / 1e5
    tighter = _num(fit, "lnSpcReduction") / 1e5
    out: list[_Paragraph] = []
    counts: dict[int, int] = {}
    for p in body.findall(f"{A}p"):
        props = _child(p, "pPr")
        level = int(_num(props, "lvl"))
        level_props = _child(lists, f"lvl{level + 1}pPr")
        start = _with(base, _child(level_props, "defRPr"), theme)

        def attr(name: str, default: str) -> str:
            for source in (props, level_props):
                if source is not None and source.get(name) is not None:
                    return source.get(name) or default
            return default

        def part(name: str):
            found = _child(props, name)
            return found if found is not None else _child(level_props, name)

        text = ""
        formats: list[QTextLayout.FormatRange] = []
        largest = 0.0
        first_run: _Run | None = None
        for piece in p:
            tag = _tag(piece)
            if tag not in ("r", "br", "fld"):
                continue
            run = _with(start, _child(piece, "rPr"), theme)
            first_run = first_run or run
            t = "\u2028" if tag == "br" else (_child(piece, "t").text or "" if _child(piece, "t") is not None else "")
            t = t.replace("\r\n", "\u2028").replace("\n", "\u2028").replace("\v", "\u2028")
            if not t:
                continue
            fmt = QTextCharFormat()
            font = _font(run, look, painter, shrink)
            fmt.setFont(font)
            fmt.setForeground(_print_color(run.color or QColor(f"#{theme.colors['dk1']}"), look))
            if run.baseline:
                fmt.setVerticalAlignment(QTextCharFormat.VerticalAlignment.AlignSuperScript if run.baseline > 0 else QTextCharFormat.VerticalAlignment.AlignSubScript)
                fmt.setFont(_font(replace(run, baseline=0.0), look, painter, shrink))
            spot = QTextLayout.FormatRange()
            spot.start, spot.length, spot.format = _utf16(text), _utf16(t), fmt
            formats.append(spot)
            text += t
            largest = max(largest, run.size)
        if not text:
            first_run = _with(start, _child(p, "endParaRPr"), theme)
            largest = first_run.size
        layout = QTextLayout(text, _font(first_run or start, look, painter, shrink), painter.device())
        layout.setFormats(formats)
        option = QTextOption({"ctr": Qt.AlignmentFlag.AlignHCenter, "r": Qt.AlignmentFlag.AlignRight, "just": Qt.AlignmentFlag.AlignJustify, "dist": Qt.AlignmentFlag.AlignJustify}.get(attr("algn", "l"), Qt.AlignmentFlag.AlignLeft))
        option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere if wrap else QTextOption.WrapMode.ManualWrap)
        option.setTabStopDistance(_num(props, "defTabSz", 914400.0) * look.emu)
        if attr("rtl", "0") in ("1", "true"):
            option.setTextDirection(Qt.LayoutDirection.RightToLeft)
        layout.setTextOption(option)
        margin = float(attr("marL", "0") or 0) * look.emu
        indent = float(attr("indent", "0") or 0) * look.emu

        mark = None
        char, auto = part("buChar"), part("buAutoNum")
        if auto is not None and part("buNone") is None:
            counts[level] = counts.get(level, int(_num(auto, "startAt", 1)) - 1) + 1
            sign = _number(auto.get("type") or "arabicPeriod", counts[level])
        else:
            counts.pop(level, None)
            sign = (_BULLETS.get(char.get("char") or "", char.get("char") or "")) if char is not None and part("buNone") is None else ""
        if sign and text:
            made = QTextLayout(sign, _font(first_run or start, look, painter, shrink), painter.device())
            made.beginLayout()
            made.createLine()
            made.endLayout()
            mark = (made, margin + indent)

        spacing = part("lnSpc")
        percent = (_num(_child(spacing, "spcPct"), "val", 100000) / 1e5 if _child(spacing, "spcPct") is not None else 1.0) - tighter
        exact = _num(_child(spacing, "spcPts"), "val") / 100.0 * look.pt if _child(spacing, "spcPts") is not None else 0.0

        def gap(name: str) -> float:
            around = part(name)
            if _child(around, "spcPts") is not None:
                return _num(_child(around, "spcPts"), "val") / 100.0 * look.pt
            if _child(around, "spcPct") is not None:
                return _num(_child(around, "spcPct"), "val") / 1e5 * largest * 1.2 * look.pt
            return 0.0

        tops: list[float] = []
        y = 0.0
        layout.beginLayout()
        while True:
            line = layout.createLine()
            if not line.isValid():
                break
            shift = margin + (indent if not tops and mark is None else 0.0)
            line.setLineWidth(max(1.0, width - shift) if wrap else 1.0e6)
            line.setPosition(QPointF(shift, y))
            tops.append(y)
            y += exact or line.height() * percent
        layout.endLayout()
        out.append(_Paragraph(layout, gap("spcBef") if out else 0.0, gap("spcAft"), y, tops, mark))
    return out


def _paint_text(painter: QPainter, node, body, area: QRectF, shape: QRectF, turn: float, flipped: bool, look: Look) -> None:
    if not any(t.text for t in body.iter(f"{A}t")):
        return
    props = _child(body, "bodyPr")
    e = look.emu
    left, top, right, bottom = (_num(props, k, d) * e for k, d in (("lIns", 91440), ("tIns", 45720), ("rIns", 91440), ("bIns", 45720)))
    vert = (props.get("vert") if props is not None else None) or "horz"
    painter.save()
    if props is not None and props.get("vertOverflow") == "clip" or props is not None and props.get("horzOverflow") == "clip":
        far = 1.0e5
        painter.setClipRect(
            QRectF(
                shape.x() - (0 if props.get("horzOverflow") == "clip" else far),
                shape.y() - (0 if props.get("vertOverflow") == "clip" else far),
                shape.width() + (0 if props.get("horzOverflow") == "clip" else 2 * far),
                shape.height() + (0 if props.get("vertOverflow") == "clip" else 2 * far),
            ),
            Qt.ClipOperation.IntersectClip,
        )
    painter.translate(area.center())
    angle = _num(props, "rot") / _ROT
    if flipped:
        angle += 180.0
    if _on(props, "upright"):
        angle -= turn
        if lies_on_side(turn):
            area = QRectF(0, 0, area.height(), area.width())
    if vert in ("vert", "eaVert", "mongolianVert"):
        angle += 90.0
    elif vert == "vert270":
        angle += 270.0
    w, h = area.width(), area.height()
    if vert != "horz" and not vert.startswith("wordArt"):
        w, h = h, w
        if vert == "vert270":
            left, top, right, bottom = bottom, left, top, right
        else:
            left, top, right, bottom = top, right, bottom, left
    if angle:
        painter.rotate(angle)
    box = QRectF(-w / 2 + left, -h / 2 + top, max(1.0, w - left - right), max(0.0, h - top - bottom))
    wrap = (props.get("wrap") if props is not None else None) != "none"
    paragraphs = _paragraphs(painter, node, body, box.width(), wrap, look)
    if not wrap:
        _place_unwrapped(paragraphs, box.width())
    total = sum(p.before + p.height + p.after for p in paragraphs)
    anchor = (props.get("anchor") if props is not None else None) or "t"
    y = box.top()
    if anchor == "ctr":
        y += (box.height() - total) / 2
    elif anchor == "b":
        y += box.height() - total
    for p in paragraphs:
        y += p.before
        if p.mark is not None and p.layout.lineCount():
            made, x = p.mark
            made.draw(painter, QPointF(box.left() + x, y + p.layout.lineAt(0).ascent() - made.lineAt(0).ascent()))
        p.layout.draw(painter, QPointF(box.left(), y))
        y += p.height + p.after
    painter.restore()


def _place_unwrapped(paragraphs: list[_Paragraph], width: float) -> None:
    """Lines that do not wrap stand by their alignment around the box, however long they are."""
    for p in paragraphs:
        align = p.layout.textOption().alignment()
        share = 0.5 if align & Qt.AlignmentFlag.AlignHCenter else 1.0 if align & Qt.AlignmentFlag.AlignRight else 0.0
        option = p.layout.textOption()
        option.setAlignment(Qt.AlignmentFlag.AlignLeft)
        p.layout.setTextOption(option)
        for i, top in enumerate(p.tops):
            line = p.layout.lineAt(i)
            line.setPosition(QPointF(line.position().x() + (width - line.naturalTextWidth()) * share, top))


def object_geometry(xml: str, w: float, h: float) -> Geometry | None:
    """Outline and connection points of a kept shape, or ``None`` for groups and others."""
    root = parse_xml(xml)
    if root is None or _tag(root) not in ("sp", "cxnSp", "pic"):
        return None
    return geometry_of(_props(root), w, h)
