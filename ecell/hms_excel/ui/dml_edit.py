"""Reads and changes the XML of a drawing: fill, line, text, crop and effects."""

from __future__ import annotations

from collections.abc import Callable
from functools import lru_cache
from typing import Any
from xml.etree import ElementTree
from xml.sax.saxutils import escape, quoteattr

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A, XDR = f"{{{A_NS}}}", f"{{{XDR_NS}}}"
_HEAD = f'xmlns:xdr="{XDR_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"'

_PRESETS = {
    "rect": "rect", "text_box": "rect", "textbox": "rect", "round_rect": "roundRect", "ellipse": "ellipse", "triangle": "triangle",
    "diamond": "diamond", "arrow_right": "rightArrow", "arrow_left": "leftArrow", "arrow_up": "upArrow", "arrow_down": "downArrow",
    "pentagon": "homePlate", "hexagon": "hexagon", "star5": "star5", "plus": "mathPlus", "line": "line", "callout_rect": "wedgeRectCallout",
}
_ALIGNS = {"center": "ctr", "right": "r", "justify": "just", "left": "l", "distributed": "dist", "general": "l", "fill": "l", "center_across_selection": "ctr"}
_ANCHORS = {"top": "t", "center": "ctr", "middle": "ctr", "bottom": "b"}


def _emu(points: float) -> int:
    return round(points * 12700)


@lru_cache(maxsize=512)
def _shape_xml(preset: str, text: str, rot: int, w: int, h: int, fill: int | None, alpha: float, line: int | None, width: float,
               font: int | None, size: float, bold: bool, align: str, anchor: str) -> str:
    def solid(rgb: int, a: float = 1.0) -> str:
        inner = f'<a:alpha val="{round(a * 100000)}"/>' if a < 0.9999 else ""
        return f'<a:solidFill><a:srgbClr val="{rgb & 0xFFFFFF:06X}">{inner}</a:srgbClr></a:solidFill>'

    box = preset in ("text_box", "textbox")
    paragraphs = "".join(
        f'<a:p><a:pPr algn="{align}"/>'
        + (f'<a:r><a:rPr lang="en-US" sz="{round(size * 100)}" b="{int(bold)}">{solid(font) if font is not None else ""}</a:rPr><a:t>{escape(part)}</a:t></a:r>' if part else "")
        + "</a:p>"
        for part in text.split("\n")
    )
    return (
        f'<xdr:sp {_HEAD} macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if box else ""}/></xdr:nvSpPr>'
        f'<xdr:spPr><a:xfrm{f" rot={chr(34)}{rot}{chr(34)}" if rot else ""}><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
        f'<a:prstGeom prst="{_PRESETS.get(preset, "rect")}"><a:avLst/></a:prstGeom>'
        f'{solid(fill, alpha) if fill is not None else "<a:noFill/>"}'
        f'<a:ln w="{_emu(width)}">{solid(line) if line is not None else "<a:noFill/>"}</a:ln></xdr:spPr>'
        f'<xdr:txBody><a:bodyPr wrap="square" anchor="{anchor}"/><a:lstStyle/>{paragraphs}</xdr:txBody></xdr:sp>'
    )


@lru_cache(maxsize=512)
def _with_turn(xml: str, rot: int) -> str:
    """The XML of a file with the turn the object has now."""
    root = ElementTree.fromstring(xml)
    props = shape_props(root)
    x = next((c for c in props if _tag(c) == "xfrm"), None) if props is not None else None
    if x is None or abs(int(float(x.get("rot") or 0)) % 21600000 - rot) < 600:
        return xml

    def change(node) -> None:
        next(c for c in shape_props(node) if _tag(c) == "xfrm").set("rot", str(rot))

    return edit(xml, change)


def xml_of(drw: dict[str, Any]) -> str | None:
    """XML of a shape or picture: that of its file, or made from the plain fields."""
    kept = drw.get("source")
    if kept:
        return _with_turn(str(kept), round(float(drw.get("rotation_deg") or 0.0) * 60000) % 21600000)
    kind = drw.get("kind")
    x, y, w, h = drw.get("rect") or (0.0, 0.0, 1.0, 1.0)
    rot = round(float(drw.get("rotation_deg") or 0.0) * 60000)
    if 45.0 <= (rot / 60000) % 180.0 < 135.0:
        w, h = h, w
    cx, cy = round(w * 9525), round(h * 9525)
    if kind == "picture" and not drw.get("camera_range"):
        turn = f' rot="{rot}"' if rot else ""
        return (
            f'<xdr:pic {_HEAD}><xdr:nvPicPr><xdr:cNvPr id="0" name="" descr={quoteattr(str(drw.get("description") or ""))}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm{turn}><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
        )
    if kind not in ("shape", "textbox"):
        return None
    st = drw.get("style") or {}
    rgb = lambda key: None if st.get(key) is None else int(st[key])  # noqa: E731
    return _shape_xml(
        str(drw.get("preset") or "rect"), str(drw.get("text") or ""), rot, cx, cy, rgb("fill_rgb"), float(st.get("fill_alpha", 1.0)), rgb("stroke_rgb"),
        float(st.get("stroke_width_pt") or 0.0), rgb("font_rgb"), float(st.get("font_size_pt") or 11.0), bool(st.get("bold")),
        _ALIGNS.get(str(st.get("h_align") or "left"), "l"), _ANCHORS.get(str(st.get("v_align") or "top"), "t"),
    )


def new_shape(preset: str, text: str = "", accent: int = 0x4472C4) -> tuple[str, str, dict[str, Any], str]:
    """A shape of the gallery in Excel's first look: plain preset, text, plain style and XML.

    Lines are named ``straightConnector1`` and the like, with ``>`` or ``<>`` for arrowheads.
    """
    prst = preset_name(preset.rstrip("<>"))
    heads = preset[len(preset.rstrip("<>")):]
    dark = sum(((accent >> s & 0xFF) // 2) << s for s in (0, 8, 16))
    if prst == "line" or "Connector" in prst:
        kind = "line" if prst == "line" else prst
        ends = ('<a:headEnd type="triangle"/>' if heads == "<>" else "") + ('<a:tailEnd type="triangle"/>' if heads else "")
        xml = (
            f'<xdr:cxnSp {_HEAD} macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="{kind}"><a:avLst/></a:prstGeom><a:ln>{ends}</a:ln></xdr:spPr>'
            '<xdr:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>'
            '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></xdr:style></xdr:cxnSp>'
        )
        return "line", "", {"stroke_rgb": accent, "stroke_width_pt": 0.5}, xml
    box = preset in ("textbox", "text_box")
    lines = "".join(
        f'<a:p><a:pPr algn="{"l" if box else "ctr"}"/>'
        + (f'<a:r><a:rPr lang="en-US" sz="1100"/><a:t>{escape(part)}</a:t></a:r>' if part else '<a:endParaRPr lang="en-US" sz="1100"/>')
        + "</a:p>"
        for part in text.split("\n")
    )
    if box:
        look = '<a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:ln w="9525" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"><a:shade val="50000"/></a:schemeClr></a:solidFill></a:ln>'
        refs, font = (0, 0), "dk1"
        style = {"fill_rgb": 0xFFFFFF, "stroke_rgb": 0x7F7F7F, "stroke_width_pt": 0.75, "font_rgb": 0}
    else:
        look, refs, font = "", (2, 1), "lt1"
        style = {"fill_rgb": accent, "stroke_rgb": dark, "stroke_width_pt": 1.0, "font_rgb": 0xFFFFFF, "h_align": "center", "v_align": "center"}
    shade = "" if box else '<a:shade val="50000"/>'
    xml = (
        f'<xdr:sp {_HEAD} macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if box else ""}/></xdr:nvSpPr>'
        f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>{look}</xdr:spPr>'
        f'<xdr:style><a:lnRef idx="{refs[0]}"><a:schemeClr val="accent1">{shade}</a:schemeClr></a:lnRef><a:fillRef idx="{refs[1]}"><a:schemeClr val="accent1"/></a:fillRef>'
        f'<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="{font}"/></a:fontRef></xdr:style>'
        f'<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" wrap="square" rtlCol="0" anchor="{"t" if box else "ctr"}"/><a:lstStyle/>{lines}</xdr:txBody></xdr:sp>'
    )
    known = preset if preset in ("textbox", "text_box") or preset_name(preset) in _PRESETS.values() else "rect"
    return known, text, style, xml


def media_of(drw: dict[str, Any], rid: str) -> int | None:
    """Number of the picture a link of the XML means."""
    known = drw.get("source_media") or {}
    if rid in known:
        return int(known[rid])
    if not known and drw.get("media_id") is not None:
        return int(drw["media_id"])
    return None


# --- changes -----------------------------------------------------------------------------------


def _tag(node) -> str:
    return node.tag.rsplit("}", 1)[-1]


def _prefixes(xml: str) -> dict[str, str]:
    import re

    return {uri: prefix for prefix, uri in re.findall(r'xmlns:([\w.-]+)="([^"]+)"', xml)}


def edit(xml: str, change: Callable[[Any], None]) -> str:
    """``xml`` after ``change`` has worked on its element tree; prefixes stay as they are."""
    root = ElementTree.fromstring(xml)
    change(root)
    for uri, prefix in _prefixes(xml).items():
        if not prefix.startswith("ns") or not prefix[2:].isdigit():
            ElementTree.register_namespace(prefix, uri)
    return ElementTree.tostring(root, encoding="unicode")


def shape_props(root):
    """The ``spPr`` (or ``grpSpPr``) element of an object."""
    return next((c for c in root if _tag(c) in ("spPr", "grpSpPr")), None)


#: Children of ``spPr`` in the order the format wants them.
_ORDER = ("xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst")
_FILLS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
_EFFECTS = ("blur", "fillOverlay", "glow", "innerShdw", "outerShdw", "prstShdw", "reflection", "softEdge")
_LINE = _FILLS + ("prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst")
_BLIP = ("alphaBiLevel", "alphaCeiling", "alphaFloor", "alphaInv", "alphaMod", "alphaModFix", "alphaRepl", "biLevel", "blur", "clrChange", "clrRepl",
         "duotone", "fillOverlay", "grayscl", "hsl", "lum", "tint", "extLst")


def put(parent, node, order: tuple[str, ...], instead: tuple[str, ...] = ()) -> None:
    """Puts ``node`` where the format wants it, in place of what it replaces."""
    for c in [c for c in parent if _tag(c) in (instead or (_tag(node),))]:
        parent.remove(c)
    rank = order.index(_tag(node)) if _tag(node) in order else len(order)
    at = len(parent)
    for i, c in enumerate(parent):
        if _tag(c) in order and order.index(_tag(c)) > rank:
            at = i
            break
    parent.insert(at, node)


def drop(parent, *names: str) -> None:
    for c in [c for c in parent if _tag(c) in names]:
        parent.remove(c)


def color(rgb: int, alpha: float = 1.0):
    node = ElementTree.Element(f"{A}srgbClr", {"val": f"{int(rgb) & 0xFFFFFF:06X}"})
    if alpha < 0.9999:
        ElementTree.SubElement(node, f"{A}alpha", {"val": str(round(alpha * 100000))})
    return node


def solid(rgb: int | None, alpha: float = 1.0):
    if rgb is None:
        return ElementTree.Element(f"{A}noFill")
    node = ElementTree.Element(f"{A}solidFill")
    node.append(color(rgb, alpha))
    return node


def set_fill(root, rgb: int | None, alpha: float = 1.0) -> None:
    put(shape_props(root), solid(rgb, alpha), _ORDER, _FILLS)


def line_node(root):
    props = shape_props(root)
    node = props.find(f"{A}ln")
    if node is None:
        node = ElementTree.Element(f"{A}ln")
        put(props, node, _ORDER)
    return node


def set_line(root, *, rgb: int | None | str = "", width_pt: float | None = None, dash: str | None = None, head: str | None = None, tail: str | None = None) -> None:
    """Changes the given properties of the outline; ``rgb=None`` takes the line away."""
    node = line_node(root)
    if width_pt is not None:
        node.set("w", str(_emu(max(0.0, width_pt))))
    if rgb != "":
        put(node, solid(rgb), _LINE, _FILLS)  # type: ignore[arg-type]
    if dash is not None:
        put(node, ElementTree.Element(f"{A}prstDash", {"val": dash}), _LINE, ("prstDash", "custDash"))
    for name, kind in (("headEnd", head), ("tailEnd", tail)):
        if kind is not None:
            put(node, ElementTree.Element(f"{A}{name}", {"type": kind}), _LINE)


def set_effect(root, name: str, attrs: dict[str, int | str] | None, rgb: int | None = None, alpha: float = 1.0) -> None:
    """Sets one effect (``outerShdw``, ``glow``, ``softEdge``, ``reflection``, ``innerShdw``); ``None`` takes it away."""
    props = shape_props(root)
    effects = props.find(f"{A}effectLst")
    if effects is None:
        effects = ElementTree.Element(f"{A}effectLst")
        put(props, effects, _ORDER)
    if name in ("outerShdw", "innerShdw", "prstShdw"):
        drop(effects, "outerShdw", "innerShdw", "prstShdw")
    drop(effects, name)
    if attrs is None:
        return
    node = ElementTree.Element(f"{A}{name}", {k: str(v) for k, v in attrs.items()})
    if rgb is not None:
        node.append(color(rgb, alpha))
    put(effects, node, _EFFECTS)


def clear_effects(root) -> None:
    props = shape_props(root)
    put(props, ElementTree.Element(f"{A}effectLst"), _ORDER)
    drop(props, "scene3d", "sp3d")


def _blip_fill(root):
    return next((c for c in root if _tag(c) == "blipFill"), None)


def crop_of(xml: str) -> tuple[float, float, float, float]:
    """Parts cut off at the left, top, right and bottom (0..1)."""
    fill = _blip_fill(ElementTree.fromstring(xml))
    node = fill.find(f"{A}srcRect") if fill is not None else None
    return tuple(float(node.get(k) or 0) / 100000.0 if node is not None else 0.0 for k in "ltrb")  # type: ignore[return-value]


def set_crop(root, left: float, top: float, right: float, bottom: float) -> None:
    fill = _blip_fill(root)
    if fill is None:
        return
    drop(fill, "srcRect")
    values = {k: str(round(v * 100000)) for k, v in zip("ltrb", (left, top, right, bottom)) if abs(v) > 1e-6}
    if values:
        at = next((i + 1 for i, c in enumerate(fill) if _tag(c) == "blip"), 0)
        fill.insert(at, ElementTree.Element(f"{A}srcRect", values))


def set_picture_color(root, *, light: tuple[float, float] | None = None, recolor: str | tuple[int, int] | None = None, opacity: float | None = None,
                      clear_color: int | None = None) -> None:
    """Brightness and contrast (-1..1), ``gray``, ``black_white``, a pair of colours or ``none``, opacity, colour to see through."""
    fill = _blip_fill(root)
    blip = fill.find(f"{A}blip") if fill is not None else None
    if blip is None:
        return
    if light is not None:
        drop(blip, "lum")
        if any(light):
            put(blip, ElementTree.Element(f"{A}lum", {k: str(round(v * 100000)) for k, v in zip(("bright", "contrast"), light) if v}), _BLIP)
    if recolor is not None:
        drop(blip, "grayscl", "biLevel", "duotone")
        if recolor == "gray":
            put(blip, ElementTree.Element(f"{A}grayscl"), _BLIP)
        elif recolor == "black_white":
            put(blip, ElementTree.Element(f"{A}biLevel", {"thresh": "50000"}), _BLIP)
        elif isinstance(recolor, tuple):
            node = ElementTree.Element(f"{A}duotone")
            node.extend([color(recolor[0]), color(recolor[1])])
            put(blip, node, _BLIP)
    if opacity is not None:
        drop(blip, "alphaModFix")
        if opacity < 0.9999:
            put(blip, ElementTree.Element(f"{A}alphaModFix", {"amt": str(round(opacity * 100000))}), _BLIP)
    if clear_color is not None:
        node = ElementTree.Element(f"{A}clrChange")
        ElementTree.SubElement(node, f"{A}clrFrom").append(color(clear_color))
        gone = color(clear_color)
        ElementTree.SubElement(gone, f"{A}alpha", {"val": "0"})
        ElementTree.SubElement(node, f"{A}clrTo").append(gone)
        put(blip, node, _BLIP)


def reset_picture(root) -> None:
    """The picture as it was put in: no colour changes, effects, frame or crop."""
    fill = _blip_fill(root)
    blip = fill.find(f"{A}blip") if fill is not None else None
    if blip is not None:
        drop(blip, *(n for n in _BLIP if n != "extLst"))
    set_crop(root, 0, 0, 0, 0)
    props = shape_props(root)
    drop(props, "ln", "effectLst", "scene3d", "sp3d", *_FILLS)
    set_preset(root, "rect")


def preset_name(preset: str) -> str:
    """The name files use for a shape of the gallery."""
    return _PRESETS.get(preset.lower().replace("-", "_").replace(" ", "_"), preset if preset[:1].islower() else "rect")


def set_preset(root, prst: str) -> None:
    node = ElementTree.Element(f"{A}prstGeom", {"prst": prst})
    ElementTree.SubElement(node, f"{A}avLst")
    put(shape_props(root), node, _ORDER, ("custGeom", "prstGeom"))


def flip(root, *, across: bool) -> None:
    """Mirrors the object left to right (``across``) or upside down."""
    x = next((c for c in shape_props(root) if _tag(c) == "xfrm"), None)
    if x is None:
        return
    key = "flipH" if across else "flipV"
    if x.get(key) in ("1", "true"):
        del x.attrib[key]
    else:
        x.set(key, "1")


def _run_props(root) -> list:
    return [n for n in root.iter() if _tag(n) in ("rPr", "endParaRPr")]


def set_text(root, text: str) -> None:
    """New text in the look of the first letters and of the paragraph that stood there."""
    body = next((c for c in root if _tag(c) == "txBody"), None)
    if body is None:
        body = ElementTree.SubElement(root, f"{XDR}txBody")
        ElementTree.SubElement(body, f"{A}bodyPr", {"wrap": "square"})
        ElementTree.SubElement(body, f"{A}lstStyle")
    old = body.findall(f"{A}p")
    looks = []
    for p in old:
        run = next((r for r in p if _tag(r) in ("r", "fld") and r.find(f"{A}rPr") is not None), None)
        looks.append((p.find(f"{A}pPr"), run.find(f"{A}rPr") if run is not None else None))
        body.remove(p)
    if not looks:
        looks = [(None, None)]
    for i, part in enumerate(text.split("\n")):
        ppr, rpr = looks[min(i, len(looks) - 1)]
        p = ElementTree.SubElement(body, f"{A}p")
        if ppr is not None:
            p.append(ppr)
        if part:
            r = ElementTree.SubElement(p, f"{A}r")
            r.append(rpr if rpr is not None else ElementTree.Element(f"{A}rPr", {"lang": "en-US", "sz": "1100"}))
            ElementTree.SubElement(r, f"{A}t").text = part


def set_text_look(root, *, rgb: int | None = None, size_pt: float | None = None, bold: bool | None = None, align: str | None = None) -> None:
    for props in _run_props(root):
        if size_pt is not None:
            props.set("sz", str(round(size_pt * 100)))
        if bold is not None:
            props.set("b", "1" if bold else "0")
        if rgb is not None:
            drop(props, *_FILLS)
            props.insert(1 if len(props) and _tag(props[0]) == "ln" else 0, solid(rgb))
    if align is not None:
        for p in root.iter(f"{A}p"):
            props = p.find(f"{A}pPr")
            if props is None:
                props = ElementTree.Element(f"{A}pPr")
                p.insert(0, props)
            props.set("algn", _ALIGNS.get(align, "l"))


def follow_fields(xml: str, *, text: str | None, preset: str | None, style: dict[str, Any] | None) -> str:
    """The XML after a change made to the plain fields of a shape."""
    st = style or {}

    def change(root) -> None:
        if preset is not None:
            set_preset(root, preset_name(preset))
        if "fill_rgb" in st or "fill_alpha" in st:
            rgb = st.get("fill_rgb")
            if "fill_rgb" not in st:
                old = shape_props(root).find(f"{A}solidFill/{A}srgbClr")
                rgb = int(old.get("val") or "0", 16) if old is not None else 0xFFFFFF
            set_fill(root, None if rgb is None else int(rgb), float(st.get("fill_alpha", 1.0)))
        if "stroke_rgb" in st:
            set_line(root, rgb=None if st["stroke_rgb"] is None else int(st["stroke_rgb"]))
        if st.get("stroke_width_pt") is not None and (st.get("stroke_width_pt") or shape_props(root).find(f"{A}ln") is not None):
            set_line(root, width_pt=float(st["stroke_width_pt"]))
        if text is not None:
            set_text(root, text)
        if any(st.get(k) is not None for k in ("font_rgb", "font_size_pt", "bold", "h_align")):
            set_text_look(root, rgb=st.get("font_rgb"), size_pt=st.get("font_size_pt"), bold=st.get("bold"), align=st.get("h_align"))

    return edit(xml, change)
