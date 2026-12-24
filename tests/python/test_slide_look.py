"""Slides show the background, the shapes and the bullets that the design of the file gives them."""

from __future__ import annotations

import base64
import copy
import json
import re
import zipfile
from pathlib import Path

import hms_office_core
import pytest
from PySide6.QtCore import QBuffer, QIODevice, QRectF
from PySide6.QtGui import QColor, QFont, QImage, QPainter

from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide
from hms_office.ppoint.slide_look import bullet_sign, list_numbers, plain_sign, rich_text, share_looks, slide_look

_NS = (
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
)
_PT = 12700
_CIRCLE = (
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000">'
    '<a:srgbClr val="000000"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" '
    'r="50000" b="50000"/></a:path></a:gradFill>'
)
_TONED = (
    '<a:blipFill><a:blip r:embed="rId9"><a:duotone><a:srgbClr val="FF0000"/><a:srgbClr val="0000FF"/>'
    "</a:duotone></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>"
)


def _box(x: float, y: float, w: float, h: float, color: str, num: int, geometry: str = "", turn: str = "") -> str:
    geometry = geometry or '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{num}" name="S{num}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm{turn}>'
        f'<a:off x="{round(x * _PT)}" y="{round(y * _PT)}"/><a:ext cx="{round(w * _PT)}" cy="{round(h * _PT)}"/>'
        f'</a:xfrm>{geometry}<a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:ln><a:noFill/></a:ln>'
        "</p:spPr></p:sp>"
    )


def _png(dark: str, light: str) -> bytes:
    im = QImage(20, 20, QImage.Format.Format_RGB32)
    im.fill(QColor(light))
    p = QPainter(im)
    p.fillRect(0, 0, 10, 20, QColor(dark))
    p.end()
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    im.save(buf, "PNG")
    return bytes(buf.data())


def _deck(
    tmp_path: Path,
    *,
    background: str = '<p:bg><p:bgRef idx="1001"><a:srgbClr val="FFFFFF"/></p:bgRef></p:bg>',
    theme_fill: str = _CIRCLE,
    master: str = "",
    layout: str = "",
    layout_attrs: str = "",
    slide: str = "",
    slide_attrs: str = "",
    slide_background: str = "",
    media: dict[str, bytes] | None = None,
) -> tuple[Path, dict]:
    """A presentation whose first slide has the layout "Title Slide" with these additions."""
    plain = tmp_path / "plain.pptx"
    start = {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "slides": [{"layout_type": "title", "elements": []}]}
    hms_office_core.ppt_write_pptx_json(json.dumps(start), str(plain), False)
    with zipfile.ZipFile(plain) as z:
        parts = {n: z.read(n) for n in z.namelist()}

    def change(name: str, *pairs: tuple[str, str]) -> None:
        text = parts[name].decode()
        for old, new in pairs:
            assert old in text, (name, old)
            text = text.replace(old, new, 1)
        parts[name] = text.encode()

    names = "ppt/slideMasters/slideMaster1.xml", "ppt/slideLayouts/slideLayout1.xml", "ppt/slides/slide1.xml"
    text = parts[names[0]].decode()
    if "<p:bg>" in text:
        text = text[: text.index("<p:bg>")] + text[text.index("</p:bg>") + 7 :]
    parts[names[0]] = text.replace("<p:cSld>", "<p:cSld>" + background, 1).encode()
    change(names[0], ("</p:spTree>", master + "</p:spTree>"))
    change(names[1], ("</p:spTree>", layout + "</p:spTree>"), ("<p:sldLayout ", f"<p:sldLayout {layout_attrs} "))
    text = parts[names[2]].decode()
    if "<p:bg>" in text:
        text = text[: text.index("<p:bg>")] + text[text.index("</p:bg>") + 7 :]
    start_tag = text[text.index("<p:cSld") : text.index(">", text.index("<p:cSld")) + 1]
    parts[names[2]] = text.replace(start_tag, start_tag + slide_background, 1).encode()
    change(names[2], ("</p:spTree>", slide + "</p:spTree>"), ("<p:sld ", f"<p:sld {slide_attrs} "))

    theme = parts["ppt/theme/theme1.xml"].decode()
    begin, end = theme.index("<a:bgFillStyleLst>"), theme.index("</a:bgFillStyleLst>")
    fills = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' * 2 + theme_fill
    theme = theme[:begin] + "<a:bgFillStyleLst>" + fills + theme[end:]
    if "xmlns:r=" not in theme:
        theme = theme.replace("<a:theme ", '<a:theme xmlns:r="' + _NS.split('xmlns:r="')[1].split('"')[0] + '" ', 1)
    parts["ppt/theme/theme1.xml"] = theme.encode()
    kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    parts["ppt/theme/_rels/theme1.xml.rels"] = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId9" Type="{kind}/image" Target="../media/theme.png"/></Relationships>'
    ).encode()
    for name, data in {"theme.png": _png("#000000", "#FFFFFF"), **(media or {})}.items():
        parts[f"ppt/media/{name}"] = data
    path = tmp_path / "design.pptx"
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path, json.loads(hms_office_core.ppt_read_pptx_json(str(path)))


def _paint(slide: dict, deck: dict | None = None) -> QImage:
    im = QImage(960, 540, QImage.Format.Format_RGB32)
    im.fill(QColor("white"))
    p = QPainter(im)
    deck = deck or {}
    paint_slide(p, QRectF(0, 0, 960, 540), slide, 960, 540, deck.get("media") or {}, looks=deck.get("looks"))
    p.end()
    return im


def _near(im: QImage, x: int, y: int, color: str, by: int = 6) -> bool:
    a, b = im.pixelColor(x, y), QColor(color)
    return max(abs(a.red() - b.red()), abs(a.green() - b.green()), abs(a.blue() - b.blue())) <= by


def test_shapes_of_master_and_layout_are_below_the_slide(tmp_path):
    _, deck = _deck(
        tmp_path,
        master=_box(0, 0, 100, 5, "FF0000", 20) + _box(0, 300, 100, 100, "FF0000", 21),
        layout=_box(200, 0, 100, 100, "00FF00", 22),
        slide=_box(200, 50, 100, 100, "0000FF", 23),
    )
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 50, 2, "#FF0000") and _near(im, 50, 350, "#FF0000")
    assert _near(im, 50, 8, "#FFFFFF")  # A bar can be thinner than 10 points
    assert _near(im, 250, 25, "#00FF00") and _near(im, 250, 75, "#0000FF")
    # They are not elements that the user could move
    assert len(deck["slides"][0]["elements"]) == 1


def test_design_shapes_can_be_hidden(tmp_path):
    shapes = {"master": _box(0, 0, 100, 100, "FF0000", 20), "layout": _box(200, 0, 100, 100, "00FF00", 22)}
    _, deck = _deck(tmp_path, layout_attrs='showMasterSp="0"', **shapes)
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 50, 50, "#FFFFFF") and _near(im, 250, 50, "#00FF00")
    _, deck = _deck(tmp_path, slide_attrs='showMasterSp="0"', **shapes)
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 50, 50, "#FFFFFF") and _near(im, 250, 50, "#FFFFFF")


def test_placeholders_of_the_design_are_not_shown(tmp_path):
    _, deck = _deck(tmp_path)
    assert deck["looks"]
    assert not any(look["elements"] for look in deck["looks"].values())


def test_background_gradient_of_the_theme(tmp_path):
    third = '<p:bg><p:bgRef idx="1003"><a:srgbClr val="FF0000"/></p:bgRef></p:bg>'
    _, deck = _deck(tmp_path, background=third)
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 480, 270, "#FF0000", 8) and _near(im, 1, 1, "#000000", 8)
    # A circle: as far to the side as down gives the same colour
    assert abs(im.pixelColor(480 + 200, 270).red() - im.pixelColor(480, 270 + 200).red()) <= 3


def test_background_picture_takes_the_colours_of_the_theme(tmp_path):
    third = '<p:bg><p:bgRef idx="1003"><a:srgbClr val="FF0000"/></p:bgRef></p:bg>'
    _, deck = _deck(tmp_path, background=third, theme_fill=_TONED)
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 100, 270, "#FF0000") and _near(im, 860, 270, "#0000FF")


def test_background_that_the_user_changes_wins(tmp_path):
    third = '<p:bg><p:bgRef idx="1003"><a:srgbClr val="FF0000"/></p:bgRef></p:bg>'
    _, deck = _deck(tmp_path, background=third)
    slide = {**deck["slides"][0], "bg_color": "#00FF00"}
    assert _near(_paint(slide, deck), 480, 270, "#00FF00")


def test_background_of_the_slide_itself_with_three_colours(tmp_path):
    stops = "".join(
        f'<a:gs pos="{pos}"><a:srgbClr val="{c}"/></a:gs>'
        for pos, c in ((0, "FF0000"), (50000, "00FF00"), (100000, "0000FF"))
    )
    own = f'<p:bg><p:bgPr><a:gradFill><a:gsLst>{stops}</a:gsLst><a:lin ang="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>'
    _, deck = _deck(tmp_path, slide_background=own)
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 2, 270, "#FF0000") and _near(im, 480, 270, "#00FF00") and _near(im, 957, 270, "#0000FF")


def test_look_follows_the_layout_of_the_slide(tmp_path):
    _, deck = _deck(tmp_path, layout=_box(200, 0, 100, 100, "00FF00", 22))
    slide = deck["slides"][0]
    assert slide_look(slide, deck["looks"])["elements"]
    assert not slide_look({**slide, "layout_type": "blank"}, deck["looks"])["elements"]
    # A new slide gets the layout that the file will give it
    assert slide_look({"layout_type": "title"}, deck["looks"])["elements"]
    assert slide_look({"layout_type": "title"}, None) is None


def test_lines_run_along_their_diagonal(tmp_path):
    line = (
        '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="30" name="L"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm{0}>'
        f'<a:off x="{100 * _PT}" y="{100 * _PT}"/><a:ext cx="{200 * _PT}" cy="{300 * _PT}"/></a:xfrm>'
        '<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="50800"><a:solidFill><a:srgbClr val="FF0000"/>'
        "</a:solidFill></a:ln></p:spPr></p:cxnSp>"
    )
    _, deck = _deck(tmp_path, layout=line.format(""))
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 150, 175, "#FF0000", 40) and _near(im, 250, 175, "#FFFFFF")
    _, deck = _deck(tmp_path, layout=line.format(' flipH="1"'))
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 150, 175, "#FFFFFF") and _near(im, 250, 175, "#FF0000", 40)


def test_right_angled_triangle(tmp_path):
    corner = '<a:prstGeom prst="triangle"><a:avLst><a:gd name="adj" fmla="val 0"/></a:avLst></a:prstGeom>'
    _, deck = _deck(tmp_path, layout=_box(100, 100, 200, 200, "FF0000", 22, corner))
    im = _paint(deck["slides"][0], deck)
    assert _near(im, 105, 130, "#FF0000") and _near(im, 200, 130, "#FFFFFF")


def test_translucent_gradient_and_picture_in_shapes(tmp_path):
    fade = (
        '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FF0000">'
        '<a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>'
    )
    solid = '<a:solidFill><a:srgbClr val="123456"/></a:solidFill>'
    shape = _box(100, 100, 200, 100, "123456", 22).replace(solid, fade)
    _, deck = _deck(tmp_path, slide=shape)
    slide = deck["slides"][0]
    im = _paint(slide, deck)
    assert _near(im, 102, 150, "#FF0000", 8) and _near(im, 298, 150, "#FFFFFF", 8)
    # The colour that the user picks afterwards
    slide["elements"][0].update(fill_color="#0000FF", fill_gradient_end="", fill_opacity=1.0)
    assert _near(_paint(slide, deck), 298, 150, "#0000FF")


def test_file_does_not_change_when_nothing_was_edited(tmp_path):
    fade = _box(100, 100, 200, 100, "123456", 22).replace(
        '<a:solidFill><a:srgbClr val="123456"/></a:solidFill>', _CIRCLE.replace('schemeClr val="phClr"', 'srgbClr val="FF0000"')
    )
    _, deck = _deck(tmp_path, slide=fade, layout=_box(200, 0, 100, 100, "00FF00", 24))
    saved = tmp_path / "saved.pptx"
    hms_office_core.ppt_write_pptx_json(json.dumps(deck), str(saved), False)
    with zipfile.ZipFile(saved) as z:
        slide = z.read("ppt/slides/slide1.xml").decode()
        assert "fillToRect" in slide and "00FF00" not in slide
        layouts = [z.read(n).decode() for n in z.namelist() if n.startswith("ppt/slideLayouts/slideLayout")]
    assert sum("00FF00" in x for x in layouts) == 1


def test_undo_steps_share_the_looks():
    deck = {"looks": {"a": {"elements": [{"id": "1"}]}}, "slides": [{}]}
    share_looks(deck)
    other = copy.deepcopy(deck)
    assert other["looks"] is deck["looks"] and other["slides"][0] is not deck["slides"][0]
    assert json.loads(json.dumps(deck))["looks"] == {"a": {"elements": [{"id": "1"}]}}


def test_window_shows_the_design(qtbot, tmp_path):
    path, _ = _deck(tmp_path, master=_box(0, 0, 200, 200, "FF0000", 20))
    win = PPointMainWindow()
    qtbot.addWidget(win)
    win.on_load_file(path)
    assert win.canvas._looks
    assert _near(win.render_print_preview_pixmap().toImage(), 50, 50, "#FF0000")
    assert _near(win._render_slide_thumb_icon(win._cur_slide(), 160, 90).pixmap(160, 90).toImage(), 15, 15, "#FF0000", 20)


# ---- bullets and lines of text


def _text(**extra) -> dict:
    box = {"id": "a", "kind": "textbox", "x_pt": 40.0, "y_pt": 40.0, "w_pt": 600.0, "h_pt": 400.0}
    look = {"font_family": "Arial", "font_size_pt": 40.0, "text_color": "#000000", "margin_left_pt": 10.0}
    return {"elements": [{**box, **look, "text": "HHHH\nHHHH\nHHHH", **extra}]}


def _runs(im: QImage, x0: int, x1: int, test) -> list[tuple[int, int]]:
    """First and last rows of the areas with pixels that pass ``test``."""
    rows = [any(test(im.pixelColor(x, y)) for x in range(x0, x1)) for y in range(im.height())]
    out, start = [], None
    for y, row in enumerate([*rows, False]):
        if row and start is None:
            start = y
        elif not row and start is not None:
            out.append((start, y - 1))
            start = None
    return out


def _black(c: QColor) -> bool:
    return c.lightness() < 100 and c.saturation() < 60


@pytest.mark.parametrize(("extra", "step"), [
    ({}, 48.0),
    ({"line_spacing": 0.9}, 43.2),
    ({"line_spacing": 1.5}, 72.0),
    ({"space_before_pt": 10.0}, 58.0),
    ({"space_after_pt": 12.0}, 60.0),
    ({"list_kind": "bullet", "space_before_pt": 10.0, "line_spacing": 0.9}, 53.2),
    ({"font_family": "Segoe UI"}, 48.0),
])  # fmt: skip
def test_lines_are_as_far_apart_as_in_powerpoint(extra, step):
    im = _paint(_text(**extra))
    bottoms = [b for _, b in _runs(im, 75, 200, _black)]
    assert len(bottoms) == 3
    assert abs((bottoms[2] - bottoms[0]) / 2 - step) <= 1.0


def test_bullet_hangs_and_has_its_own_colour_and_size():
    red = {"list_kind": "bullet", "bullet_color": "#FF0000", "para_left_indent_pt": 60.0, "para_first_line_indent_pt": -40.0}
    im = _paint(_text(**red, text="HHHH " * 8))
    is_red = lambda c: c.red() > 200 and c.green() < 120  # noqa: E731
    assert len(_runs(im, 40, 110, is_red)) == 1  # Only on the first line
    xs = [x for x in range(960) if any(is_red(im.pixelColor(x, y)) for y in range(40, 100))]
    assert 70 <= xs[0] <= 80  # 40 + 10 + 60 - 40, and the space beside the dot
    lines = _runs(im, 40, 640, _black)
    assert len(lines) > 1
    left = [min(x for x in range(960) if any(_black(im.pixelColor(x, y)) for y in range(a, b))) for a, b in lines]
    assert max(left) - min(left) <= 1 and 110 <= left[0] <= 116
    tall = _paint(_text(**red, bullet_size_pct=200, text="HHHH"))
    small, large = (_runs(i, 40, 110, is_red)[0] for i in (im, tall))
    assert (large[1] - large[0]) > 1.7 * (small[1] - small[0])


def test_symbol_bullets_are_not_letters():
    assert plain_sign("u", "Wingdings 3") == plain_sign("\uf075", "Wingdings 3") == "▶"
    assert plain_sign("§", "Wingdings") == "▪" and plain_sign("ü", "Wingdings") == "✓"
    assert plain_sign("–", "Arial") == "–"
    sign, font = bullet_sign("u", "Wingdings 3", QFont("Arial"))
    assert (sign, font.family()) in (("\uf075", "Wingdings 3"), ("▶", "Arial"))
    assert bullet_sign("•", "", QFont("Calibri"))[1].family() == "Arial"


def test_design_can_have_a_space_as_bullet(tmp_path):
    with_space = _text(list_kind="bullet", bullet_char=" ", text="HHHH", para_left_indent_pt=30.0, para_first_line_indent_pt=-30.0)
    im = _paint(with_space)
    assert not _runs(im, 40, 78, _black) and _runs(im, 78, 200, _black)
    path = tmp_path / "a.pptx"
    hms_office_core.ppt_write_pptx_json(json.dumps({"slides": [with_space]}), str(path), False)
    with zipfile.ZipFile(path) as z:
        assert '<a:buChar char=" "/>' in z.read("ppt/slides/slide1.xml").decode()


def test_numbered_list_and_picture_bullets():
    im = _paint(_text(list_kind="numbered", bullet_color="#FF0000"))
    assert len(_runs(im, 40, 75, lambda c: c.red() > 200 and c.green() < 120)) == 3
    slide = _text(list_kind="bullet", bullet_image_name="b.png")
    media = {"b.png": base64.b64encode(_png("#00FF00", "#00FF00")).decode()}
    im = _paint(slide, {"media": media})
    assert len(_runs(im, 40, 68, lambda c: c.green() > 200 and c.red() < 60)) == 3


def test_turned_and_curved_text_is_painted_once():
    im = _paint(_text(text="HHHH", text_vertical="vert"))
    dark = [x for x in range(960) if any(_black(im.pixelColor(x, y)) for y in range(540))]
    assert dark[-1] - dark[0] < 40


# ---- text with several formats


_ARIAL = '<a:latin typeface="Arial"/>'


def _item(text: str, level: int = 0, props: str = "", inner: str = "", run: str = "") -> str:
    run = run or f'<a:r><a:rPr lang="en-US" sz="4000"{props}>{_ARIAL}</a:rPr><a:t>{text}</a:t></a:r>'
    return f'<a:p><a:pPr lvl="{level}" marL="{(level + 1) * 40 * _PT}" indent="{-30 * _PT}">{inner}</a:pPr>{run}</a:p>'


def _text_box(paragraphs: str, body: str = "") -> str:
    return (
        '<p:sp><p:nvSpPr><p:cNvPr id="40" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>'
        f'<a:off x="{40 * _PT}" y="{40 * _PT}"/><a:ext cx="{600 * _PT}" cy="{400 * _PT}"/></a:xfrm><a:prstGeom prst="rect">'
        f'<a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0"{body}</a:bodyPr><a:lstStyle/>'
        f"{paragraphs}</p:txBody></p:sp>"
    )


def _box_with(tmp_path: Path, paragraphs: str, body: str = ">") -> tuple[dict, dict]:
    _, deck = _deck(tmp_path, slide=_text_box(paragraphs, body))
    return deck, next(e for e in deck["slides"][0]["elements"] if e["name"] == "T")


def _left(im: QImage, rows: tuple[int, int]) -> int:
    return min(x for x in range(im.width()) if any(_black(im.pixelColor(x, y)) for y in range(rows[0], rows[1] + 1)))


_DOT = '<a:buFont typeface="Arial"/><a:buChar char="•"/>'


def test_every_level_has_its_own_size_and_indent(tmp_path):
    deck, el = _box_with(
        tmp_path, _item("HHHH", inner=_DOT) + _item("HHHH", 1, inner=_DOT).replace('sz="4000"', 'sz="2000"')
    )
    im = _paint(deck["slides"][0], deck)
    text = [_runs(im, x, x + 60, _black) for x in (80, 120)]
    large, small = text[0][0], text[1][-1]
    assert 1.8 < (large[1] - large[0] + 1) / (small[1] - small[0] + 1) < 2.2
    assert 50 <= _left(im, large) <= 56 and 90 <= _left(im, small) <= 95  # The bullets
    assert small[1] - large[1] == pytest.approx(24 + (48 - 36.2) - (24 - 18.1), abs=2)
    # One format for all, as in the file that is saved then
    el["font_size_pt"] = 30.0
    im = _paint(deck["slides"][0], deck)
    heights = {b - a for a, b in _runs(im, 100, 200, _black)}
    assert len(heights) == 1


def test_new_line_gets_the_level_of_the_one_before(tmp_path):
    deck, el = _box_with(tmp_path, _item("HHHH", inner=_DOT) + _item("HHHH", 1, inner=_DOT))
    el["text"] += "\n• HHHH"
    rich = rich_text(el)
    assert rich["edited"] and [p["level"] for p in rich["paragraphs"]] == [0, 1, 1]
    im = _paint(deck["slides"][0], deck)
    lines = _runs(im, 121, 200, _black)
    assert len(lines) == 3
    assert _left(im, lines[1]) == _left(im, lines[2]) > _left(im, lines[0]) + 30


def test_formats_within_a_line(tmp_path):
    run = '<a:r><a:rPr lang="en-US" sz="{0}"{1}>{2}<a:latin typeface="Arial"/></a:rPr><a:t>HH</a:t></a:r>'
    red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
    runs = run.format(2000, "", "") + run.format(6000, "", red) + run.format(2000, ' baseline="30000"', "")
    deck, _ = _box_with(tmp_path, _item("", run=runs))
    im = _paint(deck["slides"][0], deck)
    is_red = lambda c: c.red() > 200 and c.green() < 80  # noqa: E731
    (top, bottom) = _runs(im, 40, 400, is_red)[0]
    normal, raised = sorted(_runs(im, 40, 400, _black), key=lambda r: -r[1])[:1], _runs(im, 160, 400, _black)
    assert abs(normal[0][1] - bottom) <= 1 and bottom - top > 38
    assert raised[0][1] <= bottom - 4


def test_line_break_keeps_the_paragraph(tmp_path):
    part = '<a:r><a:rPr lang="en-US" sz="4000"/><a:t>HHHH</a:t></a:r>'
    deck, _ = _box_with(tmp_path, _item("", inner=_DOT, run=f'{part}<a:br><a:rPr sz="4000"/></a:br>{part}'))
    im = _paint(deck["slides"][0], deck)
    assert len(_runs(im, 80, 200, _black)) == 2
    assert len(_runs(im, 40, 78, _black)) == 1  # Only one bullet


def test_numbers_count_on_every_level():
    def para(level: int, number: str = "arabicPeriod", text: str = "x", start: int = 1) -> dict:
        return {"level": level, "number": number, "number_start": start, "runs": [{"text": text}]}

    paras = [para(0), para(1), para(1), para(2), para(1), para(0), para(0, text=""), para(0), para(1)]
    assert list_numbers(paras) == [1, 1, 2, 1, 3, 2, 0, 3, 1]
    assert list_numbers([para(0), para(0, ""), para(0), para(0, start=5), para(0, start=5)]) == [1, 0, 1, 5, 6]


def test_text_from_the_file_is_as_large_as_the_file_says(tmp_path):
    paras = _item("HHHH") * 12
    heights = []
    for body in ("><a:normAutofit/>", '><a:normAutofit fontScale="50000"/>'):
        deck, _ = _box_with(tmp_path, paras, body)
        first = _runs(_paint(deck["slides"][0], deck), 40, 300, _black)[0]
        heights.append(first[1] - first[0] + 1)
    assert heights[0] == pytest.approx(29, abs=1) and heights[1] == pytest.approx(14.5, abs=1)


def test_vietnamese_text_has_the_font_that_the_theme_has_for_it(tmp_path):
    deck, el = _box_with(tmp_path, _item("iiiiiiii"))
    slide = deck["slides"][0]
    theme = '<a:latin typeface="+mn-lt"/>'
    widths = []
    for lang in ("en-US", "vi-VN"):
        el["source_text"] = el["source_text"].replace("en-US", lang)
        if theme not in el["source_text"]:
            el["source_text"] = re.sub(r"<a:latin[^>]*/>", theme, el["source_text"])
        looks = {k: {**v, "fonts": ["Arial", "Arial", "Courier New", "Courier New"]} for k, v in deck["looks"].items()}
        im = _paint(slide, {**deck, "looks": looks})
        dark = [x for x in range(960) if any(_black(im.pixelColor(x, y)) for y in range(40, 100))]
        widths.append(dark[-1] - dark[0])
    assert theme in el["source_text"] and widths[1] > 2 * widths[0]
