"""Guides, turning and connection points with the mouse, and picture effects, in the page programs."""

from __future__ import annotations

import base64

import pytest
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QPoint, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtTest import QTest

from hms_office.common.box_drag import BoxDrag
from hms_office.common.snapping import Page
from hms_office.onote.app import _InkOverlayCanvas, _NoteContainerBox
from hms_office.ppoint.canvas import SlideCanvasWidget, paint_slide
from hms_office.ppoint.connect import distance, ends_of, follow, rect_of, set_ends, sites_of
from hms_office.publi.app import PubliCanvasWidget, page_lines

LEFT = Qt.MouseButton.LeftButton
SHIFT = Qt.KeyboardModifier.ShiftModifier
ALT = Qt.KeyboardModifier.AltModifier
NONE = Qt.KeyboardModifier.NoModifier


def _shape(name, x, y, w=100.0, h=60.0, **more):
    return {"id": name, "kind": "rect", "x_pt": x, "y_pt": y, "w_pt": w, "h_pt": h, "fill_color": "#336699", **more}


@pytest.fixture
def slide(qapp):
    canvas = SlideCanvasWidget()
    canvas.resize(1004, 584)  # one point of the slide is one pixel
    canvas.show()

    def use(*elements, selected=None):
        canvas.set_slide({"bg_color": "#FFFFFF", "elements": list(elements)}, 960.0, 540.0, {}, selected_id=selected)
        return canvas

    yield use
    canvas.close()


def _drag(canvas, start, end, keys=NONE, release=True):
    at = [canvas._on_screen(*p).toPoint() for p in (start, end)]
    QTest.mousePress(canvas, LEFT, keys, at[0])
    from PySide6.QtCore import QEvent
    from PySide6.QtGui import QMouseEvent
    from PySide6.QtWidgets import QApplication

    for point in ((at[0] + at[1]) / 2, at[1]):
        QApplication.sendEvent(canvas, QMouseEvent(QEvent.Type.MouseMove, QPointF(point), QPointF(canvas.mapToGlobal(point)), Qt.MouseButton.NoButton, LEFT, keys))
    if release:
        QTest.mouseRelease(canvas, LEFT, keys, at[1])


def test_a_moved_shape_is_caught_by_its_neighbour_and_alt_lets_go(slide):
    canvas = slide(_shape("a", 100, 100), _shape("b", 400, 300))
    _drag(canvas, (450, 330), (450, 133), release=False)
    assert canvas._smart_guides
    QTest.mouseRelease(canvas, LEFT, NONE, QPoint(0, 0))
    b = canvas._find_el("b")
    assert b["y_pt"] == 100 and b["x_pt"] == 400 and not canvas._smart_guides
    _drag(canvas, (450, 130), (450, 134), ALT)
    assert b["y_pt"] == 104


def test_shift_keeps_the_row_and_the_middle_of_the_slide_catches(slide):
    canvas = slide(_shape("a", 100, 100))
    _drag(canvas, (150, 130), (482, 160), SHIFT)
    a = canvas._find_el("a")
    assert (a["x_pt"], a["y_pt"]) == (430, 100)


def test_corners_of_a_picture_keep_its_proportions_and_a_side_does_not(slide):
    canvas = slide(_shape("p", 100, 100, 200, 100, kind="image"), selected="p")
    _drag(canvas, (300, 200), (437, 240), ALT)
    p = canvas._find_el("p")
    assert p["w_pt"] / p["h_pt"] == pytest.approx(2.0, abs=0.01) and p["w_pt"] > 300
    wide = p["w_pt"]
    _drag(canvas, (100 + wide, 100 + p["h_pt"] / 2), (100 + wide + 50, 100), ALT)
    assert p["w_pt"] == pytest.approx(wide + 50, abs=1.5) and p["h_pt"] < 170


def test_the_round_handle_turns_and_the_turned_shape_is_found_and_sized(slide):
    canvas = slide(_shape("a", 300, 200, 200, 40), selected="a")
    _drag(canvas, (400, 200 - 22), (500, 220))
    a = canvas._find_el("a")
    assert a["rotation_deg"] == pytest.approx(90.0, abs=1.5)
    assert canvas._element_at(QPointF(400, 300)) is a and canvas._element_at(QPointF(320, 220)) is None
    top = 220 - 100
    _drag(canvas, (400, 220 + 100), (400, 220 + 160), ALT)
    assert a["w_pt"] == pytest.approx(260, abs=1.5)
    assert a["y_pt"] + a["h_pt"] / 2 - a["w_pt"] / 2 == pytest.approx(top, abs=1.0)


def test_an_end_of_a_line_holds_on_to_a_shape_and_follows_it(slide):
    line = {"id": "l", "kind": "connector_elbow", "x_pt": 500, "y_pt": 100, "w_pt": 100, "h_pt": 80}
    canvas = slide(_shape("a", 100, 300), line, selected="l")
    _drag(canvas, (500, 100), (204, 334))
    assert line["start_conn_id"] == "a" and line["start_conn_idx"] == 3
    assert ends_of(line)[0] == pytest.approx((200, 330), abs=0.1)
    assert ends_of(line)[1] == pytest.approx((600, 180), abs=0.1)
    _drag(canvas, (150, 330), (190, 400), ALT)
    assert ends_of(line)[0] == pytest.approx((240, 400), abs=0.1)
    assert ends_of(line)[1] == pytest.approx((600, 180), abs=0.1)
    canvas._selected_id = "l"
    _drag(canvas, (240, 400), (330, 480), ALT)
    assert not line["start_conn_id"]


def test_lines_are_clicked_beside_them_and_ends_go_any_way():
    for kind in ("line", "connector_elbow", "connector_curved"):
        el = {"kind": kind, "rotation_deg": 0.0}
        for a, b in (((10, 10), (110, 10)), ((200, 90), (20, 30)), ((20, 90), (200, 30))):
            set_ends(el, a, b)
            assert ends_of(el) == (pytest.approx(a), pytest.approx(b))
            assert distance(((a[0] + b[0]) / 2, (a[1] + b[1]) / 2), el) < 1.0
    turned = {"kind": "connector_elbow", "rotation_deg": 90.0}
    set_ends(turned, (50, 50), (150, 250))
    assert ends_of(turned) == (pytest.approx((50, 50)), pytest.approx((150, 250)))


def test_lines_follow_a_shape_that_is_turned_and_sized():
    shape = _shape("a", 100, 100, 100, 100)
    line = {"kind": "line", "end_conn_id": "a"}
    set_ends(line, (0, 0), sites_of(shape)[3])
    before = (rect_of(shape), 0.0)
    shape["rotation_deg"] = 90.0
    follow([shape, line], shape, before)
    assert ends_of(line)[1] == pytest.approx((150, 200), abs=0.1)
    assert ends_of(line)[0] == pytest.approx((0, 0), abs=0.1)


def test_box_drag_steps_grid_and_middle():
    box = BoxDrag((0, 0, 100, 50), "turn", QPointF(50, -20))
    assert box.to(QPointF(100, -20), 0.0, SHIFT)[1] % 15 == 0
    move = BoxDrag((10, 10, 100, 50), "move", QPointF(0, 0))
    assert move.to(QPointF(7, 3), 2.0, grid=5.0)[0] == (15, 15, 100, 50)
    grow = BoxDrag((10, 10, 100, 50), "r", QPointF(0, 0))
    assert grow.to(QPointF(10, 0), 0.0, Qt.KeyboardModifier.ControlModifier)[0] == (0, 10, 120, 50)
    near = BoxDrag((10, 10, 100, 50), "move", QPointF(0, 0), page=Page((0, 0, 300, 200)))
    assert near.to(QPointF(-8, 0), 3.0)[0][0] == 0


def _publication(**more):
    frames = [{"id": "f", "kind": "rect", "x_mm": 60.0, "y_mm": 60.0, "w_mm": 40.0, "h_mm": 20.0, "fill_color": "#336699"}]
    return {"width_mm": 210.0, "height_mm": 297.0, "margin_mm": 12.0, "pages": [{"frames": frames}], **more}


def test_publication_frames_are_caught_by_margins_columns_and_guides(qapp):
    canvas = PubliCanvasWidget()
    canvas.resize(900, 1200)
    canvas.show()
    doc = _publication(columns=2, gutter_mm=6.0, guides_y_mm=[100.0])
    canvas.set_document(doc, 0)
    frame = doc["pages"][0]["frames"][0]
    assert page_lines(doc, 0).lines_x == [12.0, 198.0, 102.0, 108.0]
    _drag(canvas, (80, 70), (80 - 47.5, 70 + 30.6))
    assert (frame["x_mm"], frame["y_mm"]) == (12.0, 90.0)
    _drag(canvas, (52, 100), (101.4, 100))
    assert frame["x_mm"] == 12.0 and frame["w_mm"] == pytest.approx(90.0)
    canvas.close()


def test_mirrored_pages_have_their_own_margins():
    doc = _publication(facing_pages=True, inside_margin_mm=20.0, outside_margin_mm=10.0)
    assert page_lines(doc, 0).lines_x == [20.0, 200.0] and page_lines(doc, 1).lines_x == [10.0, 190.0]


def test_a_note_is_caught_by_another_note(qapp):
    page = _InkOverlayCanvas()
    page.set_page({"blocks": [{"id": "a", "x": 100, "y": 100, "w": 300}, {"id": "b", "x": 450, "y": 400, "w": 300}]}, {})
    page.show()
    first, second = page.findChildren(_NoteContainerBox)
    QTest.mousePress(second, LEFT, NONE, QPoint(5, 5))
    QTest.mouseMove(second, QPoint(5 - 347, 5))
    qapp.processEvents()
    assert second.x() == first.x()
    QTest.mouseRelease(second, LEFT, NONE, QPoint(5, 5))
    assert not page.smart_guides
    page.close()


def _picture() -> str:
    image = QImage(40, 40, QImage.Format.Format_RGB32)
    image.fill(QColor("#C00000"))
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return base64.b64encode(bytes(data)).decode()


def _painted(**effects) -> QImage:
    page = QImage(300, 300, QImage.Format.Format_RGB32)
    p = QPainter(page)
    el = {"id": "p", "kind": "image", "image_name": "p.png", "x_pt": 100, "y_pt": 100, "w_pt": 100, "h_pt": 100, **effects}
    paint_slide(p, QRectF(0, 0, 300, 300), {"bg_color": "#FFFFFF", "elements": [el]}, 300, 300, {"p.png": _picture()})
    p.end()
    return page


def test_pictures_show_their_effects(qapp):
    white = QColor("#FFFFFF")
    plain = _painted()
    assert plain.pixelColor(150, 210) == white and plain.pixelColor(150, 150) == QColor("#C00000")
    assert _painted(shadow=True).pixelColor(150, 203) != white
    glow = _painted(glow_color="#0000FF", glow_radius_pt=12.0)
    assert glow.pixelColor(150, 95).blue() > glow.pixelColor(150, 95).red()
    mirror = _painted(reflection=True).pixelColor(150, 206)
    assert mirror.red() > mirror.green() + 40
    soft = _painted(soft_edge_pt=12.0)
    assert soft.pixelColor(150, 101).green() > 200 and soft.pixelColor(150, 150) == QColor("#C00000")


def test_most_of_a_picture_can_be_cut_off(qapp):
    assert _painted(crop_left=0.7).pixelColor(150, 150) == QColor("#C00000")


def test_picture_colours_change_as_asked(qapp):
    from hms_office.common.picture_look import cut, with_look

    image = QImage(6, 2, QImage.Format.Format_RGB32)
    for x, name in enumerate(("#FFFFFF", "#000000", "#C00000", "#00C000", "#0000C0", "#808080")):
        for y in (0, 1):
            image.setPixelColor(x, y, QColor(name))

    def after(x, **look):
        return with_look(image, look).pixelColor(x, 0)

    assert with_look(image, {}) is image
    assert after(0, img_transparent_color="#FFFFFF").alpha() == 0 and after(5, img_transparent_color="#FFFFFF").alpha() == 255
    assert after(2, img_clr_repl_from="#C00000", img_clr_repl_to="#112233") == QColor("#112233")
    assert after(3, img_clr_repl_from="#C00000", img_clr_repl_to="#112233") == QColor("#00C000")
    gray = after(3, img_grayscale=True)
    assert gray.red() == gray.green() == gray.blue() and 90 < gray.red() < 130
    assert after(0, img_duotone_dark="#102030", img_duotone_light="#F0E0D0") == QColor("#F0E0D0")
    assert after(1, img_duotone_dark="#102030", img_duotone_light="#F0E0D0") == QColor("#102030")
    assert after(5, img_bilevel_thresh=60) == QColor("#000000") and after(5, img_bilevel_thresh=40) == QColor("#FFFFFF")
    assert after(5, img_brightness_pct=20).red() == 179 and after(5, img_alpha_pct=50).alpha() == 128
    assert cut(image, {"crop_left": 0.5}).pixelColor(0, 0) == QColor("#00C000")


def _page_with(**look) -> QImage:
    from hms_office.publi.app import paint_publication_page

    frame = {"id": "p", "kind": "image", "image_name": "p.png", "x_mm": 30.0, "y_mm": 30.0, "w_mm": 40.0, "h_mm": 40.0, "look": look}
    doc = {"width_mm": 100.0, "height_mm": 100.0, "crop_marks": False, "media": {"p.png": _picture()}, "pages": [{"frames": [frame]}]}
    page = QImage(500, 500, QImage.Format.Format_RGB32)
    p = QPainter(page)
    paint_publication_page(p, QRectF(0, 0, 500, 500), doc, 0, show_guides=False)
    p.end()
    return page


def test_publications_show_and_keep_picture_effects(qapp, tmp_path):
    import json

    import hms_office_core

    assert _page_with().pixelColor(250, 355) == QColor("#FFFFFF")
    glow = _page_with(glow_color="#0000FF", glow_radius_pt=12.0).pixelColor(250, 355)
    assert glow.blue() > glow.red()
    mirror = _page_with(reflection=True).pixelColor(250, 356)
    assert mirror.red() > mirror.green() + 40
    assert _page_with(soft_edge_pt=12.0).pixelColor(250, 152).green() > 180
    toned = _page_with(img_grayscale=True).pixelColor(250, 250)
    assert toned.red() == toned.green()

    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow()
    frame = {"id": "p", "kind": "image", "x_mm": 30.0, "y_mm": 30.0, "w_mm": 40.0, "h_mm": 40.0}
    win._cur_page()["frames"].append(frame)
    win._selected_frame = frame
    win._put_look(glow_color="#0000FF", glow_radius_pt=9.0, shadow=True, img_grayscale=False)
    assert frame["shadow"] is True and frame["look"] == {"glow_color": "#0000FF", "glow_radius_pt": 9.0}
    hms_office_core.publi_write_hpub_json(json.dumps(win._pub_doc), str(tmp_path / "a.hpub"))
    kept = json.loads(hms_office_core.publi_read_hpub_json(str(tmp_path / "a.hpub")))
    assert next(f for f in kept["pages"][0]["frames"] if f["id"] == "p")["look"] == frame["look"]
    win._no_look()
    assert frame["look"] == {} and frame["shadow"] is False
    win.set_dirty(False)
    win.close()
