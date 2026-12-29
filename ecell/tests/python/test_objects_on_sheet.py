"""Objects on a sheet: dragging with guides, turning, connectors, cropping, copying and saving."""

from __future__ import annotations

import math

import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QImage, QMouseEvent
from PySide6.QtCore import QBuffer, QEvent, QIODevice

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui import connectors, dml_edit
from hms_excel.ui.dml_shape import paint_drawing
from hms_excel.ui.grid_canvas import GridCanvas


@pytest.fixture
def canvas(qapp):
    bridge = WorkbookBridge()
    c = GridCanvas(bridge)
    c.resize(1200, 800)
    yield c
    c.deleteLater()


def _png(color: str = "#336699", w: int = 40, h: int = 20) -> bytes:
    image = QImage(w, h, QImage.Format.Format_RGB32)
    image.fill(QColor(color))
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return bytes(buffer.data())


def _send(canvas, kind, pos, modifiers=Qt.KeyboardModifier.NoModifier):
    button = Qt.MouseButton.LeftButton
    held = Qt.MouseButton.NoButton if kind == QEvent.Type.MouseButtonRelease else button
    event = QMouseEvent(kind, pos, canvas.mapToGlobal(pos), button if kind != QEvent.Type.MouseMove else Qt.MouseButton.NoButton, held, modifiers)
    {
        QEvent.Type.MouseButtonPress: canvas.mousePressEvent,
        QEvent.Type.MouseMove: canvas.mouseMoveEvent,
        QEvent.Type.MouseButtonRelease: canvas.mouseReleaseEvent,
    }[kind](event)


def _drag(canvas, start: QPointF, dx: float, dy: float, modifiers=Qt.KeyboardModifier.NoModifier, drop=True):
    _send(canvas, QEvent.Type.MouseButtonPress, start)
    _send(canvas, QEvent.Type.MouseMove, start + QPointF(dx / 2, dy / 2), modifiers)
    _send(canvas, QEvent.Type.MouseMove, start + QPointF(dx, dy), modifiers)
    if drop:
        _send(canvas, QEvent.Type.MouseButtonRelease, start + QPointF(dx, dy), modifiers)


def _now(canvas, did):
    return next(d for d in canvas._bridge.list_drawings() if d["id"] == did)


def _grab(canvas, did, handle):
    canvas.select_drawing(did)
    return canvas.selected_drawing_handles()[handle].center()


def test_moving_catches_the_edge_of_another_object(canvas):
    b = canvas._bridge
    b.add_shape(preset="rect", text="A", x=100, y=100, width=120, height=60)
    did = b.add_shape(preset="rect", text="B", x=300, y=300, width=80, height=40)["id"]
    at = canvas.drawing_screen_rect(did).center()
    _drag(canvas, at, -197, 33, drop=False)
    assert canvas.object_drag.guides and not canvas.grab().isNull()
    _send(canvas, QEvent.Type.MouseButtonRelease, at + QPointF(-197, 33))
    assert _now(canvas, did)["rect"][:2] == pytest.approx((100, 333), abs=0.6)
    assert not canvas.object_drag.active
    b.undo()
    assert _now(canvas, did)["rect"][:2] == pytest.approx((300, 300), abs=0.6)


def test_alt_catches_cells_and_shift_keeps_the_row(canvas):
    b = canvas._bridge
    did = b.add_shape(preset="rect", text="B", x=300, y=300, width=80, height=40)["id"]
    at = canvas.drawing_screen_rect(did).center()
    _drag(canvas, at, 27, 5, Qt.KeyboardModifier.AltModifier)
    x, y = _now(canvas, did)["rect"][:2]
    assert x == pytest.approx(320) and y == pytest.approx(300)
    at = canvas.drawing_screen_rect(did).center()
    _drag(canvas, at, 50, 21, Qt.KeyboardModifier.ShiftModifier)
    assert _now(canvas, did)["rect"][:2] == pytest.approx((370, 300), abs=0.6)


def test_ctrl_drags_a_copy(canvas):
    b = canvas._bridge
    did = b.add_shape(preset="rect", text="B", x=300, y=300, width=80, height=40)["id"]
    _drag(canvas, canvas.drawing_screen_rect(did).center(), 0, 100, Qt.KeyboardModifier.ControlModifier)
    rects = sorted(tuple(round(v) for v in d["rect"][:2]) for d in b.list_drawings())
    assert rects == [(300, 300), (300, 400)]


def test_a_picture_keeps_its_shape_at_the_corner_and_can_be_cropped(canvas):
    b = canvas._bridge
    did = b.add_picture(_png(), x=200, y=200, width=200, height=100)["id"]
    _drag(canvas, _grab(canvas, did, "se"), 100, 0)
    w, h = _now(canvas, did)["rect"][2:]
    assert w > 210 and w / h == pytest.approx(2.0, abs=0.03)
    before = _now(canvas, did)["rect"]
    canvas.object_drag.crop_id = did
    _drag(canvas, _grab(canvas, did, "e"), -before[2] / 4, 0)
    drw = _now(canvas, did)
    assert dml_edit.crop_of(drw["source"]) == pytest.approx((0, 0, 0.25, 0), abs=0.01)
    assert drw["rect"][2] == pytest.approx(before[2] * 0.75, abs=1.5)


def test_turning_swaps_the_sides_of_the_anchor(canvas):
    b = canvas._bridge
    did = b.add_shape(preset="rect", text="B", x=300, y=300, width=80, height=40)["id"]
    grip = _grab(canvas, did, "turn")
    center = canvas.drawing_screen_rect(did).center()
    arm = center.y() - grip.y()
    _drag(canvas, grip, arm, arm)
    drw = _now(canvas, did)
    assert drw["rotation_deg"] == pytest.approx(90.0)
    assert drw["rect"] == pytest.approx((320, 280, 40, 80), abs=0.6)
    # The handle at the right of the upright box is now at the bottom.
    handles = canvas.object_drag.handles(drw, canvas.drawing_screen_rect(did))
    assert handles["e"].center().y() > handles["w"].center().y()
    _drag(canvas, _grab(canvas, did, "e"), 0, 20)
    assert _now(canvas, did)["rect"] == pytest.approx((320, 280, 40, 100), abs=0.6)


def test_a_line_holds_on_to_shapes_and_follows_them(canvas):
    b = canvas._bridge
    box = b.add_shape(preset="rect", text="A", x=400, y=100, width=100, height=60)["id"]
    line = b.add_shape(preset="line", text="", x=100, y=100, width=200, height=100)["id"]
    assert set(canvas.object_drag.handles(_now(canvas, line), canvas.drawing_screen_rect(line))) == {"start", "end"}
    _drag(canvas, _grab(canvas, line, "end"), 97, -67)
    drw = _now(canvas, line)
    assert f'<a:endCxn id="{box}" idx="1"' in drw["source"]
    assert connectors.ends_of(drw)[1] == pytest.approx((400, 130), abs=0.6)
    _drag(canvas, canvas.drawing_screen_rect(box).center(), 60, 211)
    x, y, _w, h = _now(canvas, box)["rect"]
    assert connectors.ends_of(_now(canvas, line))[1] == pytest.approx((x, y + h / 2), abs=1.0)
    b.undo()
    assert connectors.ends_of(_now(canvas, line))[1] == pytest.approx((400, 130), abs=0.6)
    # Taking the end away lets go of the shape.
    _drag(canvas, _grab(canvas, line, "end"), -20, 250)
    assert "endCxn" not in _now(canvas, line)["source"]


def test_a_level_line_is_drawn_level(canvas):
    b = canvas._bridge
    did = b.add_shape(preset="line", text="", x=100, y=205, width=200, height=0, style={"stroke_rgb": 0, "stroke_width_pt": 1.0})["id"]
    canvas.select_drawing(None)
    rect = canvas.drawing_screen_rect(did)
    assert rect.height() == 0
    image = canvas.grab().toImage()

    def dark(x):
        return [y for y in range(int(rect.y()) - 6, int(rect.y()) + 7) if image.pixelColor(int(x), y).lightness() < 100]

    assert dark(rect.left() + 10) == dark(rect.right() - 10) != []


def test_effects_and_changes_of_the_look_are_saved(tmp_path, canvas):
    b = canvas._bridge
    did = b.add_picture(_png(), x=20, y=20, width=200, height=100)["id"]

    def change(root):
        dml_edit.set_crop(root, 0.1, 0.0, 0.2, 0.0)
        dml_edit.set_picture_color(root, light=(0.2, -0.1), recolor="gray", opacity=0.5)
        dml_edit.set_effect(root, "outerShdw", {"blurRad": 50800, "dist": 38100, "dir": 2700000}, 0, 0.4)
        dml_edit.set_effect(root, "softEdge", {"rad": 63500})
        dml_edit.set_line(root, rgb=0xFF0000, width_pt=2.0, dash="dash")

    b.update_drawing(did, source_xml=dml_edit.edit(dml_edit.xml_of(_now(canvas, did)), change))
    path = tmp_path / "x.xlsx"
    b.save_file(str(path))
    again = WorkbookBridge()
    again.open_file(str(path))
    drw = again.list_drawings()[0]
    xml = drw["source"]
    order = [xml.index(tag) for tag in ("<a:prstGeom", "<a:ln", "<a:effectLst", "<a:outerShdw", "<a:softEdge")]
    assert order == sorted(order)
    for part in ("<a:srcRect", "<a:grayscl", "<a:lum", 'amt="50000"', 'prst="rect"', 'val="dash"'):
        assert part in xml
    image = QImage(260, 160, QImage.Format.Format_ARGB32)
    image.fill(Qt.GlobalColor.white)
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QPainter

    painter = QPainter(image)
    raw = again.get_media_bytes(int(drw["media_id"]))
    assert paint_drawing(painter, drw, QRectF(20, 20, 200, 100), pt=96 / 72, image=lambda _i: QImage.fromData(raw))
    painter.end()
    seen = image.pixelColor(120, 70)
    assert seen.red() == seen.green() == seen.blue() and 100 < seen.red() < 250


def test_text_and_fill_changes_keep_what_the_file_says(tmp_path, canvas):
    b = canvas._bridge
    did = b.add_shape(preset="rect", text="A", x=20, y=20, width=200, height=100)["id"]
    xml = dml_edit.edit(dml_edit.xml_of(_now(canvas, did)), lambda r: dml_edit.set_effect(r, "glow", {"rad": 63500}, 0x00FF00))
    b.update_drawing(did, source_xml=xml)
    b.update_drawing(did, text="Một\nHai", style={"fill_rgb": 0x123456})
    drw = _now(canvas, did)
    assert drw["text"] == "Một\nHai" and "<a:glow" in drw["source"] and "123456" in drw["source"]
    assert "<a:t>Hai</a:t>" in drw["source"]


def test_copied_sheets_keep_the_look_of_objects(canvas):
    b = canvas._bridge
    did = b.add_shape(preset="rect", text="A", x=20, y=20, width=200, height=100)["id"]
    b.update_drawing(did, source_xml=dml_edit.edit(dml_edit.xml_of(_now(canvas, did)), lambda r: dml_edit.set_preset(r, "cloud")))
    b.duplicate_sheet(b.sheet_names()[0])
    copies = b.list_drawings(b.sheet_names()[1])
    assert len(copies) == 1 and 'prst="cloud"' in copies[0]["source"]


def test_connection_points_turn_with_the_shape(canvas):
    b = canvas._bridge
    did = b.add_shape(preset="rect", text="", x=100, y=100, width=100, height=50, rotation_deg=30.0)["id"]
    top = connectors.sites_of(_now(canvas, did))[0]
    assert top == pytest.approx((150 + 25 * math.sin(math.radians(30)), 125 - 25 * math.cos(math.radians(30))), abs=0.6)


def _key(canvas, key, modifiers=Qt.KeyboardModifier.NoModifier):
    from PySide6.QtGui import QKeyEvent

    canvas.keyPressEvent(QKeyEvent(QEvent.Type.KeyPress, key, modifiers))


def test_drawing_a_shape_and_a_connector_with_the_mouse(canvas):
    b = canvas._bridge
    origin = canvas.drawing_screen_rect(b.add_shape(preset="rect", text="", x=0, y=0, width=10, height=10)["id"]).topLeft()
    ids = []
    for x in (100, 400):
        canvas.draw_shape("flowChartDecision")
        _drag(canvas, origin + QPointF(x, 100), 120, 80)
        ids.append(canvas.selected_drawing_id())
    drw = _now(canvas, ids[1])
    assert drw["rect"] == pytest.approx((400, 100, 120, 80), abs=0.6)
    assert 'prst="flowChartDecision"' in drw["source"] and drw["style"]["fill_rgb"] is not None
    canvas.draw_shape("bentConnector3>")
    _drag(canvas, origin + QPointF(217, 142), 186, -3)
    line = canvas.selected_drawing()
    assert [n.get("id") for _k, n in connectors._glue(connectors.parse_xml(line["source"]))] == [str(i) for i in ids]
    assert connectors.ends_of(line) == (pytest.approx((220, 140), abs=0.6), pytest.approx((400, 140), abs=0.6))
    # From the top of one shape a bent line leaves upwards.
    canvas.draw_shape("bentConnector3")
    _drag(canvas, origin + QPointF(160, 102), 300, 200)
    assert canvas.selected_drawing()["rotation_deg"] == 90.0
    count = len(b.list_drawings())
    b.undo()
    assert len(b.list_drawings()) == count - 1
    canvas.draw_shape("star5")
    _key(canvas, Qt.Key.Key_Escape)
    assert canvas.object_drag.pending is None


def test_keys_move_size_turn_and_copy_objects(canvas):
    b = canvas._bridge
    did = b.insert_shape("star5", x=100, y=100, width=100, height=60)["id"]
    canvas.select_drawing(did)
    _key(canvas, Qt.Key.Key_Right)
    _key(canvas, Qt.Key.Key_Down, Qt.KeyboardModifier.ControlModifier)
    assert _now(canvas, did)["rect"][:2] == pytest.approx((105, 101), abs=0.6)
    _key(canvas, Qt.Key.Key_Right, Qt.KeyboardModifier.ShiftModifier)
    assert _now(canvas, did)["rect"][2] == pytest.approx(110, abs=0.6)
    _key(canvas, Qt.Key.Key_Left, Qt.KeyboardModifier.AltModifier)
    assert _now(canvas, did)["rotation_deg"] == pytest.approx(345.0)
    _key(canvas, Qt.Key.Key_D, Qt.KeyboardModifier.ControlModifier)
    assert len(b.list_drawings()) == 2 and canvas.selected_drawing_id() != did


def test_objects_go_through_the_clipboard(canvas):
    b = canvas._bridge
    did = b.add_picture(_png(), x=20, y=20, width=200, height=100)["id"]
    b.update_drawing(did, source_xml=dml_edit.edit(dml_edit.xml_of(_now(canvas, did)), lambda r: dml_edit.set_crop(r, 0.2, 0, 0, 0)))
    canvas.select_drawing(did)
    canvas.copy_selection(cut=True)
    assert b.list_drawings() == []
    b.set_selection((5, 2), [(5, 2, 5, 2)])
    assert canvas.paste_from_clipboard()
    drw = canvas.selected_drawing()
    assert drw["rect"] == pytest.approx((128, 100, 200, 100), abs=0.6)
    assert dml_edit.crop_of(drw["source"])[0] == pytest.approx(0.2)
    # Into another workbook.
    other = GridCanvas(WorkbookBridge())
    assert other.paste_from_clipboard()
    assert dml_edit.crop_of(other.selected_drawing()["source"])[0] == pytest.approx(0.2)
    # A picture of another program.
    from PySide6.QtWidgets import QApplication

    image = QImage(30, 40, QImage.Format.Format_RGB32)
    image.fill(QColor("red"))
    QApplication.clipboard().setImage(image)
    canvas.select_drawing(None)
    assert canvas.paste_from_clipboard()
    assert canvas.selected_drawing()["rect"][2:] == pytest.approx((30, 40), abs=0.6)
    other.deleteLater()


def test_format_tab_works_on_the_selected_object(qapp):
    from hms_excel.app import ExcelMainWindow
    from hms_excel.ui.object_format import COMMANDS, _SHADOWS

    win = ExcelMainWindow()
    try:
        b, canvas, fmt = win.bridge, win.grid_canvas, win.object_format
        assert not win.ribbon.is_contextual_tab_visible("TabObjectFormat")
        assert set(COMMANDS) <= set(win._command_handlers)
        pic = b.add_picture(_png(), x=100, y=100, width=200, height=100)["id"]
        canvas.select_drawing(pic)
        assert win.ribbon.is_contextual_tab_visible("TabObjectFormat")
        assert win.ribbon.command_button("object.crop").isEnabled()
        for cid in ("object.effects", "object.corrections", "object.recolor", "object.transparency", "object.outline", "object.snap"):
            menu = win.ribbon.command_button(cid).menu()
            menu.aboutToShow.emit()
            assert menu.actions(), cid
        fmt.effect(_SHADOWS[0][1], _SHADOWS[0][2], 0, 0.4)
        fmt.picture(light=(0.2, 0.0))
        fmt.outline(rgb=0xFF0000, width_pt=3.0)
        fmt.change_shape("ellipse")
        xml = _now(canvas, pic)["source"]
        assert all(part in xml for part in ("outerShdw", "<a:lum", "FF0000", 'w="38100"', 'prst="ellipse"'))
        win.execute_command("object.crop")
        assert canvas.object_drag.crop_id == pic
        b.update_drawing(pic, source_xml=dml_edit.edit(xml, lambda r: dml_edit.set_crop(r, 0.5, 0, 0, 0)), x=200, y=100, width=100, height=100)
        win.execute_command("object.reset")
        drw = _now(canvas, pic)
        assert drw["rect"] == pytest.approx((100, 100, 200, 100), abs=0.6)
        assert not any(part in drw["source"] for part in ("outerShdw", "<a:lum", "FF0000", "srcRect"))
        dlg = win.open_shape_edit_dialog(pic)
        dlg.width_spin.setValue(dlg.width_spin.value() * 2)
        dlg.accept()
        assert _now(canvas, pic)["rect"][2:] == pytest.approx((400, 200), abs=1.0)
        shape = b.insert_shape("cloud", text="Mây", x=20, y=300, width=100, height=60)["id"]
        canvas.select_drawing(shape)
        assert not win.ribbon.command_button("object.crop").isEnabled()
        dlg = win.open_shape_edit_dialog(shape)
        dlg.text_edit.setPlainText("Mây trắng")
        dlg.accept()
        drw = _now(canvas, shape)
        assert drw["text"] == "Mây trắng" and 'prst="cloud"' in drw["source"]
        canvas.select_drawing(None)
        assert not win.ribbon.is_contextual_tab_visible("TabObjectFormat")
    finally:
        b.mark_clean() if hasattr(b, "mark_clean") else None
        win.deleteLater()


def test_ink_and_macro_shapes_reach_the_paper(qapp):
    from hms_excel.automation.objects import Shapes
    from hms_excel.ui.print_engine import render_print_page_image

    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "a")
    bridge.add_ink_stroke([(20.0, 420.0), (140.0, 460.0), (240.0, 430.0)], color_rgb=0xD32F2F, width_px=4.0)
    last_row = bridge.compute_print_pages(sheet="Sheet1")["pages"][-1]["row_range"][1]
    assert last_row >= 21
    Shapes(bridge, "Sheet1").AddShape(9, 180.0, 100.0, 80.0, 60.0, Name="Dot")
    made = bridge.list_drawings("Sheet1")[0]
    assert made["preset"] == "ellipse" and made["name"] == "Dot"
    page = render_print_page_image(bridge, "Sheet1", 0, width_px=800)
    colours = {page.pixelColor(x, y).name() for x in range(0, 800, 3) for y in range(0, 700, 3)}
    assert "#4472c4" in colours and "#d32f2f" in colours


def test_black_and_white_print_has_no_coloured_picture(qapp):
    from PySide6.QtCore import QBuffer, QIODevice
    from PySide6.QtGui import QColor, QImage

    from hms_excel.ui.print_engine import render_print_page_image

    image = QImage(40, 40, QImage.Format.Format_ARGB32)
    image.fill(QColor(220, 40, 40, 200))
    held = QBuffer()
    held.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(held, "PNG")
    bridge = WorkbookBridge()
    bridge.add_picture(bytes(held.data()), extension="png", x=60.0, y=60.0, width=90.0, height=90.0)
    bridge.set_page_setup({"black_and_white": True})
    page = render_print_page_image(bridge, "Sheet1", 0, width_px=800)
    seen = {(c.red(), c.green(), c.blue()) for x in range(0, 500, 4) for y in range(0, 500, 4) for c in [page.pixelColor(x, y)]}
    assert all(r == g == b for r, g, b in seen) and any(60 < r < 200 for r, _g, _b in seen)
