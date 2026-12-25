"""What people do every day with a presentation: nothing they made or got from others may be lost."""

from __future__ import annotations

import base64
import json
from pathlib import Path
import re
import zipfile
from xml.etree import ElementTree

import fitz
import hms_office_core
from PySide6.QtCore import QBuffer, QEvent, QIODevice, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QImage, QKeyEvent, QMouseEvent, QPainter
from PySide6.QtWidgets import QApplication, QDialog, QMessageBox, QPushButton, QTableWidget
import pytest

from hms_office.ppoint import canvas as canvas_module
from hms_office.ppoint.app import PPointMainWindow, _new_slide
from hms_office.ppoint.canvas import SlideShowWindow, number_text, paint_slide, read_number


@pytest.fixture
def win(qtbot):
    window = PPointMainWindow()
    qtbot.addWidget(window)
    yield window
    window.set_dirty(False)


def picture(color: str, w: int = 40, h: int = 20) -> bytes:
    img = QImage(w, h, QImage.Format.Format_RGB32)
    img.fill(QColor(color))
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return bytes(buf.data())


def box(text: str = "Doanh số", **more) -> dict:
    return {"id": "b1", "kind": "textbox", "x_pt": 100.0, "y_pt": 100.0, "w_pt": 300.0, "h_pt": 60.0, "text": text, **more}


def deck(*slides: list[dict]) -> dict:
    return {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "slides": [{"elements": els} for els in slides], "media": {}}


def write(data: dict, path: Path) -> Path:
    hms_office_core.ppt_write_pptx_json(json.dumps(data), str(path), False)
    return path


def read(path: Path) -> dict:
    return json.loads(hms_office_core.ppt_read_pptx_json(str(path)))


def parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as zf:
        return {n: zf.read(n) for n in zf.namelist()}


def change(path: Path, edits: dict[str, object]) -> None:
    """Replace parts of a file; an edit is the new content or a function of the old text."""
    old = parts(path)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in old.items():
            if name in edits:
                edit = edits[name]
                data = edit(data.decode("utf-8")).encode("utf-8") if callable(edit) else edit
            zf.writestr(name, data)


CHART = {
    "chart_type": "bar",
    "title": "Doanh số",
    "categories": ["Q1", "Q2", "Q3"],
    "series": [{"name": "Kế hoạch", "values": [1, 2, 3]}, {"name": "Thực tế", "values": [4, 5, 6]}],
}


@pytest.fixture
def foreign(tmp_path: Path) -> Path:
    """A file with a table and a chart that have more than the editor knows, as PowerPoint makes them."""
    table = {"id": "t", "kind": "table", "x_pt": 50, "y_pt": 50, "w_pt": 400, "h_pt": 120, "table_rows": [["Mục", "Số"], ["Lương", "10"], ["Thuê", "20"]]}
    chart = {"id": "c", "kind": "chart", "x_pt": 480, "y_pt": 50, "w_pt": 400, "h_pt": 300, "chart": CHART}
    path = write(deck([table, chart]), tmp_path / "goc.pptx")

    def slide(xml: str) -> str:
        cells = iter(["FF0000", "00FF00", "0000FF", "FFFF00", "00FFFF", "FF00FF"])
        xml = re.sub(r"<a:tcPr[^>]*>.*?</a:tcPr>", lambda _m: f'<a:tcPr marL="12345"><a:solidFill><a:srgbClr val="{next(cells)}"/></a:solidFill></a:tcPr>', xml)
        two = '<a:r><a:rPr lang="vi-VN" sz="2400" b="1"/><a:t>Lương</a:t></a:r><a:r><a:rPr lang="vi-VN" sz="1000" i="1"/><a:t> (tr)</a:t></a:r>'
        return re.sub(r"<a:r><a:rPr[^>]*>(?:(?!</a:r>).)*<a:t>Lương</a:t></a:r>", two, xml)

    names = parts(path)
    book = next(n for n in names if n.endswith(".xlsx"))
    inner = tmp_path / "book.xlsx"
    inner.write_bytes(names[book])
    with zipfile.ZipFile(inner, "a") as zf:
        zf.writestr("custom/ghi_chu.xml", "<a/>")
    change(
        path,
        {
            "ppt/slides/slide1.xml": slide,
            "ppt/charts/chart1.xml": lambda x: x.replace("<c:chartSpace ", '<c:chartSpace xmlns:hms="urn:x" hms:keep="1" ', 1),
            book: inner.read_bytes(),
        },
    )
    return path


def chart_parts(path: Path) -> tuple[str, bytes]:
    all_parts = parts(path)
    chart = next(d.decode("utf-8") for d in all_parts.values() if b"<c:chartSpace" in d)
    return chart, next(d for n, d in all_parts.items() if n.endswith(".xlsx"))


def cells(path: Path) -> list[list[tuple[str, str]]]:
    """Text and fill of each cell."""
    root = ElementTree.fromstring(parts(path)["ppt/slides/slide1.xml"])
    a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    return [
        [("".join(t.text or "" for t in tc.iter(f"{a}t")), tc.find(f"{a}tcPr").find(f".//{a}srgbClr").get("val")) for tc in row.iter(f"{a}tc")]
        for row in root.iter(f"{a}tr")
    ]


# ── Files ──


def test_control_characters_do_not_break_the_file(tmp_path: Path) -> None:
    data = deck([box("Dòng 1\x0bDòng 2\x01\ufffe", alt_text="a\x0cb")])
    data["slides"][0]["notes"] = "Một\x0bHai"
    path = write(data, tmp_path / "a.pptx")
    for name, content in parts(path).items():
        if name.endswith((".xml", ".rels")):
            ElementTree.fromstring(content)
    back = read(path)["slides"][0]
    assert back["elements"][0]["text"] == "Dòng 1\nDòng 2"
    assert back["notes"] == "Một\nHai"

    # Also in text that is put into the content of the file
    data = read(path)
    data["slides"][0]["elements"][0]["text"] = "Khác\x0bnữa\x02"
    write(data, path)
    assert read(path)["slides"][0]["elements"][0]["text"] == "Khác\nnữa"


def test_other_office_files_are_not_opened_as_an_empty_presentation(win, tmp_path: Path) -> None:
    path = tmp_path / "la_word.pptx"
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", "<w/>")
    before = win._deck
    with pytest.raises(ValueError):
        win.on_load_file(path)
    assert win._deck is before


def test_untouched_table_and_chart_are_written_as_they_were(foreign: Path, tmp_path: Path) -> None:
    chart, book = chart_parts(foreign)
    data = read(foreign)
    data["slides"][0]["elements"].append(box())
    out = write(data, tmp_path / "ra.pptx")
    assert chart_parts(out) == (chart, book)
    assert cells(out) == cells(foreign)
    xml = parts(out)["ppt/slides/slide1.xml"].decode("utf-8")
    assert 'sz="2400"' in xml and 'marL="12345"' in xml
    # And again after the file was opened once more
    again = write(read(out), tmp_path / "ra2.pptx")
    assert chart_parts(again) == (chart, book)
    assert [e["kind"] for e in read(again)["slides"][0]["elements"]] == ["table", "chart", "textbox"]


def test_a_changed_number_goes_into_the_chart_and_its_workbook(foreign: Path, tmp_path: Path) -> None:
    data = read(foreign)
    chart = data["slides"][0]["elements"][1]["chart"]
    chart["series"][1]["values"][0] = 44.5
    chart["series"][0]["name"] = "Dự kiến"
    chart["title"] = "Tiêu đề mới"
    out = write(data, tmp_path / "ra.pptx")
    xml, book = chart_parts(out)
    assert 'hms:keep="1"' in xml
    (tmp_path / "b.xlsx").write_bytes(book)
    with zipfile.ZipFile(tmp_path / "b.xlsx") as zf:
        assert "custom/ghi_chu.xml" in zf.namelist()
        sheet = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert "44.5" in sheet and "Dự kiến" in sheet and "Kế hoạch" not in sheet
    back = read(out)["slides"][0]["elements"][1]["chart"]
    assert back["title"] == "Tiêu đề mới"
    assert [s["name"] for s in back["series"]] == ["Dự kiến", "Thực tế"]
    assert back["series"][1]["values"] == [44.5, 5, 6]


def test_added_series_and_categories_keep_the_chart(foreign: Path, tmp_path: Path) -> None:
    data = read(foreign)
    chart = data["slides"][0]["elements"][1]["chart"]
    chart["categories"].append("Q4")
    for ser in chart["series"]:
        ser["values"].append(7)
    chart["series"].append({"name": "Năm trước", "values": [1, 1, 1, 1]})
    out = write(data, tmp_path / "ra.pptx")
    xml, book = chart_parts(out)
    assert 'hms:keep="1"' in xml
    assert "Sheet1!$D$2:$D$5" in xml
    ids = re.findall(r"<c:ser><c:idx val=\"(\d+)\"", xml)
    assert len(ids) == len(set(ids)) == 3
    back = read(out)["slides"][0]["elements"][1]["chart"]
    assert back["categories"] == ["Q1", "Q2", "Q3", "Q4"]
    assert [s["values"] for s in back["series"]] == [[1, 2, 3, 7], [4, 5, 6, 7], [1, 1, 1, 1]]
    (tmp_path / "b.xlsx").write_bytes(book)
    with zipfile.ZipFile(tmp_path / "b.xlsx") as zf:
        assert "Năm trước" in zf.read("xl/worksheets/sheet1.xml").decode("utf-8")


def test_only_the_changed_cell_of_a_table_changes(foreign: Path, tmp_path: Path) -> None:
    data = read(foreign)
    data["slides"][0]["elements"][0]["table_rows"][2][1] = "25"
    out = write(data, tmp_path / "ra.pptx")
    want = cells(foreign)
    want[2][1] = ("25", want[2][1][1])
    assert cells(out) == want
    assert 'i="1"' in parts(out)["ppt/slides/slide1.xml"].decode("utf-8")


def run_dialog(monkeypatch, act) -> None:
    """Let ``act`` use the next dialog instead of a person."""

    def execute(dlg: QDialog) -> int:
        act(dlg)
        return dlg.result()

    monkeypatch.setattr(QDialog, "exec", execute)


def click(dlg: QDialog, text: str) -> None:
    next(b for b in dlg.findChildren(QPushButton) if text in b.text()).click()


def ok(dlg: QDialog) -> None:
    dlg.findChild(canvas_module.QDialogButtonBox).accepted.emit()


def test_formats_move_with_the_rows_and_columns_of_a_table(win, foreign: Path, tmp_path: Path, monkeypatch) -> None:
    win._lang = "en"
    win.on_load_file(foreign)
    el = win._cur_slide()["elements"][0]
    before = cells(foreign)

    def act(dlg: QDialog) -> None:
        table = dlg.findChild(QTableWidget)
        table.setCurrentCell(1, 0)
        click(dlg, "- Row")
        click(dlg, "+ Row")
        table.item(1, 0)  # "Thuê" is now here
        ok(dlg)

    run_dialog(monkeypatch, act)
    assert win.canvas.edit_table_dialog(el)
    assert el["table_rows"] == [["Mục", "Số"], ["Thuê", "20"], ["", ""]]
    win.on_save_file(tmp_path / "ra.pptx")
    after = cells(tmp_path / "ra.pptx")
    assert after[:2] == [before[0], before[2]]
    assert [fill for _t, fill in after[2]] == [fill for _t, fill in before[2]]


def test_styles_of_own_tables_move_with_their_row() -> None:
    el = box(kind="table", table_rows=[["a", "b"], ["c", "d"], ["e", "f"]])
    el["table_cell_styles"] = [{"row": 2, "col": 0, "fill_color": "#FF0000"}, {"row": 1, "col": 1, "fill_color": "#00FF00"}]
    el["table_merges"] = [{"row": 1, "col": 0, "row_span": 2, "col_span": 1}]
    after = json.loads(hms_office_core.ppt_edit_table_json(json.dumps(el), [0, 2, None], [0, 1], [["a", "b"], ["e", "f"], ["", ""]]))
    assert [(s["row"], s["col"], s["fill_color"]) for s in after["table_cell_styles"]] == [(1, 0, "#FF0000")]
    assert not after.get("table_merges")


# ── Pictures and slides ──


def test_two_pictures_with_the_same_name_both_stay(win, tmp_path: Path) -> None:
    for folder, color in (("a", "#FF0000"), ("b", "#0000FF")):
        (tmp_path / folder).mkdir()
        (tmp_path / folder / "logo.png").write_bytes(picture(color))
    first = win._insert_picture(tmp_path / "a" / "logo.png")
    second = win._insert_picture(tmp_path / "b" / "logo.png")
    media = win._deck["media"]
    assert first["image_name"] != second["image_name"]
    assert base64.b64decode(media[first["image_name"]]) == picture("#FF0000")
    assert base64.b64decode(media[second["image_name"]]) == picture("#0000FF")
    assert first["w_pt"] / first["h_pt"] == pytest.approx(2.0, abs=0.01)


def test_a_file_that_is_no_picture_is_refused(win, tmp_path: Path) -> None:
    (tmp_path / "x.png").write_bytes(b"no picture")
    count = len(win._cur_slide()["elements"])
    with pytest.raises(ValueError):
        win._insert_picture(tmp_path / "x.png")
    assert len(win._cur_slide()["elements"]) == count and not win._undo_stack


def test_the_copy_of_a_slide_is_edited_and_not_the_first_one(win) -> None:
    win._deck = deck([box(), box("nối", id="b2", start_conn_id="b1")])
    win._refresh_all()
    win._on_el_selected(win._cur_slide()["elements"][0])
    win._on_command("ppt.dup_slide")
    win.prop_text.setPlainText("Sửa")
    one, two = win._deck["slides"]
    assert one["elements"][0]["text"] == two["elements"][0]["text"] == "Doanh số"
    assert one["elements"][0]["id"] != two["elements"][0]["id"]
    assert two["elements"][1]["start_conn_id"] == two["elements"][0]["id"]


def test_a_slide_picked_in_the_sorter_has_no_old_selection(win) -> None:
    win._deck = deck([box("một")], [box("hai")])
    win._refresh_all()
    win._on_el_selected(win._cur_slide()["elements"][0])
    win._on_sorter_pick(win.sorter_list.item(1))
    assert win._cur_idx == 1 and win._selected_el is None
    assert win.prop_text.toPlainText() == ""


def test_another_layout_keeps_the_content(win) -> None:
    slide = _new_slide("content")
    slide["elements"][0]["text"] = "Kế hoạch 2027"
    slide["elements"][1]["text"] = "• Việc một\n• Việc hai"
    slide["elements"].append(box(kind="table", id="t9", table_rows=[["1"]]))
    slide.update(notes="Nhớ chào", transition="fade", comments=[{"author": "An", "text": "ok"}])
    win._deck["slides"] = [slide]
    win._refresh_all()
    for layout in ("two_col", "title", "blank", "content"):
        win.apply_slide_layout(layout)
        now = win._cur_slide()
        texts = [e.get("text") for e in now["elements"]]
        assert "Kế hoạch 2027" in texts and "• Việc một\n• Việc hai" in texts
        assert any(e["id"] == "t9" for e in now["elements"])
        assert (now["notes"], now["transition"], now["layout_type"]) == ("Nhớ chào", "fade", layout)
        assert now["comments"]


# ── Undo ──


def test_typing_is_undone_in_one_step(win) -> None:
    win._deck = deck([box()])
    win._refresh_all()
    for text in ("G", "Gh", "Ghi"):
        win.notes_edit.setPlainText(text)
    assert len(win._undo_stack) == 1
    win._on_el_selected(win._cur_slide()["elements"][0])
    for text in ("M", "Mớ", "Mới"):
        win.prop_text.setPlainText(text)
    assert len(win._undo_stack) == 2
    win._undo()
    assert win._cur_slide()["elements"][0]["text"] == "Doanh số" == win.prop_text.toPlainText()
    assert win._cur_slide()["notes"] == "Ghi"
    key = QKeyEvent(QEvent.Type.KeyPress, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    win.notes_edit.keyPressEvent(key)
    assert not win._cur_slide().get("notes") and win.notes_edit.toPlainText() == ""
    win._redo()
    assert win.notes_edit.toPlainText() == "Ghi"


def mouse(canvas, kind: QEvent.Type, x_pt: float, y_pt: float) -> None:
    area = canvas._canvas_rect()
    pos = QPointF(area.left() + x_pt * area.width() / 960.0, area.top() + y_pt * area.height() / 540.0)
    event = QMouseEvent(kind, pos, pos, Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier)
    {
        QEvent.Type.MouseButtonPress: canvas.mousePressEvent,
        QEvent.Type.MouseMove: canvas.mouseMoveEvent,
        QEvent.Type.MouseButtonRelease: canvas.mouseReleaseEvent,
        QEvent.Type.MouseButtonDblClick: canvas.mouseDoubleClickEvent,
    }[kind](event)


def test_a_click_changes_nothing_and_keeps_redo(win) -> None:
    win._deck = deck([box()])
    win._refresh_all()
    win._push_undo_snapshot()
    win._cur_slide()["elements"][0]["text"] = "Khác"
    win._undo()
    win.set_dirty(False)
    mouse(win.canvas, QEvent.Type.MouseButtonPress, 150, 120)
    mouse(win.canvas, QEvent.Type.MouseMove, 150.5, 120)
    mouse(win.canvas, QEvent.Type.MouseButtonRelease, 150.5, 120)
    assert win._redo_stack and not win._undo_stack and not win._dirty
    assert win._selected_el is win._cur_slide()["elements"][0]
    mouse(win.canvas, QEvent.Type.MouseButtonPress, 150, 120)
    mouse(win.canvas, QEvent.Type.MouseMove, 200, 120)
    mouse(win.canvas, QEvent.Type.MouseButtonRelease, 200, 120)
    assert len(win._undo_stack) == 1 and win._dirty
    assert win._cur_slide()["elements"][0]["x_pt"] == pytest.approx(150.0, abs=0.5)
    win._undo()
    assert win._cur_slide()["elements"][0]["x_pt"] == 100.0


# ── Charts ──


def test_the_numbers_of_a_chart_can_be_typed(win, monkeypatch) -> None:
    win._lang = "en"
    el = win.insert_chart()
    win._on_el_selected(el)
    win.prop_text.setPlainText("không được vẽ lên biểu đồ")
    assert el["text"] == ""

    def act(dlg: QDialog) -> None:
        table = dlg.findChild(QTableWidget)
        table.item(1, 1).setText("999")
        table.item(0, 1).setText("Plan")
        click(dlg, "+ Row")
        click(dlg, "+ Series")
        ok(dlg)

    run_dialog(monkeypatch, act)
    mouse(win.canvas, QEvent.Type.MouseButtonPress, 200, 200)
    mouse(win.canvas, QEvent.Type.MouseButtonDblClick, 200, 200)
    chart = el["chart"]
    assert chart["series"][0]["name"] == "Plan" and chart["series"][0]["values"] == [999, 150, 180, 210, 0]
    assert chart["series"][0]["color"] == "#185ABD"
    assert len(chart["categories"]) == 5 and len(chart["series"]) == 3


def test_text_that_is_no_number_is_not_taken_over(win, monkeypatch) -> None:
    el = win.insert_chart()
    asked = []
    monkeypatch.setattr(QMessageBox, "warning", lambda *a: asked.append(a[2]))

    def act(dlg: QDialog) -> None:
        dlg.findChild(QTableWidget).item(1, 1).setText("mười")
        ok(dlg)

    run_dialog(monkeypatch, act)
    assert not win.canvas.edit_chart_dialog(el)
    assert asked and el["chart"]["series"][0]["values"][0] == 120.0


@pytest.mark.parametrize(
    ("text", "point", "value"),
    [("1.234.567,5", ",", 1234567.5), ("1,234,567.5", ".", 1234567.5), ("12,5", ",", 12.5), ("12.5", ",", 12.5), ("1.234", ",", 1234), ("1.234", ".", 1.234), ("-3 000", ",", -3000), ("", ".", 0)],
)
def test_numbers_as_people_type_them(text: str, point: str, value: float) -> None:
    assert read_number(text, point) == value
    assert read_number(number_text(value, point), point) == value


# ── Look ──


def test_text_can_be_read_on_a_dark_slide(win) -> None:
    for bg in ("#000000", "#7A1022", "#1E293B"):
        for el in _new_slide("content", bg)["elements"]:
            assert QColor(el["text_color"]).lightness() > 120
    win._deck = deck([box(text_color="#1F1F1F"), box(id="b2", text_color="#FACC15"), box(id="b3", text_color="#1F1F1F", fill_color="#FFFFFF")])
    win._on_command("ppt.theme_dark")
    colors = [QColor(e["text_color"]).lightness() for e in win._cur_slide()["elements"]]
    assert colors[0] > 200 and QColor("#FACC15").lightness() == colors[1] and colors[2] < 60
    win._on_command("ppt.theme_light")
    assert QColor(win._cur_slide()["elements"][0]["text_color"]).lightness() < 60


def test_comments_are_only_for_the_editor() -> None:
    def paint(**more) -> QImage:
        img = QImage(480, 270, QImage.Format.Format_RGB32)
        p = QPainter(img)
        paint_slide(p, QRectF(0, 0, 480, 270), {"elements": [], "comments": [{"author": "An", "text": "x"}]}, 960, 540, {}, **more)
        p.end()
        return img

    white = QImage(480, 270, QImage.Format.Format_RGB32)
    white.fill(QColor("#FFFFFF"))
    assert paint() == white
    assert paint(show_comments=True) != white


def test_only_changed_slides_are_drawn_again(win, monkeypatch) -> None:
    win._deck = deck(*[[box(f"Trang {i}")] for i in range(20)])
    win._refresh_all()
    drawn = []
    real = win._render_slide_thumb_icon
    monkeypatch.setattr(win, "_render_slide_thumb_icon", lambda sl, w, h: (drawn.append(sl), real(sl, w, h))[1])
    win._show_slide(3)
    assert not drawn
    win._cur_slide()["elements"][0]["x_pt"] = 150.0
    win._on_mutated()
    assert len(drawn) == 1 and drawn[0] is win._cur_slide()
    win._on_command("ppt.view_sorter")
    assert len(drawn) == 21
    assert not win.sorter_list.item(19).icon().isNull()


# ── Show and export ──


def test_a_show_opens_only_web_pages_and_mail(win, monkeypatch) -> None:
    opened = []
    monkeypatch.setattr(canvas_module.QDesktopServices, "openUrl", lambda url: opened.append(url.toString()))
    links = ["file:///C:/Windows/System32/calc.exe", "C:\\x.bat", "ms-settings:x", "https://hms.vn", "mailto:a@b.vn"]
    data = deck(*[[box(hyperlink=link)] for link in links])
    data["slides"][0]["hidden"] = False
    show = SlideShowWindow(data, 0, win)
    show.resize(960, 540)
    for i, link in enumerate(links):
        show._idx = i
        pos = QPointF(150, 120)
        show.mousePressEvent(QMouseEvent(QEvent.Type.MouseButtonPress, pos, pos, Qt.MouseButton.LeftButton, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier))
        assert show._idx == i
        assert (link in show._notice) == (i < 3)
        show._notice = ""
    assert opened == links[3:]
    show.close()


def test_png_export_tells_when_a_picture_was_not_written(win, tmp_path: Path) -> None:
    win._deck = deck([box()], [box()])
    assert win._export_png_files(tmp_path) == 2
    assert not QImage(str(tmp_path / "Slide_02.png")).isNull()
    with pytest.raises(OSError):
        win._export_png_files(tmp_path / "không có")


def test_paper_lies_like_the_slides(tmp_path):
    QApplication.instance() or QApplication([])
    win = PPointMainWindow()
    win.open_backstage("print")
    assert win.backstage.get_print_settings()["orientation"] == "landscape"
    win._deck["slide_width_pt"], win._deck["slide_height_pt"] = 540.0, 720.0
    win.on_export_pdf(tmp_path / "a.pdf")
    with fitz.open(tmp_path / "a.pdf") as doc:
        assert doc[0].rect.height > doc[0].rect.width
