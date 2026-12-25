"""HMS-EPRINT as people use it all day: text and pictures stay, and paper shows what the screen shows."""

from __future__ import annotations

import base64
import json
from pathlib import Path
import xml.etree.ElementTree as ET

import fitz
import pytest
from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QPoint, QPointF, Qt
from PySide6.QtGui import QColor, QFontDatabase, QImage, QPainter
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.publi import app as publi_app
from hms_office.publi import pictures
from hms_office.publi.app import PubliMainWindow, resolve_linked_text_overflow


@pytest.fixture
def make(tmp_path):
    QApplication.instance() or QApplication([])
    ids = [QFontDatabase.addApplicationFont(f"C:/Windows/Fonts/{f}.ttf") for f in ("segoeui", "segoeuib")]
    made = []

    def new() -> PubliMainWindow:
        win = PubliMainWindow(SuiteRuntimePaths("eprint", tmp_path, tmp_path, tmp_path / "data", False))
        win._lang = "vi"
        win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        win.resize(1366, 860)
        win.show()
        made.append(win)
        return win

    yield new
    for win in made:
        win.set_dirty(False)
        win.close()
    for i in ids:
        QFontDatabase.removeApplicationFont(i)


def _add_text(win, text: str, **geometry) -> dict:
    win._on_command("pub.add_text")
    fr = win._selected_frame
    fr.update(text=text, **geometry)
    win._on_frame_selected(fr)
    win._on_mutated()
    return fr


def _at(win, x: float, y: float) -> QPoint:
    page, doc = win.canvas._page_rect(), win._pub_doc
    return QPointF(page.left() + x * page.width() / doc["width_mm"], page.top() + y * page.height() / doc["height_mm"]).toPoint()


def _drag(win, start: tuple[float, float], end: tuple[float, float]) -> None:
    QTest.mousePress(win.canvas, Qt.MouseButton.LeftButton, pos=_at(win, *start))
    QTest.mouseMove(win.canvas, _at(win, *end))
    QTest.mouseRelease(win.canvas, Qt.MouseButton.LeftButton, pos=_at(win, *end))


def _pdf_words(win, path: Path, page: int = 0) -> list[str]:
    win.on_export_pdf(path)
    with fitz.open(str(path)) as pdf:
        return pdf[page].get_text().split()


def _picture(path: Path, w: int, h: int, color: str = "#ff0000", left: str = "") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    im = QImage(w, h, QImage.Format.Format_RGB32)
    im.fill(QColor(color))
    if left:
        p = QPainter(im)
        p.fillRect(0, 0, w // 2, h, QColor(left))
        p.end()
    im.save(str(path))
    return path


WORDS = [f"tu{i}" for i in range(210)]


# ── Text ──


def test_no_text_is_cut_while_the_frame_has_room(make, tmp_path):
    win = make()
    _add_text(win, " ".join(WORDS[:70]), w_mm=90.0, h_mm=66.0)
    assert win.run_preflight_checks() == []
    assert [w for w in _pdf_words(win, tmp_path / "a.pdf") if w.startswith("tu")] == WORDS[:70]


@pytest.mark.parametrize("text", [" ".join(WORDS), "\n".join(WORDS[:30])])
def test_text_that_does_not_fit_is_reported_and_runs_on_into_the_linked_frame(make, tmp_path, text):
    win = make()
    first = _add_text(win, text, w_mm=90.0, h_mm=45.0)
    assert any("tràn" in issue for issue in win.run_preflight_checks())
    second = _add_text(win, "CUOI", y_mm=100.0, w_mm=90.0, h_mm=150.0)
    first["linked_next_id"] = second["id"]
    assert win.run_preflight_checks() == []
    assert _pdf_words(win, tmp_path / "a.pdf") == [*text.split(), "CUOI"]
    assert first["text"] == text  # the document keeps the text in one piece


@pytest.mark.parametrize("wrap", ["square", "top_bottom"])
def test_text_runs_around_a_shape(make, tmp_path, wrap):
    win = make()
    _add_text(win, " ".join(WORDS[:70]), w_mm=120.0, h_mm=120.0)
    win._on_command("pub.add_rect")
    win._selected_frame.update(x_mm=100.0, y_mm=35.0, w_mm=42.0, h_mm=25.0, text_wrap=wrap)
    out = tmp_path / "a.pdf"
    assert _pdf_words(win, out) == WORDS[:70]
    mm = 72 / 25.4
    with fitz.open(str(out)) as pdf:
        shape = fitz.Rect(100 * mm, 35 * mm, 142 * mm, 60 * mm)
        assert not any(fitz.Rect(w[:4]).intersects(shape) for w in pdf[0].get_text("words"))


def test_columns_drop_caps_and_line_heights_keep_all_words(make, tmp_path):
    win = make()
    fr = _add_text(win, " ".join(WORDS[:60]), w_mm=120.0, h_mm=80.0)
    for extra in ({"text_columns": 2}, {"text_columns": 3}, {"line_height": 1.2}, {"line_height": 2.0}, {"align": "center", "vertical_align": "middle"}):
        for field in ("text_columns", "line_height", "align", "vertical_align"):
            fr.pop(field, None)
        fr.update(extra)
        assert sorted(_pdf_words(win, tmp_path / "a.pdf")) == sorted(WORDS[:60]), extra
    fr.update(align="left", vertical_align="top", drop_cap_lines=3)
    assert "".join(sorted("".join(_pdf_words(win, tmp_path / "a.pdf")))) == "".join(sorted("".join(WORDS[:60])))


def test_line_height_grows_evenly(make):
    fr = {"id": "a", "kind": "text", "w_mm": 90.0, "h_mm": 200.0, "text": ""}
    make()
    tops = [publi_app.lay_out(dict(fr, line_height=lh), "a\nb").lines[1][1].y() for lh in (1.0, 1.2, 1.35, 1.5, 2.0)]
    assert tops == sorted(tops) and len(set(tops)) == 5


def test_frames_linked_in_a_circle_end(make):
    make()
    ring = [{"id": i, "kind": "text", "w_mm": 30.0, "h_mm": 12.0, "text": " ".join(WORDS), "linked_next_id": n} for i, n in (("a", "b"), ("b", "a"))]
    assert set(resolve_linked_text_overflow(ring)[0]) == {"a", "b"}


def test_svg_breaks_lines_like_the_page(make, tmp_path, monkeypatch):
    win = make()
    _add_text(win, " ".join(WORDS[:70]), w_mm=90.0, h_mm=120.0)
    out = tmp_path / "a.svg"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    win._on_command("pub.export_svg")
    root = ET.parse(out).getroot()
    assert (root.get("width"), root.get("height")) == ("210mm", "297mm")
    lines = ["".join(t.itertext()).strip() for t in root.iter("{http://www.w3.org/2000/svg}text")]
    assert len(lines) > 3 and " ".join(lines).split() == WORDS[:70]
    win._selected_frame["h_mm"] = 20.0
    win._on_command("pub.export_svg")
    root = ET.parse(out).getroot()
    shown = [t for t in root.iter("{http://www.w3.org/2000/svg}text") if "".join(t.itertext()).strip()]
    assert 0 < len(shown) < 4  # what has no room does not run over the page


def test_page_numbers_follow_the_page(make, tmp_path):
    win = make()
    win._on_command("pub.add_page_num")
    win._on_command("pub.add_page")
    win._page_idx = 0
    win.move_page(1)
    assert _pdf_words(win, tmp_path / "a.pdf", page=1) == ["2"]


# ── The side panel ──


def test_changing_the_width_after_a_drag_only_changes_the_width(make):
    win = make()
    win._on_command("pub.add_text")
    fr = win._selected_frame
    _drag(win, (60, 50), (100, 150))
    x, y = fr["x_mm"], fr["y_mm"]
    assert x > 50 and (win.frame_x.value(), win.frame_y.value()) == (x, y)
    win.frame_w.setValue(120.0)
    assert (fr["x_mm"], fr["y_mm"], fr["w_mm"], fr["h_mm"]) == (x, y, 120.0, 45.0)
    win._undo()
    assert win._selected_frame["w_mm"] == 90.0 == win.frame_w.value()
    win._on_command("pub.add_line")
    win.frame_h.setValue(0.5)
    assert win._selected_frame["h_mm"] == 0.5


def test_typing_on_a_new_page_leaves_the_other_pages_alone(make):
    win = make()
    _add_text(win, "Trang một")
    win._on_command("pub.add_page")
    assert win.frame_text.toPlainText() == "" and not win.frame_text.isEnabled()
    win.frame_text.setPlainText("Trang hai")
    assert [[f["text"] for f in p["frames"]] for p in win._pub_doc["pages"]] == [["Trang một"], []]


# ── Undo ──


def test_every_action_is_one_step_and_a_click_is_none(make, tmp_path):
    win = make()
    fr = _add_text(win, "A")
    win.set_dirty(False)
    win._undo_stack.clear()
    QTest.mouseClick(win.canvas, Qt.MouseButton.LeftButton, pos=_at(win, 60, 50))
    assert win._selected_frame is fr and not win._undo_stack and not win._dirty

    def shown() -> str:
        return json.dumps({k: v for k, v in win._pub_doc.items() if k != "media"}, sort_keys=True)

    other = _add_text(win, "B", y_mm=100.0)
    picture = _picture(tmp_path / "a.png", 30, 30)
    actions = {
        "text": lambda: [win.frame_text.setPlainText("A" * n) for n in (2, 3, 4)],
        "size": lambda: win.frame_pt.setValue(20),
        "x": lambda: win.frame_x.setValue(33.0),
        "drag": lambda: _drag(win, (60, 50), (80, 70)),
        "crop": lambda: win._on_toggled("pub.crop", False),
        "picture": lambda: win.insert_picture(picture),
        "pin": lambda: win._on_command("pub.master_pin"),
    }
    for name, act in actions.items():
        win._on_frame_selected(next(f for f in win._cur_page()["frames"] if f["id"] == fr["id"]))
        win.set_dirty(False)
        before, steps = shown(), len(win._undo_stack)
        act()
        after = shown()
        assert after != before and win._dirty and len(win._undo_stack) == steps + 1, name
        win._undo()
        assert shown() == before, name
        win._redo()
        assert shown() == after, name
        win._undo()
    assert other["text"] == "B"


def test_ctrl_z_in_the_text_box_takes_back_the_typing(make):
    win = make()
    _add_text(win, "Cũ")
    win.activateWindow()
    win.frame_text.setFocus()
    QTest.keyClicks(win.frame_text, " moi")
    assert win._selected_frame["text"] == "Cũ moi"
    QTest.keyClick(win.frame_text, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    assert win._selected_frame["text"] == "Cũ" == win.frame_text.toPlainText()
    QTest.keyClicks(win.frame_text, "!")
    assert win._cur_page()["frames"][0]["text"] == "Cũ!"


# ── Pictures ──


def test_two_pictures_with_the_same_name_are_both_kept(make, tmp_path):
    win = make()
    for folder, color in (("a", "#ff0000"), ("b", "#0000ff"), ("c", "#ff0000")):
        assert win.insert_picture(_picture(tmp_path / folder / "hinh.png", 40, 30, color))
    names = [f["image_name"] for f in win._cur_page()["frames"]]
    assert names == ["hinh.png", "hinh (2).png", "hinh.png"]
    assert [pictures.picture(win._pub_doc["media"][n]).pixelColor(1, 1).name() for n in names] == ["#ff0000", "#0000ff", "#ff0000"]


def test_pictures_keep_their_proportions_and_stand_upright(make, tmp_path):
    win = make()
    win.insert_picture(_picture(tmp_path / "logo.png", 200, 200))
    assert win._selected_frame["w_mm"] == win._selected_frame["h_mm"] == 60.0
    im = QImage(str(_picture(tmp_path / "x.png", 80, 40, "#0000ff", left="#ff0000")))
    raw = QByteArray()
    buffer = QBuffer(raw)
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    im.save(buffer, "JPEG", 100)
    exif = b"Exif\0\0MM\0*\0\0\0\x08\0\x01\x01\x12\0\x03\0\0\0\x01\0\x06\0\0\0\0\0\0"  # turn it clockwise
    jpg = raw.data()
    photo = tmp_path / "photo.jpg"
    photo.write_bytes(jpg[:2] + b"\xff\xe1" + (len(exif) + 2).to_bytes(2, "big") + exif + jpg[2:])
    win.insert_picture(photo)
    fr = win._selected_frame
    assert (fr["w_mm"], fr["h_mm"]) == (30.0, 60.0)
    stored = pictures.picture(win._pub_doc["media"][fr["image_name"]])
    assert (stored.width(), stored.height()) == (40, 80)
    assert stored.pixelColor(20, 10).red() > 200 and stored.pixelColor(20, 70).blue() > 200
    win._handle_new_template("bizcard")
    win.insert_picture(photo)
    fr = win._selected_frame
    assert fr["y_mm"] + fr["h_mm"] <= 54.0


def test_a_broken_picture_is_refused_and_reported(make, tmp_path, monkeypatch):
    win = make()
    warned = []
    monkeypatch.setattr(OfficeAppMainWindow, "_is_interactive", lambda _w: True)
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: warned.append(text))
    bad = tmp_path / "bad.png"
    bad.write_bytes(b"\x89PNG nothing")
    assert not win.insert_picture(bad) and "KHÔNG chèn" in warned[0]
    assert not win._cur_page()["frames"] and not win._undo_stack
    win.insert_picture(_picture(tmp_path / "a.png", 40, 30))
    win._pub_doc["media"]["a.png"] = base64.b64encode(b"damaged").decode()
    assert any("a.png" in issue for issue in win.run_preflight_checks())


def test_a_photo_is_not_decoded_for_every_letter(make, tmp_path, monkeypatch):
    win = make()
    win.insert_picture(_picture(tmp_path / "photo.jpg", 4000, 3000))
    _add_text(win, "")
    decoded, painted = [], []
    read, thumb = pictures._read, win._render_page_thumb
    monkeypatch.setattr(pictures, "_read", lambda *a, **k: decoded.append(1) or read(*a, **k))
    monkeypatch.setattr(win, "_render_page_thumb", lambda idx: painted.append(idx) or thumb(idx))
    win._on_command("pub.add_page")
    painted.clear()
    _add_text(win, "trang 2")
    painted.clear()
    for letter in "abcdefghij":
        win.frame_text.setPlainText(win.frame_text.toPlainText() + letter)
        win.canvas.grab()
    assert not decoded and set(painted) == {1}


# ── Files ──


def test_a_failed_export_says_so_and_keeps_the_old_file(make, tmp_path, monkeypatch):
    win = make()
    _add_text(win, "mới")
    warned = []
    monkeypatch.setattr(OfficeAppMainWindow, "_is_interactive", lambda _w: True)
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: warned.append(text))
    for ext, run in (
        ("png", lambda: win._on_command("pub.export_png")),
        ("svg", lambda: win._on_command("pub.export_svg")),
        ("pdf", win.export_pdf_dialog),
    ):
        for out in (tmp_path / f"a.{ext}", tmp_path / "missing" / "x" / f"a.{ext}"):
            if out.parent == tmp_path:
                out.write_bytes(b"old")
                out.chmod(0o444)
            elif ext == "png":
                continue  # makes the folder
            monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, p=out, **k: (str(p), ""))
            win.status_left.setText("-")
            try:
                run()
            finally:
                if out.exists():
                    out.chmod(0o666)
            assert "CHƯA XUẤT" in warned.pop() and win.status_left.text() == "-"
            assert not out.exists() or out.read_bytes() == b"old"


def test_a_failed_save_keeps_the_good_file(make, tmp_path):
    import msvcrt

    win = make()
    _add_text(win, "Bản một")
    path = tmp_path / "a.hpub"
    win.on_save_file(path)
    good = path.read_bytes()
    _add_text(win, "Bản hai")
    with open(path, "rb+") as fh:
        msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 10)
        with pytest.raises(Exception):
            win.on_save_file(path)
        fh.seek(0)
        msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 10)
    assert path.read_bytes() == good


# ── Master page, copies of pages, colleagues ──


def test_a_pinned_frame_shows_once_on_every_page(make, tmp_path):
    win = make()
    win._on_command("pub.add_page")
    win._page_idx = 0
    win._refresh_all()
    fr = _add_text(win, "CONGTY")
    win._on_command("pub.master_pin")
    master = win._pub_doc["master_frames"][0]
    assert win._cur_page()["frames"] == [] and master["id"] != fr["id"] and win._selected_frame is None
    win._on_toggled("pub.edit_master", True)
    win._on_frame_selected(master)
    win.frame_text.setPlainText("CONGTYMOI")
    win._on_toggled("pub.edit_master", False)
    out = tmp_path / "a.pdf"
    assert _pdf_words(win, out, 0) == ["CONGTYMOI"] == _pdf_words(win, out, 1)


def test_a_file_pinned_by_an_older_version_shows_both_texts(make, tmp_path):
    win = make()
    fr = _add_text(win, "TRANG")
    win._pub_doc["master_frames"] = [dict(fr, text="MASTER", y_mm=150.0)]
    assert sorted(_pdf_words(win, tmp_path / "a.pdf")) == ["MASTER", "TRANG"]


def test_linked_frames_of_a_copied_page_are_linked_to_each_other(make, tmp_path):
    win = make()
    first = _add_text(win, "\n".join(WORDS[:30]), h_mm=45.0)
    second = _add_text(win, "", y_mm=100.0, h_mm=150.0)
    first["linked_next_id"] = second["id"]
    win._duplicate_current_page()
    copied = win._cur_page()["frames"]
    assert copied[0]["linked_next_id"] == copied[1]["id"] != second["id"]
    assert _pdf_words(win, tmp_path / "a.pdf", 1) == WORDS[:30]


def test_typing_goes_on_after_a_colleagues_change(make, tmp_path):
    host = make()
    _add_text(host, "gốc")
    host._on_command("pub.add_page")
    _add_text(host, "hai")
    theirs = json.loads(json.dumps(host.serialize_lan_snapshot()))
    theirs["pages"][1]["frames"].append({"id": "g", "kind": "rect", "x_mm": 1.0, "y_mm": 1.0, "w_mm": 9.0, "h_mm": 9.0})
    host.apply_lan_snapshot(theirs)
    assert host._page_idx == 1 and host.frame_text.toPlainText() == "hai"
    host.frame_text.setPlainText("hai và ba")
    host.on_save_file(tmp_path / "a.hpub")
    back = make()
    back.on_load_file(tmp_path / "a.hpub")
    assert [f["text"] for f in back._pub_doc["pages"][1]["frames"]] == ["hai và ba", ""]
