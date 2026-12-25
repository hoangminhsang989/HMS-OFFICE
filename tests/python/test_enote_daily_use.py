"""HMS-ENOTE as people use it all day: nothing typed is lost, and what is protected stays protected."""

from __future__ import annotations

import base64
import copy
import json
from pathlib import Path
import zipfile

import fitz
import pytest
from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QColor, QFontDatabase, QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog, QInputDialog, QLineEdit, QMessageBox, QPlainTextEdit, QPushButton, QTableWidget

import hms_office_core
from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.onote import notebook_state as state
from hms_office.onote.app import ONoteMainWindow


@pytest.fixture
def make(tmp_path):
    QApplication.instance() or QApplication([])
    made = []

    def new() -> ONoteMainWindow:
        win = ONoteMainWindow(SuiteRuntimePaths("enote", tmp_path, tmp_path, tmp_path / "data", False))
        win._lang = "vi"
        win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        win.resize(1280, 760)
        win.show()
        made.append(win)
        return win

    yield new
    for win in made:
        win._lan_hub = win._lan_client = None
        win.set_dirty(False)
        win.close()


def _in_file(path: Path) -> str:
    return zipfile.ZipFile(path).read("notebook.json").decode("utf-8")


def _blocks(win) -> list[tuple[str, str]]:
    return [(b["title"], b.get("body", "")) for b in win._cur_page()["blocks"]]


def _body(win, n: int) -> QPlainTextEdit:
    return win.canvas._containers[n].findChild(QPlainTextEdit)


def _press(win, n: int, label: str) -> None:
    next(b for b in win.canvas._containers[n].findChildren(QPushButton) if b.text() == label).click()


def _titles(win) -> list[str]:
    return [("  " * p.get("level", 0)) + p["title"] for p in win._cur_section()["pages"]]


def _picture(path: Path, color: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    im = QImage(120, 90, QImage.Format.Format_RGB32)
    im.fill(QColor(color))
    im.save(str(path))
    return path


@pytest.fixture
def fonts():
    """The offscreen platform of Qt brings no letters of its own."""
    QApplication.instance() or QApplication([])
    ids = [QFontDatabase.addApplicationFont(f"C:/Windows/Fonts/{f}.ttf") for f in ("segoeui", "seguisb", "segoeuib", "seguisym")]
    yield
    for i in ids:
        QFontDatabase.removeApplicationFont(i)


def _pdf_text(path: Path) -> str:
    with fitz.open(str(path)) as pdf:
        return "".join(p.get_text() for p in pdf)


# ── Another notebook ──


def test_undo_never_brings_back_the_notebook_opened_before(make, tmp_path):
    win = make()
    win._on_command("note.add_block")
    other = tmp_path / "B.hnote"
    b = make()
    b.page_title_in.setText("TRANG B")
    b.on_save_file(other)
    win.open_document_path(other)
    win.canvas.setFocus()
    win._smart_undo_ink()
    assert _titles(win) == ["TRANG B"]
    win.save_document()
    assert "TRANG B" in _in_file(other)


def test_new_notebook_is_empty_and_ctrl_n_only_adds_a_page(make, tmp_path):
    win = make()
    _body(win, 0).setPlainText("bí mật A")
    a = tmp_path / "A.hnote"
    win._current_path = a
    win.save_document()
    win._shortcut_new.activated.emit()
    assert len(win._cur_section()["pages"]) == 2 and win._current_path == a
    win.save_document()
    win._handle_new_template("blank")
    assert win._current_path is None and "bí mật A" not in json.dumps(win._nb, ensure_ascii=False)
    win.canvas.setFocus()
    win._smart_undo_ink()
    assert "bí mật A" not in json.dumps(win._nb, ensure_ascii=False)


# ── Typing and undo ──


def test_a_table_cell_being_typed_in_is_saved_and_asked_about(make, tmp_path, monkeypatch):
    win = make()
    win._on_command("note.add_table")
    win._current_path = tmp_path / "t.hnote"
    win.save_document()
    tbl = win.canvas.findChildren(QTableWidget)[-1]

    def type_in(text: str) -> None:
        tbl.setCurrentCell(1, 2)
        tbl.editItem(tbl.item(1, 2))
        tbl.viewport().findChildren(QLineEdit)[-1].setText(text)

    type_in("1500000")
    win.save_document()
    assert "1500000" in _in_file(tmp_path / "t.hnote")
    type_in("2700000")
    asked = []
    monkeypatch.setattr(OfficeAppMainWindow, "confirm_close_if_dirty", lambda w, **k: asked.append(w._dirty) or False)
    win.confirm_close_if_dirty()
    assert asked == [True]


def test_ctrl_z_takes_back_the_last_action_and_nothing_else(make):
    win = make()
    win._on_command("note.add_block")
    QTest.keyClicks(_body(win, 1), "MUOI TRANG BIEN BAN")
    _press(win, 0, "×")
    assert len(_blocks(win)) == 1
    win.canvas.setFocus()
    win._smart_undo_ink()
    assert len(_blocks(win)) == 2 and _blocks(win)[1][1] == "MUOI TRANG BIEN BAN"
    win._smart_redo_ink()
    assert [b for _t, b in _blocks(win)] == ["MUOI TRANG BIEN BAN"]
    win._smart_undo_ink()
    win.canvas.setFocus()
    win._smart_undo_ink()  # the typing
    assert _blocks(win)[1][1] == ""


@pytest.mark.parametrize("label", ["×", "🎨", "★", "⧉", "→", "+ Hàng", "- Cột"])
def test_every_button_of_a_note_can_be_undone(make, label):
    win = make()
    win._on_command("note.add_table")
    before = copy.deepcopy(win._nb)
    _press(win, 1, label)
    assert win._nb != before
    win._smart_undo_ink()
    assert win._nb == before


def test_undo_and_redo_go_to_the_page_they_change(make):
    win = make()
    win._on_command("note.add_page")
    win.undo_notebook()
    assert win._page_idx == 0
    win.redo_notebook()
    assert win._page_idx == 1


def test_erased_ink_picture_and_link_can_be_undone(make, tmp_path, monkeypatch):
    win = make()
    win._cur_page()["ink_strokes"] = [{"color": "#000000", "width": 2.0, "points": [[600.0, 600.0], [640.0, 640.0]]}]
    win._refresh_nav()
    win._reset_history()
    win.canvas.eraser_mode = True
    QTest.mouseClick(win.canvas, Qt.MouseButton.LeftButton, pos=QPoint(600, 600))
    assert win._cur_page()["ink_strokes"] == []
    win._smart_undo_ink()
    assert len(win._cur_page()["ink_strokes"]) == 1
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(_picture(tmp_path / "a.png", "#ff0000")), ""))
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("https://a.vn", True))
    _body(win, 0).setPlainText("giữ lại")
    for cmd in ("note.add_image", "note.add_link"):
        win._on_command(cmd)
        assert len(_blocks(win)) == 2
        win._smart_undo_ink()
        assert [b for _t, b in _blocks(win)] == ["giữ lại"]


# ── The page ──


def test_two_pictures_with_the_same_name_are_both_kept(make, tmp_path, monkeypatch):
    win = make()
    for month, color in (("may1", "#ff0000"), ("may2", "#0000ff")):
        monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, p=_picture(tmp_path / month / "image.png", color), **k: (str(p), ""))
        win._on_command("note.add_image")
    seen = [QImage.fromData(base64.b64decode(win._nb["media"][b["image_name"]])).pixelColor(5, 5).name() for b in win._cur_page()["blocks"][1:]]
    assert seen == ["#ff0000", "#0000ff"]


def test_the_page_grows_to_every_note(make):
    win = make()
    for _ in range(19):
        win._on_command("note.add_block")
    win._cur_page()["blocks"][0]["x"] = 1500
    win._refresh_nav()
    QApplication.processEvents()
    size = win.canvas.size()
    assert all(b.geometry().right() < size.width() and b.geometry().bottom() < size.height() for b in win.canvas._containers)
    assert win._scroll.verticalScrollBar().maximum() > 0 and win._scroll.horizontalScrollBar().maximum() > 0


@pytest.mark.parametrize("theme", ["colorful", "dark"])
def test_pdf_has_the_title_and_all_text_dark_on_white(make, fonts, tmp_path, theme):
    win = make()
    win.set_office_theme(theme, persist=False)
    win.page_title_in.setText("Biên bản họp")
    _body(win, 0).setPlainText("\n".join(f"Dòng {i} của biên bản" for i in range(1, 121)))
    win._on_command("note.add_table")
    out = tmp_path / "x.pdf"
    win.on_export_pdf(out)
    text = _pdf_text(out)
    assert "Biên bản họp" in text and all(f"Dòng {i} của" in text for i in range(1, 121)) and "Công việc 2" in text
    assert "×" not in text
    with fitz.open(str(out)) as pdf:
        assert len(pdf) > 1
        px = pdf[0].get_pixmap(dpi=50)
        assert px.pixel(3, 3) == (255, 255, 255) and sum(px.samples) / len(px.samples) > 200
    assert not win.render_print_preview_pixmap().isNull()


def test_exports_have_pictures_links_and_drawings(make, tmp_path, monkeypatch):
    win = make()
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(_picture(tmp_path / "hình & 1.png", "#00ff00")), ""))
    win._on_command("note.add_image")
    win.add_hyperlink_block("Tài liệu", "https://hms.example/t?a=1&b=2")
    win._cur_page()["ink_strokes"] = [{"color": "#DC2626", "width": 4.0, "points": [[100.0, 700.0], [300.0, 760.0]]}]
    win.export_page_html(tmp_path / "p.html")
    win.export_notebook_html(tmp_path / "n.html")
    for name in ("p.html", "n.html"):
        text = (tmp_path / name).read_text("utf-8")
        assert text.count("<img ") == 2 and "https://hms.example/t?a=1&amp;b=2" in text
    win._export_markdown(tmp_path / "Trang 1.md")
    text = (tmp_path / "Trang 1.md").read_text("utf-8")
    assert "hms.example" in text and "](<Trang 1_files/" in text
    files = sorted(p.name for p in (tmp_path / "Trang 1_files").iterdir())
    assert len(files) == 2 and all(f"Trang 1_files/{f}>" in text for f in files)
    win.export_page_docx(tmp_path / "p.docx")
    with zipfile.ZipFile(tmp_path / "p.docx") as z:
        assert len([n for n in z.namelist() if n.startswith("word/media/")]) == 2
        rels = z.read("word/_rels/document.xml.rels").decode()
        assert "hms.example" in rels and z.read("word/document.xml").decode().count("<w:drawing") == 2
    win.on_export_pdf(tmp_path / "p.pdf")
    with fitz.open(str(tmp_path / "p.pdf")) as pdf:
        assert sum(len(p.get_images()) for p in pdf) == 2


def test_a_failed_export_says_so(make, tmp_path, monkeypatch):
    win = make()
    warned = []
    monkeypatch.setattr(OfficeAppMainWindow, "_is_interactive", lambda _w: True)
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: warned.append(text))
    for cmd, ext in (("note.export_docx", "docx"), ("note.export_html", "html"), ("note.export_md", "md"), ("note.export_notebook", "html")):
        out = tmp_path / f"x.{ext}"
        out.write_bytes(b"old")
        out.chmod(0o444)
        monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, p=out, **k: (str(p), ""))
        win.status_left.setText("-")
        try:
            win._on_command(cmd)
        finally:
            out.chmod(0o666)
        assert "CHƯA XUẤT" in warned.pop() and win.status_left.text() == "-" and out.read_bytes() == b"old"


@pytest.mark.parametrize(
    "line,lang,result",
    [
        ("2,5*4=", "vi", "10"), ("1.500+500=", "vi", "2000"), ("1,000+2=", "vi", ""), ("1,000+2=", "en", "1002"), ("5×3=", "vi", "15"),
        ("12:4=", "vi", "3"), ("Tổng 5+3=", "vi", "8"), ("Chi phí: 25*4=", "vi", "100"), ("Phòng 3: 25*4=", "vi", "100"), ("17/8=", "vi", "2,125"),
        ("17/8=", "en", "2.125"), ("1.234,5*2=", "vi", "2469"), ("1.500*2.5=", "vi", ""), ("25%*200=", "vi", "50"), ("200+10%=", "vi", ""),
        ("A-5+3=", "vi", ""), ("Năm 2024=", "vi", ""), ("10/0=", "vi", ""), ("sqrt(144)=", "en", "12"),
    ],
)  # fmt: skip
def test_quick_math_is_right_or_silent(line, lang, result):
    assert ONoteMainWindow.evaluate_math_in_text(line, lang) == (line + result, int(bool(result)))


# ── Pages and their subpages ──


def test_subpages_stay_with_their_page(make):
    win = make()
    win.page_title_in.setText("Z")
    for title, cmd in (("Z1", "note.add_subpage"), ("Z2", "note.add_subpage"), ("An", "note.add_page"), ("An1", "note.add_subpage"), ("Kho", "note.add_page")):
        win._on_command(cmd)
        win.page_title_in.setText(title)
    win.page_list.setCurrentRow(0)
    win._on_command("note.add_subpage")
    win.page_title_in.setText("Z3")
    start = _titles(win)
    assert start == ["Z", "  Z1", "  Z2", "  Z3", "An", "  An1", "Kho"]
    win.sort_section_pages("title")
    assert _titles(win) == ["An", "  An1", "Kho", "Z", "  Z1", "  Z2", "  Z3"]
    win.canvas.setFocus()
    win._smart_undo_ink()
    assert _titles(win) == start
    win._page_idx = 4
    win.toggle_pin_page()
    assert _titles(win) == ["An", "  An1", "Z", "  Z1", "  Z2", "  Z3", "Kho"]


# ── Protected sections ──


def _with_secret(win, tmp_path) -> None:
    win._nb["sections"].append({"id": "luong", "title": "Lương", "pages": []})
    win._sec_idx = 1
    win._refresh_nav()
    win._cur_page()["blocks"] = [
        {"id": "b", "x": 40.0, "y": 40.0, "w": 320.0, "title": "Giám đốc", "body": "LUONG 95 trieu", "tag": "todo"},
        {"id": "c", "x": 40.0, "y": 240.0, "w": 320.0, "title": "ảnh", "body": "", "image_name": win._store_file("luong.png", b"ANH-MAT")},
    ]
    win._on_command("note.add_page")
    win._cur_page()["title"] = "TRANG DA XOA"
    win.delete_current_page()


def _exports(win, tmp_path: Path) -> str:
    out = tmp_path / f"exports{len(list(tmp_path.iterdir()))}"
    win.export_notebook_html(out / "n.html")
    win.export_notebook_docx(out / "n.docx")
    win.export_markdown_vault(out / "md")
    win.export_notebook_json_backup_and_restore(out / "b.json")
    win.on_export_pdf(out / "p.pdf")
    word = zipfile.ZipFile(out / "n.docx").read("word/document.xml").decode()
    plain = "".join(p.read_text("utf-8") for p in out.rglob("*") if p.suffix in (".html", ".md", ".json"))
    return word + plain + _pdf_text(out / "p.pdf")


def test_a_protected_section_is_unreadable_without_the_password(make, fonts, tmp_path):
    win = make()
    _with_secret(win, tmp_path)
    secrets = ("LUONG 95", "Giám đốc", "TRANG DA XOA", base64.b64encode(b"ANH-MAT").decode())
    assert win.set_section_password("mật khẩu", sec_idx=1)
    assert win.is_section_locked(1) and not win.undo_notebook()
    path = tmp_path / "mk.hnote"
    win.on_save_file(path)
    for owner in (win, make()):
        if owner is not win:
            owner.open_document_path(path)
        for text in (_in_file(path), json.dumps(owner._nb, ensure_ascii=False), _exports(owner, tmp_path)):
            assert not any(s in text for s in secrets)
        owner._on_search("trieu")
        assert owner.search_results_list.count() == 0
        assert not [t for t in owner._refresh_tag_summary() if "Giám" in t["label"]]
        assert owner.build_tag_summary() == [] or all(t["section"] != "Lương" for t in owner.build_tag_summary())
    assert not owner.unlock_section("sai", sec_idx=1)
    assert owner.unlock_section("mật khẩu", sec_idx=1)
    text = json.dumps(owner._nb, ensure_ascii=False)
    assert all(s in text for s in secrets) and not owner._dirty
    # open here, but still protected in the file and in the copy kept for a crash
    owner._sec_idx = 1
    owner._refresh_nav()
    _body(owner, 0).setPlainText("LUONG 95 va THUONG 20")
    owner.on_save_file(path)
    owner.write_recovery_copy(tmp_path / "copy.hnote")
    assert "THUONG 20" not in _in_file(path) + _in_file(tmp_path / "copy.hnote")
    third = make()
    third.on_load_file(path)
    assert third.unlock_section("mật khẩu", sec_idx=1) and "THUONG 20" in json.dumps(third._nb)
    assert third._nb["sections"][1]["pages"][0]["blocks"][0]["body"] == "LUONG 95 va THUONG 20"
    assert third.remove_section_password("mật khẩu", sec_idx=1)
    third.on_save_file(path)
    assert "THUONG 20" in _in_file(path)


def test_a_locked_section_cannot_be_changed_or_emptied(make, tmp_path):
    win = make()
    _with_secret(win, tmp_path)
    win.set_section_password("x", sec_idx=1)
    win._sec_idx = 1
    win._refresh_nav()
    before = copy.deepcopy(win._nb)
    for cmd in ("note.add_block", "note.add_page", "note.add_subpage", "note.del_page", "note.clear_ink", "note.rule_grid", "note.page_template"):
        win._on_command(cmd)
    assert not win.set_section_password("mine", sec_idx=1) and win.merge_sections(1, 0) == 0
    win._sec_idx = win._page_idx = 0
    assert not win.move_page_to_section(1) and not win.copy_page_to_section(1)
    assert win._nb == before


def test_sections_protected_by_older_versions_open_and_become_encrypted(make, tmp_path):
    import hashlib

    from cryptography.hazmat.primitives.ciphers.aead import AESGCM

    pages = [{"id": "p", "title": "Trang cũ", "blocks": [{"id": "b", "x": 1.0, "y": 1.0, "w": 200.0, "title": "", "body": "NOI DUNG CU"}]}]
    key = state.SectionKey("cũ", b"0" * 16, state.OLD_ITERATIONS)
    text = lambda b: base64.b64encode(b).decode()  # noqa: E731
    nb = {
        "title": "Cũ",
        "sections": [
            {"id": "a", "title": "Băm", "password_hash": "muoi:" + hashlib.sha256("muoi:cũ".encode()).hexdigest(), "pages": copy.deepcopy(pages)},
            {
                "id": "b", "title": "AES", "locked": True, "lock_salt_b64": text(b"0" * 16), "lock_nonce_b64": text(b"1" * 12),
                "encrypted_pages_b64": text(AESGCM(key._key).encrypt(b"1" * 12, json.dumps(pages).encode(), b"b")),
                "pages": [{"id": "locked_b", "title": "Phần đã khóa mật khẩu", "blocks": []}],
            },
        ],
    }  # fmt: skip
    path = tmp_path / "cu.hnote"
    hms_office_core.onote_write_hnote_json(json.dumps(nb), str(path))
    win = make()
    win.on_load_file(path)
    assert win.is_section_locked(0) and win.is_section_locked(1)
    assert "NOI DUNG CU" not in json.dumps(win._nb)
    win.on_save_file(path)  # nothing may get lost before the password is given
    win.on_load_file(path)
    for i in (0, 1):
        assert not win.unlock_section("sai", sec_idx=i) and win.unlock_section("cũ", sec_idx=i)
        assert win._nb["sections"][i]["pages"][0]["blocks"][0]["body"] == "NOI DUNG CU"
        assert len(win._nb["sections"][i]["pages"]) == 1
    win.on_save_file(path)
    assert "NOI DUNG CU" not in _in_file(path)
    win.on_load_file(path)
    assert win.unlock_section("cũ", sec_idx=0) and win.unlock_section("cũ", sec_idx=1)


def test_setting_a_password_warns_that_it_cannot_be_recovered(make, monkeypatch):
    win = make()
    warned, typed = [], iter(["một", "hai", "một", "một"])
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: warned.append(text) or QMessageBox.StandardButton.Cancel)
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: (next(typed), True))
    assert win._ask_new_password() == "" and "KHÔNG AI CÓ THỂ LẤY LẠI" in warned[0]
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: warned.append(text) or QMessageBox.StandardButton.Ok)
    assert win._ask_new_password() == "" and "không giống nhau" in warned[-1]
    assert win._ask_new_password() == "một"


# ── Two computers ──


def test_a_colleagues_change_keeps_my_page_and_protected_sections(make, tmp_path):
    host, guest = make(), make()
    _with_secret(host, tmp_path)
    host.set_section_password("pw", sec_idx=1)
    guest.apply_lan_snapshot(json.loads(json.dumps(host.serialize_lan_snapshot())))
    assert guest.is_section_locked(1)
    assert guest.unlock_section("pw", sec_idx=1) and host.unlock_section("pw", sec_idx=1)
    guest._sec_idx, guest._page_idx = 1, 0
    guest._refresh_nav()
    host._sec_idx, host._page_idx = 1, 0
    host._refresh_nav()
    _body(host, 0).setPlainText("THUONG 20")
    sent = json.dumps(host.serialize_lan_snapshot())
    assert "THUONG 20" not in sent and sent == json.dumps(host.serialize_lan_snapshot())
    guest.apply_lan_snapshot(json.loads(sent))
    assert guest._sec_idx == 1 and _blocks(guest)[0][1] == "THUONG 20"
    assert not guest.undo_notebook()
    assert json.dumps(guest.serialize_lan_snapshot()["sections"]) == json.dumps(host.serialize_lan_snapshot()["sections"])
