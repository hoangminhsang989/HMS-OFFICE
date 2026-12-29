"""The commands known from Word, PowerPoint, Publisher, OneNote, Outlook, Access and Acrobat, as a user runs them."""

from __future__ import annotations

import datetime as dt
import importlib
from pathlib import Path
import xml.dom.minidom
import zipfile

import fitz
import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QImage, QPainter, QTextCursor
from PySide6.QtWidgets import QFileDialog, QInputDialog, QMessageBox

from hms_office.common import i18n
from hms_office.common.forms import FormDialog
from hms_office.common.ribbon import RibbonCommandDef

APPS = {"werd": "Werd", "ppoint": "PPoint", "publi": "Publi", "onote": "ONote", "outlok": "Outlok", "axess": "Axess", "epdf": "EPdf"}


@pytest.fixture
def said(monkeypatch) -> list[str]:
    """Every message the user gets; a question is answered with yes."""
    texts: list[str] = []
    for kind in ("information", "warning"):
        monkeypatch.setattr(QMessageBox, kind, lambda *a, **_k: texts.append(a[2]) or QMessageBox.StandardButton.Ok)
    monkeypatch.setattr(QMessageBox, "question", lambda *a, **_k: texts.append(a[2]) or QMessageBox.StandardButton.Yes)
    return texts


@pytest.fixture
def start(qtbot, tmp_path, monkeypatch, said):
    monkeypatch.setattr(i18n, "_ACTIVE_LANGUAGE", "vi")
    monkeypatch.setenv("APPDATA", str(tmp_path / "appdata"))

    def new(app: str):
        module = importlib.import_module(f"hms_office.{app}.app")
        cls = next(c for n, c in vars(module).items() if n.endswith("MainWindow") and n != "OfficeAppMainWindow")
        win = cls(db_path=tmp_path / "x.db") if app == "outlok" else cls()
        win._lang = "vi"
        win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
        win.resize(1366, 800)
        win.show()
        win.confirm_close_if_dirty = lambda **_k: True
        qtbot.addWidget(win)
        return win

    return new


@pytest.fixture
def press(monkeypatch):
    """Press a button and fill in its dialog; what is not named keeps what the dialog offers."""

    def run(win, cmd: str, **answers) -> None:
        module = importlib.import_module(type(win).__module__.replace(".app", ".extras"))

        def ask(parent, title, fields, *, lang, note="", ok=""):
            values = FormDialog(parent, title, fields, lang=lang, note=note, ok=ok).values()
            assert set(answers) <= set(values), title
            return {**values, **answers}

        monkeypatch.setattr(module, "ask_form", ask)
        win._on_command(cmd)

    return run


def _commands(win) -> list[RibbonCommandDef]:
    tabs, quick = win.build_ribbon_defs("vi")
    return [c for t in tabs for g in t.groups for c in g.commands] + list(quick)


@pytest.mark.parametrize("app", APPS)
def test_every_button_has_a_picture_and_does_something(start, app):
    win = start(app)
    source = "".join(p.read_text(encoding="utf-8") for p in Path(importlib.import_module(f"hms_office.{app}").__file__).parent.glob("*.py"))
    known = set(win._ribbon_actions()) if app != "epdf" else set()
    icons = {p.stem for folder in Path(__file__).parents[2].glob("**/icons/commands") for p in folder.glob("*.svg")}
    for cmd in _commands(win):
        assert cmd.icon_key in icons, (cmd.cmd_id, cmd.icon_key)
        assert cmd.cmd_id in known or cmd.menu_builder or cmd.checkable or f'startswith("{cmd.cmd_id.rpartition("_")[0]}_")' in source or source.count(f'"{cmd.cmd_id}"') > 1, cmd.cmd_id


# ── HMS-EDOC ────────────────────────────────────────────────────────────────


def _write(win, text: str, at: int = 0) -> None:
    win.editor.setPlainText(text)
    _go(win, at)


def _go(win, block: int) -> None:
    win.editor.setTextCursor(QTextCursor(win.editor.document().findBlockByNumber(block)))


def _again(win, tmp_path: Path):
    """The document after saving and opening it."""
    path = tmp_path / "again.docx"
    win.on_save_file(path)
    win.on_load_file(path)
    return win.editor.document()


def test_paragraph_dialog_and_undo_in_one_step(start, press, tmp_path):
    win = start("werd")
    _write(win, "Một\nHai\nBa")
    cur = win.editor.textCursor()
    cur.movePosition(QTextCursor.MoveOperation.End, QTextCursor.MoveMode.KeepAnchor)
    win.editor.setTextCursor(cur)
    press(win, "werd.paragraph", align="justify", left=2.0, right=1.0, special="hang", by=1.0, before=6.0, after=12.0, rule="exact", lines=20.0)
    blocks = [win.editor.document().findBlockByNumber(n).blockFormat() for n in range(3)]
    assert all(b.bottomMargin() == 12 and b.alignment() & Qt.AlignmentFlag.AlignJustify for b in blocks)
    form = _again(win, tmp_path).findBlockByNumber(1).blockFormat()
    para = [b for b in win.to_document_model()["blocks"] if b["kind"] == "paragraph"][1]
    assert abs(para["indent_twips"] - 1134) <= 1 and abs(para["hanging_twips"] - 567) <= 1
    assert form.topMargin() == 6 and form.lineHeightType() == 2
    _write(win, "Một\nHai")
    win.editor.selectAll()
    press(win, "werd.paragraph", after=30.0)
    win.editor.undo()
    assert [win.editor.document().findBlockByNumber(n).blockFormat().bottomMargin() for n in range(2)] == [0, 0]


def test_table_tools(start, press, said, tmp_path):
    from hms_office.werd.extras import cell_text

    win = start("werd")
    press(win, "werd.t_sort")
    assert "bảng" in said[-1]
    table = win.editor.textCursor().insertTable(4, 2)
    for r, row in enumerate([("Tên", "Tiền"), ("Táo", "1.200"), ("Cam", "15.000"), ("Xoài", "900,5")]):
        for c, text in enumerate(row):
            table.cellAt(r, c).firstCursorPosition().insertText(text)

    def stand(r: int, c: int) -> None:
        win.editor.setTextCursor(table.cellAt(r, c).firstCursorPosition())

    stand(1, 1)
    press(win, "werd.t_sort", down=True)
    assert [cell_text(table, r, 0) for r in range(4)] == ["Tên", "Cam", "Táo", "Xoài"]
    stand(3, 0)
    press(win, "werd.t_row_below")
    stand(4, 1)
    press(win, "werd.t_formula")
    assert cell_text(table, 4, 1) == "17.100,5"
    stand(4, 0)
    press(win, "werd.t_row_above")
    assert table.rows() == 6 and cell_text(table, 4, 0) == ""
    press(win, "werd.t_del_row")
    press(win, "werd.t_cols", c0=8.0, c1=4.0)
    cur = table.cellAt(0, 0).firstCursorPosition()
    cur.setPosition(table.cellAt(0, 1).lastPosition(), QTextCursor.MoveMode.KeepAnchor)
    win.editor.setTextCursor(cur)
    press(win, "werd.t_merge")
    again = next(f for f in _again(win, tmp_path).rootFrame().childFrames())
    assert again.cellAt(0, 0).columnSpan() == 2 and cell_text(again, 4, 1) == "17.100,5"


@pytest.mark.parametrize(
    ("text", "value"),
    [("1.200.000 đ", 1200000), ("1,200.50", 1200.5), ("12,5%", 12.5), ("0,125", 0.125), ("-3", -3), ("(4)", -4), ("abc", None), ("", None), ("1.500", 1500)],
)
def test_numbers_as_people_write_them(text, value):
    from hms_office.werd.extras import number_of

    assert number_of(text) == value


def _printed(win, page: int = 0) -> tuple[QImage, int]:
    from hms_office.werd.printing import Pages

    pages = Pages(win.to_document_model())
    size = pages.pages[page].section
    image = QImage(int(size.width), int(size.height), QImage.Format.Format_RGB32)
    image.fill(QColor("white"))
    painter = QPainter(image)
    pages.paint(painter, page)
    painter.end()
    return image, len(pages.pages)


def _ink(image: QImage, want=lambda c: c.lightness() < 140) -> tuple[int, int, int, int]:
    """Left, top, right and bottom of what is drawn."""
    spots = [(x, y) for y in range(image.height()) for x in range(0, image.width()) if want(image.pixelColor(x, y))]
    assert spots
    xs, ys = [x for x, _ in spots], [y for _, y in spots]
    return min(xs), min(ys), max(xs), max(ys)


def test_print_keeps_distances_borders_and_hides_hidden_text(start, press):
    win = start("werd")
    _write(win, "Một dòng")
    left, top, *_rest = _ink(_printed(win)[0])
    press(win, "werd.paragraph", left=2.54, before=36.0)
    moved = _ink(_printed(win)[0])
    assert abs(moved[0] - left - 96) <= 2 and abs(moved[1] - top - 48) <= 2
    press(win, "werd.para_border", style="double", color="#C00000")
    red = _ink(_printed(win)[0], lambda c: c.red() > 150 and c.green() < 90)
    assert red[0] < moved[0] and red[2] > moved[2]
    press(win, "werd.para_border", style="")
    win.editor.selectAll()
    press(win, "werd.font_more", hidden=True)
    image, _n = _printed(win)
    assert all(image.pixelColor(x, y).lightness() > 200 for y in range(0, image.height(), 3) for x in range(0, image.width(), 3))


def test_page_setup_prints_as_chosen(start, press, said):
    win = start("werd")
    _write(win, "Giữa trang")
    press(win, "werd.page_setup", paper="A5", wide=True, valign="center", margin_left_twips=5.0)
    image, _n = _printed(win)
    left, top, _right, bottom = _ink(image)
    assert image.width() > image.height() and abs(left - 5.0 / 2.54 * 96) <= 4
    assert abs((top + bottom) / 2 - image.height() / 2) < 12
    press(win, "werd.page_setup", margin_left_twips=20.0)
    assert "Lề quá rộng" in said[-1] and win._page_setup["margin_left_twips"] == round(5 * 1440 / 2.54)


def test_tab_leaders_and_checkbox_survive_saving(start, press, tmp_path):
    win = start("werd")
    _write(win, "Chương 1\t12")
    press(win, "werd.tabs", at=10.0, align="right", leader="dot")
    press(win, "werd.tabs", at=14.0, align="left", leader="")
    win.editor.moveCursor(QTextCursor.MoveOperation.End)
    press(win, "werd.checkbox", label="Đồng ý")
    _again(win, tmp_path)
    stops = win._tab_stops(win.editor.document().firstBlock())
    assert [(round(t["pos_twips"] / 567), t["align"], t["leader"]) for t in stops] == [(10, "right", "dot"), (14, "left", "")]
    assert "☐" in win.editor.toPlainText() and "Đồng ý" in win.editor.toPlainText()


# ── HMS-ESHOW and HMS-EPRINT ────────────────────────────────────────────────


def test_custom_show_goes_in_its_own_order(start, qtbot):
    from hms_office.ppoint.canvas import SlideShowWindow

    win = start("ppoint")
    while len(win._deck["slides"]) < 4:
        win._on_command("ppt.new_slide")
    show = SlideShowWindow(win._deck, 0, None, order=[3, 1])
    qtbot.addWidget(show)
    assert show._numbers[show._idx] == 3
    show._run_action("nextslide")
    assert show._numbers[show._idx] == 1
    show._run_action("previousslide")
    assert show._numbers[show._idx] == 3


def test_ready_made_publications_speak_vietnamese_and_can_be_saved(start, press, tmp_path):
    win = start("publi")
    press(win, "pub.tpl_invoice", company="Công ty Ánh Dương")
    invoice = str(win._pub_doc)
    press(win, "pub.tpl_calendar", month=2, year=2027, title="Tết")
    calendar = str(win._pub_doc)
    assert "Công ty Ánh Dương" in invoice and "Invoice" not in invoice
    assert "Tết" in calendar and "February" not in calendar
    path = tmp_path / "x.hpub"
    win.on_save_file(path)
    pages = len(win._pub_doc["pages"])
    win.on_load_file(path)
    assert len(win._pub_doc["pages"]) == pages


# ── HMS-ENOTE ───────────────────────────────────────────────────────────────


def test_journal_opens_the_same_page_all_day(start, press):
    win = start("onote")
    press(win, "note.daily")
    page = win._cur_page()
    assert f"{dt.date.today():%d/%m/%Y}" in page["title"]
    win._go_to(0, 0)
    press(win, "note.daily")
    assert win._cur_page() is page


def test_pages_that_link_here_and_replacing_everywhere(start, press, said, monkeypatch):
    win = start("onote")
    press(win, "note.cornell", topic="Tế bào")
    press(win, "note.kanban")
    win._cur_page()["blocks"][0]["body"] = "Đọc [[tế bào]]"
    win._cur_page()["blocks"][1]["table_rows"] = [["Tế bào", "1"]]
    win._on_mutated()
    lists = []
    monkeypatch.setattr(win, "_pick_page", lambda _title, rows, _nothing: lists.append([r[0] for r in rows]))
    win._go_to(win._sec_idx, win._page_idx - 1)
    press(win, "note.backlinks")
    assert len(lists[0]) == 1 and lists[0][0].startswith("Bảng công việc")
    press(win, "note.recent")
    assert any(r.split()[2:4] == ["Tế", "bào"] for r in lists[1])
    press(win, "note.replace_all", find="tế bào", put=r"C:\new")
    assert "3 chỗ trên 2 trang" in said[-1] and win._cur_page()["title"] == r"C:\new"


def test_whole_notebook_as_book_and_pdf(start, press, tmp_path, monkeypatch, said):
    win = start("onote")
    press(win, "note.cornell", topic="Sinh học <1>")
    win._cur_page()["blocks"][1].update(body="Nội dung & bảng", table_rows=[["A", "B<"], ["1", "2"]])
    win._on_mutated()
    for cmd, name in (("note.book_epub", "s.epub"), ("note.book_pdf", "s.pdf")):
        monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *_a, n=name, **_k: (str(tmp_path / n), ""))
        press(win, cmd)
    with zipfile.ZipFile(tmp_path / "s.epub") as book:
        for name in book.namelist():
            if name.endswith((".xhtml", ".opf", ".xml")):
                xml.dom.minidom.parseString(book.read(name))
        assert b"dcterms:modified" in book.read("OEBPS/content.opf")
        assert any("Nội dung &amp; bảng" in book.read(n).decode() for n in book.namelist() if "chap_" in n)
    with fitz.open(tmp_path / "s.pdf") as pdf:
        assert "Sinh học <1>" in "".join(p.get_text() for p in pdf)


def test_locked_section_stays_out_of_lists_and_books(start, press, tmp_path, monkeypatch, said):
    win = start("onote")
    press(win, "note.daily")
    win._cur_page()["blocks"][0]["body"] = "BÍ MẬT"
    win._on_mutated()
    monkeypatch.setattr(QInputDialog, "getText", lambda *_a, **_k: ("mk", True))
    press(win, "note.lock_section")
    assert win.is_section_locked()
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *_a, **_k: (str(tmp_path / "s.epub"), ""))
    press(win, "note.book_epub")
    with zipfile.ZipFile(tmp_path / "s.epub") as book:
        assert not any("BÍ MẬT".encode() in book.read(n) for n in book.namelist())
    press(win, "note.lock_section")
    assert not win.is_section_locked() and win._cur_page()["blocks"][0]["body"] == "BÍ MẬT"


# ── HMS-EMAIL ───────────────────────────────────────────────────────────────


def test_attachments_of_several_mails_do_not_replace_each_other(start, press, tmp_path, monkeypatch):
    win = start("outlok")
    ids = []
    for n in (b"mot", b"hai"):
        ids.append(win.store.add_message(folder="Inbox", subject="Hóa đơn", sender="a@b.vn", recipients="toi@c.vn", body=""))
        win.store.set_attachments(ids[-1], [("hoa don.pdf", n)])
    out = tmp_path / "ra"
    out.mkdir()
    (out / "hoa don.pdf").write_bytes(b"cua toi")
    monkeypatch.setattr(win, "selected_message_ids", lambda: ids)
    monkeypatch.setattr(QFileDialog, "getExistingDirectory", lambda *_a, **_k: str(out))
    press(win, "ol.save_attachments")
    assert sorted(p.read_bytes() for p in out.iterdir()) == [b"cua toi", b"hai", b"mot"]


def test_away_dialog(start, press, said):
    win = start("outlok")
    press(win, "ol.out_of_office", enabled=True, until="31/02/2027")
    assert "Ngày không đúng" in said[-1] and not win.store.get_ooo_settings()["enabled"]
    press(win, "ol.out_of_office", enabled=True, until="5/1/2027")
    assert win.store.get_ooo_settings()["until"] == "2027-01-05"
    press(win, "ol.out_of_office", enabled=False)
    assert not win.store.get_ooo_settings()["enabled"]


def test_conversations_show_one_line(start, press):
    win = start("outlok")
    win.store.conn.execute("DELETE FROM messages")
    for subject in ("Họp", "Re: Họp", "Khác"):
        win.store.add_message(folder="Inbox", subject=subject, sender="a@b.vn", recipients="toi@c.vn", body="")
    win._refresh_mail()
    press(win, "ol.conversations")
    assert win.msg_list.count() == 2
    press(win, "ol.conversations")
    assert win.msg_list.count() == 3


# ── HMS-EDATA ───────────────────────────────────────────────────────────────


@pytest.fixture
def data(start):
    win = start("axess")
    win.db.conn.executescript(
        """CREATE TABLE khach (id INTEGER PRIMARY KEY, ten TEXT, tuoi INTEGER);
        CREATE TABLE don (id INTEGER PRIMARY KEY, khach_id INTEGER REFERENCES khach(id));
        INSERT INTO khach(ten, tuoi) VALUES ('An', 20), ('Bình', 30), ('An', 40);
        INSERT INTO don(khach_id) VALUES (1), (3);"""
    )
    win._refresh_objects()
    win._cur_table = "khach"
    return win


def test_duplicates_and_unmatched(data, press, said):
    press(data, "ax.duplicates", a="ten")
    assert data._last_sql_rows == [["An", 2]]
    press(data, "ax.unmatched")  # offers the relation of the tables
    assert [r[1] for r in data._last_sql_rows] == ["Bình"]
    press(data, "ax.dedupe", a="ten")
    assert "1 dòng trùng" in said[-2] and "bảng khác" in said[-1]
    assert data.db.conn.execute("SELECT COUNT(*) FROM khach").fetchone()[0] == 3
    data.db.conn.execute("DELETE FROM don WHERE khach_id = 3")
    press(data, "ax.dedupe", a="ten")
    assert [r[0] for r in data.db.conn.execute("SELECT id FROM khach")] == [1, 2]


def test_rules_stop_wrong_values(data, press, said):
    import sqlite3

    press(data, "ax.rule", column="tuoi", kind="between", value="25;60", message="Tuổi từ 25 đến 60")
    assert "1 dòng có sẵn" in said[-1] and "Tuổi từ 25 đến 60" in said[-1]
    with pytest.raises(sqlite3.IntegrityError, match="Tuổi từ 25 đến 60"):
        data.db.conn.execute("INSERT INTO khach(ten, tuoi) VALUES ('Cũ', 90)")
    press(data, "ax.rule", column="tuoi", kind="")
    data.db.conn.execute("INSERT INTO khach(ten, tuoi) VALUES ('Cũ', 90)")
    press(data, "ax.unique", column="ten")
    assert "đang có giá trị trùng" in said[-1]
    data.db.create_index("khach", "tuoi")  # a plain one is there already
    press(data, "ax.unique", column="tuoi")
    with pytest.raises(sqlite3.IntegrityError):
        data.db.conn.execute("INSERT INTO khach(ten, tuoi) VALUES ('Mới', 90)")


@pytest.mark.parametrize(
    ("kind", "value", "rule"),
    [(">=", "18", ">= 18"), ("<=", "2,5", "<= 2.5"), ("between", "1;5", "BETWEEN 1 AND 5"), ("between", "1", ""), ("in", "Nam; Nữ", "IN ('Nam', 'Nữ')"), ("like", "O'B", "LIKE '%O''B%'"), (">=", " ", "")],
)
def test_rule_from_what_was_typed(kind, value, rule):
    from hms_office.axess.extras import rule_text

    assert rule_text(kind, value) == rule


# ── HMS-EPDF ────────────────────────────────────────────────────────────────


def test_signing_with_a_certificate_file(start, tmp_path, monkeypatch, said):
    from hms_office.epdf.pdf_engine import PdfDocumentEngine

    pdf = tmp_path / "a.pdf"
    with fitz.open() as doc:
        doc.new_page().insert_text((72, 72), "Hop dong")
        doc.save(pdf)
    cert = PdfDocumentEngine.generate_self_signed_p12(tmp_path / "toi.pfx", "Nguyen Van An", "mk")
    win = start("epdf")
    win.on_load_file(pdf)
    out = tmp_path / "ky.pdf"
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *_a, **_k: (str(cert), ""))
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *_a, **_k: (str(out), ""))
    monkeypatch.setattr(QInputDialog, "getText", lambda *_a, **_k: ("sai", True))
    win._on_ribbon_cmd("epdf.sign_pfx")
    assert "Sai mật khẩu" in said[-1] and not out.exists()
    monkeypatch.setattr(QInputDialog, "getText", lambda *_a, **_k: ("mk", True))
    win._on_ribbon_cmd("epdf.sign_pfx")
    seal = win.verify_pades_byterange(out)
    assert seal["signed"] and seal["valid"] and seal["signer"] == "Nguyen Van An"


def test_ocr_of_all_pages_leaves_text_pages_alone(start, tmp_path, monkeypatch, said):
    pdf = tmp_path / "a.pdf"
    with fitz.open() as doc:
        doc.new_page().insert_text((72, 72), "Co chu san")
        doc.new_page()
        doc.new_page()
        doc.save(pdf)
    win = start("epdf")
    win.on_load_file(pdf)
    done = []
    monkeypatch.setattr(win.engine, "ocr_page_to_searchable", lambda page, **_k: done.append(page) or {"word_count": 5, "text": ""})
    win._on_ribbon_cmd("epdf.ocr_all")
    assert done == [1, 2] and "10 từ trên 2/2" in said[-1]
