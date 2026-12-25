"""HMS-EDOC with the files and habits of a normal office day."""

from __future__ import annotations

import base64
import json
from pathlib import Path
import re
import zipfile

import fitz
import pytest
from PySide6.QtCore import QEventLoop, QMimeData, QTimer, Qt
from PySide6.QtGui import QColor, QImage, QKeyEvent, QTextCursor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QInputDialog, QMessageBox

import hms_office_core
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.werd.app import WerdMainWindow

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml"


@pytest.fixture
def win(tmp_path):
    QApplication.instance() or QApplication([])
    paths = SuiteRuntimePaths("werd", tmp_path, tmp_path, tmp_path / "data", False)
    window = WerdMainWindow(runtime_paths=paths)
    yield window
    window._dirty = False
    window.close()


def _p(text: str, props: str = "", run: str = "") -> str:
    return f'<w:p><w:pPr>{props}</w:pPr><w:r><w:rPr>{run}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def _num(level_text: str, no: int, fmt: str = "decimal") -> str:
    return (
        f'<w:abstractNum w:abstractNumId="{no}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>'
        f'<w:lvlText w:val="{level_text}"/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum>'
    )


SECTION = '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>'
HEADER = _p("CÔNG TY HOÀNG MINH", '<w:jc w:val="center"/>', '<w:b/><w:color w:val="C00000"/>') + _p("12 Lý Thường Kiệt", '<w:jc w:val="right"/>', "<w:i/>")
FOOTER = (
    '<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t xml:space="preserve">Trang </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
    '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>7</w:t></w:r>'
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
)
BODY = (
    '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="5000"/></w:tblGrid><w:tr>'
    f'<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>{_p("ỦY BAN", "<w:jc w:val=\"center\"/>")}{_p("SỞ NỘI VỤ", "<w:jc w:val=\"center\"/>", "<w:b/>")}</w:tc>'
    '<w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>'
    f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{_p("TRONG CÙNG")}</w:tc></w:tr></w:tbl>'
    f'{_p("Độc lập", "", "<w:i/>")}</w:tc></w:tr></w:tbl>'
    + _p("Bổ nhiệm ông A.", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    + _p("Có hiệu lực ngay.", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
    + _p("Kính gửi: Ban Giám đốc.", "", "<w:b/>")
)


def _docx(path: Path, body: str = BODY, *, extra: dict[str, str | bytes] | None = None, rels: str = "", section: str = SECTION) -> Path:
    parts: dict[str, str | bytes] = {
        "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
        f'<Override PartName="/word/document.xml" ContentType="{MAIN}.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="{MAIN}.numbering+xml"/><Override PartName="/word/header1.xml" ContentType="{MAIN}.header+xml"/><Override PartName="/word/footer1.xml" ContentType="{MAIN}.footer+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>',
        "word/_rels/document.xml.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="{REL}/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="{REL}/header" Target="header1.xml"/><Relationship Id="rId4" Type="{REL}/footer" Target="footer1.xml"/>{rels}</Relationships>',
        "word/document.xml": f"<w:document {W}><w:body>{body}{section}</w:body></w:document>",
        "word/numbering.xml": f'<w:numbering {W}>{_num("Điều %1.", 0)}<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
        "word/header1.xml": f"<w:hdr {W}>{HEADER}</w:hdr>",
        "word/footer1.xml": f"<w:ftr {W}>{FOOTER}</w:ftr>",
        **(extra or {}),
    }
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _part(path: Path, name: str = "word/document.xml") -> str:
    return zipfile.ZipFile(path).read(name).decode("utf-8")


def _shown(xml: str) -> str:
    return re.sub(r"<[^>]+>", "", re.sub(r"</w:p>", "\n", xml))


def _read(path: Path) -> dict:
    return json.loads(hms_office_core.word_read_docx_bytes_json(path.read_bytes()))


def _type(win: WerdMainWindow, text: str) -> None:
    for ch in text:
        if ch == "\n":
            QTest.keyClick(win.editor, Qt.Key.Key_Return)
        elif ch == "\b":
            QTest.keyClick(win.editor, Qt.Key.Key_Backspace)
        else:
            QApplication.sendEvent(win.editor, QKeyEvent(QKeyEvent.Type.KeyPress, 0, Qt.KeyboardModifier.NoModifier, ch))


def _select(win: WerdMainWindow, text: str) -> QTextCursor:
    cur = win.editor.document().find(text)
    assert not cur.isNull()
    win.editor.setTextCursor(cur)
    return cur


def _save_as(win: WerdMainWindow, path: Path) -> Path:
    win.on_save_file(path)
    return path


# -- a file from Word, a small edit, save


def test_a_small_edit_changes_nothing_else_in_a_word_file(win, tmp_path):
    src = _docx(tmp_path / "quyết định.docx")
    win.open_document_path(src)
    before = _part(src)
    cur = _select(win, "Ban Giám đốc")
    cur.insertText("Hội đồng")
    assert win.save_document()
    after = _part(src)
    assert "Kính gửi: Hội đồng." in _shown(after)
    # The letterhead with its inner table, borderless, each line in its own format
    table = lambda xml: xml[xml.index("<w:tbl>") : xml.rindex("</w:tbl>")].replace("<w:rPr></w:rPr>", "<w:rPr/>").replace("<w:pPr></w:pPr>", "<w:pPr/>")  # noqa: E731
    assert table(after) == table(before)
    assert _part(src, "word/header1.xml").count("C00000") == 1 and 'w:val="right"' in _part(src, "word/header1.xml")
    assert "PAGE" in _part(src, "word/footer1.xml")
    assert "Điều %1." in _part(src, "word/numbering.xml")
    assert after.count('<w:numId w:val="1"/>') == 2


def test_an_inner_table_and_mixed_formats_are_shown(win, tmp_path):
    win.open_document_path(_docx(tmp_path / "a.docx"))
    text = win.editor.toPlainText()
    assert all(part in text for part in ("ỦY BAN", "SỞ NỘI VỤ", "TRONG CÙNG", "Độc lập"))
    assert _select(win, "SỞ NỘI VỤ").charFormat().fontWeight() > 500
    assert _select(win, "ỦY BAN").charFormat().fontWeight() <= 500


def test_an_edit_in_a_cell_keeps_the_other_formats_of_the_cell(win, tmp_path):
    src = _docx(tmp_path / "a.docx")
    win.open_document_path(src)
    _select(win, "ỦY BAN").insertText("BỘ TÀI CHÍNH")
    assert win.save_document()
    cell = _read(src)["blocks"][0]["rows"][0]
    runs = [run for block in cell[0]["blocks"] for run in block["runs"]]
    assert [(r["text"], bool(r.get("bold"))) for r in runs] == [("BỘ TÀI CHÍNH", False), ("SỞ NỘI VỤ", True)]
    assert any(block["kind"] == "table" for block in cell[1]["blocks"])
    assert _read(src)["blocks"][0]["no_borders"]


def test_a_new_header_text_reaches_the_file(win, tmp_path):
    src = _docx(tmp_path / "a.docx")
    win.open_document_path(src)
    win.header_edit.setText("PHÒNG KẾ TOÁN")
    assert win.save_document()
    assert _read(src)["header_text"] == "PHÒNG KẾ TOÁN"


def test_a_file_with_macros_keeps_them_and_a_docx_has_none(win, tmp_path):
    rel = '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
    src = _docx(tmp_path / "a.docm", extra={"word/vbaProject.bin": b"MACRO"}, rels=rel)
    win.open_document_path(src)
    _select(win, "Ban").insertText("Hội")
    assert win.save_document()
    assert zipfile.ZipFile(src).read("word/vbaProject.bin") == b"MACRO"
    assert "document.macroEnabled.main+xml" in _part(src, "[Content_Types].xml")
    plain = _save_as(win, tmp_path / "b.docx")
    assert "word/vbaProject.bin" not in zipfile.ZipFile(plain).namelist()
    assert "vbaProject" not in _part(plain, "word/_rels/document.xml.rels")
    assert "macroEnabled" not in _part(plain, "[Content_Types].xml")


def _with_formula(path: Path) -> Path:
    """A file with a formula and a style that the editor does not know."""
    rel = '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
    _docx(path, extra={"word/vbaProject.bin": b"MACRO"}, rels=rel) if path.suffix == ".docm" else _docx(path)
    with zipfile.ZipFile(path) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    formula = b'<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>E=mc</m:t></m:r></m:oMath></w:p>'
    body = parts["word/document.xml"]
    at = body.rindex(b"</w:tbl>") + len(b"</w:tbl>")
    parts["word/document.xml"] = body[:at] + formula + body[at:]
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return path


def test_a_colleagues_change_does_not_strip_the_word_file(win, tmp_path):
    src = _with_formula(tmp_path / "chung.docx")
    win.open_document_path(src)
    state = json.loads(json.dumps(win.serialize_lan_snapshot()))
    run = next(r for b in state["blocks"] for r in b.get("runs", ()) if "Ban Giám đốc" in r["text"])
    run["text"] = run["text"].replace("Ban Giám đốc", "Hội đồng")
    win._lan_show(json.dumps(state))
    win.set_dirty(True)
    assert win.save_document()
    assert "Hội đồng" in _shown(_part(src)) and "m:oMath" in _part(src)


@pytest.mark.parametrize("suffix", [".docx", ".dotx", ".docm"])
def test_a_copy_of_a_read_only_document_keeps_everything_when_saved_again(win, tmp_path, suffix):
    win.open_document_path(_with_formula(tmp_path / "a.docm"))
    copy = _save_as(win, tmp_path / f"b{suffix}")
    win._reload_in_place(copy)
    _select(win, "Ban Giám đốc").insertText("Hội đồng")
    _save_as(win, copy)
    assert "Hội đồng" in _shown(_part(copy)) and "m:oMath" in _part(copy)
    assert ("word/vbaProject.bin" in zipfile.ZipFile(copy).namelist()) == (suffix == ".docm")


# -- the text


def test_enter_after_a_page_break_and_after_a_heading_goes_on_normally(win, tmp_path):
    win.editor.setFocus()
    _type(win, "Một")
    win._on_command("werd.page_break")
    _type(win, "Hai\nBa\nBốn")
    win._on_command("werd.style_h1")
    _type(win, "\nthường")
    blocks = _read(_save_as(win, tmp_path / "a.docx"))["blocks"]
    assert [b["page_break_before"] for b in blocks] == [False, True, False, False, False]
    assert blocks[3]["style_id"] == "Heading1" and blocks[4]["style_id"] in ("", "Normal")


def test_rejecting_a_format_change_keeps_the_word(win):
    win.editor.setPlainText("Giá trị là 500 triệu đồng.")
    win._on_toggled("werd.track_changes", True)
    _select(win, "500 triệu")
    win._on_toggled("werd.bold", True)
    win._on_command("werd.reject_revs")
    assert win.editor.toPlainText() == "Giá trị là 500 triệu đồng."


def test_vietnamese_typing_with_track_changes(win):
    win._on_toggled("werd.track_changes", True)
    _type(win, "Vie\bê\bế\bệt")  # what a Telex keyboard program sends
    assert win.editor.toPlainText() == "Việt"


def test_two_pictures_with_the_same_name_stay_two_pictures(win, tmp_path):
    for color in ("#ff0000", "#0000ff"):
        img = QImage(8, 8, QImage.Format.Format_RGB32)
        img.fill(QColor(color))
        win.editor.insert_picture(img, "IMG_0001.png")
    media = _read(_save_as(win, tmp_path / "a.docx"))["media"]
    colors = {QImage.fromData(base64.b64decode(data)).pixelColor(3, 3).name() for data in media.values()}
    assert colors == {"#ff0000", "#0000ff"}


def test_a_picture_copied_to_another_document_comes_along(win, tmp_path):
    img = QImage(8, 8, QImage.Format.Format_RGB32)
    img.fill(QColor("#00aa00"))
    win.editor.insert_picture(img, "a.png")
    win.editor.selectAll()
    copied = win.editor.createMimeDataFromSelection()
    html = QMimeData()
    html.setHtml(copied.html())
    win._dirty = False
    win._handle_new_template("blank")
    win.editor.insertFromMimeData(html)
    assert len(win.to_document_model()["media"]) == 1
    # A web page has its pictures inside
    page = _save_as(win, tmp_path / "a.html")
    assert "data:image/png;base64," in page.read_text(encoding="utf-8")
    win.open_document_path(page)
    assert len(win.to_document_model()["media"]) == 1


def test_comments_and_footnotes_move_and_vanish_with_their_text(win, tmp_path, monkeypatch):
    win.editor.setPlainText("Đoạn một\nĐoạn hai cần xem\nĐoạn ba")
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("Xem lại số này", True))
    monkeypatch.setattr(QInputDialog, "getMultiLineText", lambda *a, **k: ("Xem lại số này", True))
    _select(win, "hai")
    win._on_command("werd.add_comment")
    cur = _select(win, "cần xem")
    cur.clearSelection()
    win.editor.setTextCursor(cur)
    win.add_footnote("Nguồn: kế toán")
    QTextCursor(win.editor.document()).insertText("Mới 1\nMới 2\n")
    paragraphs = _part(_save_as(win, tmp_path / "a.docx")).split("</w:p>")
    marked = [_shown(p) for p in paragraphs if "commentRangeStart" in p or "footnoteReference" in p]
    assert marked == ["Đoạn hai cần xem"]
    cur = _select(win, "Đoạn hai")
    cur.select(QTextCursor.SelectionType.BlockUnderCursor)
    cur.removeSelectedText()
    xml = _part(_save_as(win, tmp_path / "b.docx"))
    assert "commentRangeStart" not in xml and "footnoteReference" not in xml


def test_two_numbered_lists_count_for_themselves(win, tmp_path):
    win.editor.setPlainText("a1\na2\nGiữa\nb1\nb2")
    for text in ("a1\na2", "b1\nb2"):
        start = win.editor.toPlainText().index(text)
        cur = win.editor.textCursor()
        cur.setPosition(start)
        cur.setPosition(start + len(text), QTextCursor.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        win._on_command("werd.numbering")
    ids = re.findall(r'<w:numId w:val="(\d+)"', _part(_save_as(win, tmp_path / "a.docx")))
    assert ids[0] == ids[1] != ids[2] == ids[3]


def test_bullets_become_numbers(win):
    win.editor.setPlainText("một\nhai")
    for command in ("werd.bullets", "werd.numbering"):
        win.editor.selectAll()
        win._on_command(command)
    last = win.editor.document().lastBlock()
    assert last.textList().itemText(last) == "2."


def test_the_first_enter_in_the_find_bar_finds_the_first_place(win):
    win.editor.setPlainText("anh A, anh B, anh C")
    win._on_command("werd.replace")
    win.find_in.setText("anh")
    win.replace_in.setText("chị")
    win._rep_one_btn.click()
    assert win.editor.toPlainText() == "chị A, anh B, anh C"


# -- other kinds of files


def test_nothing_of_the_file_before_goes_into_the_next_one(win, tmp_path):
    src = _docx(tmp_path / "a.docx", section=SECTION.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906" w:orient="landscape"'))
    win.open_document_path(src)
    assert win._page_setup["landscape"]
    text = tmp_path / "b.txt"
    text.write_text("ghi chú", encoding="utf-8")
    win.open_document_path(text)
    assert not win.header_edit.text() and not win._page_setup["landscape"]
    win.open_document_path(src)
    win._handle_new_template("blank")
    assert not win.header_edit.text() and not win._page_setup["landscape"]


@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16"])
def test_a_text_file_keeps_its_encoding(win, tmp_path, encoding):
    path = tmp_path / "a.txt"
    path.write_bytes("Tiếng Việt\r\n".encode(encoding))
    win.open_document_path(path)
    assert win.editor.toPlainText() == "Tiếng Việt\n"
    win.editor.textCursor().insertText("X")
    win.on_save_file(path)
    assert path.read_bytes() == "XTiếng Việt\r\n".encode(encoding)


def test_an_old_vietnamese_text_file(win, tmp_path):
    path = tmp_path / "a.txt"
    raw = "Tiê\u0301ng Viê\u0323t café đ\r\n".encode("cp1258")
    path.write_bytes(raw)
    win.open_document_path(path)
    assert win.editor.toPlainText() == "Tiếng Việt café đ\n"
    win.on_save_file(path)
    assert path.read_bytes() == raw


RTF = (
    rb"{\rtf1\ansi\ansicpg1258\uc1{\fonttbl{\f0 Arial;}}{\colortbl;\red192\green0\blue0;}{\info{\title BIMAT}}"
    rb"{\header Cong ty\par}\pard\f0\b Ti\'ea\'ecng\b0  Vi\u7879\'65t \cf1 do\par"
    rb"\trowd\cellx2000\cellx5000\pard\intbl 1\cell 2\cell\row\pard cuoi\par}"
)


def test_an_rtf_file_from_word_and_back(win, tmp_path):
    path = tmp_path / "a.rtf"
    path.write_bytes(RTF)
    for _ in range(2):  # the second time it is the one that this program wrote
        win.open_document_path(path)
        assert win.editor.toPlainText().split("\n")[1 if win.editor.toPlainText().startswith("\n") else 0] == "Tiếng Việt do"
        assert "BIMAT" not in win.editor.toPlainText() and win.header_edit.text() == "Cong ty"
        model = win.to_document_model()
        table = next(b for b in model["blocks"] if b["kind"] == "table")
        assert [c["text"] for c in table["rows"][0]] == ["1", "2"]
        assert _select(win, "do").charFormat().foreground().color().name() == "#c00000"
        win.on_save_file(path)


def test_a_word_file_under_the_name_of_another_format_opens(win, tmp_path):
    path = _docx(tmp_path / "a.docx").rename(tmp_path / "a.doc")
    win.open_document_path(path)
    assert "Ban Giám đốc" in win.editor.toPlainText()


# -- paper


def test_a_pdf_has_the_headers_page_numbers_notes_and_margins(win, tmp_path):
    body = BODY + "".join(_p(f"Đoạn {i}. " + "nội dung hợp đồng dài " * 12) for i in range(40))
    win.open_document_path(_docx(tmp_path / "a.docx", body))
    cur = _select(win, "Đoạn 3.")
    cur.clearSelection()
    win.editor.setTextCursor(cur)
    win.add_footnote("Chưa kiểm toán")
    out = tmp_path / "a.pdf"
    win.on_export_pdf(out)
    pages = list(fitz.open(out))
    assert len(pages) > 1
    for number, page in enumerate(pages, 1):
        text = page.get_text()
        assert "CÔNG TY HOÀNG MINH" in text and "12 Lý Thường Kiệt" in text and f"Trang {number}" in text
        assert (round(page.rect.width), round(page.rect.height)) == (595, 842)
    assert [("Chưa kiểm toán" in p.get_text()) for p in pages] == ["Đoạn 3." in p.get_text() for p in pages]
    body_words = [w for w in pages[1].get_text("words") if 80 < w[1] < 760]
    assert abs(min(w[0] for w in body_words) - 85) < 2  # 3 cm
    # No line is lost or cut in two between the pages
    everything = " ".join(p.get_text() for p in pages)
    assert [i for i in range(40) if f"Đoạn {i}." not in everything] == []


def test_a_landscape_section_gets_landscape_pages(win, tmp_path):
    first = f'<w:p><w:pPr>{SECTION}</w:pPr><w:r><w:t>đứng</w:t></w:r></w:p>'
    body = first + _p("ngang")
    wide = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>'
    win.open_document_path(_docx(tmp_path / "a.docx", body, section=wide))
    out = tmp_path / "a.pdf"
    win.on_export_pdf(out)
    assert [p.rect.width > p.rect.height for p in fitz.open(out)] == [False, True]


def test_a_long_document_opens_quickly(win, tmp_path):
    """Every paragraph used to count all words again."""
    counted = []
    count = win._refresh_stats
    win._refresh_stats = lambda *a: (counted.append(1), count(*a))
    win.open_document_path(_docx(tmp_path / "a.docx", "".join(_p(f"Đoạn {i}") for i in range(300))))
    assert win.editor.document().blockCount() == 300
    assert len(counted) < 5


def _wait_for_pages(win) -> None:
    # An event loop like that of the app: ``QTest.qWait`` holds Python, so that the counting thread hardly runs
    loop, poll = QEventLoop(), QTimer()
    poll.timeout.connect(lambda: "/" in win.status_metrics.text() and loop.quit())
    poll.start(50)
    QTimer.singleShot(30_000, loop.quit)
    loop.exec()


def _pages_doc(path: Path) -> Path:
    return _docx(path, "".join(_p(f"Dòng số {i}", "", "<w:b/>" if i % 9 == 0 else "") for i in range(200)) + _p("CHƯƠNG HAI", "<w:pageBreakBefore/>") + _p("Hết"))


def test_the_status_bar_shows_the_real_number_of_pages(win, tmp_path) -> None:
    win.open_document_path(str(_pages_doc(tmp_path / "a.docx")))
    QTest.qWait(400)
    assert "…" in win.status_metrics.text() and "/" not in win.status_metrics.text()
    _wait_for_pages(win)
    win.on_export_pdf(tmp_path / "a.pdf")
    with fitz.open(tmp_path / "a.pdf") as pdf:
        first = [page.get_text() for page in pdf]
    assert f"Trang 1/{len(first)} " in win.status_metrics.text()

    # The numbers are gone while the user types, and come back in the pause
    _type(win, "x")
    QTest.qWait(400)
    assert "/" not in win.status_metrics.text()
    _wait_for_pages(win)
    assert f"/{len(first)} " in win.status_metrics.text()


def test_go_to_page_goes_where_the_page_starts_on_paper(win, tmp_path) -> None:
    win.open_document_path(str(_pages_doc(tmp_path / "a.docx")))
    win.on_export_pdf(tmp_path / "a.pdf")
    with fitz.open(tmp_path / "a.pdf") as pdf:
        texts = [page.get_text() for page in pdf]
    assert win.count_pages() == len(texts) > 4
    for number in range(2, len(texts) + 1):
        assert win.go_to_page(number) == number
        line = win.editor.textCursor().block().text()
        assert line in texts[number - 1].splitlines()
        before = win.editor.textCursor().block().previous().text()
        assert before in texts[number - 2].splitlines()
    assert line == "CHƯƠNG HAI"
    assert f"Trang {len(texts)}/{len(texts)} " in win.status_metrics.text()


def test_closing_while_the_pages_are_counted(win, tmp_path) -> None:
    win.open_document_path(str(_pages_doc(tmp_path / "a.docx")))
    win._count_pages_aside()
    count = win._page_count
    assert count is not None
    win._dirty = False
    win.close()
    assert win._page_count is None and count.ready()


class _Answers:
    """Presses the button with the given text in the question about lost content."""

    def __init__(self, monkeypatch, win, *buttons: str) -> None:
        self.asked: list[str] = []
        left = list(buttons)
        monkeypatch.setattr(win, "_is_interactive", lambda: True)

        def answer(box) -> int:
            self.asked.append(box.text() + box.informativeText())
            want = left.pop(0)
            button = next(b for b in box.buttons() if b.text() == want)
            monkeypatch.setattr(QMessageBox, "clickedButton", lambda _self: button)
            return 0

        monkeypatch.setattr(QMessageBox, "exec", answer)


def _strict(path: Path) -> Path:
    """A "Strict Open XML" file, which cannot be merged with."""
    _docx(path)
    with zipfile.ZipFile(path) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    with zipfile.ZipFile(path, "w") as archive:
        for name, data in parts.items():
            archive.writestr(name, data.replace(b"http://schemas.openxmlformats.org/wordprocessingml/2006/main", b"http://purl.oclc.org/ooxml/wordprocessingml/main"))
    return path


def test_a_word_file_that_would_lose_content_is_not_overwritten_unasked(win, tmp_path, monkeypatch) -> None:
    path = _strict(tmp_path / "a.docx")
    win.open_document_path(str(path))
    old = path.read_bytes()
    _type(win, "x")
    answers = _Answers(monkeypatch, win, "Hủy", "Vẫn lưu")
    assert win.save_document() is False
    assert path.read_bytes() == old and win._dirty
    # A copy for the case of a crash is written without a question
    assert win.perform_autorecover_snapshot() is not None and len(answers.asked) == 1
    assert win.save_document() is True
    assert path.read_bytes() != old and "a.docx" in answers.asked[1]
    _type(win, "y")
    assert win.save_document() is True and len(answers.asked) == 2


def test_nobody_there_to_ask_leaves_the_word_file_alone(win, tmp_path) -> None:
    path = _strict(tmp_path / "a.docx")
    win.open_document_path(str(path))
    old = path.read_bytes()
    _type(win, "x")
    with pytest.raises(ValueError):
        win.save_document()
    assert path.read_bytes() == old


def test_another_name_keeps_the_old_file(win, tmp_path, monkeypatch) -> None:
    path = _strict(tmp_path / "a.docx")
    win.open_document_path(str(path))
    old = path.read_bytes()
    _type(win, "x")
    answers = _Answers(monkeypatch, win, "Lưu tên khác...")
    monkeypatch.setattr("hms_office.common.base_window.QFileDialog.getSaveFileName", lambda *a, **k: (str(tmp_path / "b.docx"), ""))
    assert win.save_document() is True
    assert path.read_bytes() == old and (tmp_path / "b.docx").exists()
    assert win._current_path == tmp_path / "b.docx" and len(answers.asked) == 1


def test_an_rtf_file_that_would_lose_content_is_not_overwritten_unasked(win, tmp_path, monkeypatch) -> None:
    path = tmp_path / "a.rtf"
    path.write_bytes(rb"{\rtf1\ansi{\header\pard\qc\b Cong ty\par}\pard Text {\*\annotation note}{\shp{\*\shpinst\shpleft0}}\par}")
    win.open_document_path(str(path))
    old = path.read_bytes()
    _type(win, "x")
    answers = _Answers(monkeypatch, win, "Hủy", "Vẫn lưu")
    assert win.save_document() is False and path.read_bytes() == old
    for word in ("Nhận xét", "Hộp chữ", "đầu trang"):
        assert word in answers.asked[0]
    assert win.save_document() is True and path.read_bytes() != old
    _type(win, "y")
    assert win.save_document() is True and len(answers.asked) == 2


def test_a_simple_rtf_file_is_saved_without_a_question(win, tmp_path, monkeypatch) -> None:
    path = tmp_path / "a.rtf"
    path.write_bytes(rb"{\rtf1\ansi{\*\mmathPr\mmathFont34}\pard Text \b bold\b0\par}")
    win.open_document_path(str(path))
    _type(win, "x")
    answers = _Answers(monkeypatch, win)
    assert win.save_document() is True and not answers.asked


def test_a_word_file_saved_as_rtf_tells_what_is_lost(win, tmp_path, monkeypatch) -> None:
    win.open_document_path(str(_docx(tmp_path / "a.docx")))
    answers = _Answers(monkeypatch, win, "Hủy")
    monkeypatch.setattr("hms_office.common.base_window.QFileDialog.getSaveFileName", lambda *a, **k: (str(tmp_path / "b.rtf"), ""))
    assert win.save_document_as() is False
    assert not (tmp_path / "b.rtf").exists()
    assert "Bảng lồng" in answers.asked[0] and "đầu trang" in answers.asked[0]
