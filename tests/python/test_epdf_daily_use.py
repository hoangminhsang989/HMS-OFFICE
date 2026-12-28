"""HMS-EPDF as an office worker uses it: marks, saving, passwords, printing, forms, redaction and signing."""

from __future__ import annotations

from pathlib import Path
import stat

import fitz
import pytest
from PySide6.QtCore import QEvent, QPointF, Qt
from PySide6.QtGui import QMouseEvent
from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from PySide6.QtWidgets import QApplication, QCheckBox, QDialog, QFileDialog, QInputDialog, QLineEdit, QMessageBox

from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.epdf import app as epdf_app
from hms_office.epdf.app import EPdfMainWindow, parse_page_list
from hms_office.epdf.pdf_engine import PdfCommandError, PdfDocumentEngine


@pytest.fixture
def answers(monkeypatch):
    """What a user types and presses; ``warned`` and ``told`` collect the messages."""
    state = {"press": "", "text": "", "save": "", "open": "", "warned": [], "told": []}
    pressed: list = [None]

    def run(box):
        pressed[0] = next(b for b in box.buttons() if state["press"] in b.text())
        return 0

    monkeypatch.setattr(QMessageBox, "exec", run)
    monkeypatch.setattr(QMessageBox, "clickedButton", lambda _box: pressed[0])
    monkeypatch.setattr(QMessageBox, "warning", lambda _p, _t, text, *a, **k: state["warned"].append(text))
    monkeypatch.setattr(QMessageBox, "information", lambda _p, _t, text, *a, **k: state["told"].append(text))
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: (state["text"], True))
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(state["save"]), ""))
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(state["open"]), ""))
    monkeypatch.setattr(OfficeAppMainWindow, "_is_interactive", lambda _w: True)
    return state


@pytest.fixture
def make(tmp_path, answers):
    QApplication.instance() or QApplication([])
    windows = []

    def new(path: Path | None = None) -> EPdfMainWindow:
        win = EPdfMainWindow(runtime_paths=SuiteRuntimePaths("epdf", tmp_path, tmp_path, tmp_path / "data", False))
        windows.append(win)
        if path is not None:
            win.open_document_path(path)
        return win

    yield new
    for win in windows:
        win.set_dirty(False)
        win.close()


def _pdf(path: Path, *texts: str, password: str = "", size=(595, 842), rotate: int = 0) -> Path:
    doc = fitz.open()
    for text in texts:
        page = doc.new_page(width=size[0], height=size[1])
        page.insert_text((72, 100), text, fontsize=14)
        page.set_rotation(rotate)
    if password:
        doc.save(path, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=password, owner_pw=password)
    else:
        doc.save(path)
    doc.close()
    return path


def _notes(path: Path) -> list[str]:
    doc = fitz.open(path)
    page = doc[0]
    return [a.info["content"] for a in page.annots()]


def _drag(win: EPdfMainWindow, start: QPointF, end: QPointF) -> None:
    left, none = Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier
    win.canvas.mousePressEvent(QMouseEvent(QEvent.Type.MouseButtonPress, start, start, left, left, none))
    win.canvas.mouseMoveEvent(QMouseEvent(QEvent.Type.MouseMove, end, end, left, left, none))
    win.canvas.mouseReleaseEvent(QMouseEvent(QEvent.Type.MouseButtonRelease, end, end, left, left, none))


def _drag_over(win: EPdfMainWindow, word: str, side: int = 0) -> None:
    """Drag a box with the mouse around a word, where it is on the screen."""
    page = win.engine.doc[win.current_page + side]
    r = page.search_for(word)[0] * page.rotation_matrix
    r.normalize()
    corner = win.canvas._page_rects()[side].topLeft()
    at = lambda x, y: QPointF(corner.x() + x * win.zoom, corner.y() + y * win.zoom)  # noqa: E731
    _drag(win, at(r.x0 - 1, r.y0 - 1), at(r.x1 + 1, r.y1 + 1))


def _dark(page: fitz.Page, clip: fitz.Rect | None = None) -> int:
    pix = page.get_pixmap(clip=clip, colorspace=fitz.csGRAY)
    return sum(1 for v in pix.samples if v < 100)


# ── Saving ────────────────────────────────────────────────────────────────


def test_every_change_counts_as_unsaved_work(make, tmp_path):
    win = make(_pdf(tmp_path / "a.pdf", "Mot", "Hai"))
    for change in (
        lambda: win.engine.add_highlight(0, (60, 80, 200, 110)),
        lambda: win.rotate_current_page(90),
        lambda: win.add_bookmark_current("X"),
        lambda: win.apply_watermark("MẬT"),
        lambda: win.delete_current_page(),
        lambda: win.engine.set_metadata({"title": "T"}),
    ):
        assert not win._dirty
        change()
        assert win._dirty
        assert win.save_document()


def test_a_save_that_fails_loses_nothing(make, tmp_path, answers):
    path = _pdf(tmp_path / "a.pdf", "Mot")
    old = path.read_bytes()
    win = make(path)
    win.engine.add_sticky_note(0, (100, 100), "ghi chú")
    path.chmod(stat.S_IREAD)
    try:
        assert not win.save_document()
        assert win._dirty and "CHƯA LƯU" in answers["warned"][-1]
        assert path.read_bytes() == old
        assert win.engine.extract_page_text(0).strip() == "Mot"  # still open and usable
    finally:
        path.chmod(stat.S_IWRITE)
    assert win.save_document()
    assert _notes(path) == ["ghi chú"]
    assert [p.name for p in tmp_path.glob("*.pdf")] == ["a.pdf"]


def test_the_open_file_is_not_locked_for_others(make, tmp_path):
    path = _pdf(tmp_path / "a.pdf", "Mot")
    make(path)
    path.rename(tmp_path / "b.pdf")


def test_saving_keeps_the_password(make, tmp_path, answers):
    path = _pdf(tmp_path / "khoa.pdf", "Bi mat", password="abc")
    answers["text"] = "abc"
    win = make(path)
    assert win.engine.is_encrypted and "🔒" in win._page_dim_lbl.text()
    win.engine.add_sticky_note(0, (100, 100), "x")
    for target in (None, tmp_path / "khac.pdf"):
        assert win.save_document(target)
        doc = fitz.open(win._current_path)
        assert doc.needs_pass and not doc.authenticate("sai") and doc.authenticate("abc")
        assert doc[0].get_text().strip() == "Bi mat" and len(list(doc[0].annots())) == 1


def test_encrypt_and_decrypt_over_the_open_file(make, tmp_path, answers):
    path = _pdf(tmp_path / "a.pdf", "Mot", "Hai")
    win = make(path)
    win.go_to_page(1)
    answers.update(text="mk1", save=path)
    win._on_ribbon_cmd("epdf.encrypt")
    assert fitz.open(path).needs_pass
    assert win._current_path == path and win.engine.is_encrypted and win.current_page == 1
    win.engine.add_sticky_note(0, (100, 100), "x")
    assert win.save_document() and fitz.open(path).needs_pass
    win._on_ribbon_cmd("epdf.decrypt")
    assert not fitz.open(path).needs_pass and not win.engine.is_encrypted
    assert answers["warned"] == []


def test_a_restored_copy_asks_for_a_name(make, tmp_path, answers):
    path = _pdf(tmp_path / "hop dong.pdf", "Goc")
    crashed = make(path)
    crashed.engine.add_sticky_note(0, (100, 100), "chưa lưu")
    crashed.perform_autorecover_snapshot()
    assert crashed.engine.path == crashed._current_path == path
    crashed._recovery._running.close()
    win = make()
    answers["press"] = "Mở bản sao lưu"
    assert win.offer_recovery()
    assert win.engine.path is None and win._current_path is None and win._dirty
    answers["save"] = tmp_path / "moi.pdf"
    assert win.save_document()
    assert win.engine.path == win._current_path == tmp_path / "moi.pdf"
    assert _notes(tmp_path / "moi.pdf") == ["chưa lưu"]
    assert _notes(path) == []


def test_cancelling_save_as_is_not_saved(make, answers):
    win = make()
    win.engine.add_sticky_note(0, (100, 100), "x")
    assert not win.save_document()
    assert win._dirty


# ── Messages ──────────────────────────────────────────────────────────────


def test_merge_with_a_protected_or_wrong_file(make, tmp_path, answers):
    win = make(_pdf(tmp_path / "a.pdf", "Mot"))
    answers.update(open=_pdf(tmp_path / "khoa.pdf", "Hai", password="abc"), text="abc")
    win._on_ribbon_cmd("epdf.merge")
    assert win.engine.page_count == 2 and "Hai" in win.engine.extract_page_text(1)
    bad = tmp_path / "hong.pdf"
    bad.write_bytes(b"rubbish")
    for wrong in (bad, tmp_path / "khong co.pdf"):
        answers["open"] = wrong
        win._on_ribbon_cmd("epdf.merge")
    assert len(answers["warned"]) == 2 and win.engine.page_count == 2
    with pytest.raises(PdfCommandError):
        win.engine.merge_pdf(tmp_path / "khoa.pdf")
    assert win.engine.page_count == 2


def test_extracted_pages_do_not_replace_the_open_file(make, tmp_path, answers):
    path = _pdf(tmp_path / "a.pdf", "Mot", "Hai", "Ba")
    old = path.read_bytes()
    win = make(path)
    answers.update(text="2", save=path)
    win._on_ribbon_cmd("epdf.extract")
    assert path.read_bytes() == old and "tên khác" in answers["warned"][-1]
    answers.update(text="2-3", save=tmp_path / "b.pdf")
    win._on_ribbon_cmd("epdf.extract")
    assert [p.get_text().strip() for p in fitz.open(tmp_path / "b.pdf")] == ["Hai", "Ba"]


def test_page_list():
    assert parse_page_list("1, 3-5", 6) == [0, 2, 3, 4]
    assert parse_page_list("3–2", 6) == [2, 1]
    for wrong in ("1,x", "0", "2-9", "", "1,,2", "-3"):
        with pytest.raises(PdfCommandError):
            parse_page_list(wrong, 6)


# ── Marks where the mouse is ──────────────────────────────────────────────


@pytest.mark.parametrize("rotate", [0, 90, 180, 270])
@pytest.mark.parametrize("size", [(595, 842), (150, 200)])
def test_marks_are_where_the_mouse_was(make, tmp_path, rotate, size):
    path = _pdf(tmp_path / "a.pdf", "", size=size)
    doc = fitz.open(path)
    page = doc[0]
    page.insert_text((20, 60), "ALPHA", fontsize=12)
    page.insert_text((80, 150), "BETA", fontsize=12)
    page.set_rotation(rotate)
    doc.saveIncr()
    doc.close()
    win = make(path)
    word = win.engine.doc[0].search_for("BETA")[0]
    for tool in ("highlight", "underline", "strikeout", "rect"):
        win.set_tool_mode(tool)
        _drag_over(win, "BETA")
        page = win.engine.doc[0]
        annot = list(page.annots())[-1]
        assert abs(annot.rect.x0 - word.x0) < 6 and abs(annot.rect.y1 - word.y1) < 11, tool
        assert annot.rect.width < word.width + 14 and annot.rect.height < word.height + 20, tool
    win.set_tool_mode("redact")
    _drag_over(win, "BETA")
    text = win.engine.extract_page_text(0)
    assert "BETA" not in text and "ALPHA" in text
    hit = win.engine.search_text("ALPHA")[0]["rect"]
    seen = win.engine.doc[0].search_for("ALPHA")[0] * win.engine.doc[0].rotation_matrix
    assert abs(hit[0] - min(seen.x0, seen.x1)) < 1


def test_words_read_by_ocr_lie_on_the_picture_of_a_turned_page(tmp_path, monkeypatch):
    engine = PdfDocumentEngine()
    engine.open(_pdf(tmp_path / "a.pdf", "", size=(300, 400), rotate=90))
    word = {"text": "Hopdong", "x": 100, "y": 50, "w": 80, "h": 14}
    monkeypatch.setattr(PdfDocumentEngine, "_run_windows_winrt_ocr", lambda *a: {"width": 400, "height": 300, "words": [word]})
    engine.ocr_page_to_searchable(0)
    x0, y0, x1, y1 = engine.search_text("Hopdong")[0]["rect"]
    assert abs(x0 - 100) < 3 and abs(y0 - 50) < 6 and x1 - x0 > y1 - y0


def test_marks_on_the_right_page_of_the_two_page_view(make, tmp_path):
    win = make(_pdf(tmp_path / "a.pdf", "TRAI", "PHAI"))
    win.set_facing_view(True)
    win.set_tool_mode("redact")
    _drag_over(win, "PHAI", side=1)
    assert "TRAI" in win.engine.extract_page_text(0) and "PHAI" not in win.engine.extract_page_text(1)


@pytest.mark.parametrize("rotate", [0, 90, 180, 270])
def test_stamp_text_and_page_numbers_can_be_read_on_a_turned_page(make, tmp_path, rotate):
    win = make(_pdf(tmp_path / "a.pdf", "x", rotate=rotate, size=(300, 400)))
    w, h = win.engine.get_page_size_pt(0)
    win.apply_signature_rect((w - 20, h - 90, w + 100, h - 40), "Nguyễn Văn Ấn")
    win.apply_header_footer("Đầu trang", "", page_numbers=True)
    page = win.engine.doc[0]
    for words in ("Nguyễn Văn Ấn", "Đầu trang"):
        line = next(ln for b in page.get_text("dict")["blocks"] for ln in b.get("lines", ()) if words in "".join(s["text"] for s in ln["spans"]).replace("\xa0", " "))
        assert page.rect.contains((fitz.Rect(line["bbox"]) * page.rotation_matrix).normalize())
        direction = fitz.Point(line["dir"]) * fitz.Matrix(rotate)
        assert abs(direction.y) < 0.01 and abs(abs(direction.x) - 1) < 0.01


def test_long_bates_prefix_is_not_left_out(make, tmp_path):
    win = make(_pdf(tmp_path / "a.pdf", "x"))
    codes = win.apply_bates("CONG-TY-TNHH-THUONG-MAI-ABC-", 1, 6)
    assert codes[0].replace("-", "") in win.engine.extract_page_text(0).replace("-", "").replace("\n", "").replace("\xad", "").replace("‐", "")


def test_korean_and_vietnamese_stamp(make, tmp_path):
    win = make(_pdf(tmp_path / "a.pdf", "x"))
    win.apply_signature_rect((100, 300, 300, 360), "김철수")
    assert "김철수" in win.engine.extract_page_text(0)


# ── Redaction ─────────────────────────────────────────────────────────────


def _secret_pdf(path: Path) -> Path:
    """SECRET1 on a page, in a field on two pages, a note, the title, a bookmark and as a scanned picture with OCR text."""
    doc = fitz.open()
    for _ in range(3):
        doc.new_page()
    first, second, scan = doc
    first.insert_text((72, 100), "Ma SECRET1 day", fontsize=14)
    for page in (first, second):
        w = fitz.Widget()
        w.field_name, w.field_type, w.field_value, w.rect = "ma", fitz.PDF_WIDGET_TYPE_TEXT, "SECRET1", fitz.Rect(72, 230, 300, 250)
        page.add_widget(w)
    first.add_text_annot((400, 400), "nho SECRET1")
    source = fitz.open()
    drawn = source.new_page()
    drawn.insert_text((72, 100), "SECRET1", fontsize=30)
    scan.insert_image(scan.rect, pixmap=drawn.get_pixmap(dpi=100))
    scan.insert_text((72, 100), "SECRET1", fontsize=30, render_mode=3)
    doc.set_metadata({"title": "Ho so SECRET1", "author": "An"})
    doc.set_toc([[1, "Muc SECRET1", 1], [1, "Khac", 2]])
    doc.save(path)
    return path


def _raw(path: Path) -> bytes:
    doc = fitz.open(path)
    parts = [doc.xref_object(x).encode() + (doc.xref_stream(x) or b"" if doc.xref_is_stream(x) else b"") for x in range(1, doc.xref_length())]
    return b"\n".join(parts)


def test_search_redaction_leaves_the_words_nowhere(make, tmp_path, answers):
    win = make(_secret_pdf(tmp_path / "a.pdf"))
    answers["text"] = "SECRET1"
    win._on_ribbon_cmd("epdf.search_redact")
    assert "hình ảnh" in answers["told"][-1]  # the limit is said
    out = tmp_path / "b.pdf"
    assert win.save_document(out)
    raw = _raw(out)
    assert b"SECRET1" not in raw and "SECRET1".encode("utf-16-be").hex().upper().encode() not in raw.upper()
    doc = fitz.open(out)
    assert doc.metadata["author"] == "An" and [t[1] for t in doc.get_toc()][1] == "Khac"
    assert list(doc[0].widgets()) == list(doc[1].widgets()) == []
    assert "Ma" in doc[0].get_text()
    picture = fitz.Pixmap(doc, doc[2].get_images()[0][0])
    if picture.colorspace.n != 1:
        picture = fitz.Pixmap(fitz.csGRAY, picture)
    # one even box where the letters were: no letter shapes are left
    values = {picture.pixel(x, y)[0] for x in range(105, 200, 3) for y in range(105, 138, 3)}
    assert len(values) == 1


def test_mouse_redaction_takes_fields_and_notes_and_tells_what_is_left(make, tmp_path, answers):
    win = make(_secret_pdf(tmp_path / "a.pdf"))
    win.set_tool_mode("redact")
    _drag_over(win, "Ma SECRET1 day")
    page = win.engine.doc[0]
    assert "SECRET1 day" not in page.get_text()
    win._on_canvas_rect_drawn((60, 225, 310, 255))
    win._on_canvas_rect_drawn((390, 390, 430, 430))
    assert [list(p.widgets()) for p in win.engine.doc][:2] == [[], []]
    assert not list(win.engine.doc[0].annots())
    assert any("thuộc tính" in m and "mục lục" in m for m in answers["warned"])


# ── Forms ─────────────────────────────────────────────────────────────────


def _form_pdf(path: Path) -> Path:
    doc = fitz.open()
    page = doc.new_page()
    for i, (name, kind) in enumerate((("ten", fitz.PDF_WIDGET_TYPE_TEXT), ("dong y", fitz.PDF_WIDGET_TYPE_CHECKBOX), ("khoa", fitz.PDF_WIDGET_TYPE_TEXT))):
        w = fitz.Widget()
        w.field_name, w.field_type, w.rect = name, kind, fitz.Rect(72, 100 + 40 * i, 292, 120 + 40 * i)
        w.field_value = False if kind == fitz.PDF_WIDGET_TYPE_CHECKBOX else "cu"
        if name == "khoa":
            w.field_flags = fitz.PDF_FIELD_IS_READ_ONLY
        page.add_widget(w)
    doc.xref_set_key(doc.pdf_catalog(), "AcroForm/DA", "(/Helv 0 Tf 0 g)")
    doc.save(path)
    return path


def test_form_dialog_changes_only_what_the_user_changed(make, tmp_path, monkeypatch):
    path = _form_pdf(tmp_path / "form.pdf")
    win = make(path)
    seen = {}

    def look(dlg):
        seen["ticked"] = [c.isChecked() for c in dlg.findChildren(QCheckBox)]
        seen["enabled"] = [e.isEnabledTo(dlg) for e in dlg.findChildren(QLineEdit)]
        return QDialog.DialogCode.Accepted

    monkeypatch.setattr(QDialog, "exec", look)
    win._on_ribbon_cmd("epdf.form_fields")
    assert seen == {"ticked": [False], "enabled": [True, False]}
    assert not win._dirty

    def fill(dlg):
        dlg.findChildren(QCheckBox)[0].setChecked(True)
        dlg.findChildren(QLineEdit)[0].setText("Nguyễn Thị Hằng")
        return QDialog.DialogCode.Accepted

    monkeypatch.setattr(QDialog, "exec", fill)
    win._on_ribbon_cmd("epdf.form_fields")
    assert win._dirty and win.save_document()
    values = {w.field_name: w.field_value for w in fitz.open(path)[0].widgets()}
    assert values["ten"] == "Nguyễn Thị Hằng" and values["khoa"] == "cu" and values["dong y"] not in ("Off", False, "")


@pytest.mark.parametrize("text", ["Nguyễn Thị Hằng", "Yy", "김철수"])
def test_form_text_stands_inside_its_box(make, tmp_path, text):
    win = make(_form_pdf(tmp_path / "form.pdf"))
    win.engine.set_form_field(0, "ten", text)
    pix = win.engine.doc[0].get_pixmap(matrix=fitz.Matrix(4, 4), clip=fitz.Rect(72, 100, 292, 120), colorspace=fitz.csGRAY)
    rows = [y for y in range(pix.height) if any(v < 90 for v in pix.samples[y * pix.stride : y * pix.stride + pix.width])]
    assert rows[0] > 4 and rows[-1] < 76  # 80 rows high: whole letters with air above and below


# ── Printing ──────────────────────────────────────────────────────────────


@pytest.fixture
def printed(monkeypatch, tmp_path):
    """The print dialog of a user who presses Print; the job goes to a PDF file."""
    job = {"range": (0, 0), "dialogs": 0, "file": tmp_path / "in.pdf"}

    def accept(dlg):
        job["dialogs"] += 1
        printer = dlg.printer()
        job["before"] = (printer.copyCount(), printer.pageLayout().orientation().name, printer.pageLayout().pageSize().id().name)
        printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        printer.setOutputFileName(str(job["file"]))
        printer.setResolution(100)
        printer.setFromTo(*job["range"])
        return QDialog.DialogCode.Accepted

    monkeypatch.setattr(QPrintDialog, "exec", accept)
    order = []
    monkeypatch.setattr(PdfDocumentEngine, "render_page_qimage", _noting(PdfDocumentEngine.render_page_qimage, order))
    job["order"] = order
    return job


def _noting(render, order):
    def wrapped(self, page, zoom=1.0, **k):
        if zoom == 4.0:
            order.append(page)
        return render(self, page, zoom, **k)

    return wrapped


@pytest.mark.parametrize("way", ["ribbon", "backstage"])
def test_print_pages_copies_paper_and_orientation(make, tmp_path, printed, way):
    win = make(_pdf(tmp_path / "a.pdf", "1", "2", "3", "4"))
    settings = {"copies": 2, "paper": "a5", "orientation": "landscape", "margins": "normal"}
    win.backstage.get_print_settings = lambda: settings
    printed["range"] = (2, 3)
    if way == "ribbon":
        win._on_ribbon_cmd("epdf.print")
    else:
        win.backstage.print_requested.emit()
    assert printed["dialogs"] == 1
    assert printed["before"] == (2, "Landscape", "A5")
    assert printed["order"] == [1, 2, 1, 2]
    sheets = fitz.open(printed["file"])
    assert sheets.page_count == 4
    assert round(sheets[0].rect.width) in range(594, 597) and round(sheets[0].rect.height) in range(418, 422)


@pytest.mark.parametrize("paper", ["portrait", "landscape"])
def test_landscape_pages_fill_the_paper(make, tmp_path, printed, paper):
    doc = fitz.open()
    doc.new_page(width=842, height=595).draw_rect((0, 0, 842, 595), fill=(0, 0, 0))
    doc.save(tmp_path / "ngang.pdf")
    win = make(tmp_path / "ngang.pdf")
    settings = {"copies": 1, "paper": "a4", "orientation": paper, "margins": "normal"}
    win.backstage.get_print_settings = lambda: settings
    win._on_ribbon_cmd("epdf.print")
    sheet = fitz.open(printed["file"])[0]
    assert (sheet.rect.height > sheet.rect.width) == (paper == "portrait")
    pix = sheet.get_pixmap(colorspace=fitz.csGRAY)
    covered = sum(1 for v in pix.samples if v < 60) / len(pix.samples)
    assert covered > 0.85  # turned, and as large as the paper without the edge the printer cannot reach


def test_a_printer_that_does_not_start_is_reported(make, tmp_path, printed, answers):
    win = make(_pdf(tmp_path / "a.pdf", "1"))
    printed["file"] = tmp_path / "khong co" / "in.pdf"
    win._on_ribbon_cmd("epdf.print")
    assert "in" in answers["warned"][-1]


# ── Signing ───────────────────────────────────────────────────────────────


def test_signing_leaves_the_open_document_and_no_key_beside_the_file(make, tmp_path, answers):
    out_dir = tmp_path / "ra"
    out_dir.mkdir()
    path = _form_pdf(tmp_path / "a.pdf")
    win = make(path)
    answers.update(text="Nguyễn Văn Ấn", save=out_dir / "ky.pdf")
    win._on_ribbon_cmd("epdf.crypto_sign")
    win._on_ribbon_cmd("epdf.crypto_sign")
    assert answers["warned"] == []
    assert [p.name for p in out_dir.iterdir()] == ["ky.pdf"]
    assert win.engine.path == win._current_path == path and not win._dirty
    assert "ISO" not in win.engine.extract_page_text(0)
    keys = list((tmp_path / "data" / "signing").iterdir())
    assert len(keys) == 1 and b"PRIVATE KEY" not in keys[0].read_bytes()
    res = win.verify_pades_byterange(out_dir / "ky.pdf")
    assert res["valid"] and res["signer"] == "Nguyễn Văn Ấn"
    signed = fitz.open(out_dir / "ky.pdf")
    assert {w.field_name for w in signed[0].widgets()} == {"ten", "dong y", "khoa", "HMSSignature1"}
    assert signed.xref_get_key(signed.pdf_catalog(), "AcroForm/DA")[0] == "string"


@pytest.mark.parametrize("rotate", [0, 90, 270])
def test_signature_field_lies_on_its_stamp(tmp_path, rotate):
    engine = PdfDocumentEngine()
    engine.open(_pdf(tmp_path / "a.pdf", "x", size=(300, 400), rotate=rotate))
    p12 = engine.generate_self_signed_p12(tmp_path / "k.p12", "An", "hms-seal")  # keys made by older versions
    engine.sign_pdf_pades(0, (120, 200, 290, 260), p12, "hms-seal", tmp_path / "b.pdf")
    page = fitz.open(tmp_path / "b.pdf")[0]
    field = (next(page.widgets()).rect * page.rotation_matrix).normalize()
    assert max(abs(a - b) for a, b in zip(field, (120, 200, 290, 260))) < 1


def test_changed_file_is_not_called_valid(make, tmp_path, answers):
    win = make(_pdf(tmp_path / "a.pdf", "Mot trieu"))
    answers.update(text="An", save=tmp_path / "ky.pdf")
    win._on_ribbon_cmd("epdf.crypto_sign")
    win.open_document_path(tmp_path / "ky.pdf")
    win._on_ribbon_cmd("epdf.verify_sig")
    assert "HỢP LỆ" in answers["told"][-1]
    raw = bytearray((tmp_path / "ky.pdf").read_bytes())
    raw[40] ^= 1
    (tmp_path / "ky.pdf").write_bytes(raw)
    win._on_ribbon_cmd("epdf.verify_sig")
    assert "THAY ĐỔI" in answers["told"][-1]


def test_a_signed_file_saved_again_by_another_program_counts_as_changed(tmp_path):
    engine = PdfDocumentEngine()
    engine.open(_pdf(tmp_path / "a.pdf", "Mot trieu"))
    p12 = engine.generate_self_signed_p12(tmp_path / "k.p12", "An", "x")
    engine.sign_pdf_pades(0, (300, 700, 500, 760), p12, "x", tmp_path / "b.pdf")
    doc = fitz.open(tmp_path / "b.pdf")
    doc[0].insert_text((72, 300), "them vao")
    doc.save(tmp_path / "c.pdf", garbage=3, deflate=True)
    doc = fitz.open(tmp_path / "b.pdf")
    doc[0].insert_text((72, 300), "them vao")
    doc.saveIncr()
    for changed in ("b.pdf", "c.pdf"):
        res = engine.verify_pdf_signature(tmp_path / changed)
        assert res["signed"] and res["tampered"] and not res["valid"]


def test_old_kind_of_seal_notices_another_picture(tmp_path):
    engine = PdfDocumentEngine()
    doc = fitz.open()
    page = doc.new_page()
    pictures = [fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 20, 20)) for _ in range(2)]
    pictures[0].clear_with(255)
    pictures[1].clear_with(10)
    xref = page.insert_image((50, 50, 200, 200), pixmap=pictures[0])
    doc.save(tmp_path / "a.pdf")
    engine.open(tmp_path / "a.pdf")
    p12 = engine.generate_self_signed_p12(tmp_path / "k.p12", "An", "x")
    engine.sign_pdf_cryptographic(0, (300, 700, 500, 760), p12, "x", tmp_path / "b.pdf")
    assert engine.path == tmp_path / "a.pdf"
    assert engine.verify_pdf_signature(tmp_path / "b.pdf")["valid"]
    doc = fitz.open(tmp_path / "b.pdf")
    doc[0].replace_image(doc[0].get_images()[0][0], pixmap=pictures[1])
    doc.save(tmp_path / "c.pdf")
    assert xref and engine.verify_pdf_signature(tmp_path / "c.pdf")["tampered"]


# ── Large files ───────────────────────────────────────────────────────────


def test_only_visible_thumbnails_are_drawn(make, tmp_path, monkeypatch):
    drawn = []
    render = PdfDocumentEngine.render_thumbnail_qimage
    monkeypatch.setattr(PdfDocumentEngine, "render_thumbnail_qimage", lambda self, i, **k: drawn.append(i) or render(self, i, **k))
    win = make(_pdf(tmp_path / "a.pdf", *map(str, range(120))))
    assert win.thumb_list.count() == 120 and 0 < len(set(drawn)) < 40
    win.thumb_list.scrollToItem(win.thumb_list.item(119))
    win._draw_visible_thumbnails()
    assert 119 in drawn
    drawn.clear()
    win.go_to_page(2)
    win._on_canvas_ink_drawn([[(10, 10), (50, 50)]])
    assert drawn == [2]


def test_found_places_are_forgotten_when_pages_change(make, tmp_path):
    win = make(_pdf(tmp_path / "a.pdf", "Mot", "Mot"))
    assert len(win.run_search("Mot")) == 2
    win.delete_current_page()
    assert win._search_hits == [] and win.search_count_lbl.text() == "0 / 0"


def test_search_scrolls_to_the_hit(make, tmp_path):
    doc = fitz.open()
    doc.new_page().insert_text((72, 800), "CUOI", fontsize=12)
    doc.save(tmp_path / "a.pdf")
    win = make(tmp_path / "a.pdf")
    win.resize(900, 500)
    win.show()
    win.set_zoom(2.0)
    QApplication.processEvents()
    win.run_search("CUOI")
    spot = win.canvas.mapTo(win.scroll_area.viewport(), win.canvas.scroll_target().toPoint())
    assert win.scroll_area.viewport().rect().contains(spot)


def test_module_has_one_print_path():
    assert "print_document" not in vars(epdf_app.EPdfMainWindow)
