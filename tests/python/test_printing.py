"""The print page: the preview shows the sheets that the printer gets."""

from __future__ import annotations

import importlib
from pathlib import Path
import time

import fitz
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QPageLayout
from PySide6.QtPrintSupport import QPrinter
from PySide6.QtWidgets import QApplication
import pytest

from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.printing import (
    DrawnPages,
    PrintJob,
    PrintOptions,
    TablePages,
    parse_page_range,
    sheet_layout,
)
from hms_office.common.runtime_paths import SuiteRuntimePaths


@pytest.fixture
def make(qtbot, tmp_path):
    def build(name: str):
        module = importlib.import_module(f"hms_office.{name}.app")
        kind = next(
            c for c in vars(module).values()
            if isinstance(c, type) and issubclass(c, OfficeAppMainWindow) and c.__module__ == module.__name__
        )  # fmt: skip
        data = tmp_path / name
        data.mkdir()
        win = kind(runtime_paths=SuiteRuntimePaths(name, data, data, data, False))
        qtbot.addWidget(win)
        win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen)
        win._prompt_unsaved_on_close = False
        win.resize(1300, 800)
        win.show()
        return win

    return build


def _printer(path: Path) -> QPrinter:
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(path))
    printer.setResolution(150)
    return printer


def _numbered(count: int, landscape: bool = False) -> DrawnPages:
    """Pages of A4 with a red field of 100 × 50 mm, 20 mm from the corner, and their number."""

    def draw(p, index, sheet):
        mm = sheet.width() / (297 if landscape else 210)
        p.fillRect(QRectF(sheet.left() + 20 * mm, sheet.top() + 20 * mm, 100 * mm, 50 * mm), QColor("#FF0000"))
        font = p.font()
        font.setPixelSize(max(1, round(20 * mm)))
        p.setFont(font)
        p.drawText(QRectF(sheet.left() + 20 * mm, sheet.top() + 100 * mm, 100 * mm, 40 * mm), f"No{index + 1}")

    return DrawnPages(sheet_layout("a4", landscape), count, draw)


def _numbers(path: Path) -> list[list[str]]:
    with fitz.open(path) as doc:
        return [page.get_text().split() for page in doc]


@pytest.mark.parametrize(
    ("text", "pages"),
    [("", [0, 1, 2, 3, 4]), ("2-3", [1, 2]), ("5, 1", [4, 0]), ("4-", [3, 4]), ("-2; 2", [0, 1]), ("3-99", [2, 3, 4])],
)
def test_page_ranges(text, pages):
    assert parse_page_range(text, 5) == pages


@pytest.mark.parametrize("text", ["0", "6", "3-2", "a", "1-2-3", "-", ","])
def test_wrong_page_ranges(text):
    if text == ",":
        assert parse_page_range(text, 5) == [0, 1, 2, 3, 4]
    else:
        with pytest.raises(ValueError):
            parse_page_range(text, 5)


@pytest.mark.parametrize(
    ("options", "sheets"),
    [
        (PrintOptions(), [["No1"], ["No2"], ["No3"]]),
        (PrintOptions(pages="3,1"), [["No3"], ["No1"]]),
        (PrintOptions(copies=2, pages="1-2"), [["No1"], ["No2"], ["No1"], ["No2"]]),
        (PrintOptions(copies=2, pages="1-2", collate=False), [["No1"], ["No1"], ["No2"], ["No2"]]),
        (PrintOptions(per_sheet=2), [["No1", "No2"], ["No3"]]),
        (PrintOptions(copies=2, sides="long"), [["No1"], ["No2"], ["No3"], [], ["No1"], ["No2"], ["No3"]]),
    ],
)
def test_sheets_that_the_printer_gets(qtbot, tmp_path, options, sheets):
    job = PrintJob(_numbered(3), options)
    printer = _printer(tmp_path / "a.pdf")
    job.set_up(printer)
    if options.sides == "long":  # PDF files have no sides, a printer has
        printer.duplex = lambda: QPrinter.DuplexMode.DuplexLongSide
    assert job.send(printer) == len(sheets)
    assert _numbers(tmp_path / "a.pdf") == sheets


def _red(image) -> QRectF:
    w, h = image.width(), image.height()
    spots = [(x, y) for y in range(0, h, 2) for x in range(0, w, 2) if QColor(image.pixel(x, y)) == QColor("#FF0000")]
    xs, ys = [x for x, _ in spots], [y for _, y in spots]
    return QRectF(min(xs) / w, min(ys) / h, (max(xs) - min(xs)) / w, (max(ys) - min(ys)) / h)


def test_preview_is_the_printed_sheet(qtbot, tmp_path):
    for n in (1, 2):
        job = PrintJob(_numbered(1), PrintOptions(per_sheet=n))
        shown = _red(job.picture(0, 800, 800))
        out = tmp_path / f"{n}.pdf"
        printer = _printer(out)
        job.set_up(printer)
        job.send(printer)
        with fitz.open(out) as doc:
            page = doc[0]
            assert (page.rect.width > page.rect.height) == (n == 2)
            box = next(d["rect"] for d in page.get_drawings() if d["type"] == "f" and d["fill"] == (1.0, 0.0, 0.0))
            printed = [box.x0 / page.rect.width, box.y0 / page.rect.height, box.width / page.rect.width, box.height / page.rect.height]
        assert [shown.x(), shown.y(), shown.width(), shown.height()] == pytest.approx(printed, abs=0.01)
    assert PrintJob(_numbered(1), PrintOptions(gray=True)).picture(0, 300, 300).isGrayscale()


def test_a_printer_that_keeps_its_direction_gets_turned_pages(qtbot, tmp_path):
    """Printers of Windows do not change it within a job. The page was made smaller instead."""

    class Stubborn(QPrinter):
        def setPageLayout(self, layout):
            return True

    printer = Stubborn(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(tmp_path / "a.pdf"))
    QPrinter.setPageLayout(printer, sheet_layout("a4", False))
    PrintJob(_numbered(1, landscape=True)).send(printer)
    with fitz.open(tmp_path / "a.pdf") as doc:
        assert doc[0].rect.height > doc[0].rect.width
        box = next(d["rect"] for d in doc[0].get_drawings() if d["type"] == "f" and d["fill"] == (1.0, 0.0, 0.0))
    assert (box.width * 25.4 / 72, box.height * 25.4 / 72) == pytest.approx((50, 100), abs=1)


def test_lists_have_their_heading_on_every_page_and_numbers(qtbot, tmp_path):
    rows = [(f"Người <{i}>", f"a{i}@b.vn") for i in range(150)]
    job = PrintJob(TablePages(sheet_layout("a4", False), "Danh bạ", ["Họ tên", "Email"], rows))
    job.send(_printer(tmp_path / "a.pdf"))
    with fitz.open(tmp_path / "a.pdf") as pdf:
        texts = [page.get_text() for page in pdf]
    assert len(texts) == len(job) > 2
    assert all("Email" in text and f"{i} / {len(texts)}" in text for i, text in enumerate(texts, 1))
    assert [f"Người <{i}>" in "".join(texts) for i in range(150)] == [True] * 150


def test_long_texts_of_a_table_are_printed_to_the_end(qtbot, tmp_path):
    long = " ".join(f"từ{i}" for i in range(3000))
    pages = TablePages(sheet_layout("a5", True), "Ghi chú", ["Mã", "Nội dung"], [(1, long), (2, "hết 😀\ndòng sau")])
    assert pages.count > 2
    PrintJob(pages).send(_printer(tmp_path / "a.pdf"))
    with fitz.open(tmp_path / "a.pdf") as pdf:
        words = " ".join(page.get_text() for page in pdf).split()
    assert [w for w in words if w.startswith("từ")] == long.split()
    assert "sau" in words


def test_a_large_table_does_not_keep_the_user_waiting(qtbot):
    rows = [(i, f"Khách hàng {i}", i * 1.5, "Ghi chú " * (i % 9)) for i in range(20000)]
    start = time.perf_counter()
    assert TablePages(sheet_layout("a4", False), "Bảng", ["Mã", "Tên", "Tiền", "Ghi chú"], rows).count > 100
    assert time.perf_counter() - start < 20  # some 2 s; a text document needed more than a minute


@pytest.mark.parametrize("name", ["werd", "epdf", "ppoint", "publi", "onote"])
def test_print_page_shows_every_sheet(make, name):
    win = make(name)
    if name == "werd":
        win.editor.setPlainText("Một đoạn văn dài.\n" * 120)
    win.open_backstage("print")
    page = win.backstage.print_page
    assert page._job is not None and not page.preview_label.pixmap().isNull()
    assert page.now_btn.isEnabled() == bool(page.printer_combo.currentData())
    if name == "werd":
        assert len(page._job) > 2
        assert not page.back_btn.isEnabled()
        page.next_btn.click()
        assert "2 / " in page.caption.text()
        page.pages_edit.setText("2")
        win.refresh_print_preview()
        assert len(page._job) == 1 and "1 / 1" in page.caption.text()
        page.pages_edit.setText("99")
        win.refresh_print_preview()
        assert page._job is None and "99" in page.preview_label.text() and not page.dialog_btn.isEnabled()
        page.pages_edit.setText("")
        win.refresh_print_preview()
        assert page.dialog_btn.isEnabled()


def test_new_settings_change_the_preview(make, qtbot):
    win = make("publi")
    win.open_backstage("print")
    page = win.backstage.print_page
    page.orient_combo.setCurrentIndex(page.orient_combo.findData("landscape"))
    qtbot.waitUntil(lambda: page._job.layout(0).orientation() == QPageLayout.Orientation.Landscape, timeout=5000)
    page.paper_combo.setCurrentIndex(page.paper_combo.findData("a3"))
    qtbot.waitUntil(lambda: round(page._job.layout(0).fullRect(QPageLayout.Unit.Millimeter).width()) == 420, timeout=5000)


def test_mail_is_printed_with_its_head(make, tmp_path):
    win = make("outlok")
    win.store.add_message(
        subject="Báo giá <2027>", sender="an@hms.vn", recipients="binh@hms.vn", cc="chi@hms.vn", body="<p>Kính gửi anh Bình</p>", is_html=True
    )
    win._refresh_mail()
    win._on_msg_selected(0)
    win.write_pages_pdf(tmp_path / "a.pdf")
    with fitz.open(tmp_path / "a.pdf") as pdf:
        text = pdf[0].get_text()
    for part in ("Báo giá <2027>", "an@hms.vn", "binh@hms.vn", "chi@hms.vn", "Kính gửi anh Bình"):
        assert part in text
    assert text.index("an@hms.vn") < text.index("Kính gửi")


def test_other_views_of_mail_print_their_lists(make, tmp_path):
    win = make("outlok")
    win.store.add_event("Họp xưởng", "2026-12-30 08:00")
    win.store.add_contact("Nguyễn An", "an@hms.vn")
    win.store.add_task("Gửi bản vẽ")
    for mode, text in ((1, "Họp xưởng"), (2, "Nguyễn An"), (3, "Gửi bản vẽ")):
        win.mode_stack.setCurrentIndex(mode)
        win.write_pages_pdf(tmp_path / f"{mode}.pdf")
        with fitz.open(tmp_path / f"{mode}.pdf") as pdf:
            assert text in pdf[0].get_text()


def _choose(win, scope):
    page = win.backstage.print_page
    page.scope_combo.setCurrentIndex(page.scope_combo.findData(scope))


def test_slides_with_notes(make, tmp_path):
    win = make("ppoint")
    win._deck["slides"][0]["notes"] = "Nói chậm phần này"
    _choose(win, "notes")
    win.write_pages_pdf(tmp_path / "a.pdf", PrintOptions())
    win.export_handout_pdf(tmp_path / "b.pdf")
    for name in "ab":
        with fitz.open(tmp_path / f"{name}.pdf") as pdf:
            assert "Nói chậm phần này" in pdf[0].get_text()


def test_whole_notebook(make, tmp_path):
    win = make("onote")
    first = win._cur_page()
    first["title"] = "Trang đầu"
    win._cur_section()["pages"].append({**first, "id": "p2", "title": "Trang sau", "blocks": []})
    for scope, both in (("page", False), ("section", True), ("notebook", True)):
        _choose(win, scope)
        win.write_pages_pdf(tmp_path / "a.pdf")
        with fitz.open(tmp_path / "a.pdf") as pdf:
            text = "".join(p.get_text() for p in pdf)
        assert "Trang đầu" in text and ("Trang sau" in text) == both


def test_pdf_pages_at_their_real_size_and_direction(make, tmp_path):
    doc = fitz.open()
    doc.new_page(width=200, height=300).draw_rect((0, 0, 200, 300), fill=(0, 0, 0))
    doc.new_page(width=300, height=200).draw_rect((0, 0, 300, 200), fill=(0, 0, 0))
    doc.save(tmp_path / "a.pdf")
    win = make("epdf")
    win.open_document_path(tmp_path / "a.pdf")
    page = win.backstage.print_page
    win.open_backstage("print")
    page.paper_combo.setCurrentIndex(page.paper_combo.findData("a4"))
    page.scaling_combo.setCurrentIndex(page.scaling_combo.findData("real"))
    win.write_pages_pdf(tmp_path / "b.pdf")
    with fitz.open(tmp_path / "b.pdf") as out:
        assert [p.rect.width > p.rect.height for p in out] == [False, True]
        x0, y0, x1, y1 = out[1].get_image_info()[0]["bbox"]
    assert (x1 - x0, y1 - y0) == pytest.approx((300, 200), abs=2)


def test_edata_without_a_table_says_so(make):
    win = make("axess")
    win._cur_table = ""
    win.open_backstage("print")
    page = win.backstage.print_page
    assert page._job is None and page.preview_label.text()
    QApplication.processEvents()
