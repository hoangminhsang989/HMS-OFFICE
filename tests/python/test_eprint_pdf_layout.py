"""Pages of a publication keep their size and place in every PDF and on every sheet of paper."""

from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QSize
from PySide6.QtGui import QColor, QImage, QPageLayout, QPageSize, QPainter
from PySide6.QtPdf import QPdfDocument
from PySide6.QtPrintSupport import QPrinter

from hms_office.publi.app import PubliMainWindow, print_publication

_PX = 4  # pixels per millimetre in the pictures of the pages


def _doc(width: float, height: float, pages: int = 1, **extra) -> dict:
    def box(name: str, x: float, y: float, w: float, h: float, color: str) -> dict:
        return {"id": name, "kind": "rect", "x_mm": x, "y_mm": y, "w_mm": w, "h_mm": h, "fill_color": color, "stroke_color": ""}

    frames = [box("red", 20, 30, 60, 40, "#FF0000"), box("blue", width - 10, height - 10, 10, 10, "#0000FF")]
    return {
        "title": "Thử", "width_mm": width, "height_mm": height, "bleed_mm": 3.0, "margin_mm": 12.7, "crop_marks": True,
        "media": {}, "master_frames": [], "pages": [{"id": f"p{i}", "frames": frames} for i in range(pages)], **extra,
    }  # fmt: skip


@pytest.fixture
def win(qtbot):
    w = PubliMainWindow()
    qtbot.addWidget(w)
    yield w
    w.set_dirty(False)


def _page(path: Path, page: int = 0) -> QImage:
    pdf = QPdfDocument()
    pdf.load(str(path))
    size = pdf.pagePointSize(page) * (25.4 / 72.0 * _PX)
    picture = pdf.render(page, QSize(round(size.width()), round(size.height())))
    pdf.close()
    im = QImage(picture.size(), QImage.Format.Format_RGB32)
    im.fill(QColor("white"))
    p = QPainter(im)
    p.drawImage(0, 0, picture)
    p.end()
    return im


def _boxes(im: QImage, color: str) -> tuple[float, float, float, float]:
    """Left, top, width and height in mm of everything in this colour."""
    want = QColor(color)
    data = bytes(im.constBits())
    step = bytes((want.blue(), want.green(), want.red()))
    xs, ys = [], []
    for y in range(im.height()):
        row = data[y * im.bytesPerLine() : (y + 1) * im.bytesPerLine()]
        hits = [x for x in range(im.width()) if row[x * 4 : x * 4 + 3] == step]
        if hits:
            ys.append(y)
            xs += [hits[0], hits[-1]]
    assert xs, f"nothing in {color}"
    return min(xs) / _PX, min(ys) / _PX, (max(xs) - min(xs) + 1) / _PX, (max(ys) - min(ys) + 1) / _PX


def _near(*mm: float):
    return pytest.approx(mm, abs=0.6)


@pytest.mark.parametrize(("width", "height"), [(210, 297), (297, 210), (148, 210), (90, 55)])
def test_exported_page_is_the_page_of_the_publication(win, tmp_path: Path, width: float, height: float) -> None:
    win._pub_doc = _doc(width, height, 2)
    out = tmp_path / "a.pdf"
    win.on_export_pdf(out)
    im = _page(out, 1)
    assert (im.width() / _PX, im.height() / _PX) == _near(width, height)
    assert _boxes(im, "#0000FF") == _near(width - 10, height - 10, 10, 10)
    if height > 100:
        assert _boxes(im, "#FF0000") == _near(20, 30, 60, 40)


@pytest.mark.parametrize(
    ("paper", "scale"),
    [(QPageSize.PageSizeId.A3, 1.0), (QPageSize.PageSizeId.A4, 1.0), (QPageSize.PageSizeId.A5, 148 / 210)],
)
def test_print_is_centred_and_only_shrinks_for_small_paper(qtbot, tmp_path: Path, paper, scale: float) -> None:
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(tmp_path / "a.pdf"))
    printer.setPageSize(QPageSize(paper))
    print_publication(printer, _doc(210, 297))
    im = _page(tmp_path / "a.pdf")
    left = (im.width() / _PX - 210 * scale) / 2
    top = (im.height() / _PX - 297 * scale) / 2
    assert _boxes(im, "#FF0000") == _near(left + 20 * scale, top + 30 * scale, 60 * scale, 40 * scale)


def test_booklet_pages_meet_at_the_fold(win, tmp_path: Path) -> None:
    win._pub_doc = _doc(148.5, 210, 4)
    win.export_booklet_pdf(tmp_path / "a.pdf")
    im = _page(tmp_path / "a.pdf")
    assert (im.width() / _PX, im.height() / _PX) == _near(297, 210)
    assert _boxes(im, "#FF0000") == _near(20, 30, 148.5 + 60, 40)
    assert _boxes(im, "#0000FF") == _near(138.5, 200, 148.5 + 10, 10)


def test_pages_on_one_sheet_are_not_stretched(win, tmp_path: Path) -> None:
    win._pub_doc = _doc(297, 210, 1)
    win.export_imposition_nup_grid_pdf(tmp_path / "a.pdf")
    _x, _y, w, h = _boxes(_page(tmp_path / "a.pdf"), "#FF0000")
    assert w / h == pytest.approx(60 / 40, rel=0.05)


def test_proof_is_at_real_size(win, tmp_path: Path) -> None:
    win._pub_doc = _doc(210, 297)
    win.export_press_crop_bleed_proof_pdf(tmp_path / "a.pdf", bleed_mm=3.0, slug_mm=12.0)
    im = _page(tmp_path / "a.pdf")
    assert (im.width() / _PX, im.height() / _PX) == _near(240, 327)
    assert _boxes(im, "#FF0000") == _near(35, 45, 60, 40)


def test_slug_line_is_small_on_a_printer(win, tmp_path: Path) -> None:
    win._pub_doc = _doc(210, 297, slug_mm=6.0)
    win.export_print_ready_pdf(tmp_path / "a.pdf")
    _x, _y, _w, h = _boxes(_page(tmp_path / "a.pdf").copy(48, 0, 200, 319 * _PX), "#0369A1")
    assert h < 5.0
