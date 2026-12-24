"""Text on a slide is as large as its size in points says, on every screen, picture and printer."""

from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QMarginsF, QRectF, QSize
from PySide6.QtGui import QColor, QFont, QImage, QPageLayout, QPainter
from PySide6.QtPdf import QPdfDocument
from PySide6.QtPrintSupport import QPrinter

from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import paint_slide, print_slides

_KINDS = {
    "plain": {},
    "spaced": {"line_spacing": 1.2},
    "highlighted": {"text_highlight": "#FFFF80"},
}


def _slide(**extra) -> dict:
    box = {"id": "a", "kind": "textbox", "x_pt": 40.0, "y_pt": 40.0, "w_pt": 880.0, "h_pt": 200.0}
    return {"elements": [{**box, "text": "HHHH", "font_family": "Arial", "font_size_pt": 60.0, **extra}]}


def _deck(*slides: dict) -> dict:
    return {"slide_width_pt": 960.0, "slide_height_pt": 540.0, "media": {}, "slides": list(slides)}


def _image(width: int, height: int, dpi: float = 96.0) -> QImage:
    im = QImage(width, height, QImage.Format.Format_RGB32)
    im.setDotsPerMeterX(round(dpi / 0.0254))
    im.setDotsPerMeterY(round(dpi / 0.0254))
    im.fill(QColor("white"))
    return im


def _dark(im: QImage) -> tuple[int, int, int, int]:
    """Left, top, width and height of the dark pixels."""
    gray = im.convertToFormat(QImage.Format.Format_Grayscale8)
    rows = [bytes(gray.constScanLine(y))[: gray.width()] for y in range(gray.height())]
    ys = [y for y, row in enumerate(rows) if min(row) < 110]
    xs = [x for x in range(gray.width()) if any(rows[y][x] < 110 for y in ys)]
    return xs[0], ys[0], xs[-1] - xs[0] + 1, ys[-1] - ys[0] + 1


def _expected() -> tuple[int, int]:
    im = _image(960, 540)
    font = QFont("Arial")
    font.setPixelSize(60)
    p = QPainter(im)
    p.setFont(font)
    p.drawText(50, 200, "HHHH")
    p.end()
    return _dark(im)[2:]


def _page(path: Path, page: int = 0) -> QImage:
    doc = QPdfDocument()
    doc.load(str(path))
    size = doc.pagePointSize(page)
    picture = doc.render(page, QSize(1200, round(1200 * size.height() / size.width())))
    im = _image(picture.width(), picture.height())
    p = QPainter(im)
    p.drawImage(0, 0, picture)
    p.end()
    doc.close()
    return im


def _pdf_printer(path: Path) -> QPrinter:
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(path))
    printer.setPageOrientation(QPageLayout.Orientation.Landscape)
    printer.setPageMargins(QMarginsF(20, 20, 20, 20), QPageLayout.Unit.Millimeter)
    return printer


@pytest.mark.parametrize("kind", _KINDS)
@pytest.mark.parametrize("dpi", [72.0, 96.0, 300.0])
def test_text_has_its_size_in_pictures_of_any_resolution(qtbot, kind: str, dpi: float) -> None:
    im = _image(960, 540, dpi)
    p = QPainter(im)
    paint_slide(p, QRectF(0, 0, 960, 540), _slide(**_KINDS[kind]), 960, 540, {})
    p.end()
    assert _dark(im)[2:] == pytest.approx(_expected(), abs=3)


@pytest.mark.parametrize("kind", _KINDS)
def test_text_has_its_size_on_a_printer(qtbot, tmp_path: Path, kind: str) -> None:
    out = tmp_path / "slides.pdf"
    print_slides(_pdf_printer(out), _deck(_slide(**_KINDS[kind])))
    im = _page(out)
    # The slide fills the width between the margins of 20 mm on a page of 297 mm.
    scale = im.width() * 257.0 / 297.0 / 960.0
    assert _dark(im)[2:] == pytest.approx([v * scale for v in _expected()], abs=4)


def test_printed_slide_keeps_its_shape_inside_the_margins(qtbot, tmp_path: Path) -> None:
    out = tmp_path / "slides.pdf"
    dark = {"bg_color": "#202020", "elements": []}
    print_slides(_pdf_printer(out), _deck(dark, dark))
    im = _page(out, 1)
    left, top, width, height = _dark(im)
    assert width / height == pytest.approx(960 / 540, rel=0.01)
    assert left == pytest.approx(im.width() * 20 / 297, abs=3)
    assert top == pytest.approx((im.height() - height) / 2, abs=3)


def test_handout_stays_on_the_page(qtbot, tmp_path: Path) -> None:
    win = PPointMainWindow()
    qtbot.addWidget(win)
    win._deck = _deck({"bg_color": "#202020", "elements": [], "notes": "Ghi chú"})
    im = _page(win.export_handout_pdf(tmp_path / "handout.pdf"))
    left, _top, width, _height = _dark(im)
    assert left == pytest.approx(im.width() - left - width, abs=4)


def test_long_text_with_spacing_is_not_cut_off(qtbot) -> None:
    im = _image(960, 540)
    p = QPainter(im)
    paint_slide(p, QRectF(0, 0, 960, 540), _slide(text="H\nH\nH\nH", h_pt=80.0, line_spacing=1.2), 960, 540, {})
    p.end()
    assert _dark(im)[3] > 200
