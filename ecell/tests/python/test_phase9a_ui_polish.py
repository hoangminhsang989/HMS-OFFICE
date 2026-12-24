"""Phase 9A UI polish, Print DPI scaling, visible scrollbars, and lazy startup tests."""

from __future__ import annotations

import os
import re
import zlib
from pathlib import Path

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QFontMetricsF, QPainter
from PySide6.QtWidgets import QApplication, QToolButton

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.print_engine import (
    _print_qfont,
    export_workbook_pdf,
    render_print_page_image,
)
from hms_excel_core import MAX_COLS, MAX_ROWS


def test_lazy_backstage_and_ribbon_startup_contracts(qtbot) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)

    assert win._backstage is None
    assert win.is_backstage_open() is False
    assert win.ribbon._built_tabs == {0}

    btn = win.ribbon.command_button("formulas.recalc_now")
    assert btn is not None
    assert btn.text() != ""

    win.open_backstage("Print")
    assert win._backstage is not None
    assert win.is_backstage_open() is True
    assert win.backstage.current_section() == "Print"

    win.close_backstage()
    assert win.is_backstage_open() is False


def test_ribbon_all_tabs_zero_button_text_clipping(qtbot) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1366, 860)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.show()
    QApplication.processEvents()

    r = win.ribbon
    r.ensure_all_tabs_built()

    goto_btn = r.command_button("home.goto_special")
    assert goto_btn is not None
    assert goto_btn.text() == "Đi tới..."
    assert goto_btn.width() >= 104

    clipped: list[tuple[str, str, str, int, int]] = []
    for i in range(r._stack.count()):
        r._stack.setCurrentIndex(i)
        QApplication.processEvents()
        page = r._stack.widget(i)
        tab_lbl = r._all_tab_labels[i] if i < len(r._all_tab_labels) else f"tab_{i}"
        for btn in page.findChildren(QToolButton):
            txt = btn.text()
            if not txt or btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonIconOnly:
                continue
            fm = btn.fontMetrics()
            tw = max(fm.horizontalAdvance(part) for part in txt.split("\n"))
            bw = btn.width()
            ico = (
                btn.iconSize().width() + 4
                if btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextBesideIcon
                else 0
            )
            avail = bw - ico - 6
            if tw > avail:
                clipped.append((tab_lbl, btn.objectName(), txt, tw, avail))

    assert clipped == []


def test_grid_scrollbars_keep_sparse_bounds_and_render_handles(qtbot) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1200, 760)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.show()
    QApplication.processEvents()

    g = win.grid_canvas
    assert g.v_scroll.maximum() == MAX_ROWS - 1
    assert g.h_scroll.maximum() == MAX_COLS - 1
    assert g.v_scroll.isVisible()
    assert g.h_scroll.isVisible()

    v_img = g.v_scroll.grab().toImage()
    h_img = g.h_scroll.grab().toImage()
    v_colors = {v_img.pixelColor(v_img.width() // 2, y).name() for y in range(4, min(60, v_img.height() - 4))}
    h_colors = {h_img.pixelColor(x, h_img.height() // 2).name() for x in range(4, min(60, h_img.width() - 4))}
    assert len(v_colors) >= 2
    assert len(h_colors) >= 2


def test_print_engine_font_dpi_compensation_and_pdf_scale(qtbot, tmp_path: Path) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "Product")
    bridge.set_cell_input(0, 1, "Monitor 4K")
    bridge.set_cell_input(0, 2, "Dock USB-C")
    bridge.set_cell_input(0, 3, "Grand Total")

    img = render_print_page_image(bridge, bridge.active_sheet(), 1, width_px=800)
    assert img.width() == 800
    p = QPainter(img)
    try:
        f_img = _print_qfont(p, "Calibri", 11.0)
        expected_pt = 11.0 * (72.0 / float(img.logicalDpiY() or 72.0))
        assert abs(f_img.pointSizeF() - expected_pt) < 0.05
    finally:
        p.end()

    pdf_path = tmp_path / "parity.pdf"
    written = export_workbook_pdf(bridge, pdf_path)
    assert written == 1

    raw = pdf_path.read_bytes()
    assert raw.startswith(b"%PDF-") and len(raw) > 2000
    tf_sizes: list[float] = []
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", raw, re.S):
        try:
            dec = zlib.decompress(m.group(1)).decode("latin1", errors="replace")
        except Exception:
            continue
        for match in re.finditer(r"/F\d+\s+([0-9]+(?:\.[0-9]+)?)\s+Tf", dec):
            tf_sizes.append(float(match.group(1)))

    if tf_sizes:
        assert max(tf_sizes) <= 13.0


def test_review_fixes_high_dpi_print_overflow_and_lazy_ribbon_contracts(qtbot) -> None:
    # Finding 1: High-DPI QPrinter (600 / 1200 DPI) must not clamp scaled pointSizeF to 1.0
    class _FakeHighDpiDevice:
        def __init__(self, dpi: int) -> None:
            self._dpi = dpi

        def logicalDpiY(self) -> int:
            return self._dpi

    class _FakePainter:
        def __init__(self, dpi: int) -> None:
            self._dev = _FakeHighDpiDevice(dpi)

        def device(self):
            return self._dev

    f600 = _print_qfont(_FakePainter(600), "Calibri", 7.5)  # type: ignore[arg-type]
    assert abs(f600.pointSizeF() - (7.5 * 72.0 / 600.0)) < 0.02
    f1200 = _print_qfont(_FakePainter(1200), "Calibri", 8.0)  # type: ignore[arg-type]
    assert f1200.pointSizeF() < 0.6

    # Finding 2: Single-neighbor overflow across empty B1, vertical merge collision guard, and 90-deg rotation
    b = WorkbookBridge()
    b.set_cell_input(0, 0, "AAAAAAAAAAAAAAAAAAAA")
    b.set_cell_input(0, 2, "Stop")
    b.set_col_width(0, 40.0)
    b.set_col_width(1, 40.0)
    b.merge_cells(3, 0, 4, 0)  # A4:A5
    b.set_cell_input(3, 0, "ZZZZZZZZZZZZZZZZZZZZ")
    b.set_cell_input(4, 1, "B5Block")
    b.set_row_height(6, 80.0)
    b.set_col_width(2, 48.0)
    b.set_cell_input(6, 2, "RotatedHeader90")
    b.apply_style_range(6, 2, 6, 2, {"alignment": {"text_rotation": 90}})
    rendered = render_print_page_image(b, b.active_sheet(), 1, width_px=800)
    assert rendered.width() == 800 and not rendered.isNull()

    # Check pixel geometry in 800px letter page (page_w_pt=612, fit_s=800/612, m_left=0.7*72=50.4pt, m_top=0.75*72=54pt)
    fit_s = 800.0 / 612.0
    pt_scale = 0.75 * fit_s
    x_b0 = round((50.4 + 40.0 * 0.75) * fit_s) + 2
    x_b1 = round((50.4 + 80.0 * 0.75) * fit_s) - 2
    y_r0 = round(54.0 * fit_s) + 1
    y_r1 = round((54.0 + 20.0 * 0.75) * fit_s) - 1
    dark_in_b1 = sum(
        1
        for x in range(x_b0, x_b1)
        for y in range(y_r0, y_r1)
        if rendered.pixelColor(x, y).lightness() < 220
    )
    assert dark_in_b1 > 20, f"Expected A1 text overflow pixels in empty B1, got {dark_in_b1}"

    # Verify A4:A5 (rows 3..4) does NOT overflow into empty B4 because B5 is occupied
    y_r3 = round((54.0 + 60.0 * 0.75) * fit_s) + 1
    y_r4 = round((54.0 + 80.0 * 0.75) * fit_s) - 1
    dark_in_b4 = sum(
        1
        for x in range(x_b0, x_b1)
        for y in range(y_r3, y_r4)
        if rendered.pixelColor(x, y).lightness() < 220
    )
    assert dark_in_b4 == 0, f"Expected vertical merge A4:A5 blocked from B4 by B5, got {dark_in_b4} pixels"

    # Verify rotated 90-degree text in tall narrow C7 (row 6, col 2) spans near top and bottom of tall cell
    x_c0 = round((50.4 + 80.0 * 0.75) * fit_s) + 2
    x_c1 = round((50.4 + (80.0 + 48.0) * 0.75) * fit_s) - 2
    y_c_top0 = round((54.0 + 120.0 * 0.75) * fit_s) + 4
    y_c_top1 = y_c_top0 + round(18.0 * pt_scale)
    y_c_bot0 = round((54.0 + 200.0 * 0.75) * fit_s) - round(18.0 * pt_scale)
    y_c_bot1 = round((54.0 + 200.0 * 0.75) * fit_s) - 4
    top_rot_px = sum(1 for x in range(x_c0, x_c1) for y in range(y_c_top0, y_c_top1) if rendered.pixelColor(x, y).lightness() < 220)
    bot_rot_px = sum(1 for x in range(x_c0, x_c1) for y in range(y_c_bot0, y_c_bot1) if rendered.pixelColor(x, y).lightness() < 220)
    assert top_rot_px > 5 and bot_rot_px > 5, f"Expected tall unclipped 90-deg text pixels, got top={top_rot_px}, bot={bot_rot_px}"

    # Finding 3, 4 & 6: Lazy state preservation + full _LazyButtonMap dict protocol + __dir__
    import hms_excel.ui as ui_pkg

    assert "FormatCellsDialog" in dir(ui_pkg)
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1200, 760)
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.open_backstage("Info")
    win.close_backstage()
    win.ribbon.sync_show_comments(True)
    win.show()
    QApplication.processEvents()

    assert win.ribbon.command_button("view.formula_bar").isChecked() is True
    assert win.ribbon.command_button("review.show_comments").isChecked() is True
    assert "review.protect_sheet" in list(win.ribbon._command_buttons.keys())
    assert len(win.ribbon._command_buttons) >= 70
    # Finding 5: Default 1200x760 Home tab must fit cleanly on Windows and never squeeze labels below text width
    home_page = win.ribbon._stack.widget(0)
    if os.environ.get("QT_QPA_PLATFORM", "").lower() != "offscreen":
        assert home_page.sizeHint().width() <= 1200
    for btn in home_page.findChildren(QToolButton):
        txt = btn.text()
        if not txt or btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonIconOnly:
            continue
        fm = btn.fontMetrics()
        tw = max(fm.horizontalAdvance(part) for part in txt.split("\n"))
        ico = btn.iconSize().width() + 4 if btn.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextBesideIcon else 0
        assert tw <= btn.width() - ico - 6, f"Clipped Home button {btn.objectName()}: tw={tw}, w={btn.width()}"

