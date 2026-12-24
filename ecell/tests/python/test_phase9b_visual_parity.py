"""Phase 9B UI, View Mode, Table/CF Print Parity, and Chart DPI tests."""

from __future__ import annotations

import re
import zlib
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QApplication, QGroupBox

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.charts.chart_renderer import _chart_font
from hms_excel.ui.print_engine import export_workbook_pdf, render_print_page_image


def test_backstage_groupbox_titles_escape_ampersands(qtbot) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    titles = [gb.title() for gb in win.backstage.findChildren(QGroupBox)]
    assert "Nhà phát triển, Tự động hóa && Tiện ích" in titles
    assert "Bảo vệ Sổ tính && Trang tính" in titles
    assert "Công thức && Tính toán" in titles


def test_ribbon_smart_multiline_wrap_splits_delimited_labels(qtbot) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.ribbon.ensure_all_tabs_built()

    dev_btn = win.ribbon.command_button("developer.automation")
    ttc_btn = win.ribbon.command_button("data.text_to_columns")
    assert dev_btn is not None and dev_btn.text() == "Macros /\nTự động hóa"
    assert ttc_btn is not None and ttc_btn.text() == "Tách\ncột"


def test_page_layout_badge_positioned_right_of_col_a_and_table_print_cf_parity(
    qtbot, tmp_path: Path
) -> None:
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    win.resize(1366, 860)
    b = win.bridge
    b.set_cell_input(0, 0, "Region")
    b.set_cell_input(0, 1, "Q1")
    b.set_cell_input(0, 2, "Total")
    b.set_cell_input(1, 0, "North")
    b.set_cell_input(1, 1, "100")
    b.set_cell_input(1, 2, "250")
    b.set_cell_input(2, 0, "South")
    b.set_cell_input(2, 1, "50")
    b.set_cell_input(2, 2, "80")

    b.create_table(0, 0, 2, 2, name="PerfTbl")
    b.add_cf_rule("C2:C3", {"kind": "data_bar", "color_rgb": 0x638EC6})
    b.add_cf_rule("B2:B3", {"kind": "icon_set", "icon_set": "3Arrows"})
    b.create_chart_from_selection(
        0, 0, 2, 1, chart_type="column_clustered", title="Sales Chart", x=20.0, y=100.0, width=360.0, height=200.0
    )

    b.set_view_mode("page_layout")
    win.setAttribute(Qt.WidgetAttribute.WA_DontShowOnScreen, True)
    win.show()
    QApplication.processEvents()

    # Cell A1 top-left padding corner must display table header fill (#4472C4 blue-ish), not gray badge (#F3F4F6)
    img_grid = win.grid_canvas.grab().toImage()
    a1_x = win.grid_canvas._row_header_width() + 2
    a1_y = win.grid_canvas._col_header_height() + 2
    a1_col = img_grid.pixelColor(a1_x, a1_y)
    assert a1_col.blue() > a1_col.red() + 40, f"Expected blue Table header under Page Layout, got {a1_col.name()}"

    # Print preview image must render Table blue header AND DataBar blue fill inside C2
    pimg = render_print_page_image(b, b.active_sheet(), 1, width_px=800)
    fit_s = 800.0 / 612.0
    hx = round((50.4 + 2.0) * fit_s)
    hy = round((54.0 + 2.0) * fit_s)
    hdr_col = pimg.pixelColor(hx, hy)
    assert hdr_col.blue() > hdr_col.red() + 40, f"Expected Table header blue in Print Preview, got {hdr_col.name()}"

    c2_x = round((50.4 + 132.0 * 0.75) * fit_s)
    c2_y = round((54.0 + 22.0 * 0.75) * fit_s)
    c2_col = pimg.pixelColor(c2_x, c2_y)
    assert c2_col != QColor("#FFFFFF"), "Expected DataBar fill inside printed C2 cell"

    # Chart DPI font scaling stays proportional across 96-DPI and 150-DPI PDF output
    f_scaled = _chart_font(10.0, 96.0 / 150.0, demibold=True)
    assert abs(f_scaled.pointSizeF() - 6.4) < 0.05

    pdf_path = tmp_path / "chart_table_cf.pdf"
    assert export_workbook_pdf(b, pdf_path) == 1
    raw = pdf_path.read_bytes()
    assert raw.startswith(b"%PDF-") and len(raw) > 3000
    tf_sizes: list[float] = []
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", raw, re.S):
        try:
            dec = zlib.decompress(m.group(1)).decode("latin1", errors="replace")
        except Exception:
            continue
        for mm in re.finditer(r"/F\d+\s+([0-9]+(?:\.[0-9]+)?)\s+Tf", dec):
            tf_sizes.append(float(mm.group(1)))
    if tf_sizes:
        assert max(tf_sizes) <= 14.0


def test_print_engine_draft_table_visibility_and_cf_color_precedence() -> None:
    b = WorkbookBridge()
    b.set_cell_input(0, 0, "AlertHeader")
    b.set_cell_input(1, 0, "10")
    b.create_table(0, 0, 1, 0, name="TableDraftTest")

    # Draft mode must keep white paper + readable dark text (never white-on-white invisible header)
    b.set_page_setup({"draft": True})
    img_draft = render_print_page_image(b, b.active_sheet(), 1, width_px=800)
    fit_s = 800.0 / 612.0
    x0 = round(50.4 * fit_s) + 2
    x1 = round((50.4 + 48.0) * fit_s) - 2
    y0 = round(54.0 * fit_s) + 1
    y1 = round((54.0 + 15.0) * fit_s) - 1
    dark_draft_px = sum(
        1
        for x in range(x0, x1)
        for y in range(y0, y1)
        if img_draft.pixelColor(x, y).lightness() < 150
    )
    assert dark_draft_px > 20, f"Expected dark readable text in draft Table header, got {dark_draft_px}"

    # Non-draft CF font_color_rgb (dark red 0x9C0006) + fill (pink 0xFFC7CE) must override white Table font
    b.set_page_setup({"draft": False})
    b.add_cf_rule(
        "A1:A1",
        {
            "kind": "expression",
            "formula": "=TRUE",
            "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFC7CE}, "font": {"color_rgb": 0x9C0006, "bold": False}},
        },
    )
    img_cf = render_print_page_image(b, b.active_sheet(), 1, width_px=800)
    red_text_px = 0
    for x in range(x0, x1):
        for y in range(y0, y1):
            c = img_cf.pixelColor(x, y)
            if c.red() > 110 and c.green() < 110 and c.blue() < 110:
                red_text_px += 1
    assert red_text_px > 10, f"Expected dark-red CF text over pink CF fill in Table header, got {red_text_px}"

