"""Header pictures, numbers of pages over several sheets, and the choices of what is printed."""

from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QFont, QImage
from PySide6.QtWidgets import QApplication

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import PageSetupDialog
from hms_excel.ui.dialogs.print_preview_dialog import PrintPreviewWidget
from hms_excel.ui.print_engine import build_print_job_pages, export_workbook_pdf, render_print_page_image


@pytest.fixture()
def bridge(qapp: QApplication) -> WorkbookBridge:
    b = WorkbookBridge()
    b.set_cell_input(0, 0, "Tên")
    b.set_cell_input(1, 0, "3")
    return b


@pytest.fixture()
def logo(tmp_path: Path) -> Path:
    img = QImage(192, 96, QImage.Format.Format_RGB32)
    img.fill(QColor("#C81E1E"))
    img.setDotsPerMeterX(3780)
    img.setDotsPerMeterY(3780)
    path = tmp_path / "logo.png"
    assert img.save(str(path))
    return path


def _red_box(bridge: WorkbookBridge) -> tuple[float, float, float, float] | None:
    """Box of the red picture on the first page, in points."""
    ps = bridge.get_page_setup()
    img = render_print_page_image(bridge, bridge.active_sheet(), 1, width_px=int(ps["paper_width_in"] * 144))
    hits = [
        (x, y)
        for y in range(0, img.height(), 2)
        for x in range(0, img.width(), 2)
        if (c := img.pixelColor(x, y)).red() > 180 and c.green() < 60
    ]
    if not hits:
        return None
    xs, ys = [h[0] / 2 for h in hits], [h[1] / 2 for h in hits]
    return min(xs), min(ys), max(xs), max(ys)


def test_header_picture_is_printed_where_its_code_stands(bridge: WorkbookBridge, logo: Path, tmp_path: Path) -> None:
    dlg = PageSetupDialog(bridge)
    dlg._last_hf_edit = dlg.odd_header_left_edit
    assert dlg.insert_hf_picture(str(logo))
    dlg.odd_header_left_edit.insert("ABC\nhai")
    dlg.resize_hf_picture("LH", 36.0)
    assert dlg.apply_to_bridge()
    left, top, right, bottom = _red_box(bridge)
    margins = bridge.get_page_setup()["margins"]
    assert (left, top) == pytest.approx((margins["left"] * 72, margins["header"] * 72), abs=2)
    assert (right - left, bottom - top) == pytest.approx((72, 36), abs=2)

    path = tmp_path / "a.xlsx"
    bridge.save_file(str(path))
    again = WorkbookBridge()
    again.open_file(str(path))
    assert _red_box(again) == pytest.approx((left, top, right, bottom), abs=2)
    assert again.get_page_setup()["header_footer"]["odd_header"] == "&L&GABC\nhai"
    bridge.set_page_setup({"draft": True})
    assert _red_box(bridge) is None


def test_a_file_that_is_no_picture_is_refused(bridge: WorkbookBridge, tmp_path: Path) -> None:
    (tmp_path / "x.png").write_bytes(b"no picture")
    dlg = PageSetupDialog(bridge)
    assert not dlg.insert_hf_picture(str(tmp_path / "x.png"))
    assert dlg.odd_header_center_edit.text() == ""


def test_font_codes_go_before_the_marked_text(bridge: WorkbookBridge) -> None:
    dlg = PageSetupDialog(bridge)
    dlg.odd_header_center_edit.setText("2026")
    dlg.odd_header_center_edit.selectAll()
    dlg._last_hf_edit = dlg.odd_header_center_edit
    font = QFont("Arial", 14)
    font.setBold(True)
    dlg.format_hf_text(font)
    assert dlg.odd_header_center_edit.text() == '&"Arial,Bold"&14 2026'
    assert dlg.apply_to_bridge()
    run = bridge.format_header_footer(1, 1)["header"]["center_runs"][0]
    assert (run["font_name"], run["font_size_pt"], run["bold"], run["text"].strip()) == ("Arial", 14.0, True, "2026")


def test_raised_and_lowered_header_text(bridge: WorkbookBridge) -> None:
    bridge.set_page_setup({"header_footer": {"odd_header": "&Cm&X2&X H&Y2"}})
    runs = bridge.format_header_footer(1, 1)["header"]["center_runs"]
    assert [(r["text"], r["superscript"], r["subscript"]) for r in runs] == [
        ("m", False, False),
        ("2", True, False),
        (" H", False, False),
        ("2", False, True),
    ]


def test_centimetres_do_not_change_margins_that_were_not_touched(bridge: WorkbookBridge) -> None:
    bridge.set_page_setup({"margins": {**bridge.get_page_setup()["margins"], "left": 0.7, "top": 0.75}})
    dlg = PageSetupDialog(bridge, lang="vi")
    assert dlg.margin_left_spin.suffix() == " cm"
    assert dlg.margin_left_spin.value() == pytest.approx(1.78)
    dlg.margin_top_spin.setValue(2.54)
    assert dlg.apply_to_bridge()
    margins = bridge.get_page_setup()["margins"]
    assert margins["left"] == pytest.approx(0.7, abs=1e-9)
    assert margins["top"] == pytest.approx(1.0)


def _two_more_sheets(bridge: WorkbookBridge) -> list[str]:
    first = bridge.active_sheet()
    names = [first, bridge.add_sheet("Hai"), bridge.add_sheet("Ba")]
    for name in names:
        bridge.set_active_sheet(name)
        bridge.set_cell_input(0, 0, name)
        bridge.set_cell_input(89, 0, "cuối")
    bridge.set_active_sheet(first)
    return names


def test_page_numbers_run_on_over_the_sheets(bridge: WorkbookBridge) -> None:
    names = _two_more_sheets(bridge)
    pages = build_print_job_pages(bridge, print_what="workbook")
    assert [p["page_info"]["page_number"] for p in pages] == list(range(1, len(pages) + 1))
    assert {p["pagination"]["total_pages"] for p in pages} == {len(pages)}
    bridge.set_page_setup({"first_page_number": 20, "use_first_page_number": True}, sheet=names[2])
    pages = build_print_job_pages(bridge, print_what="workbook")
    assert [p["page_info"]["page_number"] for p in pages if p["sheet"] == names[2]][:2] == [20, 21]


def test_sheets_chosen_together_are_printed_together(bridge: WorkbookBridge) -> None:
    names = _two_more_sheets(bridge)
    assert {p["sheet"] for p in build_print_job_pages(bridge)} == {names[0]}
    bridge.select_sheets([names[2], names[0]])
    assert bridge.selected_sheets() == [names[0], names[2]]
    assert {p["sheet"] for p in build_print_job_pages(bridge)} == {names[0], names[2]}
    bridge.set_active_sheet(names[2])
    assert len(bridge.selected_sheets()) == 2
    bridge.set_active_sheet(names[1])
    assert bridge.selected_sheets() == [names[1]]


def test_tabs_are_chosen_with_ctrl_and_shift(qapp: QApplication, monkeypatch: pytest.MonkeyPatch) -> None:
    win = ExcelMainWindow()
    names = _two_more_sheets(win.bridge)
    tabs = win.sheet_tabs

    def click(name: str, key: Qt.KeyboardModifier) -> list[str]:
        monkeypatch.setattr(QApplication, "keyboardModifiers", staticmethod(lambda: key))
        tabs._on_tab_clicked(name)
        return win.bridge.selected_sheets()

    none, ctrl, shift = Qt.KeyboardModifier.NoModifier, Qt.KeyboardModifier.ControlModifier, Qt.KeyboardModifier.ShiftModifier
    assert click(names[2], ctrl) == [names[0], names[2]]
    assert tabs.tab_button(names[2]).property("grouped") is True
    assert click(names[0], ctrl) == [names[2]]
    assert win.bridge.active_sheet() == names[2]
    assert click(names[0], shift) == names
    assert click(names[1], none) == [names[1]]
    assert not tabs.tab_button(names[2]).property("grouped")
    win.close()


def test_print_area_can_be_passed_over(bridge: WorkbookBridge) -> None:
    bridge.set_cell_input(89, 0, "cuối")
    bridge.set_print_area("A1:A2")
    assert len(build_print_job_pages(bridge)) == 1
    assert len(build_print_job_pages(bridge, ignore_print_area=True)) == 2
    assert bridge.get_print_area() == [(0, 0, 1, 0)]


def test_a_table_and_a_chart_are_printed_alone(bridge: WorkbookBridge, tmp_path: Path) -> None:
    fitz = pytest.importorskip("fitz")
    bridge.set_cell_input(89, 3, "ngoài bảng")
    bridge.create_table(0, 0, 1, 0)
    bridge.set_selection((0, 0))
    page = build_print_job_pages(bridge, print_what="table")
    assert [p["page_info"]["row_range"] for p in page] == [(0, 1)]
    chart = bridge.create_chart_from_selection(0, 0, 1, 0, chart_type="column_clustered", x=80.0, y=20.0, width=320.0, height=220.0)
    out = tmp_path / "chart.pdf"
    assert export_workbook_pdf(bridge, out, print_what="chart", chart_id=int(chart["id"])) == 1
    with fitz.open(out) as pdf:
        assert pdf[0].rect.width > pdf[0].rect.height
        assert pdf[0].get_drawings()


def test_margins_are_dragged_in_the_preview(bridge: WorkbookBridge, qapp: QApplication) -> None:
    from PySide6.QtTest import QTest

    preview = PrintPreviewWidget(bridge)
    preview.resize(900, 700)
    preview.show()
    qapp.processEvents()
    preview.margins_btn.setChecked(True)
    lines = preview.canvas_label.margin_lines()
    assert set(lines) == {"left", "right", "top", "bottom", "header", "footer"}
    start = QPointF(lines["left"].x1(), lines["left"].center().y()).toPoint()
    page = preview.canvas_label._picture_rect()
    inch = page.width() / bridge.get_page_setup()["paper_width_in"]
    QTest.mousePress(preview.canvas_label, Qt.MouseButton.LeftButton, pos=start)
    QTest.mouseMove(preview.canvas_label, start + QPointF(inch, 0).toPoint())
    QTest.mouseRelease(preview.canvas_label, Qt.MouseButton.LeftButton, pos=start + QPointF(inch, 0).toPoint())
    assert bridge.get_page_setup()["margins"]["left"] == pytest.approx(1.7, abs=0.05)
    preview.margins_btn.setChecked(False)
    assert preview.canvas_label.margin_lines() == {}
    preview.close()


def test_printing_can_be_called_off(bridge: WorkbookBridge, tmp_path: Path) -> None:
    from PySide6.QtPrintSupport import QPrinter

    from hms_excel.ui.print_engine import render_print_job_to_printer

    bridge.set_cell_input(200, 0, "cuối")
    printer = QPrinter()
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(tmp_path / "p.pdf"))
    seen: list[tuple[int, int]] = []

    def progress(page: int, pages: int) -> bool:
        seen.append((page, pages))
        return page < 3

    assert render_print_job_to_printer(printer, bridge, progress=progress) == 2
    assert [p for p, _n in seen] == [1, 2, 3]


def test_print_page_offers_only_what_there_is(qapp: QApplication) -> None:
    win = ExcelMainWindow()
    combo = win.backstage.print_what_combo
    win.open_backstage("Print")
    usable = {combo.itemData(i): combo.model().item(i).isEnabled() for i in range(combo.count())}
    assert usable == {"active": True, "workbook": True, "selection": True, "table": False, "chart": False}
    win.close_backstage()
    win.bridge.set_cell_input(0, 0, "a")
    win.bridge.set_cell_input(1, 0, "1")
    chart = win.bridge.create_chart_from_selection(0, 0, 1, 0, chart_type="column_clustered", x=80.0, y=20.0, width=320.0, height=220.0)
    win.grid_canvas.select_drawing(int(chart["drawing_id"]))
    win.open_backstage("Print")
    assert combo.currentData() == "chart"
    assert win.backstage.print_preview_widget.total_pages() == 1
    win.close()


def test_charts_are_laid_out_as_in_excel(bridge: WorkbookBridge) -> None:
    from hms_excel.ui.charts.chart_renderer import _legend_entries, render_chart_to_image

    for r, row in enumerate((("", "A", "B"), ("T1", 10, 20), ("T2", 25, 15), ("T3", 18, 32))):
        for c, v in enumerate(row):
            bridge.set_cell_input(r, c, str(v))

    def chart(kind: str, turned: bool = False) -> dict:
        made = bridge.create_chart_from_selection(0, 0, 3, 2, chart_type=kind, x=80.0, y=20.0, width=320.0, height=220.0)
        snap = bridge.evaluate_chart_snapshot(int(made["id"]))
        snap["x_axis"] = {**(snap.get("x_axis") or {}), "reversed": turned}
        return snap

    def tops(snap: dict) -> dict[tuple[str, str], float]:
        _img, targets = render_chart_to_image(snap, 400, 300)
        return {(t.series_name, t.category): t.bounds.top() for t in targets}

    lying = tops(chart("bar_clustered"))
    assert lying[("A", "T1")] > lying[("B", "T1")] > lying[("A", "T3")]
    turned = tops(chart("bar_clustered", turned=True))
    assert turned[("A", "T1")] < turned[("B", "T1")] < turned[("A", "T3")]
    assert [name for name, _c, _l in _legend_entries(chart("bar_clustered"))] == ["B", "A"]
    assert [name for name, _c, _l in _legend_entries(chart("pie"))] == ["T1", "T2", "T3"]
    assert [(name, line) for name, _c, line in _legend_entries(chart("line"))] == [("A", True), ("B", True)]
