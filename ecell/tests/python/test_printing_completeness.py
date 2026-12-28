"""Comprehensive verification for HMS-ECELL printing, preview, Page Setup, Scale to Fit, and COM print methods."""

from __future__ import annotations

from pathlib import Path
import struct
import zlib

from PySide6.QtCore import QBuffer, QIODevice, QPoint, QRect, Qt
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtPdf import QPdfDocument
from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from PySide6.QtWidgets import QApplication, QDialog, QMenu
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.automation import Workbook
from hms_excel.automation.typelib_builder import build_interface_members
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.backstage import BackstageView
from hms_excel.ui.dialogs.page_setup_dialog import PageSetupDialog
from hms_excel.ui.dialogs.print_preview_dialog import PrintPreviewWidget
from hms_excel.ui.grid_canvas import GridCanvas
from hms_excel.ui.print_engine import (
    build_print_job_pages,
    export_workbook_pdf,
    render_print_job_to_printer,
    render_print_page_image,
    resolve_printable_sheets,
)

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture()
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication(["hms-ecell-test"])
    yield app


def _make_colored_png_bytes(width: int = 32, height: int = 24) -> bytes:
    img = QImage(width, height, QImage.Format.Format_ARGB32)
    img.fill(QColor("#E53935"))
    p = QPainter(img)
    p.fillRect(0, height // 2, width, height // 2, QColor("#1E88E5"))
    p.end()
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    img.save(buf, "PNG")
    return bytes(buf.data())


def _pdf_page_count(pdf_path: Path) -> int:
    doc = QPdfDocument()
    err = doc.load(str(pdf_path))
    assert err == QPdfDocument.Error.None_, f"QPdfDocument load error: {err}"
    assert doc.status() == QPdfDocument.Status.Ready
    return int(doc.pageCount())


def test_backstage_print_opens_single_page_setup_dialog(qapp, monkeypatch) -> None:
    win = ExcelMainWindow()
    try:
        win.bridge.set_cell_input(0, 0, "Header")
        win.open_backstage("Print")
        qapp.processEvents()

        exec_calls: list[bool] = []
        preview_hidden_states: list[bool] = []

        def fake_exec(self_dlg: PageSetupDialog) -> int:
            exec_calls.append(True)
            preview_hidden_states.append(bool(self_dlg.preview_btn.isHidden()))
            return int(QDialog.DialogCode.Rejected)

        monkeypatch.setattr(PageSetupDialog, "exec", fake_exec)

        # Clicking the Backstage Print "Page Setup..." link must open strictly ONE dialog.
        win.backstage.print_page_setup_link.click()
        assert len(exec_calls) == 1
        assert preview_hidden_states == [True]

        # Clicking the preview toolbar "Page Setup..." button also opens strictly ONE dialog.
        win.backstage.print_preview_widget.page_setup_btn.click()
        assert len(exec_calls) == 2
        assert preview_hidden_states == [True, True]
    finally:
        win.close()
        win.deleteLater()
        qapp.processEvents()


def test_printer_full_page_range_copies_and_collate_pdf(qapp, tmp_path: Path) -> None:
    bridge = WorkbookBridge()
    for r in range(180):
        bridge.set_cell_input(r, 0, f"Row {r + 1}")
        bridge.set_cell_input(r, 1, str((r + 1) * 10))
    bridge.set_page_setup({"fit_to_page": False, "scale": 100})

    jobs = build_print_job_pages(bridge, print_what="active")
    assert len(jobs) >= 3

    out_range = tmp_path / "range_copies.pdf"
    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(out_range))
    printer.setFullPage(True)
    printer.setPrintRange(QPrinter.PrintRange.PageRange)
    printer.setFromTo(2, 2)
    printer.setCopyCount(2)
    printer.setCollateCopies(True)

    printed = render_print_job_to_printer(printer, bridge, print_what="active")
    assert printer.fullPage() is True
    assert printer.pageLayout().paintRectPixels(1200) == printer.pageLayout().fullRectPixels(1200)
    # 1 selected page * 2 copies == 2 rendered output pages.
    assert printed == 2
    assert out_range.is_file() and out_range.stat().st_size > 500
    assert _pdf_page_count(out_range) == 2

    out_uncollated = tmp_path / "uncollated.pdf"
    p2 = QPrinter(QPrinter.PrinterMode.HighResolution)
    p2.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    p2.setOutputFileName(str(out_uncollated))
    p2.setFullPage(True)
    p2.setPrintRange(QPrinter.PrintRange.PageRange)
    p2.setFromTo(1, 2)
    p2.setCopyCount(2)
    p2.setCollateCopies(False)

    printed2 = render_print_job_to_printer(p2, bridge, print_what="active")
    assert printed2 == 4
    assert _pdf_page_count(out_uncollated) == 4


def test_backstage_print_settings_hidden_blank_and_zoom(qapp, tmp_path: Path) -> None:
    bridge = WorkbookBridge()
    for r in range(60):
        bridge.set_cell_input(r, 0, f"A{r + 1}")
        bridge.set_cell_input(r, 1, str(r * 2))
    bridge.add_sheet("HiddenSheet", switch=False)
    bridge.set_cell_input(0, 0, "Secret", sheet="HiddenSheet")
    bridge.set_sheet_visibility("hidden", sheet="HiddenSheet")
    bridge.add_sheet("VeryHiddenSheet", switch=False)
    bridge.set_cell_input(0, 0, "TopSecret", sheet="VeryHiddenSheet")
    bridge.set_sheet_visibility("veryHidden", sheet="VeryHiddenSheet")
    bridge.add_sheet("BlankSheet", switch=False)

    assert resolve_printable_sheets(bridge, print_what="workbook") == ["Sheet1", "BlankSheet"]

    bv = BackstageView(bridge)
    try:
        bv.refresh()

        # Orientation, paper, margins, scaling combos apply to active sheet setup.
        idx_land = bv.print_orient_combo.findData("landscape")
        assert idx_land >= 0
        bv.print_orient_combo.setCurrentIndex(idx_land)
        assert bridge.get_page_setup("Sheet1")["orientation"] == "landscape"

        idx_a4 = bv.print_paper_combo.findData("a4")
        assert idx_a4 >= 0
        bv.print_paper_combo.setCurrentIndex(idx_a4)
        assert bridge.get_page_setup("Sheet1")["paper_size"] == "a4"

        idx_narrow = bv.print_margins_combo.findData("narrow")
        assert idx_narrow >= 0
        bv.print_margins_combo.setCurrentIndex(idx_narrow)
        assert bridge.get_page_setup("Sheet1")["margins"]["left"] == pytest.approx(0.25, abs=0.01)

        idx_fit = bv.print_scaling_combo.findData("fit_sheet")
        assert idx_fit >= 0
        bv.print_scaling_combo.setCurrentIndex(idx_fit)
        ps = bridge.get_page_setup("Sheet1")
        assert ps["fit_to_page"] is True
        assert ps["fit_to_width"] == 1
        assert ps["fit_to_height"] == 1

        # Zoom modes in PrintPreviewWidget: Fit Width and Fit Page + HiDPI render.
        pw = bv.print_preview_widget
        pw.zoom_combo.setCurrentIndex(pw.zoom_combo.findData("fit_width"))
        assert pw._zoom_mode == "fit_width"
        pw.zoom_combo.setCurrentIndex(pw.zoom_combo.findData(150))
        assert pw._zoom_pct == 150
        pw.zoom_combo.setCurrentIndex(pw.zoom_combo.findData("fit_page"))
        assert pw._zoom_mode == "fit_page"
        bv.apply_language("vi")
        assert "Vừa trang" in pw.zoom_combo.itemText(pw.zoom_combo.findData("fit_page"))
        assert "Trang " in pw.page_status_label.text()
        bv.apply_language("en")
        assert pw.zoom_combo.itemText(pw.zoom_combo.findData("fit_page")) == "Fit Page"
        assert "Page " in pw.page_status_label.text()

        hi_img = render_print_page_image(bridge, "Sheet1", 0, width_px=600, dpr=2.0)
        assert hi_img.devicePixelRatio() == pytest.approx(2.0)
        assert hi_img.width() == 1200

        # Print What = selection uses explicit selection range without mutating Print_Area.
        pw.set_print_what("selection", selection_ranges=[(0, 0, 2, 1)])
        assert pw._print_what == "selection"
        assert pw._effective_selection() == [(0, 0, 2, 1)]

        # Print What = workbook excludes hidden/veryHidden sheets.
        idx_wb = bv.print_what_combo.findData("workbook")
        bv.print_what_combo.setCurrentIndex(idx_wb)
        assert pw._print_what == "workbook"
        wb_pdf = tmp_path / "backstage_wb.pdf"
        exported = pw.export_pdf(wb_pdf)
        assert exported >= 1
        assert _pdf_page_count(wb_pdf) == exported

        # Blank active sheet stays safe and reports no printable content.
        bridge.set_active_sheet("BlankSheet")
        idx_act = bv.print_what_combo.findData("active")
        bv.print_what_combo.setCurrentIndex(idx_act)
        bv.refresh()
        assert pw.has_printable_content() is False
    finally:
        bv.close()
        bv.deleteLater()
        qapp.processEvents()


def test_page_setup_dialog_hf_tabs_presets_path_and_dpi(qapp) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "Setup")
    dlg = PageSetupDialog(bridge, show_preview_btn=False)
    try:
        assert dlg.preview_btn.isHidden() is True

        # Print Quality DPI selection.
        dpi_idx = dlg.dpi_combo.findData(1200)
        assert dpi_idx >= 0
        dlg.dpi_combo.setCurrentIndex(dpi_idx)

        # Header/Footer options enable Even/First scope tabs.
        assert dlg.hf_scope_tabs.isTabEnabled(1) is False
        assert dlg.hf_scope_tabs.isTabEnabled(2) is False
        dlg.different_odd_even_chk.setChecked(True)
        dlg.different_first_chk.setChecked(True)
        assert dlg.hf_scope_tabs.isTabEnabled(1) is True
        assert dlg.hf_scope_tabs.isTabEnabled(2) is True

        dlg.scale_with_doc_chk.setChecked(False)
        dlg.align_with_margins_chk.setChecked(False)

        # Path (&Z) button inserts &Z&F into last focused edit.
        dlg._last_hf_edit = dlg.odd_header_right_edit
        dlg._insert_hf_token("&Z&F")
        assert "&Z&F" in dlg.odd_header_right_edit.text()

        # Quick header preset & custom even/first fields.
        assert dlg.header_preset_combo.count() >= 3
        dlg.header_preset_combo.setCurrentIndex(2)
        dlg.even_header_center_edit.setText("Even Header")
        dlg.first_footer_left_edit.setText("First Footer")

        dlg.apply_to_bridge()
        ps = bridge.get_page_setup("Sheet1")
        assert ps["horizontal_dpi"] == 1200
        hf = ps["header_footer"]
        assert hf["different_odd_even"] is True
        assert hf["different_first"] is True
        assert hf["scale_with_doc"] is False
        assert hf["align_with_margins"] is False
        assert hf["even_header"] != "" and "Even Header" in hf["even_header"]
        assert hf["first_footer"] != "" and "First Footer" in hf["first_footer"]
    finally:
        dlg.close()
        dlg.deleteLater()
        qapp.processEvents()


def test_ribbon_scale_to_fit_and_tab_page_layout_width(qapp) -> None:
    win = ExcelMainWindow()
    try:
        win.resize(1200, 800)
        # Switch to Page Layout tab and ensure GroupScaleToFit fits <= 1200px without clipping.
        idx = win.ribbon._cmd_tab_index.get("layout.scale_width")
        assert idx is not None
        win.ribbon._ensure_tab_built(idx)
        win.ribbon._tab_buttons[idx].click()
        qapp.processEvents()

        tab_widget = win.ribbon._stack.widget(idx)
        assert tab_widget is not None
        if qapp.platformName() != "offscreen":
            assert tab_widget.minimumSizeHint().width() <= 1200
            assert win.ribbon._stack.minimumSizeHint().width() <= 1200

        for cid in ("layout.scale_width", "layout.scale_height", "layout.scale_pct"):
            assert win.ribbon._command_buttons.raw_get(cid) is not None

        menu_w = QMenu(win)
        win._build_scale_width_menu(menu_w)
        act_w1 = next(a for a in menu_w.actions() if "1 trang" in a.text())
        act_w1.trigger()
        ps = win.bridge.get_page_setup()
        assert ps["fit_to_page"] is True
        assert ps["fit_to_width"] == 1

        menu_h = QMenu(win)
        win._build_scale_height_menu(menu_h)
        act_h2 = next(a for a in menu_h.actions() if "2 trang" in a.text())
        act_h2.trigger()
        ps = win.bridge.get_page_setup()
        assert ps["fit_to_height"] == 2

        menu_pct = QMenu(win)
        win._build_scale_pct_menu(menu_pct)
        act_75 = next(a for a in menu_pct.actions() if "75%" in a.text())
        act_75.trigger()
        ps = win.bridge.get_page_setup()
        assert ps["fit_to_page"] is False
        assert ps["scale"] == 75
    finally:
        win.close()
        win.deleteLater()
        qapp.processEvents()


def test_print_engine_shapes_fills_bw_ink_and_hf_layout(qapp, tmp_path: Path) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "Styled")
    bridge.set_cell_input(1, 0, 10)
    bridge.set_cell_input(2, 0, 25)
    bridge.set_cell_input(0, 1, "Q1")
    bridge.set_cell_input(1, 1, "Q2")
    bridge.apply_style_range(
        0,
        0,
        0,
        0,
        {"fill": {"pattern": "gray75", "fg_rgb": 0x1F4E79, "bg_rgb": 0xD9E1F2}},
    )
    bridge.add_shape(
        "ellipse",
        "Badge",
        x=180.0,
        y=30.0,
        width=90.0,
        height=55.0,
        rotation_deg=20.0,
        style={"fill_rgb": 0xE53935, "line_rgb": 0x1565C0, "line_width_pt": 2.0},
    )
    bridge.add_shape("triangle", "Tri", x=180.0, y=100.0, width=70.0, height=50.0)
    bridge.add_shape("rightArrow", "Arr", x=270.0, y=100.0, width=70.0, height=40.0)
    bridge.add_picture(_make_colored_png_bytes(), extension="png", x=180.0, y=170.0, width=80.0, height=50.0)
    bridge.create_chart(
        "column_clustered",
        x=40.0,
        y=240.0,
        width=260.0,
        height=160.0,
        series=[{"name": "Sales", "values_formula": "Sheet1!A2:A3", "cached_values": [10.0, 25.0]}],
    )
    bridge.add_ink_stroke([(20.0, 420.0), (140.0, 460.0), (240.0, 430.0)], color_rgb=0xD32F2F, width_px=4.0)
    def _solid_chroma_quads(img: QImage, spread: int = 40) -> int:
        # Check 6x6 pixel blocks so thin ClearType LCD subpixel fringes on black text
        # are distinguished from colored fills, shapes, images, chart bars, and ink.
        hits = 0
        for y in range(20, img.height() - 30, 4):
            for x in range(20, img.width() - 30, 4):
                ok = True
                for dy in range(6):
                    for dx in range(6):
                        c = img.pixelColor(x + dx, y + dy)
                        if max(abs(c.red() - c.green()), abs(c.green() - c.blue()), abs(c.red() - c.blue())) <= spread:
                            ok = False
                            break
                    if not ok:
                        break
                if ok:
                    hits += 1
        return hits

    img_color = render_print_page_image(bridge, "Sheet1", 0, width_px=800)
    assert _solid_chroma_quads(img_color) > 150

    bridge.set_page_setup(
        {
            "black_and_white": True,
            "margins": {"left": 0.7, "right": 0.7, "top": 0.85, "bottom": 0.85, "header": 0.3, "footer": 0.3},
            "header_footer": {
                "odd_header": "&CHeader Line 1\nHeader Line 2",
                "odd_footer": "&CFooter Line 1\nFooter Line 2",
            },
        }
    )

    img_bw = render_print_page_image(bridge, "Sheet1", 0, width_px=800)
    assert img_bw.width() == 800
    assert _solid_chroma_quads(img_bw) == 0

    def _dark_count(y0: int, y1: int) -> int:
        cnt = 0
        for y in range(max(0, y0), min(img_bw.height(), y1), 2):
            for x in range(40, img_bw.width() - 40, 2):
                c = img_bw.pixelColor(x, y)
                if c.red() < 235 or c.green() < 235 or c.blue() < 235:
                    cnt += 1
        return cnt

    # Both multi-line header and bottom-margin footer contain rendered glyphs.
    assert _dark_count(15, 85) > 20
    assert _dark_count(img_bw.height() - 85, img_bw.height() - 12) > 20
    assert _dark_count(85, img_bw.height() - 85) > 300

    pdf_out = tmp_path / "parity.pdf"
    assert export_workbook_pdf(bridge, pdf_out, sheets=["Sheet1"]) == 1
    assert _pdf_page_count(pdf_out) == 1


def test_grid_canvas_page_break_preview_shades_outside_area(qapp) -> None:
    bridge = WorkbookBridge()
    for r in range(20):
        for c in range(8):
            bridge.set_cell_input(r, c, f"{r},{c}")
    bridge.set_print_area("A1:B3", sheet="Sheet1")

    canvas = GridCanvas(bridge)
    try:
        canvas.resize(720, 480)
        canvas.set_view_mode("page_break_preview")
        qapp.processEvents()
        img = canvas.grab().toImage()

        # Cell (0, 0) center is printable white; far cell (10, 5) center is outside print area and shaded gray.
        inside_pt = canvas.cell_rect(0, 0).center() if hasattr(canvas, "cell_rect") else QPoint(85, 34)
        # Ensure we sample background pixel near top-right corner of B2 and far outside near E10.
        in_color = img.pixelColor(min(img.width() - 5, max(55, inside_pt.x() + 18)), min(img.height() - 5, max(28, inside_pt.y() + 4)))
        out_color = img.pixelColor(450, 260)
        assert in_color.red() >= 250 and in_color.green() >= 250 and in_color.blue() >= 250
        assert out_color.red() < 240 and out_color.green() < 240 and out_color.blue() < 240
    finally:
        canvas.close()
        canvas.deleteLater()
        qapp.processEvents()


def test_com_print_methods_and_typelib_contract(qapp, tmp_path: Path) -> None:
    tlb_path = REPO_ROOT / "hms_excel" / "bin" / "hms_excel.tlb"
    assert tlb_path.is_file()

    # Check TypeLib reflects new Print methods and parameters on _Worksheet and _Workbook.
    import pythoncom

    tlb = pythoncom.LoadTypeLib(str(tlb_path))
    iface_funcs: dict[str, dict[str, tuple[str, ...]]] = {}
    for idx in range(tlb.GetTypeInfoCount()):
        ti = tlb.GetTypeInfo(idx)
        name = ti.GetDocumentation(-1)[0]
        if name in ("_Worksheet", "_Workbook"):
            attr = ti.GetTypeAttr()
            funcs: dict[str, tuple[str, ...]] = {}
            for f in range(attr.cFuncs):
                fd = ti.GetFuncDesc(f)
                names = ti.GetNames(fd.memid)
                funcs[names[0]] = tuple(names[1:])
            iface_funcs[name] = funcs

    for iface in ("_Worksheet", "_Workbook"):
        assert "ExportAsFixedFormat" in iface_funcs[iface]
        assert "PrintOut" in iface_funcs[iface]
        assert "PrintPreview" in iface_funcs[iface]
        assert "Filename" in iface_funcs[iface]["ExportAsFixedFormat"]
        assert "PrToFileName" in iface_funcs[iface]["PrintOut"]

    assert any(m.name == "ExportAsFixedFormat" for m in build_interface_members(Workbook))

    bridge = WorkbookBridge()
    for r in range(70):
        bridge.set_cell_input(r, 0, f"L{r + 1}")
    bridge.set_cell_input(0, 4, "OutsidePA")
    bridge.set_print_area("A1:A10", sheet="Sheet1")
    bridge.add_sheet("Sheet2", switch=False)
    bridge.set_cell_input(0, 0, "Sheet2Data", sheet="Sheet2")
    bridge.add_sheet("HiddenTab", switch=False)
    bridge.set_cell_input(0, 0, "HiddenData", sheet="HiddenTab")
    bridge.set_sheet_visibility("hidden", sheet="HiddenTab")
    bridge._set_dirty(False)

    wb = Workbook(bridge)
    ws1 = wb.Worksheets("Sheet1")
    ws2 = wb.Worksheets("Sheet2")

    s2_pdf = tmp_path / "ws2.pdf"
    ws2.ExportAsFixedFormat(0, s2_pdf)
    assert _pdf_page_count(s2_pdf) == 1

    # IgnorePrintAreas=True exports full 70 rows (>1 page) while preserving Print_Area & dirty flag.
    pa_pdf = tmp_path / "ws1_pa.pdf"
    ign_pdf = tmp_path / "ws1_ignore_pa.pdf"
    ws1.ExportAsFixedFormat(0, pa_pdf, IgnorePrintAreas=False)
    ws1.ExportAsFixedFormat(0, ign_pdf, IgnorePrintAreas=True)
    assert _pdf_page_count(pa_pdf) == 1
    assert _pdf_page_count(ign_pdf) >= 2
    assert bridge.get_print_area("Sheet1") == [(0, 0, 9, 0)]
    assert bridge.is_dirty is False

    # PrintOut with PrintToFile + Copies.
    print_file = tmp_path / "ws1_printout.pdf"
    ws1.PrintOut(From=1, To=1, Copies=2, PrintToFile=True, PrToFileName=print_file)
    assert _pdf_page_count(print_file) == 2

    # Workbook ExportAsFixedFormat excludes hidden sheets (Sheet1 1p + Sheet2 1p == 2p).
    wb_pdf = tmp_path / "wb_all.pdf"
    wb.ExportAsFixedFormat(0, wb_pdf)
    assert _pdf_page_count(wb_pdf) == 2

    # Preview returns cleanly headless without blocking.
    ws1.PrintPreview()
    wb.PrintPreview()
    ws1.PrintOut(Preview=True)

    # Unsupported XPS raises NotImplementedError cleanly.
    with pytest.raises(NotImplementedError):
        ws1.ExportAsFixedFormat(Type=1, Filename=tmp_path / "bad.xps")


class _PrinterThatKeepsItsDirection(QPrinter):
    """Printers of Windows keep the direction of the first page for the whole job."""

    def __init__(self, path: Path) -> None:
        super().__init__(QPrinter.PrinterMode.HighResolution)
        self.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
        self.setOutputFileName(str(path))
        self._set = False

    def setPageLayout(self, layout) -> bool:  # type: ignore[override]
        if self._set:
            return True
        self._set = True
        return super().setPageLayout(layout)


def test_landscape_sheet_after_a_portrait_sheet_is_turned(qtbot, tmp_path) -> None:
    import fitz

    bridge = WorkbookBridge()
    bridge.add_sheet("Ngang")
    first, second = bridge.visible_sheet_names()
    bridge.set_cell_input(first, 0, 0, "Trang dung")
    bridge.set_cell_input(second, 0, 0, "Trang nam")
    bridge.set_page_setup({"orientation": "portrait"}, sheet=first)
    bridge.set_page_setup({"orientation": "landscape"}, sheet=second)
    printer = _PrinterThatKeepsItsDirection(tmp_path / "a.pdf")
    assert render_print_job_to_printer(printer, bridge, print_what="workbook") == 2
    lying = []
    with fitz.open(tmp_path / "a.pdf") as doc:
        for page in doc:
            pix = page.get_pixmap(dpi=100, colorspace=fitz.csGRAY)
            ink = [divmod(i, pix.stride) for i, v in enumerate(pix.samples) if v < 128]
            ys, xs = [y for y, _ in ink], [x for _, x in ink]
            lying.append(max(xs) - min(xs) > max(ys) - min(ys))
    assert lying == [True, False]


def test_a_printer_that_refuses_the_job_is_reported(qtbot, tmp_path) -> None:
    bridge = WorkbookBridge()
    bridge.set_cell_input(bridge.active_sheet(), 0, 0, "x")
    printer = _PrinterThatKeepsItsDirection(tmp_path / "khong co" / "a.pdf")
    with pytest.raises(OSError):
        render_print_job_to_printer(printer, bridge, print_what="active")


def test_new_sheets_have_the_paper_of_the_country(qtbot, monkeypatch, tmp_path) -> None:
    monkeypatch.setattr(WorkbookBridge, "default_paper", "a4")
    bridge = WorkbookBridge()
    first = bridge.active_sheet()
    assert bridge.get_page_setup(first)["paper_size"] == "a4"
    assert not bridge.can_undo()
    added = bridge.add_sheet()
    assert bridge.get_page_setup(added)["paper_size"] == "a4"
    bridge.undo()  # one step takes the sheet away again
    assert bridge.visible_sheet_names() == [first] and not bridge.can_undo()
    bridge.redo()
    assert bridge.get_page_setup(added)["paper_size"] == "a4"
    bridge.new_workbook()
    assert bridge.get_page_setup()["paper_size"] == "a4"


# --- The same pages as Excel (measured from PDF files made by Excel with Calibri 11 on A4) ---


def _a4_bridge(rows: int, cols: int) -> WorkbookBridge:
    bridge = WorkbookBridge()
    for r in range(rows):
        for c in range(cols):
            bridge.set_cell_input(r, c, f"r{r + 1}c{c + 1}")
    bridge.set_page_setup({"paper_size": 9})
    return bridge


def _cell_pages(bridge: WorkbookBridge) -> list[tuple[int, int, int, int]]:
    pages = bridge.compute_print_pages(bridge.active_sheet())["pages"]
    return [(*p["row_range"], *p["col_range"]) for p in pages]


def test_a4_page_holds_nine_columns_and_fifty_rows_like_excel(qapp) -> None:
    assert _cell_pages(_a4_bridge(60, 10))[0] == (0, 49, 0, 8)


def test_printed_headings_take_room_from_the_cells(qapp) -> None:
    bridge = _a4_bridge(60, 10)
    bridge.set_page_setup({"options": {"headings": True}})
    result = bridge.compute_print_pages(bridge.active_sheet())
    width, height = result["heading_size_pt"]
    assert width == pytest.approx(20.8, abs=0.5)
    assert height == pytest.approx(14.5, abs=0.2)
    assert _cell_pages(bridge)[0] == (0, 48, 0, 8)


def test_a_number_too_wide_for_its_printed_cell_becomes_number_signs(qapp) -> None:
    from PySide6.QtGui import QFont

    from hms_excel.ui.print_engine import _fit_number_on_paper

    image = QImage(200, 50, QImage.Format.Format_ARGB32)
    painter = QPainter(image)
    font = QFont("Calibri", 11)
    # Cut off, 987654.00 would be read as another number.
    cut = _fit_number_on_paper(painter, font, "987654.00", 20.0, lambda: "987654.00")
    # Too wide for the screen, but there is room for it on paper.
    whole = _fit_number_on_paper(painter, font, "####", 5000.0, lambda: "987654.00")
    painter.end()
    assert set(cut) == {"#"}
    assert whole == "987654.00"


def test_letters_with_their_own_format_survive_and_print(qapp, tmp_path: Path) -> None:
    bridge = _a4_bridge(1, 1)
    bridge.set_cell_input(0, 0, "H2O")
    bridge._wb.set_cell_rich_text(
        bridge.active_sheet(),
        0,
        0,
        [{"text": "H"}, {"text": "2", "vert_align": "subscript", "color": "FF0000"}, {"text": "O"}],
    )
    book = tmp_path / "rich.xlsx"
    bridge.save_file(str(book))
    again = WorkbookBridge()
    again.open_file(str(book))
    runs = again.rich_text_runs(0, 0, 0, 0)[(0, 0)]
    assert [r["text"] for r in runs] == ["H", "2", "O"]
    assert runs[1]["vert_align"] == "subscript"
    image = render_print_page_image(again, again.active_sheet(), 1, 1600)
    red = sum(
        1
        for x in range(image.width() // 5)
        for y in range(image.height() // 8)
        if (c := image.pixelColor(x, y)).red() > 200 and c.green() < 80 and c.blue() < 80
    )
    assert red > 5


def test_notes_after_the_sheet_keep_every_line(qapp, tmp_path: Path) -> None:
    from hms_excel.ui.print_engine import comments_end_page_chunks

    note = {"row": 1, "col": 1, "text": "\n".join(f"dong {i}" for i in range(130))}
    setup = {"print_comments": "at_end", "paper_width_in": 8.27, "paper_height_in": 11.69}
    chunks = comments_end_page_chunks(setup, [note, {"row": 3, "col": 2, "text": "cuoi"}])
    lines = [line for chunk in chunks for part in chunk for line in part["lines"]]
    assert lines == [f"dong {i}" for i in range(130)] + ["cuoi"]
    assert len(chunks) == 3


@pytest.mark.parametrize(
    ("font", "size", "last_row", "last_col"),
    [("Times New Roman", 13, 43, 7), ("Arial", 10, 58, 8), ("Calibri", 12, 45, 7), ("Aptos Narrow", 11, 47, 8)],
)
def test_pages_follow_the_normal_font_of_the_file(
    qapp, tmp_path: Path, font: str, size: int, last_row: int, last_col: int
) -> None:
    import zipfile

    plain = tmp_path / "plain.xlsx"
    _a4_bridge(70, 12).save_file(str(plain))
    book = tmp_path / "font.xlsx"
    with zipfile.ZipFile(plain) as src, zipfile.ZipFile(book, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/styles.xml":
                data = data.replace(b'"Calibri"', f'"{font}"'.encode()).replace(
                    b'<sz val="11"/>', f'<sz val="{size}"/>'.encode()
                )
            dst.writestr(name, data)
    bridge = WorkbookBridge()
    bridge.open_file(str(book))
    assert bridge.normal_font() == (font, float(size))
    # Rows and columns counted on the first page of the PDF file made by Excel.
    assert _cell_pages(bridge)[0] == (0, last_row, 0, last_col)
    # And the same again after saving here.
    again_path = tmp_path / "again.xlsx"
    bridge.save_file(str(again_path))
    again = WorkbookBridge()
    again.open_file(str(again_path))
    assert _cell_pages(again)[0] == (0, last_row, 0, last_col)
    assert again.get_row_height(0) == bridge.get_row_height(0)


@pytest.mark.parametrize("ext", ["xls", "xlsb"])
@pytest.mark.parametrize("orientation", ["portrait", "landscape"])
def test_older_formats_keep_the_page_and_the_columns(qapp, tmp_path: Path, ext: str, orientation: str) -> None:
    bridge = _a4_bridge(3, 3)
    bridge.set_page_setup({"orientation": orientation})
    bridge.set_col_width(1, 145.0)
    out = tmp_path / f"book.{ext}"
    bridge.save_file(str(out))
    again = WorkbookBridge()
    again.open_file(str(out))
    setup = again.get_page_setup(again.active_sheet())
    assert str(setup["orientation"]).lower() == orientation
    assert setup["paper_size"] == bridge.get_page_setup(bridge.active_sheet())["paper_size"]
    assert again.get_col_width(1) == pytest.approx(145.0, abs=0.5)


@pytest.mark.parametrize("ext", ["xls", "xlsb"])
@pytest.mark.parametrize("rtl", [False, True])
def test_older_formats_keep_the_direction_of_the_sheet(qapp, tmp_path: Path, ext: str, rtl: bool) -> None:
    bridge = _a4_bridge(2, 2)
    bridge.set_right_to_left(rtl)
    out = tmp_path / f"view.{ext}"
    bridge.save_file(str(out))
    again = WorkbookBridge()
    again.open_file(str(out))
    assert again.get_right_to_left() is rtl
    assert again.get_show_gridlines() is True
