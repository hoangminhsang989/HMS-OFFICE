"""Phase 14A tests: In-cell =IMAGE() GUI/PDF rendering, Trust Gate, SSRF, and Deep COM/TypeLib parity."""

from __future__ import annotations

import base64
import os
import struct
import zlib
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt
from PySide6.QtGui import QImage
from PySide6.QtWidgets import QApplication

from hms_excel.automation import Application
from hms_excel.automation.com_server import (
    ComDispatchWrapper,
    ComExcelApplication,
    WRAPPABLE_TYPES,
    _to_com_value,
    make_inproc_dispatch_app,
)
from hms_excel.automation.typelib_builder import build_typelib_file
from hms_excel.bridge import WorkbookBridge
from hms_excel.net_security import decode_data_image_uri, safe_fetch_image_bytes
from hms_excel.ui.grid_canvas import GridCanvas
from hms_excel.ui.print_engine import export_workbook_pdf, render_print_page_image


def _make_solid_png_bytes(width: int, height: int, rgba: tuple[int, int, int, int]) -> bytes:
    """Create a deterministic minimal uncompressed/zlib PNG image for headless tests."""
    r, g, b, a = rgba
    row = b"\x00" + bytes([r, g, b, a]) * width
    raw = row * height

    def _chunk(tag: bytes, payload: bytes) -> bytes:
        crc = zlib.crc32(tag + payload) & 0xFFFFFFFF
        return struct.pack(">I", len(payload)) + tag + payload + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(raw))
        + _chunk(b"IEND", b"")
    )


def _qt_app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def test_in_cell_image_data_uri_trust_gate_and_ssrf():
    png_bytes = _make_solid_png_bytes(8, 8, (220, 40, 40, 255))
    b64 = base64.b64encode(png_bytes).decode("ascii")
    data_uri = f"data:image/png;base64,{b64}"

    assert decode_data_image_uri(data_uri) == png_bytes
    assert safe_fetch_image_bytes(data_uri) == png_bytes

    # SSRF block on loopback IP
    with pytest.raises(ValueError):
        safe_fetch_image_bytes("http://127.0.0.1/secret.png")

    bridge = WorkbookBridge()
    trust_signals: list[bool] = []
    bridge.external_webservice_changed.connect(trust_signals.append)

    bridge.set_cell_input(0, 0, f'=IMAGE("{data_uri}", "RedBox", 0)')
    bridge.set_cell_input(1, 0, '=IMAGE("https://example.com/blue.png", "BlueBox", 0)')

    # Inline data URI is never blocked; external URL stays blocked cleanly.
    vis = bridge.evaluate_cell_images_viewport(0, 0, 5, 5)
    assert vis[(0, 0)]["blocked"] is False
    assert vis[(0, 0)]["bytes"] == png_bytes
    assert vis[(1, 0)]["blocked"] is True
    assert vis[(1, 0)]["bytes"] is None
    assert "https://example.com/blue.png" in bridge.blocked_webservice_urls()
    assert False in trust_signals

    blue_bytes = _make_solid_png_bytes(8, 8, (20, 80, 220, 255))
    fetched_urls: list[str] = []

    def _mock_fetch(url: str) -> bytes | None:
        fetched_urls.append(url)
        return blue_bytes

    bridge.set_image_fetch_handler(_mock_fetch)
    bridge.set_external_webservice_enabled(True)

    vis2 = bridge.evaluate_cell_images_viewport(0, 0, 5, 5)
    assert vis2[(1, 0)]["blocked"] is False
    assert vis2[(1, 0)]["bytes"] == blue_bytes
    assert fetched_urls == ["https://example.com/blue.png"]

    # Cache hit on subsequent viewport repaint
    bridge.evaluate_cell_images_viewport(0, 0, 5, 5)
    assert len(fetched_urls) == 1

    # Malformed data: URI short-circuits without reaching custom fetch handler
    bridge.set_cell_input(2, 0, '=IMAGE("data:image/png;base64,NOTVALID!!", "BadData", 0)')
    vis_bad = bridge.evaluate_cell_images_viewport(0, 0, 5, 5)
    assert vis_bad[(2, 0)]["bytes"] is None
    assert len(fetched_urls) == 1


def test_in_cell_image_renders_on_gridcanvas_and_pdf(tmp_path: Path):
    _qt_app()
    bridge = WorkbookBridge()
    red_png = _make_solid_png_bytes(16, 16, (215, 25, 25, 255))
    red_uri = f"data:image/png;base64,{base64.b64encode(red_png).decode('ascii')}"

    bridge.set_row_height(0, 48.0)
    bridge.set_col_width(0, 96.0)
    bridge.set_row_height(1, 48.0)
    bridge.set_col_width(1, 96.0)
    bridge.merge_cells(2, 0, 3, 1)

    # Mode 0 (Fit), Mode 1 (Fill), Mode 2 (Original), Mode 3 (Custom) in merged cell
    bridge.set_cell_input(0, 0, f'=IMAGE("{red_uri}", "FitLogo", 0)')
    bridge.set_cell_input(1, 0, f'=IMAGE("{red_uri}", "FillLogo", 1)')
    bridge.set_cell_input(0, 1, f'=IMAGE("{red_uri}", "OrigLogo", 2)')
    bridge.set_cell_input(2, 0, f'=IMAGE("{red_uri}", "MergedCustom", 3, 28, 36)')

    canvas = GridCanvas(bridge)
    canvas.resize(520, 340)
    shot = QImage(520, 340, QImage.Format.Format_ARGB32_Premultiplied)
    shot.fill(Qt.GlobalColor.white)
    canvas.render(shot)

    # Confirm red bitmap pixels were actually rendered inside A1 cell area (below headers)
    a1_rect = canvas._cell_rect(0, 0)
    cx = int(a1_rect.center().x())
    cy = int(a1_rect.center().y())
    px = shot.pixelColor(cx, cy)
    assert px.red() > 170 and px.green() < 70 and px.blue() < 70

    # Merged A3:B4 custom-sized image center should also show red pixel
    merged_rect = canvas._cell_rect(2, 0).united(canvas._cell_rect(3, 1))
    m_px = shot.pixelColor(int(merged_rect.center().x()), int(merged_rect.center().y()))
    assert m_px.red() > 170 and m_px.green() < 70

    # Tooltip check (alt_text surfaces on hover)
    info = bridge.get_cell_image_info(0, 0)
    assert info is not None and info["alt_text"] == "FitLogo"

    # Print preview QImage renders red image cleanly
    page_img = render_print_page_image(bridge, bridge.active_sheet(), 1, width_px=900)
    found_red_in_print = False
    for py in range(40, 350, 4):
        for px_i in range(40, 450, 4):
            c = page_img.pixelColor(px_i, py)
            if c.red() > 170 and c.green() < 70 and c.blue() < 70:
                found_red_in_print = True
                break
        if found_red_in_print:
            break
    assert found_red_in_print

    # Vector PDF export produces non-empty valid PDF
    pdf_path = tmp_path / "image_cell_export.pdf"
    export_workbook_pdf(bridge, pdf_path)
    pdf_bytes = pdf_path.read_bytes()
    assert pdf_bytes.startswith(b"%PDF-") and len(pdf_bytes) > 1500

    # Grayscale bw=True rendering preserves white paper over transparent RGBA background
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QPainter
    from hms_excel.ui.cell_render_helpers import paint_cell_image_in_rect

    trans_png = _make_solid_png_bytes(8, 8, (0, 0, 0, 0))
    trans_img = QImage.fromData(trans_png)
    bw_target = QImage(32, 32, QImage.Format.Format_ARGB32_Premultiplied)
    bw_target.fill(Qt.GlobalColor.white)
    bw_p = QPainter(bw_target)
    try:
        assert paint_cell_image_in_rect(bw_p, QRectF(0, 0, 32, 32), trans_img, sizing=0, bw=True) is True
    finally:
        bw_p.end()
    center_bw = bw_target.pixelColor(16, 16)
    assert center_bw.red() >= 245 and center_bw.green() >= 245 and center_bw.blue() >= 245


def test_com_deep_parity_and_typelib_expansion(tmp_path: Path):
    app = Application()
    wb = app.ActiveWorkbook
    ws = wb.ActiveSheet
    ws.Name = "Sales"

    # CutCopyMode & StatusBar
    assert app.CutCopyMode == 0
    assert app.StatusBar == "FALSE"
    app.StatusBar = "Calculating Report"
    assert app.StatusBar == "Calculating Report"
    app.StatusBar = False
    assert app.StatusBar == "FALSE"

    ws.Range("A1:B2").Value = (("Item", "Qty"), ("Pen", 5))
    assert ws.Range("A1:B2").Copy() is True
    assert app.CutCopyMode == 1
    assert ws.Range("D1").PasteSpecial() is True
    assert ws.Range("D2").Value == "Pen"
    assert app.CutCopyMode == 1
    assert ws.Range("A1:B2").Cut() is True
    assert app.CutCopyMode == 2
    assert ws.Range("F1").PasteSpecial() is True
    assert app.CutCopyMode == 0
    assert ws.Range("A1").Value is None
    assert ws.Range("G2").Value == 5
    ws.Range("A1:B2").Copy()
    app.CutCopyMode = False
    assert app.CutCopyMode == 0

    # HasSpill / SpillingToRange / CurrentArray
    ws.Range("A1").Formula = "=SEQUENCE(3, 2, 10, 5)"
    assert ws.Range("A1").HasSpill is True
    assert ws.Range("A1").SpillingToRange.Address(False, False) == "A1:B3"
    assert ws.Range("B2").CurrentArray.Address(False, False) == "A1:B3"
    assert ws.Range("Z9").HasSpill is False
    with pytest.raises(ValueError):
        _ = ws.Range("Z9").SpillingToRange

    # TextToColumns
    ws.Range("J1:J2").Value = (("a,b,c",), ("d,e,f",))
    assert ws.Range("J1:J2").TextToColumns(Destination=ws.Range("K1"), DataType=1, Comma=True) is True
    assert ws.Range("K1:M2").Value == (("a", "b", "c"), ("d", "e", "f"))

    # MergeCells / MergeArea
    ws.Range("E1:F2").Merge()
    assert ws.Range("E1").MergeCells is True
    assert ws.Range("F2").MergeArea.Address(False, False) == "E1:F2"
    ws.Range("E1:F2").MergeCells = False
    assert ws.Range("E1").MergeCells is False

    # DisplayFormat with NumberFormat & precedence: CF fill > ColorScale > explicit Fill > Table fill
    ws.Range("H1").Value = 250
    ws.Range("H1").NumberFormat = "$#,##0.00"
    assert ws.Range("H1").DisplayFormat.NumberFormat == "$#,##0.00"
    ws.Range("H1").Interior.Color = 0x112233
    assert ws.Range("H1").DisplayFormat.Interior.Color == 0x112233
    fc = ws.Range("H1").FormatConditions.Add(Type=1, Operator=5, Formula1="100")  # xlCellValue, xlGreater
    fc.Interior.Color = 0x22AA44
    fc.Font.Bold = True
    fc.Font.Color = 0xFFFFFF
    assert ws.Range("H1").DisplayFormat.Interior.Color == 0x22AA44
    assert ws.Range("H1").DisplayFormat.Font.Bold is True
    assert ws.Range("H1").DisplayFormat.Font.Color == 0xFFFFFF

    # Overlapping self-Cut must preserve moved cells cleanly
    ws.Range("A15:B16").Value = (("L1", "R1"), ("L2", "R2"))
    assert ws.Range("A15:B16").Cut(Destination=ws.Range("B15")) is True
    assert ws.Range("A15").Value is None
    assert ws.Range("B15:C16").Value == (("L1", "R1"), ("L2", "R2"))

    # Multi-workbook CutCopyMode = False & cross-workbook Cut + PasteSpecial
    wb_extra = app.Workbooks.Add()
    ws_extra = wb_extra.ActiveSheet
    ws.Activate()
    ws.Range("A18").Value = "MovedOut"
    ws.Range("A18").Copy()
    wb_extra.Activate()
    app.CutCopyMode = False
    assert ws_extra.Range("A1")._load_clipboard_snapshot() is None
    ws.Activate()
    ws.Range("A18").Cut()
    ws_extra.Range("B2").PasteSpecial()
    assert ws_extra.Range("B2").Value == "MovedOut"
    assert ws.Range("A18").Value is None
    wb_extra.Close(SaveChanges=False)
    wb.Activate()

    # ChartTitleObj (.Text, bool, str compat)
    ch_obj = ws.ChartObjects.Add(20, 20, 320, 200)
    assert bool(ch_obj.Chart.ChartTitle) is False
    ch_obj.Chart.HasTitle = True
    ch_obj.Chart.ChartTitle.Text = "Revenue Trend"
    assert bool(ch_obj.Chart.ChartTitle) is True
    assert ch_obj.Chart.ChartTitle.Text == "Revenue Trend"
    assert ch_obj.Chart.ChartTitle == "Revenue Trend"
    ch_obj.Chart.ChartTitle = "Updated Trend"
    assert ch_obj.Chart.ChartTitle.Text == "Updated Trend"

    # SparklineGroups on Range & Worksheet
    ws.Range("A5:C7").Value = ((1, 2, 3), (4, 5, 6), (2, 8, 4))
    sg = ws.Range("D5:D7").SparklineGroups.Add(1, "Sales!A5:C7")
    assert ws.Range("D5:D7").SparklineGroups.Count == 1
    assert ws.SparklineGroups.Count == 1
    assert sg.Type == 1
    assert sg.Location.Address(False, False) == "D5:D7"
    assert sg.SourceData == "A5:C7"
    sg.Type = 2
    assert ws.SparklineGroups.Item(1).Type == 2
    assert ws.SparklineGroups.Item(1).Item(1).Location.Address(False, False) == "D5"

    # Full-fidelity Worksheet.Copy preserving charts, CF, sparklines, merges, widths
    ws.Columns(1).ColumnWidth = 110.0
    ws_copy = ws.Copy(After=ws)
    assert ws_copy.Index == 2
    assert ws_copy.ChartObjects.Count == 1
    assert ws_copy.ChartObjects(1).Chart.ChartTitle.Text == "Updated Trend"
    assert ws_copy.SparklineGroups.Count == 1
    assert ws_copy.Range("H1").DisplayFormat.Interior.Color == 0x22AA44
    assert ws_copy.Columns(1).ColumnWidth == pytest.approx(110.0, abs=1.0)
    # 31-char sheet name Copy truncates safely inside Excel's 31-char limit
    long_ws = wb.Worksheets.Add(After=ws_copy)
    long_ws.Name = "S" * 31
    long_copy = long_ws.Copy(After=long_ws)
    assert len(long_copy.Name) <= 31 and long_copy.Name.endswith("(2)")
    wrapped_sg = _to_com_value(sg)
    assert wrapped_sg is not None
    sg.Delete()
    assert ws.SparklineGroups.Count == 0

    # Workbook.Queries
    m_script = (
        "let\n"
        '    Source = Excel.CurrentWorkbook(){[Name="Tbl"]}[Content],\n'
        '    #"Changed Type" = Table.TransformColumnTypes(Source,{{"A", Int64.Type}})\n'
        "in\n"
        '    #"Changed Type"'
    )
    q = wb.Queries.Add("SalesQuery", m_script, Description="Cleaned sales")
    assert wb.Queries.Count == 1
    assert wb.Queries("SalesQuery").Description == "Cleaned sales"
    assert "Table.TransformColumnTypes" in wb.Queries(1).Formula
    q.Name = "SalesQ2"
    assert wb.Queries(1).Name == "SalesQ2"
    q.Delete()
    assert wb.Queries.Count == 0

    # Rebuild / verify expanded TypeLib (63 classes + 282 Excel enums = 345 TypeInfos)
    assert len(WRAPPABLE_TYPES) >= 63
    tlb_out = tmp_path / "test_phase14a.tlb"
    build_typelib_file(tlb_out)
    import pythoncom

    bundled_tlb = Path(__file__).resolve().parents[2] / "hms_excel" / "bin" / "hms_excel.tlb"
    for check_tlb in (tlb_out, bundled_tlb):
        tl = pythoncom.LoadTypeLib(str(check_tlb))
        assert tl.GetTypeInfoCount() >= 345
        ti_list = [tl.GetTypeInfo(i).GetDocumentation(-1)[0] for i in range(tl.GetTypeInfoCount())]
        for expected_name in (
            "ChartTitleObj",
            "DisplayFormatObj",
            "DisplayFormatInterior",
            "DisplayFormatFont",
            "FormatCondition",
            "SparklineGroups",
            "SparklineGroupObj",
            "WorkbookQueries",
            "WorkbookQueryObj",
            "XlSparkType",
        ):
            assert expected_name in ti_list

    # Verify late-bound IDispatch wrapper end-to-end
    inproc = make_inproc_dispatch_app()
    assert inproc is not None
    iwb = inproc.ActiveWorkbook
    iws = iwb.ActiveSheet
    iws.Range("A1").Value = "COM Check"
    inproc.StatusBar = "COM Status"
    assert inproc.StatusBar == "COM Status"
    iws.Range("A1").Copy()
    assert int(inproc.CutCopyMode) == 1
    inproc.CutCopyMode = False
    assert int(inproc.CutCopyMode) == 0
    inproc.Quit()
