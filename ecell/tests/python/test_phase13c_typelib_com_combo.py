"""Phase 13C tests: TypeLib TKIND_ENUM export, High-Freq COM Methods, and Combo Chart parity."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys
import time
import uuid

from PySide6.QtCore import QRectF
from PySide6.QtGui import QColor, QImage, QPainter
from PySide6.QtWidgets import QApplication
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.automation import (
    Application,
    XlAxisGroup,
    XlBordersIndex,
    XlCalculation,
    XlCellType,
    XlChartType,
    XlDirection,
    XlFileFormat,
    XlFindLookIn,
    XlLineStyle,
    XlLookAt,
    XlPasteSpecialOperation,
    XlPasteType,
    XlSearchDirection,
    XlSearchOrder,
    XlSpecialCellsValue,
    com_server,
)
from hms_excel.os_integration import register_com_server, unregister_com_server
from hms_excel.automation.typelib_builder import build_typelib_file
from hms_excel.bridge import WorkbookBridge
from hms_excel.spec_loader import SpecLoader
from hms_excel.ui.charts.chart_renderer import paint_chart
from hms_excel.ui.dialogs.chart_dialog import CHART_TYPE_CHOICES, ChartDialog

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture()
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


def _nonwhite_pixel_count(img: QImage, x0: int, y0: int, x1: int, y1: int) -> int:
    cnt = 0
    for y in range(max(0, y0), min(img.height(), y1)):
        for x in range(max(0, x0), min(img.width(), x1)):
            c = img.pixelColor(x, y)
            if c.red() < 245 or c.green() < 245 or c.blue() < 245:
                cnt += 1
    return cnt


def test_phase13c_typelib_tkind_enum_powershell_and_dotnet(tmp_path: Path) -> None:
    import pythoncom

    tlb_path = tmp_path / "hms_excel_enums.tlb"
    build_typelib_file(tlb_path)
    assert tlb_path.is_file()

    # 1. Verify TKIND_ENUM metadata directly via oleaut32 / pythoncom.LoadTypeLib
    loaded = pythoncom.LoadTypeLib(str(tlb_path))
    enum_map: dict[str, dict[str, int]] = {}
    for idx in range(loaded.GetTypeInfoCount()):
        if loaded.GetTypeInfoType(idx) == pythoncom.TKIND_ENUM:
            ti = loaded.GetTypeInfo(idx)
            ename = ti.GetDocumentation(-1)[0]
            attr = ti.GetTypeAttr()
            members: dict[str, int] = {}
            for v_idx in range(attr.cVars):
                vd = ti.GetVarDesc(v_idx)
                mname = ti.GetNames(vd.memid)[0]
                members[mname] = int(vd.value)
            enum_map[ename] = members

    spec_enums = SpecLoader.default().enums
    assert len(enum_map) == len(spec_enums)
    assert enum_map["XlCalculation"]["xlCalculationManual"] == -4135
    assert enum_map["XlFileFormat"]["xlOpenXMLWorkbook"] == 51
    assert enum_map["XlBordersIndex"]["xlEdgeBottom"] == 9
    assert enum_map["XlLineStyle"]["xlContinuous"] == 1
    assert enum_map["XlDirection"]["xlDown"] == -4121
    assert enum_map["XlCellType"]["xlCellTypeFormulas"] == -4123
    assert enum_map["XlPasteType"]["xlPasteValues"] == -4163
    assert enum_map["XlChartType"]["xlLineMarkers"] == 65

    # 2. PowerShell + .NET TypeLibConverter reads TKIND_ENUM from hms_excel.tlb and drives live COM server
    ps_clsid = "{" + str(uuid.uuid4()).upper() + "}"
    ps_progid = f"HMSExcel.Phase13C.{uuid.uuid4().hex[:8]}"
    ps_tlb_guid = "{" + str(uuid.uuid4()).upper() + "}"
    ready_file = tmp_path / "com13c_ready.txt"
    interop_dll = tmp_path / "HMSExcelInterop.dll"
    out_xlsx = tmp_path / "ps13c_out.xlsx"

    register_com_server(
        executable_args=[sys.executable, "-m", "hms_excel", "--com-server", "--com-clsid", ps_clsid],
        scope="user",
        clsid=ps_clsid,
        progid=ps_progid,
        ver_progid=f"{ps_progid}.1",
        typelib_path=tlb_path,
        typelib_guid=ps_tlb_guid,
    )
    server_proc: subprocess.Popen[str] | None = None
    try:
        full_env = os.environ.copy()
        prev_pp = full_env.get("PYTHONPATH", "")
        full_env["PYTHONPATH"] = f"{REPO_ROOT}{os.pathsep}{prev_pp}" if prev_pp else str(REPO_ROOT)
        full_env["HMS_EXCEL_TYPELIB_PATH"] = str(tlb_path)
        full_env["HMS_EXCEL_COM_READY_FILE"] = str(ready_file)
        server_proc = subprocess.Popen(
            [sys.executable, "-m", "hms_excel", "--com-server", "--com-clsid", ps_clsid],
            cwd=str(REPO_ROOT),
            env=full_env,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        deadline = time.monotonic() + 12.0
        while time.monotonic() < deadline and not ready_file.exists():
            assert server_proc.poll() is None, server_proc.stderr.read() if server_proc.stderr else ""
            time.sleep(0.05)
        assert ready_file.exists(), "COM LocalServer failed to start"

        ps_cmd = rf"""
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @"
using System;
using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public class Sink : ITypeLibImporterNotifySink {{
    public void ReportEvent(ImporterEventKind ek, int ec, string msg) {{}}
    public Assembly ResolveRef(object tl) {{ return null; }}
}}

public static class TlbHelper {{
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void LoadTypeLib(string szFile, out ITypeLib ppTLib);

    public static void BuildInterop(string tlbPath, string dllPath) {{
        ITypeLib lib = null;
        LoadTypeLib(tlbPath, out lib);
        var conv = new TypeLibConverter();
        var ab = conv.ConvertTypeLibToAssembly(
            lib,
            dllPath,
            TypeLibImporterFlags.SafeArrayAsSystemArray,
            new Sink(),
            null,
            null,
            "HMSExcelInterop",
            null
        );
        ab.Save(System.IO.Path.GetFileName(dllPath));
    }}
}}
"@
[TlbHelper]::BuildInterop('{tlb_path}', '{interop_dll}')
Add-Type -Path '{interop_dll}'

$calcMan = [int][HMSExcelInterop.XlCalculation]::xlCalculationManual
$calcAuto = [int][HMSExcelInterop.XlCalculation]::xlCalculationAutomatic
$fmtXlsx = [int][HMSExcelInterop.XlFileFormat]::xlOpenXMLWorkbook
$bEdge = [int][HMSExcelInterop.XlBordersIndex]::xlEdgeBottom
$bCont = [int][HMSExcelInterop.XlLineStyle]::xlContinuous
$pasteVal = [int][HMSExcelInterop.XlPasteType]::xlPasteValues
$scConst = [int][HMSExcelInterop.XlCellType]::xlCellTypeConstants
$scNums = [int][HMSExcelInterop.XlSpecialCellsValue]::xlNumbers

$pasteAllExBdr = [int][HMSExcelInterop.XlPasteType]::xlPasteAllExceptBorders
$ctCol = [int][HMSExcelInterop.XlChartType]::xlColumnClustered
$ctLineM = [int][HMSExcelInterop.XlChartType]::xlLineMarkers
$axVal = [int][HMSExcelInterop.XlAxisType]::xlValue
$axSec = [int][HMSExcelInterop.XlAxisGroup]::xlSecondary
$combCode = [int][HMSExcelInterop.Constants]::xlCombination

$xl = New-Object -ComObject '{ps_progid}'
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Add()
$ws = $wb.ActiveSheet
$ws.Range('A1').Value = 'Month'
$ws.Range('B1').Value = 'Val'
$ws.Range('C1').Value = 'Rate'
$ws.Range('A2').Value = 'Jan'
$ws.Range('B2').Value = 40
$ws.Range('C2').Formula = '=B2*2'
$ws.Range('B3').Value = 'Feb'
$ws.Range('C3').Value = 0.25
$xl.Calculation = $calcMan
$ws.Range('B2').Value = 50
$beforeCalc = $ws.Range('C2').Value
$xl.Calculate()
$afterCalc = $ws.Range('C2').Value
$xl.Calculation = $calcAuto

[void]$ws.Range('C2').Copy()
[void]$ws.Range('D2').PasteSpecial($pasteVal)
$d2 = $ws.Range('D2').Value
$found = $ws.Range('A1:D2').Find('Jan')
$foundAddr = $found.Address($false, $false)
$numsAddr = $ws.Range('A1:D2').SpecialCells($scConst, $scNums).Address($false, $false)
$ws.Range('A1:D2').Borders.Item($bEdge).LineStyle = $bCont

$ws.Range('E1:G3').Value = @(
    @('Month', 'Sales', 'Margin'),
    @('Jan', 100, 0.2),
    @('Feb', 150, 0.35)
)
$co = $ws.ChartObjects.Add(20, 200, 380, 220)
$ch = $co.Chart
$ch.SetSourceData($ws.Range('E1:G3'))
$ch.ChartType = $ctCol
$ch.SeriesCollection(2).ChartType = $ctLineM
$ch.SeriesCollection(2).AxisGroup = $axSec
$secAx = $ch.Axes($axVal, $axSec)
$secAx.AxisTitle.Text = 'Margin %'
$secAx.TickLabels.NumberFormat = '0%'
$chComb = [int]$ch.ChartType
$secTitle = $secAx.AxisTitle.Text
$secFmt = $secAx.TickLabels.NumberFormat

$wb.SaveAs('{out_xlsx}', $fmtXlsx)
$xl.Quit()
Write-Output "PS13C_OK:$beforeCalc`:$afterCalc`:$d2`:$foundAddr`:$numsAddr`:$calcMan`:$fmtXlsx`:$chComb`:$secTitle`:$secFmt`:$combCode"
"""
        res = subprocess.run(
            ["powershell.exe", "-NoProfile", "-Command", ps_cmd],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
            timeout=45,
        )
        assert res.returncode == 0, res.stderr or res.stdout
        assert "PS13C_OK:80:100:100:A2:B2,D2:-4135:51:-4111:Margin %:0%:-4111" in res.stdout, res.stdout
        assert out_xlsx.is_file()
        assert server_proc.wait(timeout=10) == 0
    finally:
        if server_proc is not None and server_proc.poll() is None:
            server_proc.kill()
        unregister_com_server(
            scope="user",
            clsid=ps_clsid,
            progid=ps_progid,
            ver_progid=f"{ps_progid}.1",
            typelib_guid=ps_tlb_guid,
            remove_typelib=True,
        )


def test_phase13c_high_freq_com_methods_and_application_run(tmp_path: Path) -> None:
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet

    # 1. Application.Run against VBA module Sub & Function with positional args
    wb._bridge.set_vba_source_module(
        "ModCalc",
        "Standard",
        "Public Sub WriteTagged(ByVal addr As String, ByVal prefix As String, ByVal factor As Long)\n"
        "  Range(addr).Value = prefix & \":\" & CStr(factor * 10)\n"
        "End Sub\n"
        "Public Function MultiplyAdd(ByVal a As Double, ByVal b As Double, Optional ByVal c As Double = 5) As Double\n"
        "  MultiplyAdd = a * b + c\n"
        "End Function\n",
    )
    app.Run("ModCalc.WriteTagged", "E1", "KPI", 4)
    assert ws.Range("E1").Value == "KPI:40"
    assert app.Run(f"'{wb.Name}'!ModCalc.MultiplyAdd", 3, 7) == 26.0
    assert app.Run("Sheet1!ModCalc.MultiplyAdd", 3, 7, 1) == 22.0
    assert app.Run("MultiplyAdd", 3, 7, 1) == 22.0

    # 2. Range.Copy + PasteSpecial (Values, Formulas, Formats, AllExceptBorders, FormulasAndNumberFormats, Validation)
    ws.Range("A1:B3").Value = (("Item", "Amt"), ("Alpha", 10), ("Beta", "=B2*2"))
    ws.Range("B2:B3").NumberFormat = "#,##0.00"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").AddComment("Lead item")
    assert ws.Range("A1:B3").Copy() is True

    ws.Range("D1").PasteSpecial(Paste=XlPasteType.xlPasteValues, Transpose=True)
    assert ws.Range("D1:F2").Value == (("Item", "Alpha", "Beta"), ("Amt", 10.0, 20.0))

    ws.Range("H1").PasteSpecial(Paste=XlPasteType.xlPasteFormulas)
    assert ws.Range("I3").Formula == "=I2*2"

    # xlPasteFormulasAndNumberFormats must keep formula text AND number format (no scalar overwrite)
    ws.Range("R1:S3").Value = None
    ws.Range("R1").PasteSpecial(Paste=XlPasteType.xlPasteFormulasAndNumberFormats)
    assert ws.Range("S3").Formula == "=S2*2"
    assert ws.Range("S3").NumberFormat == "#,##0.00"

    # xlPasteAllExceptBorders must strip source borders AND preserve destination borders
    ws.Range("T1").Value = "SrcBold"
    ws.Range("T1").Font.Bold = True
    ws.Range("T1").Borders.Item(XlBordersIndex.xlEdgeBottom).LineStyle = 1
    ws.Range("U1").Value = "Old"
    ws.Range("U1").Borders.Item(XlBordersIndex.xlEdgeLeft).LineStyle = -4115
    assert ws.Range("T1").Copy() is True
    ws.Range("U1").PasteSpecial(Paste=XlPasteType.xlPasteAllExceptBorders)
    assert ws.Range("U1").Value == "SrcBold"
    assert ws.Range("U1").Font.Bold is True
    assert ws.Range("U1").Borders.Item(XlBordersIndex.xlEdgeBottom).LineStyle in (0, -4142, None)
    assert ws.Range("U1").Borders.Item(XlBordersIndex.xlEdgeLeft).LineStyle == -4115

    # xlPasteValidation must copy data validation rule
    ws._bridge.set_validation((0, 19, 0, 19), {"dv_type": "whole", "operator": "between", "formula1": "1", "formula2": "99"})
    assert ws.Range("T1").Copy() is True
    ws.Range("V1:V2").PasteSpecial(Paste=XlPasteType.xlPasteValidation)
    assert (ws._bridge.get_validation_at(0, 21) or {}).get("formula2") == "99"
    assert (ws._bridge.get_validation_at(1, 21) or {}).get("formula1") == "1"

    # Range.Copy(Destination) tiling only on exact integer multiples (matching Excel)
    ws.Range("W1:X2").Value = ((1, 2), (3, 4))
    assert ws.Range("W1:X2").Copy(Destination=ws.Range("Y1:AA3")) is True
    assert ws.Range("Y1:AA3").Value == ((1.0, 2.0, None), (3.0, 4.0, None), (None, None, None))
    assert ws.Range("W1:X2").Copy(Destination=ws.Range("AB1:AE4")) is True
    assert ws.Range("AB1:AE4").Value == (
        (1.0, 2.0, 1.0, 2.0),
        (3.0, 4.0, 3.0, 4.0),
        (1.0, 2.0, 1.0, 2.0),
        (3.0, 4.0, 3.0, 4.0),
    )

    ws.Range("K1:L3").Value = (("H", 5), ("X", None), ("Y", 10))
    assert ws.Range("B2:B3").Copy() is True
    ws.Range("L2").PasteSpecial(
        Paste=XlPasteType.xlPasteValues,
        Operation=XlPasteSpecialOperation.xlPasteSpecialOperationAdd,
        SkipBlanks=True,
    )
    assert ws.Range("L2").Value == 10.0  # empty + 10
    assert ws.Range("L3").Value == 30.0  # 10 + 20

    assert ws.Range("A1").Copy() is True
    ws.Range("K1").PasteSpecial(Paste=XlPasteType.xlPasteComments)
    assert ws.Range("K1").Comment == "Lead item"
    ws.Range("K1").PasteSpecial(Paste=XlPasteType.xlPasteFormats)
    assert ws.Range("K1").Font.Bold is True

    # 3. Range.Find, FindNext (with & without After), FindPrevious & Range.Replace scoped to target range
    ws.Range("N1:O4").Value = (
        ("Alpha", "KeepAlpha"),
        ("alpha-2", 99),
        ("Beta", "Alpha-3"),
        ("Gamma", "Alpha-4"),
    )
    ws.Range("N4").Value = "Alpha-4"
    f1 = ws.Range("N1:N4").Find("Alpha", LookIn=XlFindLookIn.xlValues, LookAt=XlLookAt.xlPart, SearchDirection=None, MatchCase=False)
    assert f1 is not None and f1.Address(False, False) == "N2"
    f2_auto = ws.Range("N1:N4").FindNext()
    assert f2_auto is not None and f2_auto.Address(False, False) == "N4"
    f3_auto = ws.Range("N1:N4").FindNext()
    assert f3_auto is not None and f3_auto.Address(False, False) == "N1"
    f2 = ws.Range("N1:N4").FindNext(After=f1)
    assert f2 is not None and f2.Address(False, False) == "N4"
    f_prev = ws.Range("N1:N4").FindPrevious(After=f3_auto)
    assert f_prev is not None and f_prev.Address(False, False) == "N4"
    f_prev_auto = ws.Range("N1:N4").FindPrevious()
    assert f_prev_auto is not None and f_prev_auto.Address(False, False) == "N2"
    f_whole = ws.Range("N1:N4").Find("Alpha", LookAt=XlLookAt.xlWhole, MatchCase=True)
    assert f_whole is not None and f_whole.Address(False, False) == "N1"
    assert ws.Range("N1:N4").Find("NoMatch") is None

    rep_res = ws.Range("N1:N4").Replace("Alpha", "Omega", LookAt=XlLookAt.xlPart, MatchCase=False)
    assert rep_res is True
    assert ws.Range("N1").Value == "Omega"
    assert ws.Range("N2").Value == "Omega-2"
    assert ws.Range("O1").Value == "KeepAlpha"  # Outside target range untouched

    # 4. Range.SpecialCells with XlCellType & XlSpecialCellsValue bitmask
    ws.Range("P1:Q4").Value = (
        ("Label", "=1+1"),
        (100, "=\"txt\""),
        (True, None),
        (None, "=1/0"),
    )
    sc_nums = ws.Range("P1:Q4").SpecialCells(XlCellType.xlCellTypeConstants, XlSpecialCellsValue.xlNumbers)
    assert sc_nums.Address(False, False) == "P2"
    sc_blanks = ws.Range("P1:Q4").SpecialCells(XlCellType.xlCellTypeBlanks)
    assert set(c.Address(False, False) for c in sc_blanks) == {"P4", "Q3"}
    sc_form_err = ws.Range("P1:Q4").SpecialCells(XlCellType.xlCellTypeFormulas, XlSpecialCellsValue.xlErrors)
    assert sc_form_err.Address(False, False) == "Q4"
    with pytest.raises(Exception):
        ws.Range("P1:P2").SpecialCells(XlCellType.xlCellTypeBlanks)

    # 5. DisplayAlerts & Calculation & ScreenUpdating parity
    app.Calculation = XlCalculation.xlCalculationManual
    ws.Range("B2").Value = 50
    assert ws.Range("B3").Value == 20.0
    app.Calculate()
    assert ws.Range("B3").Value == 100.0
    app.Calculation = XlCalculation.xlCalculationAutomatic

    app.ScreenUpdating = False
    ws2 = wb.Worksheets.Add(After=ws)
    ws2.Name = "TempSheet"
    assert ws._bridge.signalsBlocked() is True
    app.DisplayAlerts = False
    ws2.Delete()  # Must succeed silently
    assert wb.Worksheets.Count == 1
    app.ScreenUpdating = True
    assert ws._bridge.signalsBlocked() is False

    save_p = tmp_path / "com13c_saved.xlsx"
    wb.SaveAs(str(save_p), FileFormat=XlFileFormat.xlOpenXMLWorkbook)
    ws.Range("A1").Value = "DirtyChange"
    wb.Close()  # DisplayAlerts=False closes dirty workbook cleanly without prompt


def test_phase13c_combo_chart_dialog_com_renderer_and_roundtrip(qapp, qtbot, tmp_path: Path) -> None:
    b = WorkbookBridge()
    b.set_range_inputs(
        [
            (0, 0, "Month"), (0, 1, "Sales"), (0, 2, "Margin"),
            (1, 0, "Jan"), (1, 1, "120"), (1, 2, "0.20"),
            (2, 0, "Feb"), (2, 1, "180"), (2, 2, "0.35"),
            (3, 0, "Mar"), (3, 1, "150"), (3, 2, "0.28"),
        ]
    )
    b.set_selection((0, 0), [(0, 0, 3, 2)])

    # 1. ChartDialog offers Combo preset & Secondary Y axis title/number format
    assert any(k == "combo_column_line_secondary" for _, k in CHART_TYPE_CHOICES)
    dlg = ChartDialog(b, default_chart_type="combo_column_line_secondary", default_range=(0, 0, 3, 2))
    qtbot.addWidget(dlg)
    assert dlg._series_override is not None and len(dlg._series_override) == 2
    assert dlg._series_override[0]["chart_type"] == "column_clustered"
    assert dlg._series_override[0]["axis_group"] == "primary"
    assert dlg._series_override[1]["chart_type"] == "line_markers"
    assert dlg._series_override[1]["axis_group"] == "secondary"
    dlg.title_edit.setText("Revenue vs Margin")
    dlg.sec_y_title_edit.setText("Margin %")
    dlg.sec_y_numfmt_combo.setCurrentText("0%")
    dlg.accept()
    assert dlg.result_chart is not None

    cid = int(dlg.result_chart["id"])
    snap = b.evaluate_chart_snapshot(cid)
    assert snap["has_secondary_axis"] is True
    assert snap["secondary_y_axis"]["title"] == "Margin %"
    assert snap["secondary_y_axis"]["num_format"] == "0%"

    # 2. Renderer draws non-blank dual-axis Combo Chart
    img = QImage(460, 280, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))
    painter = QPainter(img)
    targets = paint_chart(painter, QRectF(0, 0, 460, 280), snap)
    painter.end()
    assert _nonwhite_pixel_count(img, 20, 20, 440, 260) > 250
    assert len(targets) == 6

    # 3. COM Chart / SeriesCollection / Axes / xlCombination parity
    app = Application(b)
    com_ws = app.ActiveSheet
    com_ch = com_ws.ChartObjects(1).Chart
    assert int(com_ch.ChartType) == -4111  # xlCombination
    assert com_ch.SeriesCollection.Count == 2
    assert int(com_ch.SeriesCollection(1).ChartType) == int(XlChartType.xlColumnClustered)
    assert int(com_ch.SeriesCollection(2).ChartType) == int(XlChartType.xlLineMarkers)
    assert int(com_ch.SeriesCollection(2).AxisGroup) == int(XlAxisGroup.xlSecondary)
    assert com_ch.Axes(2, int(XlAxisGroup.xlSecondary)).AxisTitle.Text == "Margin %"
    assert com_ch.Axes(2, int(XlAxisGroup.xlSecondary)).TickLabels.NumberFormat == "0%"

    # Mutate combo chart via COM SeriesCollection & OOXML roundtrip
    com_ch.SeriesCollection(2).AxisGroup = XlAxisGroup.xlPrimary
    assert com_ws.ChartObjects(1).Chart.SeriesCollection(2).AxisGroup == int(XlAxisGroup.xlPrimary)
    com_ch.SeriesCollection(2).AxisGroup = XlAxisGroup.xlSecondary

    out_xlsx = tmp_path / "combo_13c.xlsx"
    b.save_file(out_xlsx)
    b2 = WorkbookBridge()
    b2.open_file(out_xlsx)
    charts_rt = b2.list_charts("Sheet1")
    assert len(charts_rt) == 1
    snap_rt = b2.evaluate_chart_snapshot(int(charts_rt[0]["id"]))
    assert snap_rt["has_secondary_axis"] is True
    assert snap_rt["series"][0]["chart_type"] == "column_clustered"
    assert snap_rt["series"][1]["chart_type"] == "line_markers"
    assert snap_rt["series"][1]["axis_group"] == "secondary"
    assert snap_rt["secondary_y_axis"]["title"] == "Margin %"
    assert snap_rt["secondary_y_axis"]["num_format"] == "0%"

    # Resetting Chart.ChartType to a uniform type clears combo overrides
    com_ch.ChartType = XlChartType.xlLine
    assert int(com_ch.ChartType) == int(XlChartType.xlLine)

    # ChartDialog switching existing combo chart away from Combo clears overrides
    dlg_edit = ChartDialog(b, chart_id=cid)
    qtbot.addWidget(dlg_edit)
    line_idx = dlg_edit.type_combo.findData("line_markers")
    assert line_idx >= 0
    dlg_edit.type_combo.setCurrentIndex(line_idx)
    dlg_edit.accept()
    assert dlg_edit.result_chart is not None
    assert not any(s.get("chart_type") for s in dlg_edit.result_chart.get("series") or [])
    assert not dlg_edit.result_chart.get("secondary_y_axis")

    # Renderer handles non-numeric raw values alongside pct_values in line_stacked_100
    snap_bad_raw = {
        "chart_type": "line_stacked_100",
        "show_legend": False,
        "series": [
            {
                "name": "S1",
                "values": ["#N/A", 10.0],
                "pct_values": [1.0, 0.5],
                "categories": ["A", "B"],
            }
        ],
    }
    img_bad = QImage(320, 200, QImage.Format.Format_ARGB32)
    img_bad.fill(QColor("#FFFFFF"))
    p_bad = QPainter(img_bad)
    paint_chart(p_bad, QRectF(0, 0, 320, 200), snap_bad_raw)
    p_bad.end()

    # 4. Ribbon Chart Gallery includes Combo Chart entry without widening tabs beyond 1200px
    win = ExcelMainWindow()
    qtbot.addWidget(win)
    try:
        win.show()
        qapp.processEvents()
        from PySide6.QtWidgets import QMenu

        gmenu = QMenu(win)
        win._build_chart_gallery_menu(gmenu)
        labels = [act.text() for act in gmenu.actions() if act.text()]
        assert any("Combo" in lbl for lbl in labels)
    finally:
        win.close()

    # Assert Ribbon tabs remain <= 1200px under native Windows DirectWrite
    dw_env = {k: v for k, v in os.environ.items() if k != "QT_QPA_PLATFORM"}
    dw_probe = subprocess.run(
        [
            sys.executable,
            "-c",
            (
                "from PySide6.QtWidgets import QApplication\n"
                "from hms_excel.app import ExcelMainWindow\n"
                "app = QApplication([])\n"
                "w = ExcelMainWindow()\n"
                "try:\n"
                "    for lbl in ('Home', 'Insert'):\n"
                "        w.ribbon.select_tab(lbl)\n"
                "        app.processEvents()\n"
                "        assert w.ribbon.minimumSizeHint().width() <= 1200\n"
                "        assert w.ribbon._stack.currentWidget().minimumSizeHint().width() <= 1200\n"
                "finally:\n"
                "    w.close()\n"
            ),
        ],
        env=dw_env,
        capture_output=True,
        text=True,
        timeout=30,
    )
    assert dw_probe.returncode == 0, dw_probe.stderr or dw_probe.stdout
