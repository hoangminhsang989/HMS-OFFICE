from __future__ import annotations

import datetime as dt
import time

import pytest

from hms_excel.automation import (
    Application,
    Constants,
    Range,
    Workbook,
    Worksheet,
    XlBorderWeight,
    XlBordersIndex,
    XlCalculation,
    XlChartType,
    XlConstants,
    XlDirection,
    XlFileFormat,
    XlHAlign,
    XlLineStyle,
    XlSortOrder,
    XlVAlign,
    XlYesNoGuess,
    constants,
    run_automation_script,
)
from hms_excel.automation import enums as auto_enums
from hms_excel.bridge import WorkbookBridge
from hms_excel.spec_loader import SpecLoader


def test_typelib_enums_complete_and_exact_codes():
    spec_enums = SpecLoader.default().enums
    assert len(spec_enums) == 282

    for enum_name in spec_enums:
        assert hasattr(auto_enums, enum_name), f"Missing TypeLib enum {enum_name}"

    assert int(XlCalculation.xlCalculationAutomatic) == -4105
    assert int(XlCalculation.xlCalculationManual) == -4135
    assert int(XlDirection.xlDown) == -4121
    assert int(XlDirection.xlUp) == -4162
    assert int(XlDirection.xlToLeft) == -4159
    assert int(XlDirection.xlToRight) == -4161
    assert int(constants.xlCalculationAutomatic) == -4105
    assert int(constants.xlCalculationManual) == -4135
    assert int(constants.xlDown) == -4121
    assert int(constants.xlUp) == -4162
    assert int(constants.xlToLeft) == -4159
    assert int(constants.xlToRight) == -4161
    assert int(XlConstants.xlEdgeBottom) == 9
    assert int(XlBordersIndex.xlEdgeLeft) == 7
    assert int(XlLineStyle.xlContinuous) == 1
    assert int(XlBorderWeight.xlMedium) == -4138
    assert int(XlHAlign.xlHAlignCenter) == -4108
    assert int(XlVAlign.xlVAlignTop) == -4160
    assert int(XlChartType.xlColumnClustered) == 51
    assert int(XlFileFormat.xlOpenXMLWorkbook) == 51
    assert int(XlSortOrder.xlDescending) == 2
    assert int(XlYesNoGuess.xlYes) == 1
    assert int(Constants.xlCenter) == -4108


def test_application_workbooks_and_worksheets_com_model(tmp_path):
    app = Application()
    assert app.Version == "16.0"
    assert app.Name == "HMS-ECELL"
    assert app.DisplayAlerts is True
    assert app.ScreenUpdating is True

    wb = app.ActiveWorkbook
    assert isinstance(wb, Workbook)
    assert app.Workbooks.Count == 1
    assert wb.Worksheets.Count == 1
    assert wb.Worksheets(1).Name == "Sheet1"
    assert wb.Worksheets["sheet1"].Index == 1

    # Add and rename worksheets
    ws2 = wb.Worksheets.Add()
    ws2.Name = "Summary"
    assert wb.Worksheets.Count == 2
    assert wb.Sheets("SUMMARY").Name == "Summary"
    assert isinstance(app.ActiveSheet, Worksheet)
    assert app.ActiveSheet.Name == "Summary"

    # Tab color + visibility
    ws2.Tab.Color = 0x336699  # Win32 BGR
    assert ws2.Tab.Color == 0x336699
    ws2.Visible = constants.xlSheetHidden
    assert int(ws2.Visible) == 0
    ws2.Visible = constants.xlSheetVisible
    assert int(ws2.Visible) == -1

    # Multi-workbook + SaveAs + Open + Close
    path = tmp_path / "book1.xlsx"
    wb.Worksheets(1).Range("A1").Value = "SavedVal"
    wb.SaveAs(str(path), FileFormat=XlFileFormat.xlOpenXMLWorkbook)
    assert wb.Saved is True
    assert wb.Name == "book1.xlsx"

    wb2 = app.Workbooks.Add()
    assert app.Workbooks.Count == 2
    assert app.ActiveWorkbook is wb2
    wb2.Worksheets(1).Range("A1").Value = 999
    wb2.Close(SaveChanges=False)
    assert app.Workbooks.Count == 1

    wb.Close(SaveChanges=False)
    assert app.Workbooks.Count == 0

    reopened = app.Workbooks.Open(str(path))
    assert reopened.Worksheets(1).Range("A1").Value == "SavedVal"

    # Manual calculation + Calculate() + Evaluate()
    ws1 = reopened.Worksheets(1)
    ws1.Activate()
    app.Calculation = XlCalculation.xlCalculationManual
    assert int(app.Calculation) == -4135
    ws1.Range("B1").Value = 10
    ws1.Range("B2").Value = 20
    ws1.Range("B3").Formula = "=SUM(B1:B2)"
    app.Calculate()
    assert ws1.Range("B3").Value == 30.0
    assert app.Evaluate("SUM(B1:B2) * 2") == 60.0
    app.Calculation = XlCalculation.xlCalculationAutomatic
    assert int(app.Calculation) == -4105


def test_range_coordinates_values_dates_navigation_and_sparse_end():
    app = Application()
    ws = app.ActiveSheet

    # 1-based Cell / Range / Offset / Resize / EntireRow / EntireColumn / Address
    c1 = ws.Cells(2, 3)
    assert c1.Row == 2
    assert c1.Column == 3
    assert c1.Address() == "$C$2"
    assert c1.Address(False, False) == "C2"
    assert c1.Offset(1, 2).Address(False, False) == "E3"
    assert c1.Resize(3, 2).Address(False, False) == "C2:D4"
    assert c1.Resize(3, 2).Count == 6
    assert c1.Resize(3, 2).Rows.Count == 3
    assert c1.Resize(3, 2).Columns.Count == 2
    assert c1.EntireRow.Address() == "$2:$2"
    assert c1.EntireColumn.Address() == "$C:$C"
    assert ws.Range("B2:D4").Cells(2, 2).Address(False, False) == "C3"
    assert ws.Range("B2:D4").Cells(4).Address(False, False) == "B3"

    # Scalar + 1D + 2D assignment and retrieval
    ws.Range("A1:B2").Value = ((1, 2), (3, 4))
    assert ws.Range("A1").Value == 1.0
    assert ws.Range("A1:B2").Value == ((1.0, 2.0), (3.0, 4.0))

    ws.Range("D1:F1").Value = [10, 20, 30]
    assert ws.Range("D1:F1").Value2 == ((10.0, 20.0, 30.0),)

    ws.Range("A5").Value = True
    assert ws.Range("A5").Value is True
    ws.Range("A6").Value = "Hello"
    assert ws.Range("A6").Value == "Hello"
    ws.Range("A7").Value = "=SUM(A1:B2)"
    assert ws.Range("A7").Value == 10.0
    assert ws.Range("A7").HasFormula is True
    assert ws.Range("A7").Formula == "=SUM(A1:B2)"

    # FormulaR1C1
    ws.Range("C1").FormulaR1C1 = "=RC[-2]+RC[-1]"
    assert ws.Range("C1").Formula == "=A1+B1"
    assert ws.Range("C1").Value == 3.0

    # Date Value vs Value2
    ws.Range("E5").Value = dt.datetime(2026, 3, 15, 12, 0, 0)
    assert isinstance(ws.Range("E5").Value, dt.datetime)
    assert ws.Range("E5").Value == dt.datetime(2026, 3, 15, 12, 0, 0)
    assert isinstance(ws.Range("E5").Value2, float)
    assert abs(ws.Range("E5").Value2 - 46096.5) < 1e-6

    # CurrentRegion + UsedRange (C1 bridges A1:B2 to D1:F1 -> A1:F2)
    assert ws.Range("A1").CurrentRegion.Address(False, False) == "A1:F2"
    assert ws.UsedRange.Row == 1
    assert ws.UsedRange.Column == 1

    # Sparse End(xlDown/xlUp/xlToRight/xlToLeft) across 1M rows without scanning 1M cells
    ws.Range("J1").Value = "Head"
    ws.Range("J2").Value = 1
    ws.Range("J3").Value = 2
    ws.Range("J500000").Value = 999
    assert ws.Range("J1").End(XlDirection.xlDown).Row == 3
    assert ws.Range("J3").End(XlDirection.xlDown).Row == 500000
    t0 = time.perf_counter()
    edge = ws.Range("J500000").End(XlDirection.xlDown)
    dt_ms = (time.perf_counter() - t0) * 1000.0
    assert edge.Row == 1_048_576
    assert dt_ms < 200.0
    assert edge.End(XlDirection.xlUp).Row == 500000
    assert ws.Range("A1").End(XlDirection.xlToRight).Column == 6
    assert ws.Range("F1").End(XlDirection.xlToRight).Column == 10
    assert ws.Range("Z100").End(XlDirection.xlToRight).Column == 16_384
    assert ws.Range("Z100").End(XlDirection.xlToLeft).Column == 1


def test_range_formatting_merge_copy_sort_filter_and_protection():
    app = Application()
    ws = app.ActiveSheet

    rng = ws.Range("A1:B2")
    rng.Value = ((100, 200), (300, 400))
    rng.Font.Name = "Arial"
    rng.Font.Size = 13
    rng.Font.Bold = True
    rng.Font.Italic = True
    rng.Font.Underline = XlLineStyle.xlContinuous  # or xlUnderlineStyleSingle=2
    rng.Font.Underline = 2
    rng.Font.Strikethrough = True
    rng.Font.Color = 0x794E1F  # BGR -> RGB 0x1F4E79
    rng.Interior.Color = 0x99E6FF  # BGR -> RGB 0xFFE699
    rng.Borders(XlBordersIndex.xlEdgeBottom).LineStyle = XlLineStyle.xlContinuous
    rng.Borders(XlBordersIndex.xlEdgeBottom).Weight = XlBorderWeight.xlMedium
    rng.Borders(XlBordersIndex.xlEdgeBottom).Color = 0x0000FF
    rng.HorizontalAlignment = XlHAlign.xlHAlignCenter
    rng.VerticalAlignment = XlVAlign.xlVAlignCenter
    rng.NumberFormat = "$#,##0.00"

    assert ws.Range("A1").Font.Bold is True
    assert ws.Range("A1").Font.Color == 0x794E1F
    assert ws.Range("A1").Interior.Color == 0x99E6FF
    assert int(ws.Range("A1").Borders[XlBordersIndex.xlEdgeBottom].Weight) == -4138
    assert ws.Range("A1").Text == "$100.00"

    # Copy shifts formulas and preserves styles
    ws.Range("A3").Formula = "=A1+B1"
    ws.Range("A3").Copy(Destination=ws.Range("C3"))
    assert ws.Range("C3").Formula == "=C1+D1"

    # Merge / UnMerge
    ws.Range("D5:E6").Value = "Merged"
    ws.Range("D5:E6").Merge()
    assert ws.Range("D5").MergeCells is True
    assert ws.Range("E6").MergeArea.Address(False, False) == "D5:E6"
    ws.Range("D5:E6").UnMerge()
    assert ws.Range("D5").MergeCells is False

    # ClearFormats / ClearContents / Clear
    ws.Range("A1").ClearFormats()
    assert ws.Range("A1").Font.Bold is False
    assert ws.Range("A1").Value == 100.0
    ws.Range("A1").ClearContents()
    assert ws.Range("A1").Value is None

    # Sort & AutoFilter
    ws.Range("G1:H4").Value = (
        ("Name", "Score"),
        ("Bob", 50),
        ("Alice", 90),
        ("Cara", 70),
    )
    ws.Range("G1:H4").Sort(Key1=ws.Range("H1"), Order1=XlSortOrder.xlDescending, Header=XlYesNoGuess.xlYes)
    assert ws.Range("G2:H4").Value == (("Alice", 90.0), ("Cara", 70.0), ("Bob", 50.0))

    ws.Range("G1:H4").AutoFilter(Field=1, Criteria1="Alice")
    assert ws.AutoFilterMode is True
    assert ws.FilterMode is True
    assert app.ActiveWorkbook._bridge.is_row_hidden(2) is True  # row 3 (0-based 2) hidden

    # Protection error propagation
    ws.Range("A10").Locked = True
    ws.Range("A11").Locked = False
    ws.Protect()
    assert ws.ProtectContents is True
    with pytest.raises(ValueError, match="protected"):
        ws.Range("A10").Value = "Blocked"
    ws.Range("A11").Value = "Allowed"
    assert ws.Range("A11").Value == "Allowed"
    ws.Unprotect()


def test_com_collections_page_setup_worksheet_function_and_runner():
    app = Application()
    ws = app.ActiveSheet

    ws.Range("A1:C4").Value = (
        ("Category", "Sales", "Qty"),
        ("Hardware", 120.0, 4),
        ("Software", 380.0, 10),
        ("Services", 200.0, 5),
    )

    # Names
    app.ActiveWorkbook.Names.Add(Name="SalesCol", RefersTo="=Sheet1!$B$2:$B$4")
    assert app.ActiveWorkbook.Names("SalesCol").RefersToRange.Address(False, False) == "B2:B4"

    # WorksheetFunction
    wf = app.WorksheetFunction
    assert wf.Sum(ws.Range("B2:B4")) == 700.0
    assert wf.Average(ws.Range("B2:B4")) == pytest.approx(700.0 / 3.0)
    assert wf.VLookup("Software", ws.Range("A2:C4"), 2, False) == 380.0
    assert wf.XLookup("Services", ws.Range("A2:A4"), ws.Range("C2:C4")) == 5.0
    assert wf.StDev_S([10, 20, 30]) == pytest.approx(10.0)
    assert wf.IfError(wf.Sum([1, 2]), 0) == 3.0

    # PageSetup
    ps = ws.PageSetup
    ps.Orientation = constants.xlLandscape
    ps.PaperSize = constants.xlPaperA4
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = 2
    ps.TopMargin = app.InchesToPoints(1.0)
    ps.CenterHeader = "Quarterly Report"
    ps.PrintArea = "$A$1:$C$4"
    ps.PrintTitleRows = "$1:$1"
    assert int(ps.Orientation) == 2
    assert int(ps.PaperSize) == 9
    assert ps.Zoom is False
    assert abs(ps.TopMargin - 72.0) < 1e-3
    assert ps.CenterHeader == "Quarterly Report"
    assert "$A$1:$C$4" in ps.PrintArea
    assert "$1:$1" in ps.PrintTitleRows

    # ListObjects
    lo = ws.ListObjects.Add(1, ws.Range("A1:C4"), None, 1, Name="RevenueTable")
    assert ws.ListObjects.Count == 1
    assert lo.Name == "RevenueTable"
    assert lo.HeaderRowRange.Address(False, False) == "A1:C1"
    assert lo.DataBodyRange.Address(False, False) == "A2:C4"

    # ChartObjects
    co = ws.ChartObjects.Add(20, 200, 420, 260)
    co.Chart.ChartType = XlChartType.xlColumnClustered
    co.Chart.SetSourceData(ws.Range("A1:C4"))
    assert ws.ChartObjects.Count == 1
    assert int(co.Chart.ChartType) == 51

    # Runner: safe imports allowed, OS/subprocess blocked, stdout captured
    out = run_automation_script(
        app,
        """
import math
ws.Range("D1").Value = "Sqrt"
ws.Range("D2").Value = round(math.sqrt(144), 2)
print("done:", ws.Range("D2").Value)
""",
    )
    assert "done: 12.0" in out["stdout"]
    assert ws.Range("D2").Value == 12.0

    with pytest.raises(ImportError, match="blocked"):
        run_automation_script(app, "import os\nprint(os.getcwd())")

    with pytest.raises(ImportError, match="blocked"):
        run_automation_script(app, "import subprocess")


def test_macro_recorder_end_to_end_replay_equivalence():
    # Record a realistic workflow on bridge1 -> export Python script -> replay on fresh workbook -> compare!
    b1 = WorkbookBridge()
    signals: list[bool] = []
    b1.macro_recording_changed.connect(signals.append)
    b1.start_macro_recording()
    assert b1.is_macro_recording() is True

    b1.set_range_inputs(
        [
            (0, 0, "Product"),
            (0, 1, "Qty"),
            (0, 2, "Price"),
            (0, 3, "Total"),
            (1, 0, "Widget"),
            (1, 1, "5"),
            (1, 2, "19.5"),
            (1, 3, "=B2*C2"),
            (2, 0, "Gadget"),
            (2, 1, "3"),
            (2, 2, "40"),
            (2, 3, "=B3*C3"),
            (3, 0, "Grand Total"),
            (3, 3, "=SUM(D2:D3)"),
        ]
    )
    b1.apply_style_range(
        0,
        0,
        0,
        3,
        {
            "font": {"bold": True, "color_rgb": "#FFFFFF"},
            "fill": {"pattern": "solid", "fg_rgb": "#1F4E79"},
            "alignment": {"horizontal": "center"},
        },
    )
    b1.apply_style_range(1, 2, 3, 3, {"num_format": "$#,##0.00"})
    b1.set_row_height(0, 28.0)
    b1.set_col_width(0, 140.0)
    b1.set_freeze_panes(1, 0)
    b1.merge_cells(4, 0, 4, 3)
    b1.set_cell_input(4, 0, "Notes")
    b1.set_defined_name("Tax", "=0.1", scope=None, comment="tax rate")

    actions = b1.recorded_macro_actions()
    assert len(actions) >= 7

    script = b1.stop_macro_recording()
    assert b1.is_macro_recording() is False
    assert signals == [True, False]
    assert "ws.Range(" in script

    # Replay generated script onto a brand-new workbook via Application + run_automation_script
    b2 = WorkbookBridge()
    app2 = Application(bridge=b2)
    run_automation_script(app2, script)

    for r in range(5):
        for c in range(4):
            assert b2.get_cell_value(r, c) == b1.get_cell_value(r, c), f"value mismatch at ({r},{c})"
            assert b2.get_cell_display(r, c) == b1.get_cell_display(r, c), f"display mismatch at ({r},{c})"
            assert b2.get_cell_formula(r, c) == b1.get_cell_formula(r, c), f"formula mismatch at ({r},{c})"
            assert b2.get_cell_style(r, c) == b1.get_cell_style(r, c), f"style mismatch at ({r},{c})"

    assert b2.get_row_height(0) == b1.get_row_height(0)
    assert b2.get_col_width(0) == b1.get_col_width(0)
    assert b2.get_freeze_panes() == b1.get_freeze_panes()
    assert b2.merged_ranges() == b1.merged_ranges()
    assert b2.list_defined_names() == b1.list_defined_names()


def test_screen_updating_pivot_tables_shapes_autofit_clear_and_sheet_move_copy():
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet

    # ScreenUpdating suppresses redundant Qt bridge signals until re-enabled
    cell_signals: list[str] = []
    sheet_signals: list[str] = []
    freeze_signals: list[str] = []
    dirty_signals: list[bool] = []
    wb._bridge.cells_changed.connect(cell_signals.append)
    wb._bridge.sheet_changed.connect(sheet_signals.append)
    wb._bridge.freeze_panes_changed.connect(freeze_signals.append)
    wb._bridge.dirty_changed.connect(dirty_signals.append)
    app.ScreenUpdating = False
    ws.Range("A1").Value = 1
    ws.Range("A2").Value = 2
    ws.Range("A3").Value = 3
    assert cell_signals == []
    assert sheet_signals == []
    assert freeze_signals == []
    assert dirty_signals == []
    app.ScreenUpdating = True
    assert cell_signals == ["Sheet1"]
    assert sheet_signals == ["Sheet1"]
    assert freeze_signals == ["Sheet1"]
    assert dirty_signals == [True]

    # PivotTables + PivotFields + RefreshTable
    ws.Range("A1:C5").Value = (
        ("Region", "Rep", "Sales"),
        ("North", "Ana", 100),
        ("South", "Bob", 250),
        ("North", "Ana", 150),
        ("South", "Cara", 50),
    )
    wb._bridge.create_pivot_table(
        dest_sheet="Sheet1",
        top_left=(0, 5),
        source_sheet="Sheet1",
        source_range="A1:C5",
        name="SalesPivot",
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum"}],
    )
    assert ws.PivotTables.Count == 1
    pt = ws.PivotTables("SalesPivot")
    assert pt.Name == "SalesPivot"
    assert pt.PivotFields.Count == 3
    assert pt.PivotFields("Region").Name == "Region"
    pt.RefreshTable()
    assert pt.TableRange1 is not None

    # Shapes + AutoFit + Clear + Rows/Columns property
    shp = ws.Shapes.AddShape("rect", 10.0, 20.0, 120.0, 50.0, Name="Callout", Text="Hi")
    assert ws.Shapes.Count == 1
    assert shp.Name == "Callout"
    assert shp.Text == "Hi"
    ws.Columns(1).AutoFit()
    assert ws.Columns(1).ColumnWidth >= 64.0
    assert ws.Rows.Count == 1_048_576
    assert ws.Columns.Count == 16_384

    ws.Range("B10").Value = "Temp"
    ws.Range("B10").Font.Bold = True
    ws.Range("B10").AddComment("Note")
    ws.Range("B10").Clear()
    assert ws.Range("B10").Value is None
    assert ws.Range("B10").Font.Bold is False
    assert ws.Range("B10").Comment is None

    # Worksheet.Copy + Move
    ws_copy = ws.Copy()
    assert wb.Worksheets.Count == 2
    assert ws_copy.Range("A2").Value == "North"
    ws_copy.Move(Before=ws)
    assert ws_copy.Index == 1


def _seed_filter_workbook(ws):
    ws.Range("B2:D6").Value = (
        ("Region", "Amount", "Tag"),
        ("East", 150, "alpha"),
        ("West", 250, "beta"),
        ("North", 50, "alpha"),
        ("East", 350, "gamma"),
    )
    ws.Range("F2:H6").Value = (
        ("Dept", "Revenue", "Cost"),
        ("R&D", 100, 40),
        ("Sales", 200, 60),
        ("Ops", 300, 80),
        ("Support", 400, 90),
    )


def test_com_vertical_orientation_macro_roundtrip():
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet
    wb._bridge.start_macro_recording()
    ws.Range("A1").Value = "Vert"
    ws.Range("A1").Orientation = -4166  # xlVertical
    assert ws.Range("A1").Orientation == -4166
    script = wb._bridge.stop_macro_recording()

    app2 = Application()
    app2.RunMacroScript(script)
    assert app2.ActiveSheet.Range("A1").Orientation == -4166


def test_com_autofilter_and_table_totals_macro_replay():
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet
    _seed_filter_workbook(ws)

    wb._bridge.start_macro_recording()
    ws.Range("B2:D6").AutoFilter(Field=2, Criteria1=">=100", Operator=1, Criteria2="<=300")
    ws.Range("B2:D6").AutoFilter(Field=1, Criteria1=["East", "West"], Operator=7)
    tbl = ws.ListObjects.Add(1, ws.Range("F2:H6"), 1)
    tbl.Name = "SalesTbl"
    tbl.ShowTotals = True
    tbl.ListColumns("Revenue").TotalsCalculation = 1  # xlTotalsCalculationSum
    tbl.ListColumns("Cost").TotalsCalculation = 9  # xlTotalsCalculationCustom
    tbl.ListColumns("Cost").Total.Formula = "=SUM(H3:H6)*2"
    tbl.ShowAutoFilter = False
    assert tbl.ShowAutoFilter is False
    tbl.ShowAutoFilter = True
    assert tbl.ShowAutoFilter is True
    tbl.Range.AutoFilter(Field=2, Criteria1=2, Operator=3)  # Top 2 items
    script = wb._bridge.stop_macro_recording()
    assert "RuleJson=" not in script

    app2 = Application()
    _seed_filter_workbook(app2.ActiveSheet)
    app2.RunMacroScript(script)
    ws2 = app2.ActiveSheet
    tbl2 = ws2.ListObjects("SalesTbl")
    assert tbl2.ListColumns("Revenue").TotalsCalculation == 1
    assert tbl2.ListColumns("Cost").TotalsCalculation == 9
    assert tbl2.ListColumns("Cost").Total.Formula == "=SUM(H3:H6)*2"
    assert tbl2.ListColumns("Cost").Total.Value == pytest.approx(540.0)
    # Row index 3 (0-based 3 -> row 4: North, 50) must be filtered out on sheet
    assert ws2._bridge.is_row_filter_hidden(3, sheet="Sheet1") is True


def test_com_format_conditions_all_types_and_multi_area_sqref():
    from hms_excel.automation._helpers import parse_a1_ref

    with pytest.raises(ValueError):
        parse_a1_ref("Sheet1", "A1:A5,C1:C5")

    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet
    multi = ws.Range("A1:A5,C1:C5")
    assert multi.Areas.Count == 2
    assert multi.Address() == "$A$1:$A$5,$C$1:$C$5"

    wb._bridge.start_macro_recording()
    multi.FormatConditions.Add(1, 5, "10")  # xlCellValue, xlGreater
    multi.FormatConditions.Add(2, None, "=A1>100")  # xlExpression
    multi.FormatConditions.Add(9, 0, "abc")  # xlTextString, xlContains
    multi.FormatConditions.Add(5, None, "10")  # xlTop10
    multi.FormatConditions.Add(8, None, True)  # xlUniqueValues
    multi.FormatConditions.Add(10)  # xlBlanksCondition
    multi.FormatConditions.Add(13)  # xlNoBlanksCondition
    multi.FormatConditions.Add(16)  # xlErrorsCondition
    multi.FormatConditions.Add(17)  # xlNoErrorsCondition
    multi.FormatConditions.Add(11, None, 2)  # xlTimePeriod, xlLast7Days
    multi.FormatConditions.Add(12)  # xlAboveAverageCondition
    multi.FormatConditions.AddColorScale(2)
    multi.FormatConditions.AddDatabar()
    multi.FormatConditions.AddIconSetCondition()
    script = wb._bridge.stop_macro_recording()

    orig_rules = wb._bridge.list_cf_rules("Sheet1")
    assert len(orig_rules) == 14
    assert all(len(r["ranges"]) == 2 for r in orig_rules)

    app2 = Application()
    app2.RunMacroScript(script)
    replayed_rules = app2.ActiveWorkbook._bridge.list_cf_rules("Sheet1")
    assert len(replayed_rules) == 14
    assert [r["kind"] for r in replayed_rules] == [r["kind"] for r in orig_rules]
    assert all(len(r["ranges"]) == 2 for r in replayed_rules)


def test_com_move_sheet_and_cross_sheet_chart_replay():
    app = Application()
    wb = app.ActiveWorkbook
    s1 = wb.Worksheets("Sheet1")
    s2 = wb.Worksheets.Add(After=s1)
    s2.Name = "Data Sheet"
    s2.Range("A1:B3").Value = (("Cat", "Val"), ("X", 10), ("Y", 20))
    s3 = wb.Worksheets.Add(After=s2)
    s3.Name = "Report"

    wb._bridge.start_macro_recording()
    # Forward move: move Sheet1 (idx 1) to end via bridge.move_sheet + COM Move
    wb._bridge.move_sheet(2, sheet="Sheet1")
    assert [ws.Name for ws in wb.Worksheets] == ["Data Sheet", "Report", "Sheet1"]
    # Backward move: move Sheet1 back to index 1
    wb._bridge.move_sheet(0, sheet="Sheet1")
    assert [ws.Name for ws in wb.Worksheets] == ["Sheet1", "Data Sheet", "Report"]

    rep = wb.Worksheets("Report")
    co = rep.ChartObjects.Add(10.0, 20.0, 300.0, 200.0)
    co.Name = "CrossChart"
    co.Chart.SetSourceData(s2.Range("A1:B3"))
    co.Chart.HasTitle = True
    co.Chart.ChartTitle = "Cross Revenue"
    assert rep.ChartObjects(1).Name == "CrossChart"
    assert rep.ChartObjects("CrossChart").Chart.ChartTitle == "Cross Revenue"
    with pytest.raises(IndexError):
        _ = rep.ChartObjects(999)
    script = wb._bridge.stop_macro_recording()

    app2 = Application()
    wb2 = app2.ActiveWorkbook
    d2 = wb2.Worksheets.Add(After=wb2.Worksheets("Sheet1"))
    d2.Name = "Data Sheet"
    d2.Range("A1:B3").Value = (("Cat", "Val"), ("X", 10), ("Y", 20))
    r2 = wb2.Worksheets.Add(After=d2)
    r2.Name = "Report"
    app2.RunMacroScript(script)
    # Wait: script above did NOT add sheets because Data Sheet and Report were added BEFORE start_macro_recording!
    assert [ws.Name for ws in wb2.Worksheets] == ["Sheet1", "Data Sheet", "Report"]
    replayed_chart = wb2.Worksheets("Report").ChartObjects("CrossChart").Chart
    assert replayed_chart.ChartTitle == "Cross Revenue"
    assert "Data Sheet" in str(replayed_chart._spec().get("source_range"))


def test_com_whole_axis_sparse_ops_fast_and_undoable():
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet

    t0 = time.perf_counter()
    ws.Cells.RowHeight = 27.5
    ws.Cells.ColumnWidth = 84.0
    ws.Rows.Hidden = True
    assert ws.Rows(500_000).Hidden is True
    ws.Rows.Hidden = False
    assert ws.Rows(500_000).Hidden is False
    ws.Columns("A:XFD").Hidden = True
    assert ws.Columns(10_000).Hidden is True
    ws.Columns("B").Hidden = False
    assert ws.Columns(2).Hidden is False
    elapsed = time.perf_counter() - t0
    assert elapsed < 0.75, f"whole-axis sparse operations took {elapsed:.3f}s"
    assert ws.Rows(500_000).RowHeight == pytest.approx(27.5)
    assert ws.Columns(10_000).ColumnWidth == pytest.approx(84.0)
    ws._bridge.undo()
    assert ws.Columns(10_000).ColumnWidth == pytest.approx(64.0)
    ws._bridge.undo()
    assert ws.Rows(500_000).RowHeight == pytest.approx(20.0)
    ws._bridge.redo()
    assert ws.Rows(500_000).RowHeight == pytest.approx(27.5)


def test_com_range_iter_address_r1c1_external_and_midnight_rollover():
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet

    cells = list(ws.Range("A1:B2"))
    assert [c.Address(False, False) for c in cells] == ["A1", "B1", "A2", "B2"]

    c2 = ws.Range("C2")
    assert c2.Address(True, True, -4150, True).endswith("!R2C3")
    assert c2.Address(True, False, -4150) == "R2C[2]"
    assert c2.Address(False, True, -4150) == "R[1]C3"
    assert c2.Address(False, False, -4150, RelativeTo=ws.Range("B2")) == "R[0]C[1]"

    # Midnight rollover for sub-second fractional serials rounding to 86_400s
    base_serial = 46096.999999  # 2026-03-15 23:59:59.91 -> rounds to 2026-03-16 00:00:00
    ws.Range("D1").Value = base_serial
    ws.Range("D1").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    assert ws.Range("D1").Value == dt.datetime(2026, 3, 16, 0, 0, 0)


def test_com_round2_ooxml_bands_shift_rows_charts_ensure_small_and_cf_update_replay(tmp_path):
    app = Application()
    wb = app.ActiveWorkbook
    ws = app.ActiveSheet
    ws.Range("A1").Value = "Header"
    ws.Range("A400").Value = "EndBand"
    ws.Rows("1:400").RowHeight = 35.0
    ws.Rows("10:310").Hidden = True
    ws2 = wb.Worksheets.Add(After=ws)
    ws2.Name = "FullSheet"
    ws2.Cells.RowHeight = 28.5
    ws2.Rows.Hidden = True

    out_xlsx = tmp_path / "bands_round2.xlsx"
    wb.SaveAs(str(out_xlsx))

    app_reopen = Application()
    wb_re = app_reopen.Workbooks.Open(str(out_xlsx))
    assert wb_re.Worksheets("Sheet1").Rows(250).RowHeight == pytest.approx(35.0, abs=0.3)
    assert wb_re.Worksheets("Sheet1").Rows(250).Hidden is True
    assert wb_re.Worksheets("Sheet1").Rows(401).Hidden is False
    assert wb_re.Worksheets("FullSheet").Rows(500_000).RowHeight == pytest.approx(28.5, abs=0.3)
    assert wb_re.Worksheets("FullSheet").Rows(500_000).Hidden is True

    # ShiftRowsBelow (via subtotals) shifts finite bands cleanly with undo
    ws.Range("A1:B4").Value = (("Group", "Val"), ("A", 10), ("A", 20), ("B", 30))
    sub_res = ws._bridge.insert_subtotal_groups(0, 0, 3, 1, 0, "sum", [1], sheet="Sheet1")
    delta = int(sub_res["total_rows_inserted"])
    assert delta == 3
    assert ws.Rows(400 + delta).RowHeight == pytest.approx(35.0, abs=0.3)
    assert ws.Rows(400 + delta + 1).RowHeight == pytest.approx(20.0, abs=0.3)
    assert ws.Rows(310 + delta).Hidden is True
    assert ws.Rows(310 + delta + 1).Hidden is False
    ws._bridge.undo()
    assert ws.Rows(400).RowHeight == pytest.approx(35.0, abs=0.3)
    assert ws.Rows(403).RowHeight == pytest.approx(20.0, abs=0.3)
    assert ws.Rows(313).Hidden is False

    # Chart placement across wide row_height_bands / col_width_bands uses band-aware inverse anchors
    ws3 = wb.Worksheets.Add(After=ws2)
    ws3.Name = "ChartBands"
    ws3.Rows("1:400").RowHeight = 50.0
    ws3.Columns("A:KO").ColumnWidth = 100.0
    co3 = ws3.ChartObjects.Add(200.0, 200.0, 240.0, 150.0)
    assert co3.Left == pytest.approx(200.0, abs=1.0)
    assert co3.Top == pytest.approx(200.0, abs=1.0)
    assert co3.Width == pytest.approx(240.0, abs=1.0)
    assert co3.Height == pytest.approx(150.0, abs=1.0)

    # Multi-area _ensure_small() must sum all areas, blocking oversized tail
    with pytest.raises(ValueError):
        list(ws.Range("A1,A1:XFD1048576"))

    # Post-Add FormatCondition mutations record real macro code & replay cleanly
    wb._bridge.start_macro_recording()
    fc1 = ws.Range("A1:A5").FormatConditions.Add(1, 5, "10")
    fc1.Operator = 7
    fc1.Formula1 = "25"
    fc1.Priority = 2
    fc1.StopIfTrue = True
    fc1.Font.Bold = True
    fc1.Interior.Color = 0x00FF00
    db = ws.Range("B1:B5").FormatConditions.AddDatabar()
    db.BarColor.Color = 0xFF0000
    db.ShowValue = False
    script = wb._bridge.stop_macro_recording()
    assert "# Update conditional format rule" not in script

    app_replay = Application()
    app_replay.RunMacroScript(script)
    r_rules = app_replay.ActiveWorkbook._bridge.list_cf_rules("Sheet1")
    assert len(r_rules) == 2
    assert r_rules[0]["operator"] == "greater_than_or_equal"
    assert r_rules[0]["formula1"] == "25"
    assert r_rules[0]["priority"] == 2
    assert r_rules[0]["stop_if_true"] is True
    dxf0 = app_replay.ActiveWorkbook._bridge.get_dxf(int(r_rules[0]["dxf_id"]))
    assert dxf0["font"]["bold"] is True
    assert r_rules[0]["kind"] == "cell_is"
    assert r_rules[1]["color_rgb"] == 0x0000FF
    assert r_rules[1]["show_value"] is False
