"""Phase 12D tests: PivotTable Deep Features & Two-Way PivotChart, Full DAX Time Intelligence & Diagram View, and Visual Power Query Applied Steps & Async Refresh."""

from __future__ import annotations

from pathlib import Path
import threading
import time
import zipfile
import xml.etree.ElementTree as ET

from PySide6.QtCore import QPoint, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QDialog
import pytest

from hms_excel.app import ExcelMainWindow
from hms_excel.automation.enums import (
    XlLayoutRowType,
    XlPivotFieldRepeatLabels,
    XlPivotFilterType,
)
from hms_excel.automation.typelib_builder import build_typelib_file
from hms_excel.bridge import WorkbookBridge
from hms_excel.data_tools.power_query import (
    PowerQueryDefinition,
    QueryStep,
    TabularData,
    apply_step,
    evaluate_query,
    load_queries_from_workbook,
    parse_m_script,
    refresh_all_workbook,
    render_m_script,
    save_queries_to_workbook,
)
from hms_excel.ui.dialogs.chart_dialog import ChartDialog
from hms_excel.ui.dialogs.data_model_dialog import DataModelDialog
from hms_excel.ui.dialogs.pivot_builder import PivotBuilderPane
from hms_excel.ui.dialogs.power_query_dialog import (
    AppendQueriesWizardDialog,
    ConditionalColumnWizardDialog,
    CustomColumnWizardDialog,
    MergeQueriesWizardDialog,
    PowerQueryDialog,
    QueriesConnectionsDialog,
)

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app


def _seed_sales_sheet(bridge: WorkbookBridge, sheet: str = "Sheet1") -> None:
    rows = [
        ("Region", "City", "Category", "Sales"),
        ("East", "Boston", "Tech", "100"),
        ("East", "Boston", "Office", "50"),
        ("East", "NYC", "Tech", "200"),
        ("West", "LA", "Tech", "300"),
        ("West", "SF", "Office", "150"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            bridge.set_cell_input(r, c, val, sheet=sheet)


def _cell_texts(bridge: WorkbookBridge, r0: int, c0: int, r1: int, c1: int, sheet: str = "Sheet1") -> dict[tuple[int, int], object]:
    out: dict[tuple[int, int], object] = {}
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            v = bridge.get_cell_value(r, c, sheet=sheet)
            if v not in (None, ""):
                out[(r, c)] = v
    return out


def test_phase12d_typelib_enums_and_ribbon_wiring(qapp, qtbot, tmp_path: Path) -> None:
    import pythoncom

    # 1. Verify TypeLib enums match live Excel 16.0 constants
    assert int(XlLayoutRowType.xlCompactRow) == 0
    assert int(XlLayoutRowType.xlTabularRow) == 1
    assert int(XlLayoutRowType.xlOutlineRow) == 2
    assert int(XlPivotFieldRepeatLabels.xlDoNotRepeatLabels) == 1
    assert int(XlPivotFieldRepeatLabels.xlRepeatLabels) == 2
    assert int(XlPivotFilterType.xlTopCount) == 1
    assert int(XlPivotFilterType.xlCaptionEquals) == 15
    assert int(XlPivotFilterType.xlValueIsGreaterThan) == 9

    # 2. Build/inspect hms_excel.tlb ITypeInfo metadata for Phase 12D COM interfaces
    tlb_path = build_typelib_file(tmp_path / "phase12d_test.tlb")
    pythoncom.CoInitialize()
    try:
        loaded = pythoncom.LoadTypeLib(str(tlb_path))
        ti_names = {loaded.GetTypeInfo(i).GetDocumentation(-1)[0] for i in range(loaded.GetTypeInfoCount())}
        assert {
            "Chart",
            "PivotLayout",
            "PivotTable",
            "PivotField",
            "PivotItem",
            "PivotItems",
            "PivotFilters",
            "PivotCalculatedItems",
            "Range",
        } <= ti_names

        def _member_names(iface: str) -> set[str]:
            for idx in range(loaded.GetTypeInfoCount()):
                ti = loaded.GetTypeInfo(idx)
                if ti.GetDocumentation(-1)[0] == iface:
                    attr = ti.GetTypeAttr()
                    return {ti.GetNames(ti.GetFuncDesc(fi)[0])[0] for fi in range(attr[6])}
            return set()

        assert {"RowAxisLayout", "RepeatAllLabels", "PivotChart", "CreatePivotChart"} <= _member_names("PivotTable")
        assert {"LayoutBlankLine", "PivotItems", "PivotFilters", "CalculatedItems"} <= _member_names("PivotField")
        assert "PivotLayout" in _member_names("Chart")
        assert "PivotTable" in _member_names("PivotLayout")
        assert "ShowDetail" in _member_names("Range")
        assert "ShowDetail" in _member_names("PivotItem")
    finally:
        pythoncom.CoUninitialize()

    # 3. Verify TabPivotAnalyze commands are built into Ribbon widgets AND handlers are registered
    win = ExcelMainWindow()
    try:
        win.ribbon.ensure_all_tabs_built()
        for cid in (
            "pivot.pivot_chart",
            "pivot.show_details",
            "pivot.report_layout",
            "pivot.repeat_labels",
            "pivot.blank_rows",
        ):
            assert cid in win._command_handlers, f"Missing Ribbon handler: {cid}"
            assert win.ribbon.command_button(cid) is not None, f"Missing Ribbon widget button: {cid}"

        _seed_sales_sheet(win.bridge)
        pt = win.bridge.create_pivot_table(
            dest_sheet="Sheet1",
            top_left="A8",
            source_range="A1:D6",
            fields=[{"name": "Region", "orientation": "row"}, {"name": "City", "orientation": "row"}],
            data_fields=[{"field_name": "Sales", "function": "sum"}],
        )
        assert pt["report_layout"] == "tabular"
        win.bridge.set_selection((8, 0), [(8, 0, 8, 0)])
        qapp.processEvents()

        # Cycle report layout via real Ribbon button click -> tabular -> compact -> outline -> tabular
        layout_btn = win.ribbon.command_button("pivot.report_layout")
        assert layout_btn is not None
        layout_btn.click()
        assert win.bridge.get_pivot_table(int(pt["id"]))["report_layout"] == "compact"
        layout_btn.click()
        assert win.bridge.get_pivot_table(int(pt["id"]))["report_layout"] == "outline"
        layout_btn.click()
        assert win.bridge.get_pivot_table(int(pt["id"]))["report_layout"] == "tabular"

        # Toggle Repeat All Item Labels and Insert Blank Rows via ribbon handlers
        win._command_handlers["pivot.repeat_labels"]()
        assert win.bridge.get_pivot_table(int(pt["id"]))["repeat_all_labels"] is False
        win._command_handlers["pivot.blank_rows"]()
        assert win.bridge.get_pivot_table(int(pt["id"]))["insert_blank_rows"] is True
    finally:
        win.close()


def test_phase12d_pivot_layouts_collapse_drilldown_calcitems_filters_and_com(
    qapp, qtbot, tmp_path: Path
) -> None:
    from hms_excel.automation import make_inproc_dispatch_app

    win = ExcelMainWindow()
    try:
        bridge = win.bridge
        _seed_sales_sheet(bridge)

        # Build PivotTable via PivotBuilderPane with Outline + RepeatLabels + BlankRows + CalcItem + Filters
        pane = PivotBuilderPane(bridge)
        pane.configure_pivot(
            source_range="A1:D6",
            dest_sheet="Sheet1",
            dest_top_left="F1",
            row_fields=["Region", "City"],
            data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
            report_layout="outline",
            repeat_all_labels=False,
            insert_blank_rows=True,
            calculated_items=[{"field_name": "Region", "name": "AllRegions", "formula": "=East + West"}],
        )
        pt_meta = pane.apply_pivot()
        assert pt_meta is not None
        pid = int(pt_meta["id"])
        assert pt_meta["report_layout"] == "outline"
        assert pt_meta["repeat_all_labels"] is False
        assert pt_meta["insert_blank_rows"] is True
        assert len(pt_meta["expand_buttons"]) >= 2

        # Grid shows AllRegions calculated item total = 150 + 200 + 300 + 150 = 800
        fp = pt_meta["occupied_bounds"]
        texts = _cell_texts(bridge, fp[0], fp[1], fp[2], fp[3])
        assert any(v == "AllRegions" for v in texts.values())
        assert any(v == 800.0 for v in texts.values())

        # Click interactive [-] expand button on first Region row in GridCanvas to collapse children
        win.resize(1200, 760)
        win.show()
        qapp.processEvents()
        expand_btn = pt_meta["expand_buttons"][0]
        btn_row, btn_col = int(expand_btn["row"]), int(expand_btn["col"])
        rect = win.grid_canvas._cell_rect(btn_row, btn_col)
        assert rect is not None
        click_pt = QPoint(rect.left() + 8, rect.center().y())
        QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, pos=click_pt)
        qapp.processEvents()
        pt_collapsed = bridge.get_pivot_table(pid)
        collapsed_items = pt_collapsed["fields"][0]["collapsed_items"]
        assert str(expand_btn["item_label"]) in collapsed_items

        # Re-expand via clicking [+] button again
        QTest.mouseClick(win.grid_canvas, Qt.MouseButton.LeftButton, pos=click_pt)
        qapp.processEvents()
        pt_reopened = bridge.get_pivot_table(pid)
        assert pt_reopened["fields"][0]["collapsed_items"] == []

        # Find a non-total data cell inside PivotTable and Double-Click it to Drill-Down (Show Details)
        pt_now = bridge.get_pivot_table(pid)
        fp = pt_now["occupied_bounds"]
        data_cell = None
        for rr in range(fp[0] + 1, fp[2]):
            if bridge.get_cell_value(rr, fp[1] + 1) == "Boston":
                val = bridge.get_cell_value(rr, fp[3])
                if isinstance(val, (int, float)) and val == 150.0:
                    data_cell = (rr, fp[3])
                    break
        assert data_cell is not None
        drect = win.grid_canvas._cell_rect(*data_cell)
        assert drect is not None
        before_sheets = list(bridge.sheet_names())
        QTest.mouseDClick(win.grid_canvas, Qt.MouseButton.LeftButton, pos=drect.center())
        qapp.processEvents()
        after_sheets = list(bridge.sheet_names())
        assert len(after_sheets) == len(before_sheets) + 1
        detail_sh = bridge.active_sheet()
        assert detail_sh.startswith("Detail")
        # Only Boston rows (header + 2 rows -> row count 3) materialized with TableStyleMedium9
        assert bridge.get_cell_value(1, 1, sheet=detail_sh) == "Boston"
        assert bridge.get_cell_value(2, 1, sheet=detail_sh) == "Boston"
        assert bridge.get_cell_value(3, 1, sheet=detail_sh) in (None, "")
        tbls = bridge.list_tables(sheet=detail_sh)
        assert len(tbls) == 1 and tbls[0]["style_name"] == "TableStyleMedium9"

        # Undo removes Detail sheet; Redo restores it cleanly
        bridge.undo()
        assert detail_sh not in bridge.sheet_names()
        bridge.redo()
        assert detail_sh in bridge.sheet_names()

        # Switch back to Sheet1 & test Label/Value/Top-N PivotFilters
        bridge.set_active_sheet("Sheet1")
        pt_filt = bridge.update_pivot_table(
            pid,
            calculated_items=[],
            fields=[
                {"name": "Region", "orientation": "row"},
                {
                    "name": "City",
                    "orientation": "row",
                    "filters": [{"filter_type": "label_begins_with", "value1": "B"}],
                },
            ],
        )
        fp_f = pt_filt["occupied_bounds"]
        f_texts = set(_cell_texts(bridge, fp_f[0], fp_f[1], fp_f[2], fp_f[3]).values())
        assert "Boston" in f_texts
        assert "NYC" not in f_texts and "LA" not in f_texts

        # Top-N Count filter (Top 1 City per Region by SumSales -> East/NYC=200, West/LA=300)
        pt_top = bridge.update_pivot_table(
            pid,
            fields=[
                {"name": "Region", "orientation": "row"},
                {
                    "name": "City",
                    "orientation": "row",
                    "filters": [{"filter_type": "top_count", "data_field": "SumSales", "value1": "1"}],
                },
            ],
        )
        fp_t = pt_top["occupied_bounds"]
        t_texts = set(_cell_texts(bridge, fp_t[0], fp_t[1], fp_t[2], fp_t[3]).values())
        assert {"LA", "NYC"} <= t_texts
        assert "SF" not in t_texts and "Boston" not in t_texts

        # Value filter (SumSales > 180 -> LA=300, NYC=200)
        pt_val = bridge.update_pivot_table(
            pid,
            fields=[
                {"name": "Region", "orientation": "row"},
                {
                    "name": "City",
                    "orientation": "row",
                    "filters": [{"filter_type": "value_greater_than", "data_field": "SumSales", "value1": "180"}],
                },
            ],
        )
        fp_v = pt_val["occupied_bounds"]
        v_texts = set(_cell_texts(bridge, fp_v[0], fp_v[1], fp_v[2], fp_v[3]).values())
        assert {"LA", "NYC"} <= v_texts
        assert "SF" not in v_texts and "Boston" not in v_texts

        # OOXML round-trip check
        out_xlsx = tmp_path / "phase12d_pivot.xlsx"
        bridge.save_file(out_xlsx)
        with zipfile.ZipFile(out_xlsx) as zf:
            pt_xml = zf.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
            assert 'compact="0"' in pt_xml and 'outline="1"' in pt_xml
            assert "<filters" in pt_xml

        reloaded = WorkbookBridge()
        reloaded.open_file(out_xlsx)
        r_pts = reloaded.list_pivot_tables("Sheet1")
        assert len(r_pts) == 1
        assert r_pts[0]["report_layout"] == "outline"
        assert r_pts[0]["insert_blank_rows"] is True
        pane.close()
    finally:
        win.close()

    # COM wrapper coverage (RowAxisLayout, RepeatAllLabels, PivotField.LayoutBlankLine/PivotItems/PivotFilters/CalculatedItems, Range.ShowDetail)
    from hms_excel.automation import Application

    app_com = Application()
    ws = app_com.ActiveSheet
    for r, row in enumerate(
        [("Region", "City", "Sales"), ("East", "Boston", 100), ("East", "NYC", 200), ("West", "LA", 300)],
        start=1,
    ):
        for c, v in enumerate(row, start=1):
            ws.Cells(r, c).Value = v
    b = app_com.ActiveWorkbook._bridge
    b.create_pivot_table(
        dest_sheet="Sheet1",
        top_left="A6",
        source_range="A1:C4",
        fields=[{"name": "Region", "orientation": "row"}, {"name": "City", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
    )
    pt_com = ws.PivotTables(1)
    pt_com.RowAxisLayout(int(XlLayoutRowType.xlCompactRow))
    assert pt_com._meta()["report_layout"] == "compact"
    pt_com.RowAxisLayout(int(XlLayoutRowType.xlTabularRow))
    pt_com.RepeatAllLabels = int(XlPivotFieldRepeatLabels.xlDoNotRepeatLabels)
    assert pt_com.RepeatAllLabels == 1

    pf_reg = pt_com.PivotFields("Region")
    pf_reg.LayoutBlankLine = True
    assert pf_reg.LayoutBlankLine is True
    pf_reg.CalculatedItems().Add("DoubleEast", "=East * 2")
    assert pf_reg.CalculatedItems().Count == 1
    pf_reg.PivotItems("East").ShowDetail = False
    assert pf_reg.PivotItems("East").ShowDetail is False
    pf_reg.PivotItems("East").ShowDetail = True
    assert pf_reg.PivotItems("East").ShowDetail is True

    # Range.ShowDetail toggle on expand button cell
    btns = pt_com._meta()["expand_buttons"]
    r_btn = ws.Range(f"A{int(btns[0]['row']) + 1}")
    r_btn.ShowDetail = False
    assert r_btn.ShowDetail is False
    r_btn.ShowDetail = True

    pf_city = pt_com.PivotFields("City")
    pf_city.PivotFilters.Add(Type=int(XlPivotFilterType.xlCaptionEquals), Value1="Boston")
    assert pf_city.PivotFilters.Count == 1
    pf_city.PivotFilters.ClearAllFilters()
    assert pf_city.PivotFilters.Count == 0

    # Also verify live COM IDispatch round-trip through make_inproc_dispatch_app
    com_xlsx = tmp_path / "phase12d_com_dispatch.xlsx"
    b.save_file(com_xlsx)
    import pythoncom

    pythoncom.CoInitialize()
    try:
        dapp = make_inproc_dispatch_app()
        dwb = dapp.Workbooks.Open(str(com_xlsx))
        dws = dwb.ActiveSheet
        dpt = dws.PivotTables(1)
        assert dpt.RepeatAllLabels == 1
        assert dpt.PivotFields("Region").LayoutBlankLine is True
        assert dpt.PivotFields("Region").CalculatedItems().Count == 1
    finally:
        pythoncom.CoUninitialize()


def test_phase12d_two_way_pivotchart_slicer_timeline_and_dialog(
    qapp, qtbot, tmp_path: Path
) -> None:
    from hms_excel.automation import Application

    app_com = Application()
    b = app_com.ActiveWorkbook._bridge
    ws = app_com.ActiveSheet
    rows = [
        ("Region", "Date", "Sales"),
        ("East", "2026-01-10", "100"),
        ("West", "2026-02-10", "250"),
        ("North", "2026-03-10", "400"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            b.set_cell_input(r, c, val)

    pt = b.create_pivot_table(
        dest_sheet="Sheet1",
        top_left="A6",
        source_range="A1:C4",
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
    )
    pid = int(pt["id"])
    cid = int(pt["cache_id"])

    # Create PivotChart via ChartDialog + also verify COM CreatePivotChart / PivotLayout
    dlg = ChartDialog(
        b,
        pivot_source={"pivot_table_id": pid, "pivot_name": str(pt["name"]), "fmt_id": 0},
    )
    dlg.accept()
    assert dlg.result_chart is not None
    ch_id = int(dlg.result_chart["id"])
    snap0 = b.evaluate_chart_snapshot(ch_id)
    assert len(snap0["series"][0]["values"]) == 3
    assert set(snap0["series"][0]["categories"]) == {"East", "West", "North"}

    # COM Chart.PivotLayout -> PivotTable link works cleanly
    ch_com = ws.ChartObjects(1).Chart
    assert ch_com.PivotLayout is not None
    assert int(ch_com.PivotLayout.PivotTable._pivot_id) == pid

    # Mutate Slicer -> PivotTable updates AND PivotChart snapshot automatically reflects filter!
    sl = b.create_pivot_slicer(field_name="Region", cache_id=cid, sheet="Sheet1", target_pivot_ids=[pid])
    b.toggle_slicer_selection(int(sl["id"]), "East", multi_select=False)
    snap1 = b.evaluate_chart_snapshot(ch_id)
    assert snap1["series"][0]["categories"] == ["East"]
    assert snap1["series"][0]["values"] == [100.0]

    # Clear Slicer and filter via Timeline -> PivotChart updates cleanly again!
    b.clear_slicer_filter(int(sl["id"]))
    tl = b.create_pivot_timeline(
        field_name="Date",
        cache_id=cid,
        sheet="Sheet1",
        target_pivot_ids=[pid],
        granularity="months",
    )
    b.set_timeline_selection(int(tl["id"]), start_date="2026-02-01", end_date="2026-03-31")
    snap2 = b.evaluate_chart_snapshot(ch_id)
    assert set(snap2["series"][0]["categories"]) == {"West", "North"}
    assert sum(snap2["series"][0]["values"]) == pytest.approx(650.0)

    # Save & reload preserves <c:pivotSource>
    out_xlsx = tmp_path / "phase12d_pivotchart.xlsx"
    b.save_file(out_xlsx)
    with zipfile.ZipFile(out_xlsx) as zf:
        cxml = zf.read("xl/charts/chart1.xml").decode("utf-8")
        assert "<c:pivotSource>" in cxml or "pivotSource" in cxml
    b2 = WorkbookBridge()
    b2.open_file(out_xlsx)
    assert b2.list_charts("Sheet1")[0]["pivot_source"]["pivot_name"] == pt["name"]


def test_phase12d_dax_time_intel_table_funcs_and_diagram_view(qapp, qtbot) -> None:
    b = WorkbookBridge()
    b.add_data_model_table(
        "DimDate",
        ["Date", "Year", "Quarter", "Month"],
        [
            ["2025-01-15", 2025, 1, 1],
            ["2025-03-15", 2025, 1, 3],
            ["2025-07-15", 2025, 3, 7],
            ["2026-01-15", 2026, 1, 1],
            ["2026-02-15", 2026, 1, 2],
            ["2026-03-15", 2026, 1, 3],
            ["2026-04-15", 2026, 2, 4],
        ],
    )
    b.add_data_model_table(
        "DimProduct",
        ["ProdId", "Category", "UnitPrice"],
        [["P1", "Shoes", 100.0], ["P2", "Hats", 50.0], ["P3", "Coats", 120.0]],
    )
    b.add_data_model_table(
        "FactSales",
        ["OrderId", "ProdId", "OrderDate", "ShipDate", "Amount"],
        [
            ["1", "P1", "2025-01-15", "2025-02-15", 100.0],
            ["2", "P2", "2025-03-15", "2025-03-15", 200.0],
            ["3", "P1", "2025-07-15", "2025-07-15", 400.0],
            ["4", "P1", "2026-01-15", "2026-02-15", 300.0],
            ["5", "P2", "2026-02-15", "2026-03-15", 150.0],
            ["6", "P3", "2026-03-15", "2026-04-15", 250.0],
            ["7", "P1", "2026-04-15", "2026-04-15", 600.0],
        ],
    )
    b.add_model_relationship("FactSales", "OrderDate", "DimDate", "Date", active=True)
    b.add_model_relationship("FactSales", "ShipDate", "DimDate", "Date", active=False)
    b.add_model_relationship("FactSales", "ProdId", "DimProduct", "ProdId", active=True)

    b.set_dax_measure("Total Sales", "FactSales", "SUM(FactSales[Amount])")
    mar_2026 = {"DimDate[Year]": 2026, "DimDate[Month]": 3}
    apr_2026 = {"DimDate[Year]": 2026, "DimDate[Month]": 4}

    assert b.evaluate_dax("TOTALYTD([Total Sales], DimDate[Date])", default_table="FactSales", filters=mar_2026) == pytest.approx(700.0)
    assert b.evaluate_dax("TOTALQTD([Total Sales], DimDate[Date])", default_table="FactSales", filters=apr_2026) == pytest.approx(600.0)
    assert b.evaluate_dax("TOTALMTD([Total Sales], DimDate[Date])", default_table="FactSales", filters=mar_2026) == pytest.approx(250.0)
    assert b.evaluate_dax(
        "CALCULATE([Total Sales], SAMEPERIODLASTYEAR(DimDate[Date]))",
        default_table="FactSales",
        filters=mar_2026,
    ) == pytest.approx(200.0)
    assert b.evaluate_dax(
        "CALCULATE([Total Sales], DATEADD(DimDate[Date], -1, MONTH))",
        default_table="FactSales",
        filters=mar_2026,
    ) == pytest.approx(150.0)
    assert b.evaluate_dax(
        'CALCULATE([Total Sales], DATESBETWEEN(DimDate[Date], "2026-02-01", "2026-03-31"))',
        default_table="FactSales",
    ) == pytest.approx(400.0)
    # Inactive ShipDate relationship in March 2026 => Order #5 (150) + Wait: #5 ShipDate is 2026-03-15
    assert b.evaluate_dax(
        "CALCULATE([Total Sales], USERELATIONSHIP(FactSales[ShipDate], DimDate[Date]))",
        default_table="FactSales",
        filters=mar_2026,
    ) == pytest.approx(150.0)

    # Table functions + row context + info + FORMAT
    assert b.evaluate_dax(
        'SUMX(ADDCOLUMNS(SUMMARIZE(FactSales, DimProduct[Category]), "Rev", [Total Sales]), [Rev])',
        default_table="FactSales",
    ) == pytest.approx(2000.0)
    assert b.evaluate_dax(
        "SUMX(TOPN(2, FactSales, FactSales[Amount], DESC), FactSales[Amount])",
        default_table="FactSales",
    ) == pytest.approx(1000.0)  # 600 + 400
    b.add_dax_calculated_column(
        "FactSales",
        "RankAmt",
        "COUNTROWS(FILTER(FactSales, FactSales[Amount] > EARLIER(FactSales[Amount]))) + 1",
    )
    assert b.evaluate_dax(
        'SELECTEDVALUE(DimProduct[Category], "Multi")',
        default_table="DimProduct",
        filters={"DimProduct[ProdId]": "P1"},
    ) == "Shoes"
    assert b.evaluate_dax(
        "ISINSCOPE(DimDate[Month])",
        default_table="FactSales",
        filters=mar_2026,
        scope_columns=["DimDate[Month]"],
    ) is True
    assert b.evaluate_dax('FORMAT(1234.5, "$#,##0.00")', default_table="FactSales") == "$1,234.50"

    # DataModelDialog Interactive Diagram View
    dlg = DataModelDialog(b)
    try:
        # Switch to Diagram View tab
        tab_names = [dlg.tabs.tabText(i) for i in range(dlg.tabs.count())]
        assert "Diagram View" in tab_names
        dlg.tabs.setCurrentIndex(tab_names.index("Diagram View"))
        qapp.processEvents()

        assert {"DimDate", "DimProduct", "FactSales"} <= set(dlg._card_items.keys())
        assert len(dlg._connector_items) == 3

        # Move a card and verify connectors + saved position update
        fact_card = dlg._card_items["FactSales"]
        fact_card.setPos(480.0, 120.0)
        qapp.processEvents()
        assert dlg._card_positions["FactSales"] == pytest.approx((480.0, 120.0))

        # Toggle active/inactive on ShipDate connector & Delete Link then re-link visually via Diagram View
        ship_rel = next(
            r for r in b.get_data_model()["relationships"] if r["from_column"] == "ShipDate"
        )
        dlg._select_diagram_relationship(ship_rel)
        dlg.toggle_selected_diagram_relationship()
        ship_after = next(
            r for r in b.get_data_model()["relationships"] if r["from_column"] == "ShipDate"
        )
        order_after = next(
            r for r in b.get_data_model()["relationships"] if r["from_column"] == "OrderDate"
        )
        assert ship_after["active"] is True
        assert order_after["active"] is False

        dlg._select_diagram_relationship(ship_after)
        dlg.delete_selected_diagram_relationship()
        assert len(b.get_data_model()["relationships"]) == 2

        # Select FactSales[ShipDate] and DimDate[Date] on cards and link via button
        dlg._toggle_diagram_field("FactSales", "ShipDate")
        dlg._toggle_diagram_field("DimDate", "Date")
        dlg.link_diagram_columns()
        assert len(b.get_data_model()["relationships"]) == 3
    finally:
        dlg.close()


def test_phase12d_power_query_conditional_wizards_steps_and_async_refresh(
    qapp, qtbot, tmp_path: Path
) -> None:
    # 1. ConditionalColumn + M Script round-trip
    csv_left = tmp_path / "orders.csv"
    csv_left.write_text("Id,Region,Amount\n1,East,50\n2,West,250\n3,North,120\n", encoding="utf-8")
    csv_right = tmp_path / "regions.csv"
    csv_right.write_text("Region,Manager\nEast,Alice\nWest,Bob\n", encoding="utf-8")
    csv_more = tmp_path / "more_orders.csv"
    csv_more.write_text("Id,Region,Amount\n4,South,90\n", encoding="utf-8")

    b = WorkbookBridge()
    q_regions = PowerQueryDefinition(
        name="Regions",
        source_kind="csv",
        source_params={"path": str(csv_right)},
        steps=[],
        target_sheet="RegionsOut",
    )
    q_more = PowerQueryDefinition(
        name="MoreOrders",
        source_kind="csv",
        source_params={"path": str(csv_more)},
        steps=[],
        target_sheet="MoreOut",
    )
    cond_step = QueryStep(
        op="ConditionalColumn",
        params={
            "name": "Tier",
            "clauses": [
                {"column": "Amount", "op": "ge", "value": 200, "output": "VIP"},
                {"column": "Amount", "op": "ge", "value": 100, "output": "Mid"},
            ],
            "else_value": "Std",
        },
    )
    q_orders = PowerQueryDefinition(
        name="Orders",
        source_kind="csv",
        source_params={"path": str(csv_left)},
        steps=[cond_step],
        target_sheet="OrdersOut",
    )
    m_txt = render_m_script(q_orders)
    assert "Table.ConditionalColumn(" in m_txt
    reparsed = parse_m_script("Orders", m_txt)
    eval_tbl = evaluate_query(reparsed, bridge=b)
    assert eval_tbl.columns == ["Id", "Region", "Amount", "Tier"]
    assert [r[3] for r in eval_tbl.rows] == ["Std", "VIP", "Mid"]

    save_queries_to_workbook(b, [q_regions, q_more])

    # 2. Visual Wizards & Interactive Applied Steps (add / reorder / edit / delete) in PowerQueryDialog
    cw = CustomColumnWizardDialog(["Id", "Region", "Amount"])
    cw.name_edit.setText("DoubleAmt")
    cw.formula_edit.setText("[Amount] * 2")
    s_custom = cw.to_step()
    assert s_custom.op == "AddCalculatedColumn"
    cw.close()

    ccw = ConditionalColumnWizardDialog(["Id", "Region", "Amount"])
    ccw.name_edit.setText("Bucket")
    ccw.clauses_table.cellWidget(0, 0).setCurrentText("Amount")
    ccw.clauses_table.cellWidget(0, 1).setCurrentIndex(ccw.clauses_table.cellWidget(0, 1).findData("ge"))
    ccw.clauses_table.cellWidget(0, 2).setText("150")
    ccw.clauses_table.cellWidget(0, 3).setText("High")
    ccw.else_edit.setText("Low")
    s_cond = ccw.to_step()
    ccw.close()

    mw = MergeQueriesWizardDialog(["Id", "Region", "Amount"], {"Regions": ["Region", "Manager"]})
    mw.left_key_combo.setCurrentText("Region")
    mw.right_query_combo.setCurrentText("Regions")
    mw.right_key_combo.setCurrentText("Region")
    s_merge = mw.to_step()
    mw.close()

    aw = AppendQueriesWizardDialog(["MoreOrders"])
    aw.queries_list.item(0).setCheckState(Qt.CheckState.Checked)
    s_append = aw.to_step()
    aw.close()

    pq_dlg = PowerQueryDialog(b, initial_kind="csv", query=q_orders)
    try:
        pq_dlg._steps = [s_custom, s_cond, s_merge]
        pq_dlg._sync_m_view(select_step_row=1)
        assert pq_dlg.steps_list.count() == 3

        # Reorder steps: move step 1 up -> index 0
        assert pq_dlg.move_step_up() is True
        assert pq_dlg._steps[0].op == "ConditionalColumn"
        assert pq_dlg.move_step_down() is True
        assert pq_dlg._steps[1].op == "ConditionalColumn"

        # Delete last step
        pq_dlg.steps_list.setCurrentRow(2)
        assert pq_dlg.delete_selected_step() is True
        assert len(pq_dlg._steps) == 2

        # Add append step
        pq_dlg._steps.append(s_append)
        pq_dlg._sync_m_view()

        # Run non-blocking Async Preview (QThread)
        finished_flag = {"done": False}
        pq_dlg.async_preview_done.connect(lambda: finished_flag.__setitem__("done", True))
        pq_dlg.refresh_preview_async()
        deadline = time.monotonic() + 10.0
        while not finished_flag["done"] and time.monotonic() < deadline:
            qapp.processEvents()
            time.sleep(0.01)
        assert finished_flag["done"] is True
        assert pq_dlg.last_preview is not None
        assert len(pq_dlg.last_preview.rows) == 4  # 3 Orders + 1 MoreOrders
        pq_dlg.accept()
    finally:
        pq_dlg.close()

    # 3. QueriesConnectionsDialog async Refresh All + cancellation safety (QThread cleanup)
    qc_dlg = QueriesConnectionsDialog(b)
    try:
        done_flag = {"done": False}
        qc_dlg.async_refresh_done.connect(lambda: done_flag.__setitem__("done", True))
        qc_dlg.refresh_all_async()
        deadline = time.monotonic() + 10.0
        while not done_flag["done"] and time.monotonic() < deadline:
            qapp.processEvents()
            time.sleep(0.01)
        assert done_flag["done"] is True
        assert b.get_cell_value(1, 0, sheet="OrdersOut") is not None

        # Pre-set cancellation check leaves workbook state consistent & thread exits cleanly
        done_cancel = {"done": False}
        qc_dlg.async_refresh_done.connect(lambda: done_cancel.__setitem__("done", True))
        qc_dlg.refresh_all_async()
        qc_dlg.cancel_refresh()
        deadline2 = time.monotonic() + 10.0
        while not done_cancel["done"] and time.monotonic() < deadline2:
            qapp.processEvents()
            time.sleep(0.01)
        assert done_cancel["done"] is True
    finally:
        qc_dlg.close()

    # Verify direct cancel_event raises QueryCancelledError
    from hms_excel.data_tools.power_query import QueryCancelledError

    ev = threading.Event()
    ev.set()
    with pytest.raises(QueryCancelledError):
        apply_step(TabularData(columns=["A"], rows=[[1]]), cond_step, cancel_event=ev)


def test_phase12d_review_fixes_chart_dialog_pivot_builder_rtl_com_and_slow_network_cancel(
    qapp, tmp_path: Path
) -> None:
    from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
    import pythoncom
    from hms_excel.automation import make_inproc_dispatch_app
    from hms_excel.automation.com_server import ComDispatchWrapper
    from hms_excel.data_tools.power_query import QueryCancelledError, from_web

    # 1. ChartDialog edit preserves pivot_source + PivotBuilderPane edit preserves per-field metadata
    win = ExcelMainWindow()
    try:
        b = win.bridge
        _seed_sales_sheet(b)
        pt = b.create_pivot_table(
            dest_sheet="Sheet1",
            top_left="F1",
            source_range="A1:D6",
            fields=[
                {
                    "name": "Region",
                    "orientation": "row",
                    "show_subtotals": False,
                    "sort_order": "descending",
                    "collapsed_items": ["East"],
                    "repeat_labels": False,
                },
                {"name": "City", "orientation": "row"},
            ],
            data_fields=[{"field_name": "Sales", "function": "sum", "caption": "SumSales"}],
            report_layout="outline",
        )
        pid = int(pt["id"])

        # ChartDialog edit must load and preserve pivot_source
        ch = b.create_chart(
            sheet="Sheet1",
            chart_type="column_clustered",
            pivot_source={"pivot_table_id": pid, "pivot_name": str(pt["name"]), "fmt_id": 0},
        )
        cid = int(ch["id"])
        cdlg = ChartDialog(b, chart_id=cid)
        try:
            assert cdlg._pivot_source is not None
            cur_pdata = cdlg.pivot_source_combo.currentData()
            assert isinstance(cur_pdata, dict)
            assert int(cur_pdata["pivot_table_id"]) == pid
            cdlg.title_edit.setText("Updated PivotChart")
            cdlg.accept()
        finally:
            cdlg.close()
        saved_ch = next(c for c in b.list_charts("Sheet1") if int(c["id"]) == cid)
        assert saved_ch.get("pivot_source") is not None
        assert int(saved_ch["pivot_source"]["pivot_table_id"]) == pid

        # PivotBuilderPane edit must preserve show_subtotals / sort_order / collapsed_items / repeat_labels
        pane = PivotBuilderPane(b, pivot_id=pid)
        try:
            pane.chk_blank_rows.setChecked(True)
            res_pt = pane.apply_pivot()
            assert res_pt is not None
            reg_after = next(f for f in res_pt["fields"] if f["name"] == "Region")
            assert reg_after["show_subtotals"] is False
            assert reg_after["sort_order"] == "descending"
            assert "East" in (reg_after.get("collapsed_items") or [])
            assert reg_after["repeat_labels"] is False
        finally:
            pane.close()

        # Drill-down empty match preserves exact record_count == 0 (no used_range off-by-one)
        pt2 = b.create_pivot_table(
            dest_sheet="Sheet1",
            top_left="K1",
            source_range="A1:D6",
            fields=[
                {"name": "Region", "orientation": "row", "collapsed_items": []},
                {"name": "City", "orientation": "column"},
            ],
            data_fields=[{"field_name": "Sales", "function": "sum"}],
        )
        pid2 = int(pt2["id"])
        pt2_meta = b.get_pivot_table(pid2)
        fp2 = pt2_meta["occupied_bounds"]
        # Find an empty data intersection cell (e.g. East/Seattle or West/Boston has 0 records)
        empty_dd_coord = None
        for r in range(fp2[0] + 2, fp2[2]):
            for c in range(fp2[1] + 1, fp2[3]):
                if b.get_cell_value(r, c, sheet="Sheet1") is None:
                    empty_dd_coord = (r, c)
                    break
            if empty_dd_coord is not None:
                break
        if empty_dd_coord is not None:
            dd0 = b.drill_down_pivot_cell(pid2, empty_dd_coord)
            assert dd0["record_count"] == 0
            b.set_active_sheet("Sheet1")

        # GridCanvas M1: expand/collapse hit-test wins over move_border and adapts in RTL
        canvas = win.grid_canvas
        win.resize(1200, 760)
        win.show()
        qapp.processEvents()
        # Reset West expanded on Region so West button sits at top edge of selected cell
        btns = canvas._pivot_expand_button_map()
        assert btns
        btn_coord = next(iter(btns.keys()))
        b.set_selection(btn_coord, [(btn_coord[0], btn_coord[1], btn_coord[0], btn_coord[1])])
        qapp.processEvents()
        rect_ltr = canvas._cell_rect(btn_coord[0], btn_coord[1])
        assert rect_ltr is not None
        hit_ltr = canvas._hit_test(rect_ltr.topLeft() + QPoint(5, 3))
        assert hit_ltr == ("pivot_expand", btn_coord[0], btn_coord[1])

        b.set_right_to_left(True)
        qapp.processEvents()
        rect_rtl = canvas._cell_rect(btn_coord[0], btn_coord[1])
        assert rect_rtl is not None
        hit_rtl = canvas._hit_test(QPoint(int(rect_rtl.right() - 5), int(rect_rtl.center().y())))
        assert hit_rtl == ("pivot_expand", btn_coord[0], btn_coord[1])
        b.set_right_to_left(False)

        # COM I8 fixes: property get dispatch, missing PivotItem raises KeyError, CalculatedItems upserts, LayoutBlankLine raises on unplaced field
        from hms_excel.automation import Application

        app_i8 = Application(b)
        pt_i8 = app_i8.ActiveSheet.PivotTables(1)
        pf_reg = pt_i8.PivotFields("Region")
        pf_sales = pt_i8.PivotFields("Sales")
        with pytest.raises(KeyError):
            pf_sales.LayoutBlankLine = True
        with pytest.raises(KeyError):
            pf_reg.PivotItems("NoSuchRegion")
        pf_reg.CalculatedItems().Add("Combo", "=East + West")
        pf_reg.CalculatedItems().Add("Combo", "=East * 2")
        assert pf_reg.CalculatedItems().Count == 1
        assert pf_reg.CalculatedItems("Combo")["formula"] == "=East * 2"

        import win32com.client

        wrapped_pf = ComDispatchWrapper(pf_reg, owner_app=app_i8)
        assert win32com.client.Dispatch(
            wrapped_pf._dynamic_("PivotItems", 0, pythoncom.DISPATCH_PROPERTYGET, ())
        ).Count >= 1
        assert win32com.client.Dispatch(
            wrapped_pf._dynamic_("CalculatedItems", 0, pythoncom.DISPATCH_PROPERTYGET, ())
        ).Count == 1

        # Also test live IDispatch 0-arg property get WITHOUT parens AND WITH parens
        com_i8_path = tmp_path / "com_i8.xlsx"
        b.save_file(com_i8_path)
        pythoncom.CoInitialize()
        try:
            dapp = make_inproc_dispatch_app()
            dwb = dapp.Workbooks.Open(str(com_i8_path))
            dpf = dwb.ActiveSheet.PivotTables(1).PivotFields("Region")
            assert dpf.PivotItems.Count >= 1
            assert dpf.PivotItems().Count >= 1
            assert dpf.CalculatedItems.Count == 1
            assert dpf.CalculatedItems().Count == 1
        finally:
            pythoncom.CoUninitialize()
    finally:
        win.close()

    # 2. C3: Slow streaming local HTTP server + QThread cancellation with zero RuntimeWarning / crash
    class _SlowHandler(BaseHTTPRequestHandler):
        def do_GET(self):  # noqa: N802
            self.send_response(200)
            self.send_header("Content-Type", "text/csv")
            self.end_headers()
            self.wfile.write(b"ColA,ColB\n")
            self.wfile.flush()
            for idx in range(40):
                try:
                    self.wfile.write(f"{idx},val\n".encode("utf-8"))
                    self.wfile.flush()
                    time.sleep(0.05)
                except OSError:
                    break

        def log_message(self, format, *args):  # noqa: A002, ANN001
            return

    srv = ThreadingHTTPServer(("127.0.0.1", 0), _SlowHandler)
    srv_thread = threading.Thread(target=srv.serve_forever, daemon=True)
    srv_thread.start()
    try:
        port = srv.server_address[1]
        ev = threading.Event()
        threading.Timer(0.12, ev.set).start()
        with pytest.raises(QueryCancelledError):
            from_web(
                f"http://127.0.0.1:{port}/slow.csv",
                fmt="csv",
                allow_private_network=True,
                cancel_event=ev,
                timeout=5.0,
            )

        # Now start async preview against the slow URL and cancel/close cleanly
        wb_b = WorkbookBridge()
        slow_q = PowerQueryDefinition(
            name="SlowWeb",
            source_kind="web",
            source_params={"url": f"http://127.0.0.1:{port}/slow.csv", "fmt": "csv", "allow_private_network": True},
            steps=[],
            target_sheet="SlowOut",
        )
        pq_dlg = PowerQueryDialog(wb_b, query=slow_q)
        try:
            pq_dlg.refresh_preview_async()
            time.sleep(0.1)
            pq_dlg.cancel_async_refresh()
        finally:
            pq_dlg.close()
        qapp.processEvents()
        deadline = time.monotonic() + 5.0
        while pq_dlg._retired_workers and time.monotonic() < deadline:
            qapp.processEvents()
            time.sleep(0.02)
        assert not pq_dlg._retired_workers
    finally:
        srv.shutdown()
        srv.server_close()
