from __future__ import annotations

import zipfile

import pytest

from hms_excel.bridge import WorkbookBridge


def _seed_sales(bridge: WorkbookBridge) -> None:
    rows = [
        ("Region", "Category", "Sales", "Cost"),
        ("East", "Widgets", "100", "40"),
        ("East", "Gadgets", "300", "120"),
        ("West", "Widgets", "200", "80"),
        ("West", "Gadgets", "400", "160"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            bridge.set_cell_input(r, c, val, sheet="Sheet1")


def test_python_bridge_pivot_slicers_getpivotdata_undo_and_ooxml(tmp_path):
    bridge = WorkbookBridge()
    _seed_sales(bridge)
    bridge.add_sheet("Report", switch=True)

    pivot_events: list[str] = []
    cell_events: list[str] = []
    bridge.pivots_changed.connect(pivot_events.append)
    bridge.cells_changed.connect(cell_events.append)

    pt = bridge.create_pivot_table(
        source_sheet="Sheet1",
        source_range=(0, 0, 4, 3),
        dest_sheet="Report",
        top_left=(0, 0),
        name="SalesPivot",
        fields=[
            {"name": "Region", "orientation": "row"},
            {"name": "Category", "orientation": "column"},
        ],
        calculated_fields=[{"name": "Profit", "formula": "=Sales - Cost"}],
        data_fields=[
            {"field_name": "Sales", "function": "sum", "caption": "Sum of Sales"},
            {
                "field_name": "Sales",
                "function": "sum",
                "caption": "Pct Total",
                "calculation": "percent_of_total",
            },
            {"field_name": "Profit", "function": "sum", "caption": "Sum of Profit"},
        ],
    )
    pid = pt["id"]
    cid = pt["cache_id"]
    assert "Report" in pivot_events
    assert "Report" in cell_events

    bridge.set_cell_input(12, 0, '=GETPIVOTDATA("Sum of Sales", A1, "Region", "East")')
    bridge.set_cell_input(
        12, 1, '=GETPIVOTDATA("Pct Total", A1, "Region", "East", "Category", "Gadgets")'
    )
    bridge.set_cell_input(12, 2, '=GETPIVOTDATA("Sum of Profit", A1)')
    bridge.set_cell_input(12, 3, '=GETPIVOTDATA("MissingField", A1)')
    assert bridge.get_cell_value(12, 0) == pytest.approx(400.0)
    assert bridge.get_cell_value(12, 1) == pytest.approx(0.3)
    assert bridge.get_cell_value(12, 2) == pytest.approx(600.0)
    assert bridge.get_cell_value(12, 3) == "#REF!"

    # Secondary PivotTable on Sheet2 sharing the same PivotCache (cascading Slicer!)
    bridge.add_sheet("Dash2", switch=False)
    pt2 = bridge.create_pivot_table(
        cache_id=cid,
        dest_sheet="Dash2",
        top_left="A1",
        name="CategoryPivot",
        fields=[{"name": "Category", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "Cat Sales"}],
    )
    bridge.set_cell_input(10, 0, '=GETPIVOTDATA("Cat Sales", A1, "Category", "Widgets")', sheet="Dash2")
    assert bridge.get_cell_value(10, 0, sheet="Dash2") == pytest.approx(300.0)

    # Slicer multi-select & cascading across Report + Dash2
    slicer = bridge.create_pivot_slicer(
        pivot_id=pid,
        field_name="Region",
        name="RegionSlicer",
        caption="Region",
        sheet="Report",
    )
    sid = slicer["id"]
    pivot_events.clear()
    cell_events.clear()
    bridge.toggle_slicer_selection(sid, "East", multi_select=False)
    assert "Report" in pivot_events
    assert "Dash2" in pivot_events
    assert "Report" in cell_events
    assert "Dash2" in cell_events
    assert bridge.get_cell_value(12, 2, sheet="Report") == pytest.approx(240.0)
    assert bridge.get_cell_value(10, 0, sheet="Dash2") == pytest.approx(100.0)

    # Undo/Redo slicer toggle
    assert bridge.undo()
    assert bridge.get_cell_value(12, 2, sheet="Report") == pytest.approx(600.0)
    assert bridge.get_cell_value(10, 0, sheet="Dash2") == pytest.approx(300.0)
    assert bridge.redo()
    assert bridge.get_cell_value(12, 2, sheet="Report") == pytest.approx(240.0)

    bridge.clear_slicer_filter(sid)
    assert bridge.get_cell_value(12, 2, sheet="Report") == pytest.approx(600.0)

    # Source edit + refresh_pivot_cache propagates across both pivots & GETPIVOTDATA
    bridge.set_cell_input(1, 2, "500", sheet="Sheet1")
    bridge.refresh_pivot_cache(cid)
    assert bridge.get_cell_value(12, 0, sheet="Report") == pytest.approx(800.0)
    assert bridge.get_cell_value(10, 0, sheet="Dash2") == pytest.approx(700.0)

    # Update pivot location & overlap error
    moved = bridge.update_pivot_table(pt2["id"], top_left=(3, 2))
    assert moved["top_left"] == (3, 2)
    assert bridge.get_cell_value(0, 0, sheet="Dash2") is None
    with pytest.raises(ValueError):
        bridge.create_pivot_table(
            cache_id=cid,
            dest_sheet="Report",
            top_left=(1, 1),
            fields=[{"name": "Region", "orientation": "row"}],
            data_fields=[{"field_name": "Sales", "function": "sum"}],
        )

    # Save & Reload OOXML + _reset_view_and_emit signal checks
    out = tmp_path / "pivot_rt.xlsx"
    bridge.save_xlsx(out)
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
        assert "xl/pivotCache/pivotCacheDefinition1.xml" in names
        assert "xl/pivotCache/pivotCacheRecords1.xml" in names
        assert "xl/pivotTables/pivotTable1.xml" in names
        assert "xl/pivotTables/pivotTable2.xml" in names
        assert "xl/slicerCaches/slicerCache1.xml" in names
        assert "xl/slicers/slicer1.xml" in names

    bridge2 = WorkbookBridge()
    p2_events: list[str] = []
    bridge2.pivots_changed.connect(p2_events.append)
    bridge2.load_xlsx(out)
    assert "Report" in p2_events
    assert "Dash2" in p2_events
    assert len(bridge2.list_pivot_tables(all_sheets=True)) == 2
    assert len(bridge2.list_pivot_slicers(all_sheets=True)) == 1
    assert bridge2.get_cell_value(12, 0, sheet="Report") == pytest.approx(800.0)

    # Delete slicer & pivots -> clean OOXML without stale parts
    bridge2.delete_pivot_slicer(bridge2.list_pivot_slicers(all_sheets=True)[0]["id"])
    for p_info in list(bridge2.list_pivot_tables(all_sheets=True)):
        bridge2.delete_pivot_table(p_info["id"])
    assert bridge2.get_cell_value(12, 0, sheet="Report") == "#REF!"
    clean_out = tmp_path / "pivot_deleted.xlsx"
    bridge2.save_xlsx(clean_out)
    with zipfile.ZipFile(clean_out) as zf:
        clean_names = zf.namelist()
        assert not any("pivotTable" in n for n in clean_names)
        assert not any("pivotCache" in n for n in clean_names)
        assert not any("slicer" in n for n in clean_names)


def test_python_bridge_pivot_from_table_and_grouping(tmp_path):
    bridge = WorkbookBridge()
    rows = [
        ("Dept", "HireDate", "Salary"),
        ("Eng", "=DATE(2025,1,10)", "100"),
        ("Eng", "=DATE(2025,2,14)", "150"),
        ("Ops", "=DATE(2025,4,3)", "80"),
        ("Ops", "=DATE(2025,11,20)", "120"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            bridge.set_cell_input(r, c, val, sheet="Sheet1")
    bridge.create_table(0, 0, 4, 2, name="StaffTbl", sheet="Sheet1")
    bridge.add_sheet("Summary", switch=True)

    pt = bridge.create_pivot_table(
        source_table="StaffTbl",
        dest_sheet="Summary",
        top_left="A1",
        fields=[
            {
                "name": "HireDate",
                "orientation": "row",
                "grouping": {"kind": "date", "levels": ["year", "quarter"]},
            },
            {
                "name": "Salary",
                "orientation": "column",
                "grouping": {"kind": "numeric", "start": 50.0, "end": 150.0, "by": 50.0},
            },
        ],
        data_fields=[{"field_name": "Salary", "function": "count", "caption": "Headcount"}],
    )
    assert len(bridge.list_pivot_caches()) == 1
    assert pt["fields"][0]["grouping"]["levels"] == ["year", "quarter"]

    bridge.set_cell_input(
        10,
        0,
        '=GETPIVOTDATA("Headcount", A1, "HireDate:Year", 2025, "HireDate:Quarter", "Qtr1")',
    )
    bridge.set_cell_input(10, 1, '=GETPIVOTDATA("Headcount", A1, "HireDate:Year", 2025)')
    assert bridge.get_cell_value(10, 0) == pytest.approx(2.0)
    assert bridge.get_cell_value(10, 1) == pytest.approx(4.0)

    out = tmp_path / "table_pivot.xlsx"
    bridge.save_xlsx(out)
    b2 = WorkbookBridge()
    b2.load_xlsx(out)
    assert len(b2.list_pivot_tables(all_sheets=True)) == 1
    assert b2.get_cell_value(10, 0, sheet="Summary") == pytest.approx(2.0)
    assert b2.get_cell_value(10, 1, sheet="Summary") == pytest.approx(4.0)


def test_python_bridge_create_pivot_a1_source_range_defaults_active_sheet(tmp_path):
    bridge = WorkbookBridge()
    bridge.rename_sheet("Sheet1", "Data")
    rows = [
        ("Region", "Cat", "Sales"),
        ("East", "A", "10"),
        ("West", "B", "25"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            bridge.set_cell_input(r, c, val, sheet="Data")
    bridge.add_sheet("Out", switch=False)
    assert bridge.active_sheet() == "Data"

    # A1 string source_range without sheet prefix must default to self._active_sheet ("Data")
    pt = bridge.create_pivot_table(
        source_range="A1:C3",
        dest_sheet="Out",
        top_left="A1",
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "TotalSales"}],
    )
    assert pt["sheet"] == "Out"
    assert bridge.get_cell_value(3, 1, sheet="Out") == pytest.approx(35.0)

    # Also test qualified "Data!A1:C3" when another sheet ("Out") is active
    bridge.set_active_sheet("Out")
    pt2 = bridge.create_pivot_table(
        source_range="Data!A1:C3",
        dest_sheet="Out",
        top_left="E1",
        fields=[{"name": "Cat", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "CatSales"}],
    )
    assert pt2["sheet"] == "Out"
    assert bridge.get_cell_value(3, 5, sheet="Out") == pytest.approx(35.0)
    out = tmp_path / "a1_src_pivot.xlsx"
    bridge.save_xlsx(out)
    assert out.exists()


def test_python_bridge_sparklines_crud_eval_signals_undo_and_ooxml(tmp_path):
    bridge = WorkbookBridge()
    spark_events: list[str] = []
    bridge.sparklines_changed.connect(spark_events.append)

    for r, row in enumerate([("10", "20", "-5", "30"), ("5", "", "15", "10")]):
        for c, v in enumerate(row):
            if v:
                bridge.set_cell_input(r, c, v)

    grp = bridge.create_sparkline_group(
        "A1:D2",
        "E1:E2",
        spark_type="line",
        min_axis_type="group",
        max_axis_type="group",
        display_blanks_as="zero",
        show_high=True,
        show_low=True,
        show_negative=True,
        show_markers=True,
        colors={"series_rgb": 0x1F4E79, "high_rgb": 0x00B050, "negative_rgb": 0xC00000},
    )
    gid = grp["id"]
    assert "Sheet1" in spark_events
    assert grp["spark_type"] == "line"
    assert len(grp["items"]) == 2

    vis = bridge.evaluate_sparkline_viewport(0, 0, 5, 5)
    assert (0, 4) in vis and (1, 4) in vis
    assert vis[(0, 4)]["y_min"] == pytest.approx(-5.0)
    assert vis[(0, 4)]["y_max"] == pytest.approx(30.0)
    assert vis[(0, 4)]["points"][3]["is_high"] is True

    # Edit source cell -> emits sparklines_changed & updates viewport
    spark_events.clear()
    bridge.set_cell_input(0, 3, "50")
    assert "Sheet1" in spark_events
    vis2 = bridge.evaluate_sparkline_viewport(0, 0, 5, 5)
    assert vis2[(0, 4)]["y_max"] == pytest.approx(50.0)

    # Hide column -> display_hidden=False excludes hidden col & emits sparklines_changed
    spark_events.clear()
    bridge.set_col_hidden(1, True)
    assert "Sheet1" in spark_events
    vis3 = bridge.evaluate_sparkline_viewport(0, 0, 5, 5)
    assert len(vis3[(0, 4)]["points"]) == 3

    # Update sparkline group
    updated = bridge.update_sparkline_group(
        gid,
        spark_type="column",
        display_hidden=True,
        max_axis_type="custom",
        manual_max=100.0,
    )
    assert updated["spark_type"] == "column"
    vis4 = bridge.evaluate_sparkline_viewport(0, 0, 5, 5)
    assert len(vis4[(0, 4)]["points"]) == 4
    assert vis4[(0, 4)]["y_max"] == pytest.approx(100.0)

    # Undo/Redo update
    assert bridge.undo()
    assert bridge.list_sparkline_groups()[0]["spark_type"] == "line"
    assert bridge.redo()
    assert bridge.list_sparkline_groups()[0]["spark_type"] == "column"

    # Coexistence with CF DataBar in OOXML <extLst>
    bridge.add_cf_rule(
        "A1:D2",
        {"kind": "data_bar", "color_rgb": 0x638EC6, "gradient": False},
    )
    out = tmp_path / "spark_cf.xlsx"
    bridge.save_xlsx(out)

    b2 = WorkbookBridge()
    s2_events: list[str] = []
    b2.sparklines_changed.connect(s2_events.append)
    b2.load_xlsx(out)
    assert "Sheet1" in s2_events
    assert len(b2.list_sparkline_groups()) == 1
    assert len(b2.list_cf_rules()) == 1

    # Delete sparkline group
    b2.delete_sparkline_group(group_id=b2.list_sparkline_groups()[0]["id"])
    assert b2.list_sparkline_groups() == []
    assert b2.undo()
    assert len(b2.list_sparkline_groups()) == 1


def test_python_bridge_delete_sheet_with_cross_sheet_slicer_signals_and_undo_redo():
    bridge = WorkbookBridge()
    _seed_sales(bridge)
    bridge.add_sheet("PivotSheet", switch=False)
    bridge.add_sheet("SlicerSheet", switch=True)

    pt = bridge.create_pivot_table(
        source_sheet="Sheet1",
        source_range="A1:D5",
        dest_sheet="PivotSheet",
        top_left="A1",
        name="RegionSales",
        fields=[{"name": "Region", "orientation": "row"}],
        data_fields=[{"field_name": "Sales", "function": "sum", "caption": "Sum of Sales"}],
    )
    bridge.set_cell_input(9, 0, '=GETPIVOTDATA("Sum of Sales", A1)', sheet="PivotSheet")
    assert bridge.get_cell_value(9, 0, sheet="PivotSheet") == pytest.approx(1000.0)

    sl = bridge.create_pivot_slicer(
        field_name="Region",
        sheet="SlicerSheet",
        cache_id=int(pt["cache_id"]),
        target_pivot_ids=[int(pt["id"])],
    )
    bridge.toggle_slicer_selection(int(sl["id"]), "East", multi_select=False)
    assert bridge.get_cell_value(9, 0, sheet="PivotSheet") == pytest.approx(400.0)

    pivot_events: list[str] = []
    cell_events: list[str] = []
    bridge.pivots_changed.connect(pivot_events.append)
    bridge.cells_changed.connect(cell_events.append)

    # Deleting SlicerSheet (while SlicerSheet is active) must unfilter PivotSheet's PivotTable & emit signals!
    bridge.delete_sheet("SlicerSheet")
    assert "SlicerSheet" not in bridge.sheet_names()
    assert "PivotSheet" in pivot_events
    assert "SlicerSheet" in pivot_events
    assert "PivotSheet" in cell_events
    assert bridge.get_cell_value(9, 0, sheet="PivotSheet") == pytest.approx(1000.0)

    pivot_events.clear()
    cell_events.clear()
    assert bridge.undo() is True
    assert "SlicerSheet" in bridge.sheet_names()
    assert "PivotSheet" in pivot_events
    assert "PivotSheet" in cell_events
    assert bridge.get_cell_value(9, 0, sheet="PivotSheet") == pytest.approx(400.0)

    pivot_events.clear()
    cell_events.clear()
    assert bridge.redo() is True
    assert "SlicerSheet" not in bridge.sheet_names()
    assert "PivotSheet" in pivot_events
    assert "PivotSheet" in cell_events
    assert bridge.get_cell_value(9, 0, sheet="PivotSheet") == pytest.approx(1000.0)



def test_group_buttons_do_not_cover_the_names():
    from PySide6.QtWidgets import QApplication

    from hms_excel.ui.grid_canvas import GridCanvas

    app = QApplication.instance() or QApplication([])
    bridge = WorkbookBridge()
    rows = [("Area", "Item", "Count"), ("Nam", "Pen", "1"), ("Nam", "Ink", "2"), ("Trung", "Pen", "3")]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            bridge.set_cell_input(r, c, val, sheet="Sheet1")
    bridge.add_sheet("P", switch=True)
    bridge.create_pivot_table(
        source_sheet="Sheet1",
        source_range=(0, 0, 3, 2),
        dest_sheet="P",
        top_left=(0, 0),
        fields=[{"name": "Area", "orientation": "row"}, {"name": "Item", "orientation": "row"}],
        data_fields=[{"field_name": "Count", "function": "sum"}],
        report_layout="compact",
    )
    pt = bridge.list_pivot_tables()[0]
    grand = pt["location_bounds"][2]
    # The names of groups and of their items, not the heading or the grand total.
    assert pt["beside_buttons"] == [(1, grand - 1)]
    canvas = GridCanvas(bridge)
    try:
        assert canvas._pivot_button_room()[0][0] == (1, grand - 1)
        with_buttons = canvas.autofit_col(0)
        canvas._pivot_button_room = lambda: {}
        assert with_buttons > 0 and with_buttons >= canvas.autofit_col(0)
    finally:
        canvas.deleteLater()
        app.processEvents()
