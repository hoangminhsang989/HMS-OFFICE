import zipfile
import io

from hms_excel.bridge import WorkbookBridge
from hms_excel_core import PyWorkbook


def _seed_sales(bridge: WorkbookBridge) -> None:
    bridge.set_range_inputs(
        [
            (0, 0, "Item"),
            (0, 1, "Qty"),
            (0, 2, "Price"),
            (0, 3, "Amount"),
            (1, 0, "Apple"),
            (1, 1, "3"),
            (1, 2, "2.5"),
            (2, 0, "Banana"),
            (2, 1, "4"),
            (2, 2, "1.5"),
        ]
    )


def test_bridge_tables_structured_refs_totals_and_undo():
    bridge = WorkbookBridge()
    events: list[str] = []
    bridge.tables_changed.connect(events.append)

    _seed_sales(bridge)
    t = bridge.create_table(0, 0, 2, 3, name="Sales")
    assert t["name"] == "Sales"
    assert t["style_name"] == "TableStyleMedium2"
    assert t["range"] == (0, 0, 2, 3)
    assert [c["name"] for c in t["columns"]] == ["Item", "Qty", "Price", "Amount"]
    assert events[-1] == "Sheet1"

    # Calculated column
    bridge.set_cell_input(1, 3, "=[@Qty]*[@Price]")
    assert bridge.get_cell_value(1, 3) == 7.5
    assert bridge.get_cell_value(2, 3) == 6.0

    # Totals row + Sum + Average
    bridge.update_table("Sales", show_totals=True)
    bridge.set_table_column_total("Sales", "Amount", "sum")
    bridge.set_table_column_total("Sales", 1, 2)  # xlTotalsCalculationAverage = 2
    assert bridge.get_cell_value(3, 0) == "Total"
    assert bridge.get_cell_value(3, 1) == 3.5
    assert bridge.get_cell_value(3, 3) == 13.5

    # Undo/redo total change
    assert bridge.undo()
    assert bridge.get_cell_value(3, 1) is None
    assert bridge.redo()
    assert bridge.get_cell_value(3, 1) == 3.5

    # Structured references outside table
    bridge.set_cell_input(0, 5, "=SUM(Sales[Amount])")
    bridge.set_cell_input(1, 5, "=Sales[[#Totals],[Amount]]")
    bridge.set_cell_input(2, 5, "=Sales[[#Headers],[Qty]]")
    assert bridge.get_cell_value(0, 5) == 13.5
    assert bridge.get_cell_value(1, 5) == 13.5
    assert bridge.get_cell_value(2, 5) == "Qty"

    # Table visual helper
    vis_hdr = bridge.get_table_cell_visual(0, 0)
    assert vis_hdr is not None and vis_hdr["bold"] is True
    vis_tot = bridge.get_table_cell_visual(3, 3)
    assert vis_tot is not None and vis_tot["bold"] is True
    palette = bridge.get_table_style_palette("TableStyleMedium2")
    assert palette["header_fill"] is not None

    # OOXML round-trip
    raw = bridge.workbook.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        assert "xl/tables/table1.xml" in zf.namelist()
    rt = PyWorkbook.from_xlsx_bytes(raw)
    tables = rt.list_tables("Sheet1")
    assert len(tables) == 1
    assert tables[0]["name"] == "Sales"
    assert rt.get_cell_value("Sheet1", 0, 5) == 13.5


def test_bridge_auto_expand_header_rename_and_delete():
    bridge = WorkbookBridge()
    _seed_sales(bridge)
    bridge.create_table(0, 0, 2, 3, name="Orders")
    bridge.set_cell_input(1, 3, "=[@Qty]*[@Price]")
    bridge.set_cell_input(0, 5, "=SUM(Orders[Amount])")
    assert bridge.get_cell_value(0, 5) == 13.5

    # Auto-expand on row immediately below table
    bridge.set_range_inputs([(3, 0, "Cherry"), (3, 1, "5"), (3, 2, "2")])
    tbl = bridge.get_table_at(3, 0)
    assert tbl is not None
    assert tbl["range"] == (0, 0, 3, 3)
    assert bridge.get_cell_value(3, 3) == 10.0
    assert bridge.get_cell_value(0, 5) == 23.5

    # Header rename syncs structured ref
    bridge.set_cell_input(0, 3, "TotalPrice")
    assert bridge.get_cell_formula(0, 5) == "=SUM(Orders[TotalPrice])"
    assert bridge.get_cell_value(0, 5) == 23.5

    # Convert to range preserves values
    bridge.delete_table("Orders")
    assert bridge.list_tables("Sheet1") == []
    assert bridge.get_cell_value(1, 0) == "Apple"
    assert bridge.undo()
    assert len(bridge.list_tables("Sheet1")) == 1
    assert bridge.get_cell_value(0, 5) == 23.5


def test_bridge_sheet_and_table_autofilter_options_and_subtotal():
    import pytest

    bridge = WorkbookBridge()
    bridge.set_range_inputs(
        [
            (0, 0, "Name"),
            (0, 1, "Category"),
            (0, 2, "Amount"),
            (0, 3, "OrderDate"),
            (0, 4, "Note"),
            (1, 0, "Alpha"),
            (1, 1, "Fruit"),
            (1, 2, "10"),
            (1, 3, "46037"),  # 2026-01-15
            (1, 4, "ok"),
            (2, 0, "Beta"),
            (2, 1, "Veg"),
            (2, 2, "25"),
            (2, 3, "46073"),  # 2026-02-20
            (3, 0, "Alps"),
            (3, 1, "Fruit"),
            (3, 2, "50"),
            (3, 3, "45992"),  # 2025-12-01
            (3, 4, "hi"),
            (4, 0, "Gamma"),
            (4, 1, "Veg"),
            (4, 2, "15"),
            (4, 3, "46037"),  # 2026-01-15
            (4, 4, "ok"),
        ]
    )
    bridge.apply_style_range(1, 3, 4, 3, {"num_format": "yyyy-mm-dd"})
    bridge.apply_style_range(1, 0, 1, 0, {"fill": {"pattern": "solid", "fg_rgb": 0xFF0000}})
    bridge.apply_style_range(2, 0, 2, 0, {"font": {"color_rgb": 0x0000FF}})
    bridge.set_cell_input(6, 2, "=SUBTOTAL(109, C2:C5)")
    assert bridge.get_cell_value(6, 2) == 100.0

    # Manual hide row 3 ("Alps", 50)
    bridge.set_row_hidden(3, True)
    assert bridge.get_cell_value(6, 2) == 50.0

    # Toggle sheet AutoFilter
    info = bridge.toggle_auto_filter(0, 0, 4, 4)
    assert info is not None
    assert info["range"] == (0, 0, 4, 4)

    # Column options check: unique values, Year/Month/Day tree, blank count, fill/font colors
    opts_date = bridge.get_column_filter_options(3)
    assert len(opts_date["date_tree"]) == 2
    opts_note = bridge.get_column_filter_options(4)
    assert opts_note["blank_count"] == 1
    opts_name = bridge.get_column_filter_options(0)
    assert opts_name["fill_colors"] == [0xFF0000]
    assert opts_name["font_colors"] == [0x0000FF]

    # Apply wildcard custom filter A* -> keeps Alpha (row 1) and Alps (row 3, manually hidden)
    bridge.apply_column_filter(
        0,
        {"type": "custom", "criteria": [{"op": "equals", "val": "A*"}], "and_mode": True},
    )
    assert not bridge.is_row_hidden(1)
    assert bridge.is_row_hidden(2)
    assert bridge.is_row_hidden(3)
    assert bridge.is_row_hidden(4)
    assert bridge.get_cell_value(6, 2) == 10.0

    # Clear column filter / clear auto filter preserves row 3 manual hide
    bridge.clear_auto_filter()
    assert not bridge.is_row_hidden(2)
    assert bridge.is_row_hidden(3)
    assert bridge.get_cell_value(6, 2) == 50.0

    # Undo restores filter
    assert bridge.undo()
    assert bridge.is_row_hidden(2)
    assert bridge.get_cell_value(6, 2) == 10.0

    # Reapply after edit
    bridge.clear_auto_filter()
    bridge.apply_column_filter(2, {"type": "dynamic", "criteria": "aboveAverage"})
    assert bridge.is_row_hidden(1)  # 10 < avg(25)
    bridge.set_cell_input(1, 2, "60")
    bridge.reapply_auto_filter()
    assert not bridge.is_row_hidden(1)

    # Table AutoFilter + OOXML roundtrip
    bridge2 = WorkbookBridge()
    _seed_sales(bridge2)
    bridge2.create_table(0, 0, 2, 3, name="Sales")
    bridge2.set_cell_input(1, 3, "=[@Qty]*[@Price]")
    bridge2.update_table("Sales", show_totals=True)
    bridge2.set_table_column_total("Sales", "Amount", "sum")
    assert bridge2.get_cell_value(3, 3) == 13.5

    # Sheet AutoFilter overlapping table must raise
    with pytest.raises(ValueError):
        bridge2.toggle_auto_filter(0, 1, 3, 4, enable=True)

    bridge2.apply_column_filter(
        0,
        {"type": "values", "values": ["Apple"], "include_blank": False},
        table_name="Sales",
    )
    assert bridge2.is_row_hidden(2)
    assert not bridge2.is_row_hidden(3)
    assert bridge2.get_cell_value(3, 3) == 7.5

    raw = bridge2.workbook.save_xlsx_bytes()
    rt = PyWorkbook.from_xlsx_bytes(raw)
    assert rt.is_row_hidden("Sheet1", 2)
    rt.clear_auto_filter("Sheet1", table_name="Sales")
    assert not rt.is_row_hidden("Sheet1", 2)
    assert rt.get_cell_value("Sheet1", 3, 3) == 13.5


def test_bridge_sort_range_blanks_last_colors_formulas_and_undo():
    import pytest

    bridge = WorkbookBridge()
    bridge.set_range_inputs(
        [
            (0, 0, "Key"),
            (0, 1, "Val"),
            (0, 2, "Double"),
            (1, 0, "30"),
            (1, 1, "2"),
            (1, 2, "=B2*2"),
            (2, 1, "99"),  # blank key
            (2, 2, "=B3*2"),
            (3, 0, "10"),
            (3, 1, "5"),
            (3, 2, "=B4*2"),
            (4, 0, "Alpha"),
            (4, 1, "1"),
            (4, 2, "=B5*2"),
        ]
    )
    bridge.sort_range(
        0,
        0,
        4,
        2,
        [{"col_offset": 0, "order": "descending"}],
        has_header=True,
    )
    # Descending: Text ("Alpha") > Numbers (30, 10) > Blanks LAST!
    assert bridge.get_cell_value(1, 0) == "Alpha"
    assert bridge.get_cell_value(2, 0) == 30.0
    assert bridge.get_cell_value(3, 0) == 10.0
    assert bridge.get_cell_value(4, 0) is None
    assert bridge.get_cell_formula(4, 2) == "=B5*2"
    assert bridge.get_cell_value(4, 2) == 198.0

    # Undo restores original order
    assert bridge.undo()
    assert bridge.get_cell_value(1, 0) == 30.0
    assert bridge.get_cell_value(2, 0) is None
    assert bridge.get_cell_value(2, 2) == 198.0

    # Merged range overlap rejected
    bridge.merge_cells(2, 2, 3, 3)
    with pytest.raises(ValueError):
        bridge.sort_range(0, 0, 4, 2, [{"col_offset": 0, "order": "ascending"}])


def test_bridge_table_first_filter_routing_row_height_zero_and_hidden_dirty():
    bridge = WorkbookBridge()
    bridge.set_range_inputs(
        [
            # Disjoint Sheet AutoFilter region A1:B3
            (0, 0, "SCol"),
            (0, 1, "SVal"),
            (1, 0, "x"),
            (1, 1, "10"),
            (2, 0, "y"),
            (2, 1, "20"),
            # Disjoint Table region D1:E3
            (0, 3, "TCol"),
            (0, 4, "TVal"),
            (1, 3, "p"),
            (1, 4, "100"),
            (2, 3, "q"),
            (2, 4, "200"),
            # Formula tracking row visibility
            (4, 0, "=SUBTOTAL(109, B2:B3)"),
        ]
    )
    bridge.create_table(0, 3, 2, 4, name="SideTbl")
    bridge.toggle_auto_filter(0, 0, 2, 1)

    # [Important #6a] Active cell inside SideTbl routes filter calls to SideTbl even while Sheet AutoFilter exists
    bridge.set_selection((1, 3))
    bridge.apply_column_filter(
        0,
        {"type": "values", "values": ["p"], "include_blank": False},
    )
    tbl_opts = bridge.get_column_filter_options(0)
    assert tbl_opts["header"] == "TCol"
    assert tbl_opts["active_rule"]["values"] == ["p"]
    sheet_af = bridge.get_auto_filter_info()
    assert sheet_af["columns"] == {}

    # Active cell inside Sheet AutoFilter reads sheet AutoFilter
    bridge.set_selection((1, 0))
    sheet_opts = bridge.get_column_filter_options(0)
    assert sheet_opts["header"] == "SCol"
    bridge.clear_auto_filter(table_name="SideTbl")
    assert not bridge.is_row_hidden(2)

    # [Important #4 via PyO3/Bridge] set_row_height(1, 0.0) hides row manually, updates SUBTOTAL(109), undoable
    assert bridge.get_cell_value(4, 0) == 30.0
    bridge.set_row_height(1, 0.0)
    assert bridge.is_row_hidden(1)
    assert bridge.is_row_manually_hidden(1)
    assert bridge.get_cell_value(4, 0) == 20.0
    assert bridge.undo()
    assert not bridge.is_row_hidden(1)
    assert bridge.get_cell_value(4, 0) == 30.0

    # [Important #6b] set_row_hidden calls _record_non_undoable_mutation() -> invalidates save cursor
    assert bridge._undo_cursor is not None
    bridge.set_row_hidden(2, True)
    assert bridge.is_dirty
    assert bridge._undo_cursor is None
    assert bridge.get_cell_value(4, 0) == 10.0
    # Redoing/undoing another command keeps _undo_cursor invalidated and workbook dirty
    assert bridge.redo()
    assert bridge.get_cell_value(4, 0) == 0.0
    assert bridge.undo()
    assert bridge.get_cell_value(4, 0) == 10.0
    assert bridge.is_dirty
    assert bridge._undo_cursor is None


