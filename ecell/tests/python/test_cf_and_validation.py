import io
import zipfile

from hms_excel.bridge import WorkbookBridge
from hms_excel_core import PyWorkbook


def test_bridge_cf_rules_evaluate_reorder_undo_and_ooxml_roundtrip():
    bridge = WorkbookBridge()
    cf_events: list[str] = []
    cell_events: list[str] = []
    bridge.cf_rules_changed.connect(cf_events.append)
    bridge.cells_changed.connect(cell_events.append)

    bridge.set_range_inputs(
        [
            (0, 0, "10"),
            (1, 0, "25"),
            (2, 0, "50"),
            (3, 0, "80"),
            (0, 1, "-10"),
            (1, 1, "0"),
            (2, 1, "20"),
            (3, 1, "40"),
        ]
    )

    dxf_red_id = bridge.intern_dxf(
        {
            "font": {"bold": True, "color_rgb": "#9C0006"},
            "fill": {"pattern": "solid", "fg_rgb": "#FFC7CE"},
        }
    )
    assert dxf_red_id == 0
    assert bridge.get_dxf(0)["font"]["bold"] is True

    r1 = bridge.add_cf_rule(
        "A1:A4",
        {
            "kind": "cell_is",
            "operator": "greater_than",
            "formula1": "40",
            "dxf_id": dxf_red_id,
        },
        stop_if_true=True,
    )
    assert r1["priority"] == 1
    assert r1["stop_if_true"] is True
    assert cf_events[-1] == "Sheet1"
    assert cell_events[-1] == "Sheet1"

    r2 = bridge.add_cf_rule(
        (0, 0, 3, 0),
        {
            "kind": "color_scale",
            "points": [
                ({"cfvo_type": "min"}, 0xFF0000),
                ({"cfvo_type": "max"}, 0x00FF00),
            ],
        },
    )
    assert r2["priority"] == 2

    r3 = bridge.add_cf_rule(
        "B1:B4",
        {
            "kind": "data_bar",
            "min_cfvo": {"cfvo_type": "min"},
            "max_cfvo": {"cfvo_type": "max"},
            "color_rgb": 0x4F81BD,
            "negative_color_rgb": 0xC0504D,
            "gradient": False,
            "show_value": True,
        },
    )
    assert len(bridge.list_cf_rules()) == 3

    vis = bridge.evaluate_cf_viewport(0, 0, 5, 2)
    # A3=50, A4=80 matched r1 with stop_if_true -> bold+red fill, NO color_scale_rgb
    assert vis[(2, 0)]["font_bold"] is True
    assert vis[(2, 0)]["fill_fg_rgb"] == 0xFFC7CE
    assert vis[(2, 0)]["color_scale_rgb"] is None
    # A1=10 did not match r1 -> got 2-ColorScale red
    assert vis[(0, 0)]["color_scale_rgb"] == 0xFF0000
    # B1=-10 negative dataBar
    assert vis[(0, 1)]["data_bar"]["is_negative"] is True
    assert vis[(0, 1)]["data_bar"]["color_rgb"] == 0xC0504D

    # Update & Reorder & Undo/Redo
    bridge.update_cf_rule(r1["id"], stop_if_true=False)
    vis2 = bridge.evaluate_cf_viewport(0, 0, 5, 2)
    assert vis2[(2, 0)]["color_scale_rgb"] is not None

    reordered = bridge.reorder_cf_rules([r3["id"], r2["id"], r1["id"]])
    assert [r["id"] for r in reordered] == [r3["id"], r2["id"], r1["id"]]
    assert [r["priority"] for r in reordered] == [1, 2, 3]
    assert bridge.undo()
    assert [r["id"] for r in bridge.list_cf_rules()] == [r1["id"], r2["id"], r3["id"]]
    assert bridge.redo()
    assert [r["id"] for r in bridge.list_cf_rules()] == [r3["id"], r2["id"], r1["id"]]

    # OOXML round-trip
    raw = bridge.workbook.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        sh1 = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "<conditionalFormatting" in sh1
        sxml = zf.read("xl/styles.xml").decode("utf-8")
        assert '<dxfs count="1">' in sxml

    rt = PyWorkbook.from_xlsx_bytes(raw)
    rt_rules = rt.list_cf_rules("Sheet1")
    assert len(rt_rules) == 3
    rt_vis = rt.evaluate_cf_viewport("Sheet1", 0, 0, 5, 2)
    assert rt_vis[(0, 1)]["data_bar"]["is_negative"] is True

    # Delete & Clear + Undo
    bridge.delete_cf_rule(r2["id"])
    assert len(bridge.list_cf_rules()) == 2
    assert bridge.undo()
    assert len(bridge.list_cf_rules()) == 3
    bridge.clear_cf_rules()
    assert bridge.list_cf_rules() == []
    assert bridge.undo()
    assert len(bridge.list_cf_rules()) == 3


def test_cf_additional_rules_whole_col_and_inline_dxf():
    bridge = WorkbookBridge()
    bridge.set_range_inputs(
        [
            (0, 0, "10"),
            (1, 0, "20"),
            (2, 0, "30"),
            (3, 0, "40"),
            (0, 1, "Alpha"),
            (1, 1, ""),
            (2, 1, "=1/0"),
            (3, 1, "Alpha"),
        ]
    )

    bridge.add_cf_rule(
        "A:A",
        {
            "kind": "top_bottom",
            "bottom": False,
            "percent": False,
            "rank": 1,
            "dxf": {"font": {"bold": True}},
        },
    )
    bridge.add_cf_rule(
        "B1:B4",
        {
            "kind": "text_rule",
            "op": "begins_with",
            "text": "Al",
            "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xDDEBF7}},
        },
    )
    bridge.add_cf_rule(
        "B1:B4",
        {
            "kind": "blanks",
            "invert": False,
            "dxf": {"fill": {"pattern": "solid", "fg_rgb": 0xFFF2CC}},
        },
    )
    bridge.add_cf_rule(
        "B1:B4",
        {
            "kind": "errors",
            "invert": False,
            "dxf": {"font": {"color_rgb": "#FF0000"}},
        },
    )
    bridge.add_cf_rule(
        "B1:B4",
        {
            "kind": "unique_duplicate",
            "unique": False,
            "dxf": {"font": {"italic": True}},
        },
    )
    bridge.add_cf_rule(
        "A1:A4",
        {
            "kind": "icon_set",
            "icon_set": "3Arrows",
            "thresholds": [
                {"cfvo_type": "num", "val": 0, "gte": True},
                {"cfvo_type": "num", "val": 20, "gte": False},
                {"cfvo_type": "num", "val": 30, "gte": True},
            ],
            "reverse": True,
            "show_value": False,
        },
    )

    vis = bridge.evaluate_cf_viewport(0, 0, 4, 2)
    assert vis[(3, 0)]["font_bold"] is True
    assert vis[(0, 0)]["font_bold"] is None
    # A2=20 fails gte=False (>20) -> falls in lowest bin; reverse=True reverses 3Arrows: index 2
    assert vis[(1, 0)]["icon_set"]["icon_index"] == 2
    assert vis[(1, 0)]["show_value"] is False
    # B1=Alpha matches begins_with + duplicate
    assert vis[(0, 1)]["fill_fg_rgb"] == 0xDDEBF7
    assert vis[(0, 1)]["font_italic"] is True
    # B2 blank
    assert vis[(1, 1)]["fill_fg_rgb"] == 0xFFF2CC
    # B3 =1/0 error
    assert vis[(2, 1)]["font_color_rgb"] == 0xFF0000

    # Partial range clear removes B2:B3 from B1:B4 rules
    bridge.clear_cf_rules(1, 1, 2, 1)
    vis_after = bridge.evaluate_cf_viewport(0, 0, 4, 2)
    assert (1, 1) not in vis_after or vis_after[(1, 1)]["fill_fg_rgb"] is None
    assert vis_after[(0, 1)]["fill_fg_rgb"] == 0xDDEBF7


def test_cf_omitted_dxf_and_invalid_add_no_orphan_dxf():
    import pytest

    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "50")

    # Omitted dxf_id/dxf -> dxf_id is None (no fabricated 0)
    r_none = bridge.add_cf_rule(
        "A1:A2",
        {
            "kind": "cell_is",
            "operator": "greater_than",
            "formula1": "10",
        },
        stop_if_true=True,
    )
    assert r_none["dxf_id"] is None
    assert bridge.get_dxf(0) is None

    # Failed add_cf_rule with inline dxf MUST NOT pollute workbook dxfs
    with pytest.raises(ValueError):
        bridge.add_cf_rule(
            "A1:A2",
            {
                "kind": "cell_is",
                "operator": "between",
                "formula1": "10",
                "dxf": {"font": {"bold": True}, "fill": {"pattern": "solid", "fg_rgb": "#FF0000"}},
            },
        )
    assert bridge.get_dxf(0) is None

    with pytest.raises(ValueError):
        bridge.add_cf_rule(
            "A1:A2",
            {
                "kind": "expression",
                "formula": "=A1>0",
                "dxf": {"font": {"italic": True}},
            },
            sheet="NoSuchSheet",
        )
    assert bridge.get_dxf(0) is None


def test_bridge_data_validation_and_data_tools():
    bridge = WorkbookBridge()
    dv_events: list[str] = []
    ol_events: list[str] = []
    bridge.validation_changed.connect(dv_events.append)
    bridge.outline_changed.connect(ol_events.append)

    bridge.set_range_inputs(
        [
            (0, 4, "Yes"),
            (1, 4, "No"),
            (2, 4, "Maybe"),
        ]
    )
    bridge.set_validation(
        "A1:A5",
        {
            "dv_type": "list",
            "show_dropdown": True,
            "formula1": "=$E$1:$E$3",
            "input_title": "Choice",
            "input_message": "Pick Yes/No/Maybe",
            "alert_style": "stop",
            "error_title": "Invalid",
            "error_message": "Use list item",
        },
    )
    assert dv_events[-1] == "Sheet1"
    assert bridge.get_validation_dropdown_items(0, 0) == ["Yes", "No", "Maybe"]
    assert bridge.validate_cell_input(0, 0, "Yes")["valid"] is True
    bad = bridge.validate_cell_input(0, 0, "Unknown")
    assert bad["valid"] is False
    assert bad["alert_style"] == "stop"

    bridge.set_cell_input(1, 0, "BadVal")
    assert (1, 0) in bridge.find_invalid_cells()
    bridge.delete_validation(1, 0, 1, 0)
    assert (1, 0) not in bridge.find_invalid_cells()
    assert bridge.undo()
    assert (1, 0) in bridge.find_invalid_cells()

    # Remove Duplicates + Flash Fill + Goal Seek + Outline + Subtotal
    bridge.set_range_inputs(
        [
            (0, 1, "Group"), (0, 2, "Amount"),
            (1, 1, "A"), (1, 2, "10"),
            (2, 1, "A"), (2, 2, "10"),
            (3, 1, "A"), (3, 2, "20"),
            (4, 1, "B"), (4, 2, "30"),
        ]
    )
    rd = bridge.remove_duplicates(0, 1, 4, 2, [0, 1], has_header=True)
    assert rd == {"removed_count": 1, "remaining_count": 3}

    # Flash Fill
    bridge.set_range_inputs([(0, 6, "red-10"), (1, 6, "blue-20"), (0, 7, "10")])
    applied = bridge.flash_fill(0, 7, 1, 7)
    assert len(applied) == 1
    assert bridge.get_cell_display(1, 7) == "20"

    # Goal Seek
    bridge.set_cell_input(0, 8, "1")
    bridge.set_cell_input(0, 9, "=I1*I1-25")
    gs = bridge.goal_seek(0, 9, 0.0, 0, 8)
    assert gs["converged"] is True
    assert abs(gs["input_value"] - 5.0) < 1e-6

    # Subtotal & Outline
    sub = bridge.insert_subtotal_groups(0, 1, 3, 2, 0, "sum", [1])
    assert sub["groups_inserted"] == 2
    assert bridge.get_cell_display(3, 1) == "A Total"
    assert bridge.get_cell_value(3, 2) == 30.0
    assert bridge.get_cell_display(5, 1) == "B Total"
    assert bridge.get_cell_value(5, 2) == 30.0
    assert bridge.get_cell_display(6, 1) == "Grand Total"
    assert bridge.get_cell_value(6, 2) == 60.0
    assert bridge.get_outline_info()["max_row_level"] == 2
    assert ol_events


def test_task4_review_textlength_ooxml_and_col_outline_bridge():
    bridge = WorkbookBridge()
    bridge.set_validation(
        "D1:D3",
        {
            "dv_type": "textLength",
            "operator": "between",
            "formula1": "2",
            "formula2": "5",
        },
    )
    raw = bridge.workbook.save_xlsx_bytes()
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        sxml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert 'type="textLength"' in sxml
    rt = PyWorkbook.from_xlsx_bytes(raw)
    rt_rule = rt.get_validation_at("Sheet1", 0, 3)
    assert rt_rule is not None and rt_rule["dv_type"] == "text_length"
    assert rt.validate_cell_input("Sheet1", 0, 3, "abc")["valid"] is True
    assert rt.validate_cell_input("Sheet1", 0, 3, "abcdef")["valid"] is False

    # Bridge hidden column & column outline helpers (Finding 4)
    assert bridge.is_col_hidden(1) is False
    bridge.set_col_hidden(1, True)
    assert bridge.is_col_hidden(1) is True
    bridge.set_col_outline(3, 4, group=True)
    col_info = bridge.get_col_outline_info()
    assert col_info["max_col_level"] == 1
    assert dict(col_info["col_levels"])[3] == 1
    bridge.toggle_col_outline_group(5, True)
    assert bridge.is_col_hidden(3) is True
    bridge.toggle_col_outline_group(5, False)
    assert bridge.is_col_hidden(3) is False

