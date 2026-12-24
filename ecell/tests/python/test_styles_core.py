import json
import pytest

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook


def test_style_interning_sparse_apply_and_undo_redo():
    wb = PyWorkbook()
    assert wb.allocated_chunk_count("Sheet1") == 0

    default_style = json.loads(wb.get_cell_style_json("Sheet1", 0, 0))
    assert default_style["font"]["name"] == "Calibri"
    assert default_style["font"]["size"] == 11.0
    assert default_style["num_format"] == "General"
    assert default_style["alignment"]["vertical"] == "bottom"

    style_payload = json.dumps(
        {
            "font": {
                "bold": True,
                "italic": True,
                "underline": "single",
                "color_rgb": 0x1F4E79,
            },
            "fill": {"pattern": "solid", "fg_rgb": 0xFFFF00},
            "borders": {
                "bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0x000000}
            },
            "alignment": {"horizontal": "right", "wrap_text": True},
            "num_format": "#,##0.00",
        }
    )

    wb.apply_style_range("Sheet1", 0, 0, 4, 2, style_payload)
    assert wb.allocated_chunk_count("Sheet1") == 1

    # Full JSON round-trip check
    a1_style = json.loads(wb.get_cell_style_json("Sheet1", 0, 0))
    assert a1_style["font"]["bold"] is True
    assert a1_style["font"]["italic"] is True
    assert a1_style["font"]["underline"] == "single"
    assert a1_style["font"]["color_rgb"] == 0x1F4E79
    assert a1_style["fill"]["pattern"] == "solid"
    assert a1_style["fill"]["fg_rgb"] == 0xFFFF00
    assert a1_style["borders"]["bottom"]["line_style"] == "continuous"
    assert a1_style["borders"]["bottom"]["weight"] == "thin"
    assert a1_style["alignment"]["horizontal"] == "right"
    assert a1_style["alignment"]["wrap_text"] is True
    assert a1_style["num_format"] == "#,##0.00"

    # Put 1234.567 in A1 -> display formats as "1,234.57", raw stays "1234.567"
    wb.set_cell_input("Sheet1", 0, 0, "1234.567")
    assert wb.get_cell_display("Sheet1", 0, 0) == "1,234.57"
    assert wb.get_cell_raw("Sheet1", 0, 0) == "1234.567"

    # Styled cells include all 15 cells; non_empty only includes A1
    assert len(wb.iter_non_empty_cells("Sheet1", 0, 0, 4, 2)) == 1
    styled = wb.iter_styled_cells("Sheet1", 0, 0, 4, 2)
    assert len(styled) == 15
    r, c, disp, num_val, sid_a1, color, kind = styled[0]
    assert (r, c, disp, num_val, color, kind) == (0, 0, "1,234.57", 1234.567, 0x1F4E79, "number")
    assert sid_a1 > 0
    assert styled[1][4] == sid_a1
    assert styled[1][6] == "empty"

    # Identical style at E5 interns to exact same style_id
    wb.apply_style_range("Sheet1", 4, 4, 4, 4, json.dumps(a1_style))
    e5_styled = wb.iter_styled_cells("Sheet1", 4, 4, 4, 4)
    assert len(e5_styled) == 1
    assert e5_styled[0][4] == sid_a1
    assert wb.undo() is True  # undo E5

    # Undo A1 value, then undo A1:C5 style -> chunk pruned back to 0
    assert wb.undo() is True
    assert wb.get_cell_display("Sheet1", 0, 0) == ""
    assert wb.undo() is True
    assert wb.allocated_chunk_count("Sheet1") == 0
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 0)) == default_style

    # Redo A1:C5 style and A1 value
    assert wb.redo() is True
    assert wb.redo() is True
    assert wb.get_cell_display("Sheet1", 0, 0) == "1,234.57"


def test_merge_cells_overlap_rejection_and_undo():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "TopLeft")
    wb.set_cell_input("Sheet1", 0, 1, "WillClear")
    wb.set_cell_input("Sheet1", 1, 1, "AlsoClear")

    wb.merge_cells("Sheet1", 0, 0, 1, 1)
    assert wb.merged_ranges("Sheet1") == [(0, 0, 1, 1)]
    assert wb.get_cell_display("Sheet1", 0, 0) == "TopLeft"
    assert wb.get_cell_display("Sheet1", 0, 1) == ""
    assert wb.get_cell_display("Sheet1", 1, 1) == ""

    with pytest.raises(ValueError):
        wb.merge_cells("Sheet1", 1, 1, 2, 2)
    assert wb.merged_ranges("Sheet1") == [(0, 0, 1, 1)]

    wb.unmerge_cells("Sheet1", 0, 0, 1, 1)
    assert wb.merged_ranges("Sheet1") == []

    assert wb.undo() is True  # undo unmerge
    assert wb.merged_ranges("Sheet1") == [(0, 0, 1, 1)]

    assert wb.undo() is True  # undo merge -> values restored
    assert wb.merged_ranges("Sheet1") == []
    assert wb.get_cell_display("Sheet1", 0, 1) == "WillClear"
    assert wb.get_cell_display("Sheet1", 1, 1) == "AlsoClear"


def test_freeze_panes_bounds_and_undo():
    wb = PyWorkbook()
    assert wb.get_freeze_panes("Sheet1") == (0, 0)

    wb.set_freeze_panes("Sheet1", 2, 1)
    assert wb.get_freeze_panes("Sheet1") == (2, 1)

    assert wb.undo() is True
    assert wb.get_freeze_panes("Sheet1") == (0, 0)

    assert wb.redo() is True
    assert wb.get_freeze_panes("Sheet1") == (2, 1)

    with pytest.raises(ValueError):
        wb.set_freeze_panes("Sheet1", MAX_ROWS, 0)
    with pytest.raises(ValueError):
        wb.set_freeze_panes("Sheet1", 0, MAX_COLS)
    assert wb.get_freeze_panes("Sheet1") == (2, 1)


def test_partial_patch_typelib_enums_negative_red_and_sparse_col_style():
    wb = PyWorkbook()

    # Full-column style on col 0 allocates 0 chunks
    wb.apply_style_range(
        "Sheet1",
        0,
        0,
        MAX_ROWS - 1,
        0,
        json.dumps(
            {
                "font": {"underline": 2, "color_rgb": "#0000FF"},
                "num_format": "#,##0.00_);[Red](#,##0.00)",
            }
        ),
    )
    assert wb.allocated_chunk_count("Sheet1") == 0

    wb.set_cell_input("Sheet1", 0, 0, "100")
    wb.set_cell_input("Sheet1", 1, 0, "-1234.5")

    # Excel 16 hash-fills "(1,234.50)" at the default 64px width and shows it from 67px up
    assert wb.iter_styled_cells("Sheet1", 0, 0, 1, 0)[1][2] == "########"
    wb.set_col_width("Sheet1", 0, 67.0)

    styled = wb.iter_styled_cells("Sheet1", 0, 0, 1, 0)
    assert styled[0][2] == "100.00 "
    assert styled[0][5] == 0x0000FF
    assert styled[1][2] == "(1,234.50)"
    assert styled[1][5] == 0xFF0000

    # Clearing A1 value keeps its cell/col formatting
    wb.set_cell_input("Sheet1", 0, 0, "")
    assert wb.get_cell_display("Sheet1", 0, 0) == ""
    assert json.loads(wb.get_cell_style_json("Sheet1", 0, 0))["font"]["underline"] == "single"

    # Invalid style JSON raises ValueError
    with pytest.raises(ValueError):
        wb.apply_style_range("Sheet1", 0, 0, 0, 0, '{"font": {"size": -1}}')


def test_axis_wide_styles_incremental_patch_edit_preserve_and_1x1_merge():
    # Each axis-wide op independently (full-col, full-row, full-sheet Ctrl+A) allocates 0 tiles
    for r0, c0, r1, c1, payload in [
        (0, 1, MAX_ROWS - 1, 1, '{"num_format": "#,##0.00"}'),
        (3, 0, 3, MAX_COLS - 1, '{"font": {"italic": true}}'),
        (0, 0, MAX_ROWS - 1, MAX_COLS - 1, '{"fill": {"pattern": "solid", "fg_rgb": "#F2F2F2"}}'),
    ]:
        isolated = PyWorkbook()
        isolated.apply_style_range("Sheet1", r0, c0, r1, c1, payload)
        assert isolated.allocated_chunk_count("Sheet1") == 0
        assert isolated.undo() is True
        assert isolated.get_axis_styles("Sheet1") == (0, [], [])

    wb = PyWorkbook()

    # Full-column (B) -> 0 tiles; intersecting full-row (row 3) materializes only cell B4 (1 tile)
    wb.apply_style_range("Sheet1", 0, 1, MAX_ROWS - 1, 1, '{"num_format": "#,##0.00"}')
    assert wb.allocated_chunk_count("Sheet1") == 0
    wb.apply_style_range("Sheet1", 3, 0, 3, MAX_COLS - 1, '{"font": {"italic": true}}')
    wb.apply_style_range(
        "Sheet1",
        0,
        0,
        MAX_ROWS - 1,
        MAX_COLS - 1,
        '{"fill": {"pattern": "solid", "fg_rgb": "#F2F2F2"}}',
    )
    assert wb.allocated_chunk_count("Sheet1") == 1
    b4_style = json.loads(wb.get_cell_style_json("Sheet1", 3, 1))
    assert b4_style["font"]["italic"] is True
    assert b4_style["num_format"] == "#,##0.00"
    assert b4_style["fill"]["fg_rgb"] == 0xF2F2F2

    default_sid, row_styles, col_styles = wb.get_axis_styles("Sheet1")
    assert default_sid > 0
    assert len(row_styles) == 1 and row_styles[0][0] == 3
    assert len(col_styles) == 1 and col_styles[0][0] == 1

    col_b_style = json.loads(wb.get_style_json_by_id(col_styles[0][1]))
    assert col_b_style["num_format"] == "#,##0.00"
    assert col_b_style["fill"]["fg_rgb"] == 0xF2F2F2

    with pytest.raises(ValueError):
        wb.get_style_json_by_id(999_999)

    # Empty cell inside styled col B resolves col B's style; populating formats display
    assert json.loads(wb.get_cell_style_json("Sheet1", 10, 1))["num_format"] == "#,##0.00"
    wb.set_cell_input("Sheet1", 10, 1, "1234.5")
    assert wb.get_cell_display("Sheet1", 10, 1) == "1,234.50"

    # Undo full-sheet -> default_sid returns to 0 while col B keeps "#,##0.00" and row 3 keeps italic
    assert wb.undo() is True  # undo B11 value
    assert wb.undo() is True  # undo full-sheet fill
    default_sid2, row_styles2, col_styles2 = wb.get_axis_styles("Sheet1")
    assert default_sid2 == 0
    assert json.loads(wb.get_style_json_by_id(row_styles2[0][1]))["font"]["italic"] is True
    assert json.loads(wb.get_style_json_by_id(col_styles2[0][1]))["num_format"] == "#,##0.00"

    # Incremental patch on C3: bold then yellow fill -> both preserved; edit & clear "" preserve style
    wb.apply_style_range("Sheet1", 2, 2, 2, 2, '{"font": {"bold": true}}')
    wb.apply_style_range("Sheet1", 2, 2, 2, 2, '{"fill": {"pattern": "solid", "fg_rgb": 16776960}}')
    c3_style = json.loads(wb.get_cell_style_json("Sheet1", 2, 2))
    assert c3_style["font"]["bold"] is True
    assert c3_style["fill"]["fg_rgb"] == 0xFFFF00

    wb.set_cell_input("Sheet1", 2, 2, "123")
    wb.set_cell_input("Sheet1", 2, 2, "456")
    assert wb.get_cell_display("Sheet1", 2, 2) == "456"
    assert json.loads(wb.get_cell_style_json("Sheet1", 2, 2)) == c3_style

    wb.set_cell_input("Sheet1", 2, 2, "")
    assert wb.get_cell_display("Sheet1", 2, 2) == ""
    assert json.loads(wb.get_cell_style_json("Sheet1", 2, 2)) == c3_style
    assert wb.undo() is True
    assert wb.get_cell_display("Sheet1", 2, 2) == "456"
    assert json.loads(wb.get_cell_style_json("Sheet1", 2, 2)) == c3_style

    # 1x1 merge on unmerged cell is a no-op (no undo stack pollution); overlapping 1x1 fails
    wb2 = PyWorkbook()
    wb2.merge_cells("Sheet1", 4, 4, 4, 4)
    assert wb2.merged_ranges("Sheet1") == []
    assert not wb2.can_undo()

    wb2.merge_cells("Sheet1", 0, 0, 1, 1)
    with pytest.raises(ValueError):
        wb2.merge_cells("Sheet1", 1, 1, 1, 1)
    with pytest.raises(ValueError):
        wb2.merge_cells("Sheet1", MAX_ROWS, 0, MAX_ROWS, 0)


def test_row_reset_over_sheet_default_col_override_and_border_promotion():
    wb = PyWorkbook()
    reset_json = json.dumps(
        {
            "font": None,
            "fill": None,
            "borders": None,
            "alignment": None,
            "num_format": None,
        }
    )

    # Full-sheet fill -> reset Row 2 to normal -> Row 2 reports explicit 0 in get_axis_styles
    wb.apply_style_range(
        "Sheet1",
        0,
        0,
        MAX_ROWS - 1,
        MAX_COLS - 1,
        '{"fill": {"pattern": "solid", "fg_rgb": "#E6E6E6"}}',
    )
    wb.apply_style_range("Sheet1", 2, 0, 2, MAX_COLS - 1, reset_json)
    assert wb.allocated_chunk_count("Sheet1") == 0
    def_sid, row_styles, _ = wb.get_axis_styles("Sheet1")
    assert def_sid > 0
    assert row_styles == [(2, 0)]
    assert json.loads(wb.get_cell_style_json("Sheet1", 2, 10))["fill"]["pattern"] == "none"
    assert json.loads(wb.get_cell_style_json("Sheet1", 1, 10))["fill"]["fg_rgb"] == 0xE6E6E6

    # Border weight/color without explicit line_style promotes None -> Continuous
    wb.apply_style_range(
        "Sheet1",
        0,
        0,
        0,
        0,
        '{"borders": {"bottom": {"weight": "medium", "color_rgb": "#008000"}}}',
    )
    a1_borders = json.loads(wb.get_cell_style_json("Sheet1", 0, 0))["borders"]
    assert a1_borders["bottom"]["line_style"] == "continuous"
    assert a1_borders["bottom"]["weight"] == "medium"
    assert a1_borders["bottom"]["color_rgb"] == 0x008000



