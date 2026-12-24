import math
import pytest

from hms_excel_core import MAX_COLS, MAX_ROWS, PyWorkbook


def test_pyworkbook_sparse_edit_and_undo_redo():
    wb = PyWorkbook()
    assert wb.sheet_names() == ["Sheet1"]
    assert not wb.can_undo()
    assert not wb.can_redo()
    assert wb.used_range("Sheet1") is None

    wb.set_cell_input("Sheet1", 0, 0, "10")
    assert wb.get_cell_display("Sheet1", 0, 0) == "10"
    assert wb.get_cell_raw("Sheet1", 0, 0) == "10"
    assert wb.can_undo()
    assert not wb.can_redo()

    wb.set_cell_input("Sheet1", 0, 0, "20")
    assert wb.get_cell_display("Sheet1", 0, 0) == "20"

    # Sparse bottom-right corner XFD1048576
    wb.set_cell_input("Sheet1", 1_048_575, 16_383, "Corner")
    assert wb.get_cell_display("Sheet1", 1_048_575, 16_383) == "Corner"
    assert wb.used_range("Sheet1") == ((0, 0), (1_048_575, 16_383))

    assert wb.undo() is True
    assert wb.get_cell_display("Sheet1", 1_048_575, 16_383) == ""
    assert wb.used_range("Sheet1") == ((0, 0), (0, 0))
    assert wb.can_redo()

    assert wb.undo() is True
    assert wb.get_cell_display("Sheet1", 0, 0) == "10"

    assert wb.redo() is True
    assert wb.get_cell_display("Sheet1", 0, 0) == "20"

    # Sheet operations and last-sheet guard
    wb.add_sheet("Data")
    assert wb.sheet_names() == ["Sheet1", "Data"]

    with pytest.raises(ValueError):
        wb.add_sheet("data")  # duplicate case-insensitive

    with pytest.raises(ValueError):
        wb.add_sheet("Bad/Name")

    wb.rename_sheet("Data", "Summary")
    assert wb.sheet_names() == ["Sheet1", "Summary"]

    wb.delete_sheet("Summary")
    assert wb.sheet_names() == ["Sheet1"]

    with pytest.raises(ValueError):
        wb.delete_sheet("Sheet1")
    assert wb.sheet_names() == ["Sheet1"]


def test_pyworkbook_literal_parsing_and_formula_placeholder():
    wb = PyWorkbook()

    wb.set_cell_input("Sheet1", 0, 0, "true")
    wb.set_cell_input("Sheet1", 1, 0, "FALSE")
    wb.set_cell_input("Sheet1", 2, 0, "3.5")
    wb.set_cell_input("Sheet1", 3, 0, "NaN")
    wb.set_cell_input("Sheet1", 4, 0, "inf")
    wb.set_cell_input("Sheet1", 5, 0, "=A1+1")
    wb.set_cell_input("Sheet1", 6, 0, "Tiếng Việt")

    assert wb.get_cell_display("Sheet1", 0, 0) == "TRUE"
    assert wb.get_cell_display("Sheet1", 1, 0) == "FALSE"
    assert wb.get_cell_display("Sheet1", 2, 0) == "3.5"
    assert wb.get_cell_display("Sheet1", 3, 0) == "NaN"
    assert wb.get_cell_display("Sheet1", 4, 0) == "inf"
    assert wb.get_cell_raw("Sheet1", 5, 0) == "=A1+1"
    assert wb.get_cell_display("Sheet1", 5, 0) == "2"
    assert wb.get_cell_display("Sheet1", 6, 0) == "Tiếng Việt"

    expected_errors = [
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
    ]
    for idx, err in enumerate(expected_errors):
        wb.set_cell_input("Sheet1", idx, 1, err)
        assert wb.get_cell_display("Sheet1", idx, 1) == err

    wb.set_cell_input("Sheet1", 6, 0, "")
    assert wb.get_cell_display("Sheet1", 6, 0) == ""
    assert wb.get_cell_raw("Sheet1", 6, 0) == ""


def test_pyworkbook_bounds_and_axis_dimensions():
    wb = PyWorkbook()
    assert MAX_ROWS == 1_048_576
    assert MAX_COLS == 16_384

    for bad_row, bad_col in [(MAX_ROWS, 0), (0, MAX_COLS)]:
        with pytest.raises(ValueError):
            wb.set_cell_input("Sheet1", bad_row, bad_col, "x")
        with pytest.raises(ValueError):
            wb.get_cell_display("Sheet1", bad_row, bad_col)
        with pytest.raises(ValueError):
            wb.get_cell_raw("Sheet1", bad_row, bad_col)

    with pytest.raises(ValueError):
        wb.set_col_width("Sheet1", MAX_COLS, 80.0)
    with pytest.raises(ValueError):
        wb.get_col_width("Sheet1", MAX_COLS)
    with pytest.raises(ValueError):
        wb.set_row_height("Sheet1", MAX_ROWS, 30.0)
    with pytest.raises(ValueError):
        wb.get_row_height("Sheet1", MAX_ROWS)

    default_w = wb.get_col_width("Sheet1", 5)
    default_h = wb.get_row_height("Sheet1", 5)
    assert default_w > 0
    assert default_h > 0

    wb.set_col_width("Sheet1", 5, 110.0)
    wb.set_row_height("Sheet1", 5, 36.0)
    assert wb.get_col_width("Sheet1", 5) == 110.0
    assert wb.get_row_height("Sheet1", 5) == 36.0

    wb.undo()
    assert wb.get_row_height("Sheet1", 5) == default_h
    wb.undo()
    assert wb.get_col_width("Sheet1", 5) == default_w

    with pytest.raises(ValueError):
        wb.set_col_width("Sheet1", 0, -1.0)
    with pytest.raises(ValueError):
        wb.set_row_height("Sheet1", 0, math.nan)


def test_pyworkbook_set_range_inputs_and_iter_non_empty_cells():
    wb = PyWorkbook()
    wb.set_range_inputs(
        "Sheet1",
        [
            (0, 0, "10"),
            (1, 0, "TRUE"),
            (2, 0, "Text"),
            (MAX_ROWS - 1, MAX_COLS - 1, "=A1*3"),
        ],
    )
    items = wb.iter_non_empty_cells("Sheet1", 0, 0, MAX_ROWS - 1, MAX_COLS - 1)
    assert items == [
        (0, 0, "10", 10.0),
        (1, 0, "TRUE", None),
        (2, 0, "Text", None),
        (MAX_ROWS - 1, MAX_COLS - 1, "30", 30.0),
    ]

    assert wb.undo() is True
    assert wb.used_range("Sheet1") is None
    assert wb.redo() is True
    assert wb.get_cell_display("Sheet1", MAX_ROWS - 1, MAX_COLS - 1) == "30"
