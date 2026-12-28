import hms_excel_core
from hms_excel_core import PyWorkbook


def test_precedence_and_string_concat():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "=1+2*3^2")
    wb.set_cell_input("Sheet1", 0, 1, '="A"&(1+2)')
    wb.set_cell_input("Sheet1", 0, 2, "=10/0")

    assert wb.get_cell_formula("Sheet1", 0, 0) == "=1+2*3^2"
    assert wb.get_cell_value("Sheet1", 0, 0) == 19.0
    assert wb.get_cell_display("Sheet1", 0, 0) == "19"

    assert wb.get_cell_value("Sheet1", 0, 1) == "A3"
    assert wb.get_cell_display("Sheet1", 0, 1) == "A3"

    assert wb.get_cell_value("Sheet1", 0, 2) == "#DIV/0!"
    assert wb.get_cell_display("Sheet1", 0, 2) == "#DIV/0!"


def test_diamond_dag_recalc_single_pass():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "2")
    wb.set_cell_input("Sheet1", 0, 1, "=A1*3")
    wb.set_cell_input("Sheet1", 0, 2, "=A1+5")
    wb.set_cell_input("Sheet1", 0, 3, "=B1+C1")
    assert wb.get_cell_value("Sheet1", 0, 3) == 13.0

    wb.set_cell_input("Sheet1", 0, 0, "10")
    assert wb.get_cell_value("Sheet1", 0, 1) == 30.0
    assert wb.get_cell_value("Sheet1", 0, 2) == 15.0
    assert wb.get_cell_value("Sheet1", 0, 3) == 45.0
    assert wb.last_eval_count("Sheet1", 0, 3) == 1


def test_circular_reference_keeps_cached_values_without_hang():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "=B1+1")
    wb.set_cell_input("Sheet1", 0, 1, "=A1+1")
    wb.recalculate()

    # Excel 16 (iterate off): A1 keeps the value it had before the cycle closed, B1 aborts to 0
    assert wb.get_cell_value("Sheet1", 0, 0) == 1.0
    assert wb.get_cell_value("Sheet1", 0, 1) == 0.0
    assert wb.has_circular_ref("Sheet1", 0, 0) is True
    assert wb.has_circular_ref("Sheet1", 0, 1) is True


def test_cross_sheet_and_vlookup_index_match():
    wb = PyWorkbook()
    wb.add_sheet("Sheet2")
    wb.set_cell_input("Sheet2", 0, 0, "10")
    wb.set_cell_input("Sheet2", 0, 1, "Alpha")
    wb.set_cell_input("Sheet2", 1, 0, "20")
    wb.set_cell_input("Sheet2", 1, 1, "Beta")
    wb.set_cell_input("Sheet2", 2, 0, "30")
    wb.set_cell_input("Sheet2", 2, 1, "Gamma")

    wb.set_cell_input("Sheet1", 0, 0, "=VLOOKUP(20, Sheet2!A1:B3, 2, FALSE)")
    wb.set_cell_input("Sheet1", 0, 1, "=INDEX(Sheet2!B1:B3, MATCH(30, Sheet2!A1:A3, 0))")
    wb.set_cell_input("Sheet1", 0, 2, "=IF(A1=\"Beta\", SUM(Sheet2!A1:A3), 0)")
    wb.set_cell_input("Sheet1", 0, 3, "=ROUND(AVERAGE(Sheet2!A1:A3)/7, 2)")
    wb.set_cell_input("Sheet1", 0, 4, '=LEFT(MID(TRIM("  Excel   Core "), 1, 5), 3)')

    assert wb.get_cell_value("Sheet1", 0, 0) == "Beta"
    assert wb.get_cell_value("Sheet1", 0, 1) == "Gamma"
    assert wb.get_cell_value("Sheet1", 0, 2) == 60.0
    assert wb.get_cell_value("Sheet1", 0, 3) == 2.86
    assert wb.get_cell_value("Sheet1", 0, 4) == "Exc"


def test_1900_leap_year_serial_and_invalid_bounds():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "=DATE(1900, 2, 29)")
    wb.set_cell_input("Sheet1", 0, 1, "=DATE(1900, 3, 1)")
    wb.set_cell_input("Sheet1", 0, 2, "=DATE(1899, 12, 31)")
    wb.set_cell_input("Sheet1", 0, 3, "=DATE(10000, 1, 1)")

    assert wb.get_cell_value("Sheet1", 0, 0) == 60.0
    assert wb.get_cell_value("Sheet1", 0, 1) == 61.0
    # Excel 16 adds 1900 to years 0..1899, so DATE(1899, 12, 31) is 3799-12-31
    assert wb.get_cell_value("Sheet1", 0, 2) == 693962.0
    assert wb.get_cell_value("Sheet1", 0, 3) == "#NUM!"


def test_py_undo_redo_sheet_ops_and_shift_formula():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, "=RefSheet!A1+5")
    assert wb.get_cell_value("Sheet1", 0, 0) == "#REF!"

    wb.add_sheet("RefSheet")
    wb.set_cell_input("RefSheet", 0, 0, "10")
    assert wb.get_cell_value("Sheet1", 0, 0) == 15.0

    # The formula follows the new name, as in Excel
    wb.rename_sheet("RefSheet", "OtherSheet")
    assert wb.get_cell_formula("Sheet1", 0, 0) == "=OtherSheet!A1+5"
    assert wb.get_cell_value("Sheet1", 0, 0) == 15.0

    wb.undo()
    assert wb.get_cell_formula("Sheet1", 0, 0) == "=RefSheet!A1+5"
    assert wb.get_cell_value("Sheet1", 0, 0) == 15.0

    wb.delete_sheet("RefSheet")
    assert wb.get_cell_value("Sheet1", 0, 0) == "#REF!"

    wb.undo()
    assert wb.get_cell_value("Sheet1", 0, 0) == 15.0

    wb.redo()
    assert wb.get_cell_value("Sheet1", 0, 0) == "#REF!"

    assert hms_excel_core.shift_formula("=A1+$B1+C$1+$D$1", 2, 1) == "=B3+$B3+D$1+$D$1"
    assert PyWorkbook.shift_formula("=A1", -1, 0) == "=#REF!"
