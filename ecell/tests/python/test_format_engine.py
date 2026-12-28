import pytest

from hms_excel_core import PyWorkbook


def test_general_and_numeric_sections_with_color_and_conditions():
    wb = PyWorkbook()

    assert wb.format_preview(1234.567, "General") == ("1234.567", None)
    assert wb.format_preview(123456789012.0, "General") == ("1.23457E+11", None)
    assert wb.format_preview(1234.567, "#,##0.00") == ("1,234.57", None)

    four_sec = '#,##0.00_);[Red](#,##0.00);"-";@'
    assert wb.format_preview(-1234.5, four_sec) == ("(1,234.50)", 0xFF0000)
    assert wb.format_preview(0.0, four_sec) == ("-", None)
    assert wb.format_preview("Header", four_sec) == ("Header", None)

    cond = '[>=1000]#,##0"K";#,##0'
    assert wb.format_preview(2500, cond) == ("2,500K", None)
    assert wb.format_preview(250, cond) == ("250", None)

    assert wb.format_preview(15000, "#,##0,") == ("15", None)
    assert wb.format_preview(0.256, "0.0%") == ("25.6%", None)
    assert wb.format_preview(12345.6, "0.00E+00") == ("1.23E+04", None)
    assert wb.format_preview(0.5, "# ?/?") == (" 1/2", None)

    acct = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
    text, color = wb.format_preview(1234.5, acct)
    assert text == " $1,234.50 "
    assert color is None


def test_date_time_m_disambiguation_quoted_literals_and_1900_1904():
    wb = PyWorkbook()
    assert wb.get_date_1904() is False

    assert wb.format_preview(60, "yyyy-mm-dd") == ("1900-02-29", None)
    assert wb.format_preview(45620.5, "dd/mm/yyyy hh:mm") == ("24/11/2024 12:00", None)
    assert wb.format_preview(1.5, "[h]:mm:ss") == ("36:00:00", None)
    assert wb.format_preview(12.345, '0.00 "USD"') == ("12.35 USD", None)

    wb.set_cell_input("Sheet1", 0, 0, '=TEXT(12.345, "0.00 ""USD""")')
    wb.set_cell_input("Sheet1", 0, 1, '=TEXT(60, "yyyy-mm-dd")')
    wb.set_cell_input("Sheet1", 0, 2, "=DATE(1904, 3, 1)")
    assert wb.get_cell_value("Sheet1", 0, 0) == "12.35 USD"
    assert wb.get_cell_value("Sheet1", 0, 1) == "1900-02-29"
    assert wb.get_cell_value("Sheet1", 0, 2) == 1522.0

    wb.set_date_1904(True)
    assert wb.get_date_1904() is True
    assert wb.format_preview(60, "yyyy-mm-dd") == ("1904-03-01", None)
    assert wb.get_cell_value("Sheet1", 0, 1) == "1904-03-01"
    assert wb.get_cell_value("Sheet1", 0, 2) == 60.0


def test_manual_calc_mode_defers_recalc_until_recalculate():
    wb = PyWorkbook()
    assert wb.get_calc_mode() == "auto"

    wb.set_cell_input("Sheet1", 0, 0, "5")
    wb.set_cell_input("Sheet1", 0, 1, "=A1*2")
    assert wb.get_cell_display("Sheet1", 0, 1) == "10"

    wb.set_calc_mode("manual")
    assert wb.get_calc_mode() == "manual"

    wb.set_cell_input("Sheet1", 0, 0, "10")
    assert wb.get_cell_display("Sheet1", 0, 1) == "10"

    wb.recalculate()
    assert wb.get_cell_display("Sheet1", 0, 1) == "20"

    # Undo/redo and set_range_inputs also respect manual mode
    wb.set_range_inputs("Sheet1", [(0, 0, "25")])
    assert wb.get_cell_display("Sheet1", 0, 1) == "20"
    wb.undo()
    assert wb.get_cell_display("Sheet1", 0, 1) == "20"
    wb.redo()
    assert wb.get_cell_display("Sheet1", 0, 1) == "20"
    wb.recalculate()
    assert wb.get_cell_display("Sheet1", 0, 1) == "50"

    with pytest.raises(ValueError):
        wb.set_calc_mode("invalid_mode")

    # Sheet mutations (add/rename/delete) also defer recalc in manual mode until recalculate()
    wb.set_cell_input("Sheet1", 0, 2, "=RefSheet!A1+1")
    wb.recalculate()
    assert wb.get_cell_value("Sheet1", 0, 2) == "#REF!"

    wb.add_sheet("RefSheet")
    wb.set_cell_input("RefSheet", 0, 0, "41")
    assert wb.get_cell_value("Sheet1", 0, 2) == "#REF!"
    wb.recalculate()
    assert wb.get_cell_value("Sheet1", 0, 2) == 42.0

    # The formula follows the new name, as in Excel
    wb.rename_sheet("RefSheet", "MovedSheet")
    assert wb.get_cell_value("Sheet1", 0, 2) == 42.0
    wb.set_cell_input("MovedSheet", 0, 0, "50")
    assert wb.get_cell_value("Sheet1", 0, 2) == 42.0
    wb.recalculate()
    assert wb.get_cell_value("Sheet1", 0, 2) == 51.0

    wb.undo()
    wb.undo()
    assert wb.get_cell_value("Sheet1", 0, 2) == 51.0
    wb.recalculate()
    assert wb.get_cell_value("Sheet1", 0, 2) == 42.0

    wb.delete_sheet("RefSheet")
    assert wb.get_cell_value("Sheet1", 0, 2) == 42.0
    wb.recalculate()
    assert wb.get_cell_value("Sheet1", 0, 2) == "#REF!"


def test_review_regressions_utf8_leading_decimal_fixed_den_and_elapsed():
    wb = PyWorkbook()
    assert wb.format_preview(12.34, "0.00 a€") == ("12.34 a€", None)
    # Excel 16: `g` is an era token that renders empty in TEXT(12.34, "gä€€")
    assert wb.format_preview(12.34, "gä€€") == ("ä€€", None)
    assert wb.format_preview(12.34, ".00") == ("12.34", None)
    assert wb.format_preview(-12.34, ".00") == ("-12.34", None)
    assert wb.format_preview(0.34, ".00") == (".34", None)
    assert wb.format_preview(0.3, "# ?/10") == (" 3/10", None)
    assert wb.format_preview(2_958_465.0, "[h]:mm:ss") == ("71003160:00:00", None)
    # Past the last serial (9999-12-31) Excel 16 TEXT() gives #VALUE!, so there is no preview
    assert wb.format_preview(2_958_466.0, "[h]:mm:ss") == ("", None)
