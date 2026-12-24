from hms_excel_core import PyWorkbook


def test_xlookup_dynamic_arrays_and_chaining_py():
    wb = PyWorkbook()
    wb.set_range_inputs(
        "Sheet1",
        [
            (0, 0, "SKU"),
            (0, 1, "Dept"),
            (0, 2, "Price"),
            (1, 0, "A10"),
            (1, 1, "Tools"),
            (1, 2, "25"),
            (2, 0, "B20"),
            (2, 1, "Parts"),
            (2, 2, "40"),
            (3, 0, "C30"),
            (3, 1, "Tools"),
            (3, 2, "15"),
        ],
    )

    wb.set_cell_input("Sheet1", 0, 4, '=XLOOKUP("B20", A:A, B:C)')
    assert wb.get_cell_value("Sheet1", 0, 4) == "Parts"
    assert wb.get_cell_value("Sheet1", 0, 5) == 40.0

    wb.set_cell_input("Sheet1", 2, 4, '=SORT(FILTER(A2:C4, B2:B4="Tools"), 3, 1)')
    assert wb.get_cell_value("Sheet1", 2, 4) == "C30"
    assert wb.get_cell_value("Sheet1", 2, 6) == 15.0
    assert wb.get_cell_value("Sheet1", 3, 4) == "A10"
    assert wb.get_cell_value("Sheet1", 3, 6) == 25.0

    wb.set_cell_input("Sheet1", 5, 4, "=SEQUENCE(2, 2, 10, 5)")
    assert wb.get_cell_value("Sheet1", 5, 4) == 10.0
    assert wb.get_cell_value("Sheet1", 6, 5) == 25.0


def test_let_lambda_higher_order_and_volatile_indirect_offset_py():
    wb = PyWorkbook()
    wb.set_range_inputs("Sheet1", [(0, 0, "10"), (1, 0, "20"), (2, 0, "30")])

    wb.set_cell_input("Sheet1", 0, 2, "=LET(f, LAMBDA(n, IF(n<=1, 1, n*f(n-1))), f(5))")
    assert wb.get_cell_value("Sheet1", 0, 2) == 120.0

    wb.set_cell_input("Sheet1", 1, 2, "=REDUCE(0, MAP(A1:A3, LAMBDA(x, x*2)), LAMBDA(a, b, a+b))")
    assert wb.get_cell_value("Sheet1", 1, 2) == 120.0

    wb.set_cell_input("Sheet1", 2, 2, "=BYROW({1,2;3,4}, LAMBDA(r, SUM(r)))")
    assert wb.get_cell_value("Sheet1", 2, 2) == 3.0
    assert wb.get_cell_value("Sheet1", 3, 2) == 7.0

    wb.set_cell_input("Sheet1", 4, 2, "=MAKEARRAY(2, 2, LAMBDA(r, c, r*10+c))")
    assert wb.get_cell_value("Sheet1", 4, 2) == 11.0
    assert wb.get_cell_value("Sheet1", 5, 3) == 22.0

    # INDIRECT / OFFSET volatile auto-recalc on precedent change
    wb.set_cell_input("Sheet1", 0, 4, "2")
    wb.set_cell_input("Sheet1", 0, 5, '=INDIRECT("A"&E1)')
    wb.set_cell_input("Sheet1", 1, 5, "=SUM(OFFSET(A1, 0, 0, E1, 1))")
    assert wb.get_cell_value("Sheet1", 0, 5) == 20.0
    assert wb.get_cell_value("Sheet1", 1, 5) == 30.0

    wb.set_cell_input("Sheet1", 1, 0, "99")
    assert wb.get_cell_value("Sheet1", 0, 5) == 99.0
    assert wb.get_cell_value("Sheet1", 1, 5) == 109.0


def test_modern_text_functions_py():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 0, 0, '=TEXTSPLIT("alpha|beta;gamma", "|", ";")')
    assert wb.get_cell_value("Sheet1", 0, 0) == "alpha"
    assert wb.get_cell_value("Sheet1", 0, 1) == "beta"
    assert wb.get_cell_value("Sheet1", 1, 0) == "gamma"
    assert wb.get_cell_value("Sheet1", 1, 1) == "#N/A"

    wb.set_cell_input("Sheet1", 3, 0, '=TEXTBEFORE("one/two/three", "/", -1)')
    wb.set_cell_input("Sheet1", 3, 1, '=TEXTAFTER("one/two/three", "/", 1)')
    wb.set_cell_input("Sheet1", 3, 2, '=TEXTJOIN("-", TRUE, {"a", "", "b"})')
    wb.set_cell_input("Sheet1", 3, 3, '=NUMBERVALUE("2 500,75%", ",", " ")')
    wb.set_cell_input("Sheet1", 3, 4, "=DOLLAR(-42.5, 2)")
    wb.set_cell_input("Sheet1", 3, 5, "=BAHTTEXT(100)")
    assert wb.get_cell_value("Sheet1", 3, 0) == "one/two"
    assert wb.get_cell_value("Sheet1", 3, 1) == "two/three"
    assert wb.get_cell_value("Sheet1", 3, 2) == "a-b"
    assert wb.get_cell_value("Sheet1", 3, 3) == 25.0075
    assert wb.get_cell_value("Sheet1", 3, 4) == "($42.50)"
    assert wb.get_cell_value("Sheet1", 3, 5) == "หนึ่งร้อยบาทถ้วน"
