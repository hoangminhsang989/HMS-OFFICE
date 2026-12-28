use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SheetMutCommand};
use hms_excel_core::formula::{eval_workbook_dirty, parse_formula, shift_formula};
use hms_excel_core::grid::{CellCoord, CellValue, ExcelError, Workbook};

#[test]
fn test_precedence_and_string_concat() {
    assert!(parse_formula("=1+2*3^2").is_ok());

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "=1+2*3^2").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=\"A\"&(1+2)").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "=10/0").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=-2^2").unwrap();
    wb.set_cell_input("Sheet1", 0, 4, "=2^-2").unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "=50%*4").unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "=1<2").unwrap();
    wb.set_cell_input("Sheet1", 0, 7, "=\"abc\"=\"ABC\"")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 8, "=1=\"1\"").unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(19.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("A3".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Number(0.25)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 6).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 7).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 8).unwrap(),
        CellValue::Bool(false)
    );
}

#[test]
fn test_diamond_dag_recalc_single_pass() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "2").unwrap(); // A1 = 2
    wb.set_cell_input("Sheet1", 0, 1, "=A1*3").unwrap(); // B1 = 6
    wb.set_cell_input("Sheet1", 0, 2, "=A1+5").unwrap(); // C1 = 7
    wb.set_cell_input("Sheet1", 0, 3, "=B1+C1").unwrap(); // D1 = 13

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(13.0)
    );

    // Update A1 = 10 -> B1 = 30, C1 = 15, D1 = 45 in a single topological pass
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(15.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(45.0)
    );
    assert_eq!(wb.last_eval_count("Sheet1", 0, 1).unwrap(), 1);
    assert_eq!(wb.last_eval_count("Sheet1", 0, 2).unwrap(), 1);
    assert_eq!(wb.last_eval_count("Sheet1", 0, 3).unwrap(), 1);
}

#[test]
fn test_circular_reference_returns_error_without_hang() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "=B1+1").unwrap(); // A1
    wb.set_cell_input("Sheet1", 0, 1, "=A1+1").unwrap(); // B1
    wb.set_cell_input("Sheet1", 0, 2, "=A1+10").unwrap(); // C1 downstream
    wb.set_cell_input("Sheet1", 0, 3, "=D1+1").unwrap(); // D1 self-cycle
    wb.recalculate();

    // P49-T01/T02 & P50-T01 (`EXCEL.EXE 20468` `0x0054f632`,
    // `ev_5a9cb2255ba8ed664d8999f7ba85a0877b26c824e9a6df8a837cf2071f29d5bc`):
    // In `CalcMode::Auto` (`iterate == false`), `A1 = "=B1+1"` first evaluates cleanly to `1.0`
    // while `B1` is empty; entering `B1 = "=A1+1"` forms a runtime cycle so recalc preserves
    // `A1`'s cached `1.0` and initializes `B1` to `0.0`; downstream `C1 = "=A1+10"` reads active
    // circular cell `A1` and aborts to `0.0` (without `has_circular_ref`), self-cyclic
    // `D1 = "=D1+1"` aborts to `0.0`, while `has_circular_ref == true` on cyclic cells.
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(0.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(0.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(0.0)
    );

    assert!(wb.has_circular_ref("Sheet1", 0, 0).unwrap());
    assert!(wb.has_circular_ref("Sheet1", 0, 1).unwrap());
    assert!(!wb.has_circular_ref("Sheet1", 0, 2).unwrap());
    assert!(wb.has_circular_ref("Sheet1", 0, 3).unwrap());

    // Break cycle A1 <-> B1 by replacing B1 with literal 5
    wb.set_cell_input("Sheet1", 0, 1, "5").unwrap();
    assert!(!wb.has_circular_ref("Sheet1", 0, 0).unwrap());
    assert!(!wb.has_circular_ref("Sheet1", 0, 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(6.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(16.0)
    );
}

#[test]
fn test_cross_sheet_and_vlookup_index_match() {
    let mut wb = Workbook::new();
    wb.add_sheet_direct("Data Sheet").unwrap();
    wb.set_cell_input("Data Sheet", 0, 0, "101").unwrap();
    wb.set_cell_input("Data Sheet", 0, 1, "Widget").unwrap();
    wb.set_cell_input("Data Sheet", 1, 0, "102").unwrap();
    wb.set_cell_input("Data Sheet", 1, 1, "Gadget").unwrap();
    wb.set_cell_input("Data Sheet", 2, 0, "103").unwrap();
    wb.set_cell_input("Data Sheet", 2, 1, "Gizmo").unwrap();

    wb.set_cell_input("Sheet1", 0, 0, "102").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=VLOOKUP(A1, 'Data Sheet'!A1:B3, 2, FALSE)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        0,
        2,
        "=INDEX('Data Sheet'!B1:B3, MATCH(103, 'Data Sheet'!A1:A3, 0))",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=IF(A1=102, SUM('Data Sheet'!A1:A3), 0)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 4, "=AVERAGE('Data Sheet'!A1:A3)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "=ROUND(AVERAGE('Data Sheet'!A1:A3)/3, 2)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        0,
        6,
        "=LEFT(TRIM(\"  hello   world  \"), 5)&\"-\"&MID(\"abcdef\", 2, 3)",
    )
    .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Gadget".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Text("Gizmo".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(306.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Number(102.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(34.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 6).unwrap(),
        CellValue::Text("hello-bcd".to_string())
    );
}

#[test]
fn test_1900_leap_year_serial_and_invalid_bounds() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "=DATE(1900, 1, 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=DATE(1900, 2, 29)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "=DATE(1900, 3, 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=DATE(1899, 12, 31)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 11, "=DATE(-1, 12, 31)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 4, "=DATE(10000, 1, 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "=DATE(9999, 12, 31)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "=YEAR(60)").unwrap();
    wb.set_cell_input("Sheet1", 0, 7, "=MONTH(60)").unwrap();
    wb.set_cell_input("Sheet1", 0, 8, "=DAY(60)").unwrap();
    wb.set_cell_input("Sheet1", 0, 9, "=DAY(-1)").unwrap();
    wb.set_cell_input("Sheet1", 0, 10, "=YEAR(2958466)")
        .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(60.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(61.0)
    );
    // Excel 16 DATE(0..=1899, m, d) adds 1900 -> DATE(1899, 12, 31) == 3799-12-31 (693962)
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(693_962.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 11).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(2_958_465.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 6).unwrap(),
        CellValue::Number(1900.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 7).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 8).unwrap(),
        CellValue::Number(29.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 9).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 10).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
}

#[test]
fn test_shift_formula_relative_absolute_and_bounds() {
    assert_eq!(shift_formula("=A1+B$1+$C1+$D$1", 1, 2), "=C2+D$1+$C2+$D$1");
    assert_eq!(shift_formula("=SUM(A1:B$5)", 2, 1), "=SUM(B3:C$5)");
    assert_eq!(
        shift_formula("=IF(A1=\"A1\", LOG10(B1), \"B2\")", 1, 1),
        "=IF(B2=\"A1\", LOG10(C2), \"B2\")"
    );
    assert_eq!(shift_formula("=A1+B2", -1, 0), "=#REF!+B1");
    assert_eq!(shift_formula("=XFD1048576", 1, 0), "=#REF!");
    assert_eq!(
        shift_formula("='My Sheet'!$A1+Sheet2!B2", 1, 1),
        "='My Sheet'!$A2+Sheet2!C3"
    );
    assert_eq!(shift_formula("plain text A1", 1, 1), "plain text A1");
}

#[test]
fn test_ref_operators_union_intersect_3d_and_sparse_col() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "1").unwrap(); // A1
    wb.set_cell_input("Sheet1", 1, 0, "2").unwrap(); // A2
    wb.set_cell_input("Sheet1", 1, 1, "10").unwrap(); // B2
    wb.set_cell_input("Sheet1", 2, 1, "20").unwrap(); // B3
    wb.set_cell_input("Sheet1", 2, 2, "30").unwrap(); // C3

    // Place formula assertions in cols D..H (away from col B so `=SUM(B:B)` isn't tainted by `#NULL!`)
    // Intersection A1:C3 B2:D4 => B2:C3 => 10 + 20 + 30 = 60
    wb.set_cell_input("Sheet1", 4, 3, "=SUM(A1:C3 B2:D4)")
        .unwrap();
    // Disjoint intersection => #NULL!
    wb.set_cell_input("Sheet1", 4, 4, "=SUM(A1:A2 C1:C2)")
        .unwrap();
    // Union => 1 + 2 + 30 = 33
    wb.set_cell_input("Sheet1", 4, 5, "=SUM((A1:A2, C3))")
        .unwrap();
    // Whole column sparse sum
    wb.set_cell_input("Sheet1", 4, 6, "=SUM(B:B)").unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 3).unwrap(),
        CellValue::Number(60.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 4).unwrap(),
        CellValue::Error(ExcelError::Null)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 5).unwrap(),
        CellValue::Number(33.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 6).unwrap(),
        CellValue::Number(30.0)
    );

    // 3D sheet sum across Sheet1:Sheet3
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.add_sheet_direct("Sheet3").unwrap();
    wb.set_cell_input("Sheet2", 0, 0, "5").unwrap();
    wb.set_cell_input("Sheet3", 0, 0, "7").unwrap();
    wb.set_cell_input("Sheet1", 4, 7, "=SUM(Sheet1:Sheet3!A1)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 7).unwrap(),
        CellValue::Number(13.0)
    );
}

#[test]
fn test_undo_redo_and_sheet_ops_recalculate() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let a1 = CellCoord::from_a1("A1").unwrap();
    let b1 = CellCoord::from_a1("B1").unwrap();

    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a1, "=Other!A1*2")),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // Add referenced sheet
    history
        .execute(Box::new(SheetMutCommand::add("Other")), &mut wb)
        .unwrap();
    history
        .execute(Box::new(SetRangeCommand::single("Other", a1, "7")), &mut wb)
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(14.0)
    );

    // The formula follows the new name, as in Excel
    history
        .execute(Box::new(SheetMutCommand::rename("Other", "Moved")), &mut wb)
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(14.0)
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_record(a1).unwrap().formula,
        Some("=Moved!A1*2".to_string())
    );

    // Undo rename -> restores 14.0
    history.undo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(14.0)
    );

    // Undo Other!A1=7 -> Other!A1 is empty -> 0.0
    history.undo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(0.0)
    );

    // Redo Other!A1=7 -> 14.0
    history.redo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(14.0)
    );

    // Local cell B1 on Sheet1
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", b1, "=A1+1")),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(15.0)
    );
}

#[test]
fn test_all_60_plus_core_functions_smoke() {
    let mut wb = Workbook::new();
    // Seed range A1:C4
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "20").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "30").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "apple").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "banana").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "apricot").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "TRUE").unwrap();

    let cases: Vec<(&str, CellValue)> = vec![
        ("=SUM(A1:A3)", CellValue::Number(60.0)),
        ("=SUMIF(B1:B3, \"ap*\", A1:A3)", CellValue::Number(40.0)),
        (
            "=SUMIFS(A1:A3, B1:B3, \"ap*\", A1:A3, \">15\")",
            CellValue::Number(30.0),
        ),
        ("=AVERAGE(A1:A3)", CellValue::Number(20.0)),
        ("=AVERAGEIF(B1:B3, \"ap*\", A1:A3)", CellValue::Number(20.0)),
        ("=COUNT(A1:B4)", CellValue::Number(3.0)),
        ("=COUNTA(A1:B4)", CellValue::Number(7.0)),
        ("=COUNTBLANK(A1:B4)", CellValue::Number(1.0)),
        ("=COUNTIF(B1:B3, \"ap*\")", CellValue::Number(2.0)),
        (
            "=COUNTIFS(B1:B3, \"ap*\", A1:A3, \">=10\")",
            CellValue::Number(2.0),
        ),
        ("=MIN(A1:A3)", CellValue::Number(10.0)),
        ("=MAX(A1:A3)", CellValue::Number(30.0)),
        ("=ROUND(2.5, 0)", CellValue::Number(3.0)),
        ("=ROUNDUP(2.1, 0)", CellValue::Number(3.0)),
        ("=ROUNDDOWN(-2.9, 0)", CellValue::Number(-2.0)),
        ("=INT(-2.1)", CellValue::Number(-3.0)),
        ("=TRUNC(-2.9)", CellValue::Number(-2.0)),
        ("=MOD(-3, 2)", CellValue::Number(1.0)),
        ("=ABS(-42)", CellValue::Number(42.0)),
        ("=SQRT(81)", CellValue::Number(9.0)),
        ("=POWER(2, 10)", CellValue::Number(1024.0)),
        ("=ROUND(EXP(0), 5)", CellValue::Number(1.0)),
        ("=ROUND(LN(1), 5)", CellValue::Number(0.0)),
        ("=LOG(8, 2)", CellValue::Number(3.0)),
        ("=LOG10(1000)", CellValue::Number(3.0)),
        ("=SIGN(-5)", CellValue::Number(-1.0)),
        ("=ROUND(PI()*100, 0)", CellValue::Number(314.0)),
        ("=IF(TRUE, 1, 1/0)", CellValue::Number(1.0)),
        ("=IFS(FALSE, 1, TRUE, 2)", CellValue::Number(2.0)),
        ("=IFERROR(1/0, 99)", CellValue::Number(99.0)),
        ("=IFNA(#N/A, 77)", CellValue::Number(77.0)),
        (
            "=SWITCH(2, 1, \"one\", 2, \"two\", \"other\")",
            CellValue::Text("two".to_string()),
        ),
        ("=AND(TRUE, 1, TRUE)", CellValue::Bool(true)),
        ("=OR(FALSE, 0, TRUE)", CellValue::Bool(true)),
        ("=NOT(FALSE)", CellValue::Bool(true)),
        ("=XOR(TRUE, TRUE, TRUE)", CellValue::Bool(true)),
        ("=TRUE()", CellValue::Bool(true)),
        ("=FALSE()", CellValue::Bool(false)),
        ("=HLOOKUP(10, A1:A3, 2, FALSE)", CellValue::Number(20.0)),
        (
            "=CHOOSE(2, \"a\", \"b\", \"c\")",
            CellValue::Text("b".to_string()),
        ),
        ("=ROW(C5)", CellValue::Number(5.0)),
        ("=COLUMN(C5)", CellValue::Number(3.0)),
        ("=ROWS(A1:C4)", CellValue::Number(4.0)),
        ("=COLUMNS(A1:C4)", CellValue::Number(3.0)),
        (
            "=RIGHT(\"Tiếng Việt\", 4)",
            CellValue::Text("Việt".to_string()),
        ),
        ("=LEN(\"Tiếng\")", CellValue::Number(5.0)),
        ("=CLEAN(\"a\"&\"b\")", CellValue::Text("ab".to_string())),
        ("=UPPER(\"tiếng\")", CellValue::Text("TIẾNG".to_string())),
        ("=LOWER(\"ABC\")", CellValue::Text("abc".to_string())),
        (
            "=PROPER(\"hello world\")",
            CellValue::Text("Hello World".to_string()),
        ),
        ("=CONCAT(B1:B2)", CellValue::Text("applebanana".to_string())),
        (
            "=CONCATENATE(\"hi\", \" \", \"there\")",
            CellValue::Text("hi there".to_string()),
        ),
        (
            "=TEXT(1234.5, \"#,##0.00\")",
            CellValue::Text("1,234.50".to_string()),
        ),
        ("=VALUE(\"42.5\")", CellValue::Number(42.5)),
        ("=FIND(\"p\", \"apple\")", CellValue::Number(2.0)),
        ("=SEARCH(\"AP*E\", \"Apple\")", CellValue::Number(1.0)),
        (
            "=SUBSTITUTE(\"foo bar foo\", \"foo\", \"baz\", 2)",
            CellValue::Text("foo bar baz".to_string()),
        ),
        ("=EXACT(\"Abc\", \"abc\")", CellValue::Bool(false)),
        ("=TODAY()>45000", CellValue::Bool(true)),
        ("=NOW()>=TODAY()", CellValue::Bool(true)),
        ("=TIME(12, 0, 0)", CellValue::Number(0.5)),
        ("=HOUR(0.5)", CellValue::Number(12.0)),
        ("=MINUTE(TIME(1, 25, 30))", CellValue::Number(25.0)),
        ("=SECOND(TIME(1, 25, 30))", CellValue::Number(30.0)),
        ("=WEEKDAY(DATE(1900, 1, 1), 1)", CellValue::Number(1.0)),
        ("=EDATE(DATE(2024, 1, 31), 1)", CellValue::Number(45351.0)),
        // EXCEL.EXE 0x00b8a3b8 -> 0x00baa342 -> 0x00bdc074 uses pure Gregorian leap (Feb 1900 = 28 days -> serial 59)
        ("=EOMONTH(DATE(1900, 2, 1), 0)", CellValue::Number(59.0)),
        ("=ISBLANK(A4)", CellValue::Bool(true)),
        ("=ISNUMBER(A1)", CellValue::Bool(true)),
        ("=ISTEXT(B1)", CellValue::Bool(true)),
        ("=ISLOGICAL(B4)", CellValue::Bool(true)),
        ("=ISERROR(1/0)", CellValue::Bool(true)),
        ("=ISNA(#N/A)", CellValue::Bool(true)),
        ("=SUM(INDEX(A1:B3, 0, 1))", CellValue::Number(60.0)),
        ("=COUNTIF(B1:B4, TRUE)", CellValue::Number(1.0)),
        ("=COUNTIF(B1:B4, \"TRUE\")", CellValue::Number(1.0)),
    ];

    for (idx, (formula, expected)) in cases.iter().enumerate() {
        let row = (idx + 10) as u32;
        wb.set_cell_input("Sheet1", row, 0, formula).unwrap();
        let actual = wb.get_cell_value("Sheet1", row, 0).unwrap();
        assert_eq!(
            actual, *expected,
            "Mismatch for formula {}: {}",
            idx, formula
        );
    }
}

#[test]
fn test_round_and_date_extreme_argument_overflow_guards() {
    let mut wb = Workbook::new();
    let cases: Vec<(&str, CellValue)> = vec![
        ("=ROUND(1, -3000000000)", CellValue::Number(0.0)),
        // Excel 16 (0x00af0af0 -> 0x004fe121): digits >= 2^31-1 clamp to 0x7fffffff and wrap 32-bit keep -> 0.0
        ("=ROUND(1, 3000000000)", CellValue::Number(0.0)),
        ("=ROUNDUP(1, 3000000000)", CellValue::Number(1.0)),
        ("=ROUNDDOWN(1, -3000000000)", CellValue::Number(0.0)),
        ("=TRUNC(1, -3000000000)", CellValue::Number(0.0)),
        ("=TRUNC(1.75, 3000000000)", CellValue::Number(1.75)),
        ("=DATE(2024, 1e20, 1)", CellValue::Error(ExcelError::Num)),
        ("=DATE(2024, 1, -1e20)", CellValue::Error(ExcelError::Num)),
        ("=DATE(2024, 1e18, 1)", CellValue::Error(ExcelError::Num)),
        ("=EDATE(1, 1e20)", CellValue::Error(ExcelError::Num)),
        ("=EDATE(1, -1e20)", CellValue::Error(ExcelError::Num)),
        ("=EOMONTH(1, 1e20)", CellValue::Error(ExcelError::Num)),
        ("=EOMONTH(1, -1e20)", CellValue::Error(ExcelError::Num)),
        ("=TIME(1e20, 0, 0)", CellValue::Error(ExcelError::Num)),
        ("=TIME(12, 1e18, 0)", CellValue::Error(ExcelError::Num)),
    ];

    for (idx, (formula, expected)) in cases.iter().enumerate() {
        let row = idx as u32;
        wb.set_cell_input("Sheet1", row, 0, formula).unwrap();
        let actual = wb.get_cell_value("Sheet1", row, 0).unwrap();
        assert_eq!(
            actual, *expected,
            "Mismatch for formula {}: {}",
            idx, formula
        );
    }
}

#[test]
fn test_shift_formula_structural_delete_and_cross_sheet() {
    use hms_excel_core::formula::shift_formula_structural;

    // Deleted single cell -> #REF!, deleted whole range -> #REF!, partial shrink preserves survivors
    assert_eq!(
        shift_formula_structural(
            "=A3+SUM(A3:A4)+SUM(A1:A5)",
            "Sheet1",
            "Sheet1",
            Some(4),
            None,
            -2,
            Some(2)
        ),
        "=#REF!+SUM(#REF!)+SUM(A1:A3)"
    );
    // Cross-sheet formula targeting TargetSheet shifts while local refs on Other stay untouched
    assert_eq!(
        shift_formula_structural(
            "=TargetSheet!$B$3+SUM('TargetSheet'!A1:TargetSheet!B4)+$B$3",
            "Other",
            "TargetSheet",
            Some(3),
            None,
            -1,
            Some(2)
        ),
        "=#REF!+SUM('TargetSheet'!A1:TargetSheet!B3)+$B$3"
    );
    // Spill operator # consumed cleanly when deleted
    assert_eq!(
        shift_formula_structural(
            "=SUM(Sheet1!A3#)+SUM(Sheet1!A3:A4#)",
            "Other",
            "Sheet1",
            Some(4),
            None,
            -2,
            Some(2)
        ),
        "=SUM(#REF!)+SUM(#REF!)"
    );
    // Whole-row & whole-col structural range shrinking and deleting
    assert_eq!(
        shift_formula_structural(
            "=SUM(B:D)+SUM(C:C)",
            "Sheet1",
            "Sheet1",
            None,
            Some(3),
            -1,
            Some(2)
        ),
        "=SUM(B:C)+SUM(#REF!)"
    );
    assert_eq!(
        shift_formula_structural(
            "=SUM(2:5)+SUM(3:3)",
            "Sheet1",
            "Sheet1",
            Some(3),
            None,
            -1,
            Some(2)
        ),
        "=SUM(2:4)+SUM(#REF!)"
    );
}

#[test]
fn test_hyperlink_formula_semantics_and_undoable_metadata() {
    use hms_excel_core::commands::{CommandHistory, SetHyperlinkCommand};
    use hms_excel_core::grid::{CellCoord, CellHyperlink};
    use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Dest").unwrap();
    wb.set_cell_input("Sheet1", 0, 9, "https://z1.example")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 9, "42").unwrap();

    let cases: Vec<(&str, CellValue)> = vec![
        (
            "=HYPERLINK(\"https://example.com\", \"Click\")",
            CellValue::Text("Click".to_string()),
        ),
        (
            "=HYPERLINK(\"https://example.com\")",
            CellValue::Text("https://example.com".to_string()),
        ),
        (
            "=HYPERLINK(\"#Dest!C4\", \"Jump\")",
            CellValue::Text("Jump".to_string()),
        ),
        ("=HYPERLINK(123)", CellValue::Text("123".to_string())),
        ("=HYPERLINK(123, 456)", CellValue::Number(456.0)),
        ("=HYPERLINK(TRUE, FALSE)", CellValue::Bool(false)),
        ("=HYPERLINK(\"\")", CellValue::Text(String::new())),
        (
            "=HYPERLINK(\"\", \"Empty\")",
            CellValue::Text("Empty".to_string()),
        ),
        (
            "=HYPERLINK(\"https://a\", \"\")",
            CellValue::Text(String::new()),
        ),
        (
            "=HYPERLINK(J1)",
            CellValue::Text("https://z1.example".to_string()),
        ),
        ("=HYPERLINK(J1, J2)", CellValue::Number(42.0)),
        ("=HYPERLINK(\"https://x\", Z99)", CellValue::Number(0.0)),
        ("=HYPERLINK(#N/A, \"x\")", CellValue::Error(ExcelError::Na)),
        ("=HYPERLINK(\"x\", #N/A)", CellValue::Error(ExcelError::Na)),
        (
            "=HYPERLINK(J1:J2, \"arr\")",
            CellValue::Text("arr".to_string()),
        ),
    ];
    for (idx, (formula, expected)) in cases.iter().enumerate() {
        let r = idx as u32;
        wb.set_cell_input("Sheet1", r, 0, formula).unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", r, 0).unwrap(),
            *expected,
            "formula: {formula}"
        );
    }
    // Array spill for J1:J2 verified in A15:A16 (plus dynamic link target on spilled cells)
    assert_eq!(
        wb.get_cell_value("Sheet1", 15, 0).unwrap(),
        CellValue::Text("arr".to_string())
    );
    assert_eq!(
        wb.get_cell_hyperlink("Sheet1", 14, 0).unwrap().as_deref(),
        Some("https://z1.example")
    );
    assert_eq!(
        wb.get_cell_hyperlink("Sheet1", 15, 0).unwrap().as_deref(),
        Some("42")
    );
    // Empty/invalid arity and large vector broadcast guards return #VALUE! without panicking
    wb.set_cell_input("Sheet1", 17, 0, "=HYPERLINK()").unwrap();
    wb.set_cell_input(
        "Sheet1",
        18,
        0,
        "=IF(J2=42, HYPERLINK(\"https://if.example\", \"Go\"), \"No\")",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 19, 0, "=HYPERLINK(B1:B20000, C1:Z1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 20, 0, "=HYPERLINK(\"https://err.example\", #N/A)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 17, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_hyperlink("Sheet1", 18, 0).unwrap().as_deref(),
        Some("https://if.example")
    );
    // When both arguments are multi-cell ranges (`B1:B20000`, `C1:Z1`), Excel 16 locks
    // `friendly_name` to `[0][0]` and spills `20000x1` from `A20`; `A21` obstructs it -> `#SPILL!`.
    assert_eq!(
        wb.get_cell_value("Sheet1", 19, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    assert_eq!(wb.get_cell_hyperlink("Sheet1", 20, 0).unwrap(), None);
    assert_eq!(
        wb.get_cell_hyperlink("Sheet1", 9, 0).unwrap().as_deref(),
        Some("https://z1.example")
    );

    // Undoable SetHyperlinkCommand + OOXML roundtrip
    let mut hist = CommandHistory::new();
    let coord = CellCoord::new(2, 2).unwrap();
    let link = CellHyperlink {
        target: "https://hms-ecell.example".to_string(),
        location: Some("Top".to_string()),
        display: Some("Homepage".to_string()),
        tooltip: Some("Visit".to_string()),
    };
    hist.execute(
        Box::new(SetHyperlinkCommand::new("Sheet1", coord, Some(link))),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_hyperlink("Sheet1", 2, 2).unwrap().as_deref(),
        Some("https://hms-ecell.example#Top")
    );
    assert_eq!(wb.list_cell_hyperlinks("Sheet1").unwrap().len(), 1);
    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.get_cell_hyperlink("Sheet1", 2, 2).unwrap(), None);
    hist.redo(&mut wb).unwrap();
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let reopened = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(
        reopened
            .get_cell_hyperlink("Sheet1", 2, 2)
            .unwrap()
            .as_deref(),
        Some("https://hms-ecell.example#Top")
    );
}
