use hms_excel_core::commands::{
    CommandHistory, ResizeAxisCommand, SetRangeCommand, SheetMutCommand,
};
use hms_excel_core::grid::{
    col_to_letters, letters_to_col, CellCoord, CellValue, ExcelError, Workbook, Worksheet,
    DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT,
};
use hms_excel_core::{MAX_COLS, MAX_ROWS};

#[test]
fn test_a1_roundtrip_and_bounds() {
    let a1 = CellCoord::from_a1("A1").expect("A1 should parse");
    assert_eq!(a1, (0, 0));
    assert_eq!(a1.to_a1(), "A1");

    let z1 = CellCoord::from_a1("Z1").expect("Z1 should parse");
    assert_eq!(z1, (0, 25));
    assert_eq!(z1.to_a1(), "Z1");

    let aa1 = CellCoord::from_a1("AA1").expect("AA1 should parse");
    assert_eq!(aa1, (0, 26));
    assert_eq!(aa1.to_a1(), "AA1");

    let xfd = CellCoord::from_a1("XFD1048576").expect("XFD1048576 should parse");
    assert_eq!(xfd, (1_048_575, 16_383));
    assert_eq!(xfd.to_a1(), "XFD1048576");

    let lower = CellCoord::from_a1("xfd1048576").expect("lowercase A1 should parse");
    assert_eq!(lower, (1_048_575, 16_383));

    assert!(CellCoord::from_a1("XFE1").is_err());
    assert!(CellCoord::from_a1("A1048577").is_err());
    assert!(CellCoord::from_a1("A0").is_err());
    assert!(CellCoord::from_a1("A01").is_err());
    assert!(CellCoord::from_a1("").is_err());
    assert!(CellCoord::from_a1("1A").is_err());
    assert!(CellCoord::from_a1("A-1").is_err());
    assert!(CellCoord::from_a1("A 1").is_err());
    assert!(CellCoord::from_a1("$A$1").is_err());

    assert_eq!(letters_to_col("XFD").unwrap(), MAX_COLS - 1);
    assert!(letters_to_col("XFE").is_err());
    assert_eq!(col_to_letters(0), "A");
    assert_eq!(col_to_letters(26), "AA");
    assert_eq!(col_to_letters(MAX_COLS - 1), "XFD");

    assert!(CellCoord::new(MAX_ROWS, 0).is_err());
    assert!(CellCoord::new(0, MAX_COLS).is_err());
}

#[test]
fn test_sparse_xfd1048576_does_not_allocate_dense_rows() {
    let mut sheet = Worksheet::new("Sheet1");
    assert_eq!(sheet.allocated_chunk_count(), 0);
    assert_eq!(sheet.used_range(), None);

    let corner = CellCoord::new(1_048_575, 16_383).unwrap();
    sheet.set_value(corner, CellValue::Number(42.0));

    assert_eq!(sheet.allocated_chunk_count(), 1);
    assert_eq!(
        sheet.used_range(),
        Some(((1_048_575, 16_383), (1_048_575, 16_383)))
    );
    assert_eq!(sheet.get_value(corner), CellValue::Number(42.0));

    let origin = CellCoord::new(0, 0).unwrap();
    sheet.set_value(origin, CellValue::Text("Origin".to_string()));
    assert_eq!(sheet.allocated_chunk_count(), 2);
    assert_eq!(sheet.used_range(), Some(((0, 0), (1_048_575, 16_383))));

    sheet.set_value(corner, CellValue::Empty);
    assert_eq!(sheet.allocated_chunk_count(), 1);
    assert_eq!(sheet.used_range(), Some(((0, 0), (0, 0))));

    sheet.set_value(origin, CellValue::Empty);
    assert_eq!(sheet.allocated_chunk_count(), 0);
    assert_eq!(sheet.used_range(), None);
}

#[test]
fn test_undo_redo_set_range_and_sheet_ops() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
    assert!(!history.can_undo());
    assert!(!history.can_redo());

    let a1 = CellCoord::from_a1("A1").unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a1, "10")),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "10");

    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a1, "20")),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "20");
    assert!(history.can_undo());
    assert!(!history.can_redo());

    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "10");
    assert!(history.can_redo());

    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "20");

    // Resize axis undo/redo
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_col_width(0).unwrap(),
        DEFAULT_COL_WIDTH
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(0).unwrap(),
        DEFAULT_ROW_HEIGHT
    );

    history
        .execute(
            Box::new(ResizeAxisCommand::col_width("Sheet1", 0, Some(120.0))),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().get_col_width(0).unwrap(), 120.0);

    history.undo(&mut wb).unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_col_width(0).unwrap(),
        DEFAULT_COL_WIDTH
    );

    history.redo(&mut wb).unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().get_col_width(0).unwrap(), 120.0);

    // Sheet mutations: add -> populate -> rename -> delete -> undo -> redo
    history
        .execute(Box::new(SheetMutCommand::add("Data")), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Data"]);

    history
        .execute(Box::new(SetRangeCommand::single("Data", a1, "99")), &mut wb)
        .unwrap();

    history
        .execute(Box::new(SheetMutCommand::rename("Data", "Sales")), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sales"]);
    assert_eq!(wb.get_cell_display("Sales", 0, 0).unwrap(), "99");

    history
        .execute(Box::new(SheetMutCommand::delete("Sales")), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);

    // Undo delete restores sheet and its contents
    history.undo(&mut wb).unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Sales"]);
    assert_eq!(wb.get_cell_display("Sales", 0, 0).unwrap(), "99");

    // Redo delete removes sheet again, and failed last-sheet delete keeps redo/undo state intact
    history.redo(&mut wb).unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
    assert!(history
        .execute(Box::new(SheetMutCommand::delete("Sheet1")), &mut wb)
        .is_err());
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
    assert!(history.can_undo());
}

#[test]
fn test_literal_parsing_errors_and_shared_strings() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    let errors = [
        (ExcelError::Null, "#NULL!"),
        (ExcelError::Div0, "#DIV/0!"),
        (ExcelError::Value, "#VALUE!"),
        (ExcelError::Ref, "#REF!"),
        (ExcelError::Name, "#NAME?"),
        (ExcelError::Num, "#NUM!"),
        (ExcelError::Na, "#N/A"),
        (ExcelError::Spill, "#SPILL!"),
        (ExcelError::Calc, "#CALC!"),
    ];

    for (idx, (err, expected)) in errors.iter().enumerate() {
        assert_eq!(err.as_str(), *expected);
        let coord = CellCoord::new(idx as u32, 0).unwrap();
        history
            .execute(
                Box::new(SetRangeCommand::single("Sheet1", coord, *expected)),
                &mut wb,
            )
            .unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", idx as u32, 0).unwrap(),
            CellValue::Error(*err)
        );
        assert_eq!(
            wb.get_cell_display("Sheet1", idx as u32, 0).unwrap(),
            *expected
        );
    }

    // Booleans, finite numbers, non-finite literals, formula placeholder, shared strings
    let edits = vec![
        (CellCoord::new(0, 1).unwrap(), "true".to_string()),
        (CellCoord::new(1, 1).unwrap(), "FALSE".to_string()),
        (CellCoord::new(2, 1).unwrap(), "-0.0".to_string()),
        (CellCoord::new(3, 1).unwrap(), "NaN".to_string()),
        (CellCoord::new(4, 1).unwrap(), "inf".to_string()),
        (CellCoord::new(5, 1).unwrap(), "=SUM(A1:A3)".to_string()),
        (CellCoord::new(6, 1).unwrap(), "Revenue".to_string()),
        (CellCoord::new(7, 1).unwrap(), "Revenue".to_string()),
    ];
    history
        .execute(Box::new(SetRangeCommand::new("Sheet1", edits)), &mut wb)
        .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "TRUE");
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Bool(false)
    );
    assert_eq!(wb.get_cell_display("Sheet1", 1, 1).unwrap(), "FALSE");
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(0.0)
    );
    assert_eq!(wb.get_cell_display("Sheet1", 2, 1).unwrap(), "0");
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Text("NaN".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Text("inf".to_string())
    );
    assert_eq!(wb.get_cell_raw("Sheet1", 5, 1).unwrap(), "=SUM(A1:A3)");
    assert_eq!(wb.get_cell_display("Sheet1", 5, 1).unwrap(), "=SUM(A1:A3)");
    assert_eq!(
        wb.get_cell_formula("Sheet1", 5, 1).unwrap(),
        Some("=SUM(A1:A3)".to_string())
    );

    // "NaN", "inf", and "Revenue" (interned once) = 3 unique shared strings
    assert_eq!(wb.shared_strings().len(), 3);
    assert_eq!(wb.get_cell_display("Sheet1", 6, 1).unwrap(), "Revenue");
    assert_eq!(wb.get_cell_display("Sheet1", 7, 1).unwrap(), "Revenue");
}

#[test]
fn test_iter_non_empty_cells_sparse_bounds() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "Hello").unwrap();
    wb.set_cell_input("Sheet1", 1_048_575, 16_383, "25.5")
        .unwrap();

    let all = wb
        .iter_non_empty_cells("Sheet1", 0, 0, MAX_ROWS - 1, MAX_COLS - 1)
        .unwrap();
    assert_eq!(
        all,
        vec![
            (0, 0, "10".to_string(), Some(10.0)),
            (1, 0, "TRUE".to_string(), None),
            (2, 0, "Hello".to_string(), None),
            (1_048_575, 16_383, "25.5".to_string(), Some(25.5)),
        ]
    );
    assert!(wb
        .iter_non_empty_cells("Sheet1", 5, 5, 2, 2)
        .unwrap()
        .is_empty());
}
