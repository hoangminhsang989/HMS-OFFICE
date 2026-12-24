use std::io::{Cursor, Read};

use hms_excel_core::commands::{
    CommandHistory, DeleteDefinedNameCommand, MergeRangeCommand, SetDefinedNameCommand,
    SetRangeCommand, SetStyleCommand, SheetMutCommand,
};
use hms_excel_core::formula::{
    eval_workbook_dirty, parse_formula, parse_ooxml_formula, shift_formula, BinaryOp, Expr,
    PostfixOp, UnaryOp,
};
use hms_excel_core::grid::{
    CalcMode, CellCoord, CellValue, DefinedName, ExcelError, FindLookIn, FindOptions, StylePatch,
    Workbook, XlCellType,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use zip::ZipArchive;

fn read_zip_entry(zip_bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let mut file = archive.by_name(name).unwrap();
    let mut s = String::new();
    file.read_to_string(&mut s).unwrap();
    s
}

#[test]
fn test_parse_array_literals_spill_intersect_dynamic_call_and_xlfn_xlpm() {
    // 1. Rectangular array literal with unary negative & positive numbers, text, bool, error
    let expr = parse_formula("={1,-2;\"a\",TRUE}").unwrap();
    match expr {
        Expr::ArrayLit(rows) => {
            assert_eq!(rows.len(), 2);
            assert_eq!(rows[0].len(), 2);
            assert_eq!(rows[1].len(), 2);
        }
        other => panic!("expected ArrayLit, got {other:?}"),
    }
    assert!(parse_formula("={1,#N/A;+5,FALSE}").is_ok());

    // Invalid array literals must fail to parse
    assert!(parse_formula("={}").is_err());
    assert!(parse_formula("={1,2;3}").is_err());
    assert!(parse_formula("={1,}").is_err());
    assert!(parse_formula("={1;;2}").is_err());

    // 2. Postfix `#` spill range operator on local ref, quoted sheet ref, and defined name
    assert!(matches!(
        parse_formula("=A1#").unwrap(),
        Expr::Postfix {
            op: PostfixOp::SpillRange,
            ..
        }
    ));
    assert!(matches!(
        parse_formula("='Sheet 2'!B2#").unwrap(),
        Expr::Postfix {
            op: PostfixOp::SpillRange,
            ..
        }
    ));
    assert!(matches!(
        parse_formula("=MyName#").unwrap(),
        Expr::Postfix {
            op: PostfixOp::SpillRange,
            ..
        }
    ));

    // 3. Prefix `@` implicit intersection & `_xlfn.SINGLE(...)` AST normalization
    let at_expr = parse_formula("=@A1:A5+1").unwrap();
    match at_expr {
        Expr::Binary {
            op: BinaryOp::Add,
            left,
            ..
        } => {
            assert!(matches!(
                *left,
                Expr::Unary {
                    op: UnaryOp::ImplicitIntersect,
                    ..
                }
            ));
        }
        other => panic!("expected Binary(Add, ImplicitIntersect, 1), got {other:?}"),
    }

    let single_expr = parse_formula("=_xlfn.SINGLE(A1:A5)").unwrap();
    assert!(matches!(
        single_expr,
        Expr::Unary {
            op: UnaryOp::ImplicitIntersect,
            ..
        }
    ));

    // 4. `_xlfn.` and `_xlpm.` normalization + DynamicCall
    let xlookup = parse_formula("=_xlfn.XLOOKUP(A1,B1:B3,C1:C3)").unwrap();
    match xlookup {
        Expr::Call { name, args } => {
            assert_eq!(name, "XLOOKUP");
            assert_eq!(args.len(), 3);
        }
        other => panic!("expected Call XLOOKUP, got {other:?}"),
    }

    // P47-T02: `_xlpm.` is stripped ONLY on OOXML deserialization (`ooxml_mode = true`),
    // and rejected in user/COM formula entry (`parse_formula`).
    assert!(parse_formula("=_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)").is_err());
    let dyn_call = parse_ooxml_formula("=_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(5)").unwrap();
    match dyn_call {
        Expr::DynamicCall { callee, args } => {
            assert_eq!(args.len(), 1);
            match *callee {
                Expr::Call {
                    name,
                    args: lam_args,
                } => {
                    assert_eq!(name, "LAMBDA");
                    assert_eq!(lam_args.len(), 2);
                    assert_eq!(lam_args[0], Some(Expr::Name("x".to_string())));
                }
                other => panic!("expected Call LAMBDA, got {other:?}"),
            }
        }
        other => panic!("expected DynamicCall, got {other:?}"),
    }

    // 5. shift_formula preserves array literals, `#`, `@`
    assert_eq!(shift_formula("={1,2;3,4}", 2, 2), "={1,2;3,4}");
    assert_eq!(shift_formula("=A1#", 1, 1), "=B2#");
    assert_eq!(shift_formula("=A1#", -1, 0), "=#REF!");
    assert_eq!(shift_formula("=@A1:A5+1", 1, 2), "=@C2:C6+1");
}

#[test]
fn test_2d_array_broadcasting_and_implicit_intersection() {
    let mut wb = Workbook::new();
    // Scalar * 2x2 array literal
    wb.set_cell_input("Sheet1", 0, 0, "={1,2;3,4}*10").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(40.0)
    );
    assert_eq!(wb.get_cell_formula("Sheet1", 0, 1).unwrap(), None);

    // 1xN * M×1 outer product -> M×N (2×3)
    wb.set_cell_input("Sheet1", 3, 0, "={1,2,3}*{10;20}")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 2).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 2).unwrap(),
        CellValue::Number(60.0)
    );

    // M×N + M×1 + unary + % + concat + comparison
    wb.set_cell_input("Sheet1", 6, 0, "=-{10,20;30,40}+{100;200}")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Number(90.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Number(80.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(170.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 1).unwrap(),
        CellValue::Number(160.0)
    );

    wb.set_cell_input("Sheet1", 9, 0, "={50,25}%").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Number(0.5)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 1).unwrap(),
        CellValue::Number(0.25)
    );

    wb.set_cell_input("Sheet1", 10, 0, "={\"x\",\"y\"}&{1;2}")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 0).unwrap(),
        CellValue::Text("x1".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 11, 1).unwrap(),
        CellValue::Text("y2".to_string())
    );

    wb.set_cell_input("Sheet1", 12, 0, "={1,5}={1,2}").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 1).unwrap(),
        CellValue::Bool(false)
    );

    // Mismatched dimensions pad out-of-bounds slots with #N/A (live Excel 16 parity)
    wb.set_cell_input("Sheet1", 13, 0, "={1,2,3}+{1,2}")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 1).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 2).unwrap(),
        CellValue::Error(ExcelError::Na)
    );
    wb.set_cell_input("Sheet1", 14, 0, "={1;2;3}+{1;2}")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 15, 0).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 16, 0).unwrap(),
        CellValue::Error(ExcelError::Na)
    );

    // `@` implicit intersection on single-col & single-row ranges
    wb.set_cell_input("Sheet1", 0, 5, "100").unwrap(); // F1
    wb.set_cell_input("Sheet1", 1, 5, "200").unwrap(); // F2
    wb.set_cell_input("Sheet1", 2, 5, "300").unwrap(); // F3
    wb.set_cell_input("Sheet1", 1, 6, "=@F1:F3+5").unwrap(); // G2 -> intersects row 2 -> 205
    wb.set_cell_input("Sheet1", 4, 6, "=@F1:F3+5").unwrap(); // G5 -> outside span -> #VALUE!
    wb.set_cell_input("Sheet1", 0, 6, "=@A1:B2").unwrap(); // 2D area -> #VALUE!
    wb.set_cell_input("Sheet1", 0, 7, "=@{1,2;3,4}").unwrap(); // 2D array -> top-left element 1.0

    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 6).unwrap(),
        CellValue::Number(205.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 6).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 6).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 7).unwrap(),
        CellValue::Number(1.0)
    );

    // Full-column array operation clips safely via sparse bounds (no 1M-cell blowup)
    wb.add_sheet_direct("SparseCol").unwrap();
    wb.set_cell_input("SparseCol", 0, 0, "3").unwrap();
    wb.set_cell_input("SparseCol", 1, 0, "7").unwrap();
    wb.set_cell_input("SparseCol", 0, 1, "=A:A+1").unwrap();
    assert_eq!(
        wb.get_cell_value("SparseCol", 0, 1).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("SparseCol", 1, 1).unwrap(),
        CellValue::Number(8.0)
    );

    // VLOOKUP / HLOOKUP / MATCH / INDEX / SUM on array literals
    wb.set_cell_input(
        "SparseCol",
        0,
        3,
        "=VLOOKUP(2, {1,\"one\";2,\"two\"}, 2, FALSE)",
    )
    .unwrap();
    wb.set_cell_input("SparseCol", 0, 4, "=MATCH(20, {10,20,30}, 0)")
        .unwrap();
    wb.set_cell_input("SparseCol", 0, 5, "=INDEX({10,20;30,40}, 2, 1)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("SparseCol", 0, 3).unwrap(),
        CellValue::Text("two".to_string())
    );
    assert_eq!(
        wb.get_cell_value("SparseCol", 0, 4).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("SparseCol", 0, 5).unwrap(),
        CellValue::Number(30.0)
    );
}

#[test]
fn test_spill_blocker_recovery_merge_styles_and_spill_range_op() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Apply bold style to A2 before spilling
    let a2 = CellCoord::new(1, 0).unwrap();
    let bold_patch = StylePatch::from_json(r#"{"font":{"bold":true}}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", a2, a2, bold_patch)),
            &mut wb,
        )
        .unwrap();

    // Put blocker in A2 before spilling A1
    let a1 = CellCoord::new(0, 0).unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a2, "blocker")),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a1, "={10;20;30}")),
            &mut wb,
        )
        .unwrap();

    let c1 = CellCoord::new(0, 2).unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", c1, "=SUM(A1#)")),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("blocker".to_string())
    );
    assert_eq!(wb.get_cell_value("Sheet1", 2, 0).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    assert!(wb.sheet("Sheet1").unwrap().spill_bounds(a1).is_none());

    // Clear blocker A2 -> A1 automatically unblocks, spills A1:A3, preserves A2 bold style, C1 becomes 60
    history
        .execute(Box::new(SetRangeCommand::single("Sheet1", a2, "")), &mut wb)
        .unwrap();
    eval_workbook_dirty(&mut wb);

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(60.0)
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().spill_bounds(a1),
        Some((0, 0, 2, 0))
    );
    assert_eq!(wb.sheet("Sheet1").unwrap().spill_origin_for(a2), Some(a1));
    assert!(wb.get_cell_style("Sheet1", 1, 0).unwrap().font.bold);

    // Search (`Values`) finds spilled ghost value 20, while Go To Special `Constants` skips ghost cells
    let find_hits = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "20".to_string(),
                look_in: FindLookIn::Values,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(find_hits.len(), 1);
    assert_eq!(find_hits[0].coord, a2);

    let constants = wb
        .go_to_special("Sheet1", None, XlCellType::Constants)
        .unwrap();
    assert!(
        constants.is_empty(),
        "spill ghost cells must not be reported as Constants: {constants:?}"
    );
    let formulas = wb
        .go_to_special("Sheet1", None, XlCellType::Formulas)
        .unwrap();
    assert_eq!(formulas, vec![a1, c1]);

    // Overwrite ghost cell A2 -> A1 turns to #SPILL!, A3 cleared cleanly, then undo restores spill!
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a2, "user")),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    assert_eq!(wb.get_cell_value("Sheet1", 2, 0).unwrap(), CellValue::Empty);

    history.undo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(60.0)
    );

    // Merge overlapping A3:B3 -> blocks A1 with #SPILL!; unmerge -> restores spill!
    let a3 = CellCoord::new(2, 0).unwrap();
    let b3 = CellCoord::new(2, 1).unwrap();
    history
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", a3, b3)),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );

    history
        .execute(
            Box::new(MergeRangeCommand::unmerge("Sheet1", a3, b3)),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(60.0)
    );

    // 1x1 dynamic array supports `O#`, while plain scalar returns `#REF!`
    wb.set_cell_input("Sheet1", 5, 0, "={42}").unwrap(); // A6
    wb.set_cell_input("Sheet1", 5, 1, "=SUM(A6#)").unwrap(); // B6
    wb.set_cell_input("Sheet1", 6, 0, "10").unwrap(); // A7 plain scalar
    wb.set_cell_input("Sheet1", 6, 1, "=A7#").unwrap(); // B7 -> #REF!
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Number(42.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // Clearing origin removes ghost cells and preserves A2 bold style
    history
        .execute(Box::new(SetRangeCommand::single("Sheet1", a1, "")), &mut wb)
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(wb.get_cell_value("Sheet1", 1, 0).unwrap(), CellValue::Empty);
    assert_eq!(wb.get_cell_value("Sheet1", 2, 0).unwrap(), CellValue::Empty);
    assert!(wb.get_cell_style("Sheet1", 1, 0).unwrap().font.bold);
}

#[test]
fn test_defined_names_scoping_commands_dag_and_ooxml_roundtrip() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    wb.add_sheet_direct("Data").unwrap();

    // Workbook-scoped TaxRate = =Sheet1!$A$1, Sheet-scoped TaxRate on Data = 0.25
    wb.set_cell_input("Sheet1", 0, 0, "0.1").unwrap(); // A1 = 0.1
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "TaxRate".to_string(),
                scope: None,
                formula_or_ref: "=Sheet1!$A$1".to_string(),
                comment: "Global tax".to_string(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "TaxRate".to_string(),
                scope: Some("Data".to_string()),
                formula_or_ref: "0.25".to_string(),
                comment: "Local override".to_string(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();

    // Formula on Sheet1 uses global TaxRate (0.1); formula on Data uses sheet-scoped TaxRate (0.25)
    wb.set_cell_input("Sheet1", 0, 1, "=100*TaxRate").unwrap();
    wb.set_cell_input("Data", 0, 0, "=100*taxrate").unwrap();
    eval_workbook_dirty(&mut wb);

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Data", 0, 0).unwrap(),
        CellValue::Number(25.0)
    );

    // Changing precedent Sheet1!A1 automatically recalculates Sheet1!B1 through TaxRate
    wb.set_cell_input("Sheet1", 0, 0, "0.2").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(20.0)
    );

    // Updating TaxRate via SetDefinedNameCommand updates Sheet1!B1 and supports undo/redo
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "TaxRate".to_string(),
                scope: None,
                formula_or_ref: "0.5".to_string(),
                comment: "Updated".to_string(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(50.0)
    );

    history.undo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(20.0)
    );

    history.redo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(50.0)
    );

    // DeleteData TaxRate -> Data!A1 falls back to workbook-scoped TaxRate (0.5), undo restores 0.25
    history
        .execute(
            Box::new(DeleteDefinedNameCommand::new(
                "TaxRate",
                Some("Data".to_string()),
            )),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Data", 0, 0).unwrap(),
        CellValue::Number(50.0)
    );

    history.undo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Data", 0, 0).unwrap(),
        CellValue::Number(25.0)
    );

    // Circular defined names must not hang
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "LoopA".to_string(),
                scope: None,
                formula_or_ref: "=LoopB+1".to_string(),
                comment: String::new(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "LoopB".to_string(),
                scope: None,
                formula_or_ref: "=LoopA+1".to_string(),
                comment: String::new(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=LoopA").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );

    // Add a spilled array formula & a named array to verify OOXML round-trip (`t="array" ref=...` + `<definedNames>`)
    wb.set_cell_input("Sheet1", 4, 0, "={1,2;3,4}").unwrap();
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    let wb_xml = read_zip_entry(&bytes, "xl/workbook.xml");
    assert!(
        sheet1_xml.contains("t=\"array\"") && sheet1_xml.contains("ref=\"A5:B6\""),
        "expected dynamic array <f t=\"array\" ref=\"A5:B6\"> in sheet1.xml, got:\n{sheet1_xml}"
    );
    assert!(wb_xml.contains("<definedNames>"));
    assert!(wb_xml.contains("localSheetId=\"1\""));

    let reloaded = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(50.0)
    );
    assert_eq!(
        reloaded.get_cell_value("Data", 0, 0).unwrap(),
        CellValue::Number(25.0)
    );
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(reloaded.get_cell_formula("Sheet1", 5, 1).unwrap(), None);
    let a5 = CellCoord::new(4, 0).unwrap();
    let b6 = CellCoord::new(5, 1).unwrap();
    assert_eq!(
        reloaded.sheet("Sheet1").unwrap().spill_bounds(a5),
        Some((4, 0, 5, 1))
    );
    assert_eq!(
        reloaded.sheet("Sheet1").unwrap().spill_origin_for(b6),
        Some(a5)
    );

    // Delete Sheet "Data" via SheetMutCommand drops Data's scoped name, undo restores it
    history
        .execute(Box::new(SheetMutCommand::delete("Data")), &mut wb)
        .unwrap();
    assert!(wb.lookup_defined_name("TaxRate", "Data").is_some()); // global TaxRate still exists
    assert!(wb.get_defined_name("TaxRate", Some("Data")).is_none());
    history.undo(&mut wb).unwrap();
    assert!(wb.get_defined_name("TaxRate", Some("Data")).is_some());

    // Blocked spill saved to OOXML reloads with #SPILL! watcher and auto-recovers when cleared
    let mut wb_spill = Workbook::new();
    wb_spill.set_cell_input("Sheet1", 1, 0, "stop").unwrap();
    wb_spill
        .set_cell_input("Sheet1", 0, 0, "={10;20;30}")
        .unwrap();
    assert_eq!(
        wb_spill.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    let spill_bytes = write_xlsx_bytes(&wb_spill).unwrap();
    let mut wb_spill_rt = read_xlsx_bytes(&spill_bytes).unwrap();
    assert_eq!(
        wb_spill_rt.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    wb_spill_rt.set_cell_input("Sheet1", 1, 0, "").unwrap();
    assert_eq!(
        wb_spill_rt.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb_spill_rt.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb_spill_rt.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );
}

#[test]
fn test_fix_round1_regressions_undo_multiwave_unmerge_1x1_ooxml_leading_sparse_question_iferror() {
    // 1. SetRangeCommand::undo after clearing blocker preserves blocker & detaches spill_targets
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let a1 = CellCoord::new(0, 0).unwrap();
    let a2 = CellCoord::new(1, 0).unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a2, "blocker")),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a1, "={10;20;30}")),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );

    // Clear A2 -> A1 spills A1:A3
    history
        .execute(Box::new(SetRangeCommand::single("Sheet1", a2, "")), &mut wb)
        .unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );

    // Undo clearing A2 -> A2 keeps "blocker", A1 returns #SPILL!, A3 cleared
    history.undo(&mut wb).unwrap();
    eval_workbook_dirty(&mut wb);
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("blocker".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    assert_eq!(wb.get_cell_value("Sheet1", 2, 0).unwrap(), CellValue::Empty);
    assert!(!wb.sheet("Sheet1").unwrap().is_spill_ghost(a2));

    // Editing A1 or recalculating MUST NEVER overwrite A2
    history
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", a1, "={100;200}")),
            &mut wb,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb);
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("blocker".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );

    // 2. Multi-wave spill watcher wakeup: A3 blocked by B1's ghost B3; shrinking E1 shrinks B1 in Wave 2 -> wakes A3 in Wave 3
    let mut wb_wave = Workbook::new();
    wb_wave.set_cell_input("Sheet1", 0, 4, "={1;2;3}").unwrap(); // E1 spills E1:E3
    wb_wave
        .set_cell_input("Sheet1", 0, 1, "=IF(E2=0, 100, {100;200;300})")
        .unwrap(); // B1 spills B1:B3
    wb_wave.set_cell_input("Sheet1", 2, 0, "={10,20}").unwrap(); // A3 wants A3:B3 -> blocked by B3
    assert_eq!(
        wb_wave.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );

    // Shrink E1 to 1x1 -> E2 becomes empty (0) -> Wave 2 shrinks B1 -> Wave 3 wakes A3!
    wb_wave.set_cell_input("Sheet1", 0, 4, "={1}").unwrap();
    assert_eq!(
        wb_wave.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb_wave.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb_wave.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(20.0)
    );

    // 3. Unmerging sub-rect excluding m_tl wakes blocked spill (and undo re-blocks it)
    let mut wb_m = Workbook::new();
    let mut hist_m = CommandHistory::new();
    let b2 = CellCoord::new(1, 1).unwrap();
    let c3 = CellCoord::new(2, 2).unwrap();
    let c1 = CellCoord::new(0, 2).unwrap();
    hist_m
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", b2, c3)),
            &mut wb_m,
        )
        .unwrap();
    hist_m
        .execute(
            Box::new(SetRangeCommand::single("Sheet1", c1, "={1;2;3;4}")),
            &mut wb_m,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb_m);
    assert_eq!(
        wb_m.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );

    hist_m
        .execute(
            Box::new(MergeRangeCommand::unmerge("Sheet1", c3, c3)),
            &mut wb_m,
        )
        .unwrap();
    eval_workbook_dirty(&mut wb_m);
    assert_eq!(
        wb_m.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb_m.get_cell_value("Sheet1", 3, 2).unwrap(),
        CellValue::Number(4.0)
    );

    hist_m.undo(&mut wb_m).unwrap();
    eval_workbook_dirty(&mut wb_m);
    assert_eq!(
        wb_m.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    assert_eq!(
        wb_m.get_cell_value("Sheet1", 3, 2).unwrap(),
        CellValue::Empty
    );

    // 4. 1x1 dynamic array spill metadata survives OOXML round-trip (and plain scalars omit t="array")
    let mut wb_1x1 = Workbook::new();
    wb_1x1.set_cell_input("Sheet1", 5, 0, "={42}").unwrap(); // A6
    wb_1x1.set_cell_input("Sheet1", 0, 0, "=1+1").unwrap(); // A1 plain scalar
    let bytes_1x1 = write_xlsx_bytes(&wb_1x1).unwrap();
    let sheet1_xml = read_zip_entry(&bytes_1x1, "xl/worksheets/sheet1.xml");
    assert!(sheet1_xml.contains("ref=\"A6\"") && sheet1_xml.contains("t=\"array\""));
    assert!(!sheet1_xml.contains("ref=\"A1\""));

    let mut reloaded_1x1 = read_xlsx_bytes(&bytes_1x1).unwrap();
    let a6 = CellCoord::new(5, 0).unwrap();
    assert_eq!(
        reloaded_1x1.sheet("Sheet1").unwrap().spill_bounds(a6),
        Some((5, 0, 5, 0))
    );
    reloaded_1x1.set_cell_input("Sheet1", 5, 1, "=A6#").unwrap(); // B6 -> 42
    assert_eq!(
        reloaded_1x1.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Number(42.0)
    );

    // 5. Full-col & full-row materialize_sheet_area keep row 1 / col A alignment when leading cells are empty
    let mut wb_sparse = Workbook::new();
    wb_sparse.set_cell_input("Sheet1", 1, 0, "3").unwrap(); // A2 = 3 (A1 empty!)
    wb_sparse.set_cell_input("Sheet1", 2, 0, "7").unwrap(); // A3 = 7
    wb_sparse.set_cell_input("Sheet1", 0, 1, "=A:A+1").unwrap(); // B1
    assert_eq!(
        wb_sparse.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb_sparse.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb_sparse.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(8.0)
    );

    wb_sparse.add_sheet_direct("RowTest").unwrap();
    wb_sparse.set_cell_input("RowTest", 0, 1, "10").unwrap(); // B1 = 10 (A1 empty!)
    wb_sparse.set_cell_input("RowTest", 0, 2, "20").unwrap(); // C1 = 20
    wb_sparse.set_cell_input("RowTest", 1, 0, "=1:1+5").unwrap(); // A2
    assert_eq!(
        wb_sparse.get_cell_value("RowTest", 1, 0).unwrap(),
        CellValue::Number(5.0)
    );
    assert_eq!(
        wb_sparse.get_cell_value("RowTest", 1, 1).unwrap(),
        CellValue::Number(15.0)
    );
    assert_eq!(
        wb_sparse.get_cell_value("RowTest", 1, 2).unwrap(),
        CellValue::Number(25.0)
    );

    // 6. Lexer & parser support `?` inside identifiers (`Tax?Rate`)
    assert_eq!(
        parse_formula("=Tax?Rate").unwrap(),
        Expr::Name("Tax?Rate".to_string())
    );
    wb_sparse
        .set_defined_name_direct(DefinedName {
            name: "Tax?Rate".to_string(),
            scope: None,
            formula_or_ref: "0.25".to_string(),
            comment: String::new(),
            hidden: false,
        })
        .unwrap();
    wb_sparse
        .set_cell_input("Sheet1", 0, 3, "=100*Tax?Rate")
        .unwrap();
    assert_eq!(
        wb_sparse.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(25.0)
    );

    // 7. MergeRangeCommand redo in Manual mode clears transient ghost cell value at merge top-left
    let mut wb_man = Workbook::new();
    let mut hist_man = CommandHistory::new();
    wb_man
        .set_cell_input("Sheet1", 0, 0, "={10;20;30}")
        .unwrap();
    wb_man.set_calc_mode(CalcMode::Manual);
    let b2_m = CellCoord::new(1, 1).unwrap();
    hist_man
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", a2, b2_m)),
            &mut wb_man,
        )
        .unwrap();
    assert_eq!(
        wb_man.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Empty
    );
    hist_man.undo(&mut wb_man).unwrap();
    wb_man.recalculate();
    assert_eq!(
        wb_man.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(20.0)
    );
    hist_man.redo(&mut wb_man).unwrap();
    assert_eq!(
        wb_man.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Empty
    );

    // 8. IFERROR / IFNA preserve arrays and replace errors elementwise
    let mut wb_if = Workbook::new();
    wb_if
        .set_cell_input("Sheet1", 0, 0, "=IFERROR({1,2;3,4}, 0)")
        .unwrap();
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(4.0)
    );

    wb_if
        .set_cell_input("Sheet1", 3, 0, "=IFERROR(1/{1, 0}, 99)")
        .unwrap();
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(99.0)
    );

    wb_if
        .set_cell_input("Sheet1", 4, 0, "=IFERROR({1, #DIV/0!}, 99)")
        .unwrap();
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(99.0)
    );

    wb_if
        .set_cell_input("Sheet1", 5, 0, "=IFNA({1, #N/A; #DIV/0!, 4}, 0)")
        .unwrap();
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Number(0.0)
    );
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb_if.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Number(4.0)
    );
}

#[test]
fn test_dynamic_array_generators_and_combinators() {
    let mut wb = Workbook::new();

    // SEQUENCE: 2D, start/step, invalid/empty
    wb.set_cell_input("Sheet1", 0, 0, "=SEQUENCE(2, 3, 10, 5)")
        .unwrap(); // A1:C2
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(25.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Number(35.0)
    );

    wb.set_cell_input("Sheet1", 3, 0, "=SEQUENCE(0)").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );
    wb.set_cell_input("Sheet1", 3, 1, "=SEQUENCE(1000, 1000)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Error(ExcelError::Num)
    );

    // RANDARRAY & RANDBETWEEN bounds and types
    wb.set_cell_input("Sheet1", 4, 0, "=RANDARRAY(2, 2, 10, 20, TRUE)")
        .unwrap(); // A5:B6
    for r in 4..=5 {
        for c in 0..=1 {
            match wb.get_cell_value("Sheet1", r, c).unwrap() {
                CellValue::Number(v) => {
                    assert!((10.0..=20.0).contains(&v) && v.fract() == 0.0, "got {v}");
                }
                other => panic!("expected integer number in RANDARRAY, got {other:?}"),
            }
        }
    }
    wb.set_cell_input("Sheet1", 4, 3, "=RANDBETWEEN(5, 8)")
        .unwrap();
    match wb.get_cell_value("Sheet1", 4, 3).unwrap() {
        CellValue::Number(v) => assert!((5.0..=8.0).contains(&v) && v.fract() == 0.0),
        other => panic!("expected RANDBETWEEN number, got {other:?}"),
    }
    wb.set_cell_input("Sheet1", 4, 4, "=RANDBETWEEN(10, 5)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 4).unwrap(),
        CellValue::Error(ExcelError::Num)
    );

    // Seed table on Sheet "Tbl" for FILTER, SORT, SORTBY, UNIQUE, combinators
    wb.add_sheet_direct("Tbl").unwrap();
    let rows = [
        ("Alice", "Eng", "30"),
        ("bob", "Sales", "10"),
        ("Charlie", "Eng", "20"),
        ("alice", "Eng", "30"),
        ("Dave", "HR", "40"),
    ];
    for (r, (name, dept, score)) in rows.iter().enumerate() {
        wb.set_cell_input("Tbl", r as u32, 0, name).unwrap();
        wb.set_cell_input("Tbl", r as u32, 1, dept).unwrap();
        wb.set_cell_input("Tbl", r as u32, 2, score).unwrap();
    }

    // FILTER with whole-col sparse clipping (`Tbl!A:C`, `Tbl!B:B="Eng"`), empty fallback, and #CALC!
    wb.add_sheet_direct("Out").unwrap();
    wb.set_cell_input("Out", 0, 0, "=FILTER(Tbl!A:C, Tbl!B:B=\"Eng\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 0, 0).unwrap(),
        CellValue::Text("Alice".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 0, 2).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 1, 0).unwrap(),
        CellValue::Text("Charlie".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 2, 0).unwrap(),
        CellValue::Text("alice".to_string())
    );

    wb.set_cell_input("Out", 5, 0, "=FILTER(Tbl!A1:A5, Tbl!C1:C5>999)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 5, 0).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );
    wb.set_cell_input("Out", 5, 1, "=FILTER(Tbl!A1:A5, Tbl!C1:C5>999, \"none\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 5, 1).unwrap(),
        CellValue::Text("none".to_string())
    );

    // SORT Excel order: Number < Text (case-insensitive) < Bool (FALSE < TRUE) < Error (< Empty always last)
    wb.set_cell_input(
        "Out",
        7,
        0,
        "=SORT({TRUE; \"beta\"; 10; #DIV/0!; \"Alpha\"; FALSE; 2}, 1, 1)",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 7, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 8, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 9, 0).unwrap(),
        CellValue::Text("Alpha".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 10, 0).unwrap(),
        CellValue::Text("beta".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 11, 0).unwrap(),
        CellValue::Bool(false)
    );
    assert_eq!(
        wb.get_cell_value("Out", 12, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Out", 13, 0).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );

    // SORTBY multi-key
    wb.set_cell_input(
        "Out",
        7,
        2,
        "=SORTBY(Tbl!A1:C5, Tbl!B1:B5, 1, Tbl!C1:C5, -1)",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 7, 2).unwrap(),
        CellValue::Text("Alice".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 9, 2).unwrap(),
        CellValue::Text("Charlie".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 10, 2).unwrap(),
        CellValue::Text("Dave".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 11, 2).unwrap(),
        CellValue::Text("bob".to_string())
    );

    // UNIQUE normal & exactly_once & #CALC!
    wb.set_cell_input("Out", 15, 0, "=UNIQUE(Tbl!A1:A5)")
        .unwrap(); // Alice, bob, Charlie, Dave
    assert_eq!(
        wb.get_cell_value("Out", 15, 0).unwrap(),
        CellValue::Text("Alice".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 16, 0).unwrap(),
        CellValue::Text("bob".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 17, 0).unwrap(),
        CellValue::Text("Charlie".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 18, 0).unwrap(),
        CellValue::Text("Dave".to_string())
    );
    wb.set_cell_input("Out", 15, 2, "=UNIQUE(Tbl!A1:A5, FALSE, TRUE)")
        .unwrap(); // bob, Charlie, Dave
    assert_eq!(
        wb.get_cell_value("Out", 15, 2).unwrap(),
        CellValue::Text("bob".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 17, 2).unwrap(),
        CellValue::Text("Dave".to_string())
    );
    wb.set_cell_input("Out", 15, 4, "=UNIQUE({1;1}, FALSE, TRUE)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 15, 4).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );

    // TRANSPOSE, CHOOSECOLS, CHOOSEROWS, TAKE, DROP, TOCOL, TOROW, WRAPROWS, WRAPCOLS, VSTACK, HSTACK, EXPAND
    wb.set_cell_input("Out", 20, 0, "=TRANSPOSE({1,2,3;4,5,6})")
        .unwrap(); // 3x2
    assert_eq!(
        wb.get_cell_value("Out", 20, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 20, 1).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 22, 1).unwrap(),
        CellValue::Number(6.0)
    );

    wb.set_cell_input("Out", 24, 0, "=CHOOSECOLS({10,20,30;40,50,60}, -1, 1)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 24, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 24, 1).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 25, 0).unwrap(),
        CellValue::Number(60.0)
    );

    wb.set_cell_input("Out", 24, 4, "=CHOOSEROWS({10,20;30,40;50,60}, 3, -2)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 24, 4).unwrap(),
        CellValue::Number(50.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 25, 4).unwrap(),
        CellValue::Number(30.0)
    );

    wb.set_cell_input("Out", 27, 0, "=TAKE({1,2,3;4,5,6;7,8,9}, -2, 2)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 27, 0).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 28, 1).unwrap(),
        CellValue::Number(8.0)
    );

    wb.set_cell_input("Out", 27, 4, "=DROP({1,2,3;4,5,6;7,8,9}, 1, -1)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 27, 4).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 28, 5).unwrap(),
        CellValue::Number(8.0)
    );

    wb.set_cell_input("Out", 27, 8, "=DROP({1,2}, 0, 5)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 27, 8).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );

    wb.set_cell_input("Out", 30, 0, "=TOCOL({1,#N/A;3,4}, 2, TRUE)")
        .unwrap(); // ignore errors, scan by col -> 1;3;4
    assert_eq!(
        wb.get_cell_value("Out", 30, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 31, 0).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 32, 0).unwrap(),
        CellValue::Number(4.0)
    );

    wb.set_cell_input("Out", 30, 2, "=TOCOL({#N/A,#DIV/0!}, 2)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 30, 2).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );

    wb.set_cell_input("Out", 30, 4, "=TOROW({1,2;3,4}, 0, TRUE)")
        .unwrap(); // 1,3,2,4
    assert_eq!(
        wb.get_cell_value("Out", 30, 4).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 30, 5).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 30, 6).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 30, 7).unwrap(),
        CellValue::Number(4.0)
    );

    wb.set_cell_input("Out", 34, 0, "=WRAPROWS({1,2,3,4,5}, 3)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 34, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 35, 1).unwrap(),
        CellValue::Number(5.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 35, 2).unwrap(),
        CellValue::Error(ExcelError::Na)
    );

    wb.set_cell_input("Out", 34, 5, "=WRAPCOLS({1,2,3,4,5}, 2, 0)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 34, 5).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 35, 5).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 34, 7).unwrap(),
        CellValue::Number(5.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 35, 7).unwrap(),
        CellValue::Number(0.0)
    );

    wb.set_cell_input("Out", 38, 0, "=VSTACK({1,2}, {3,4,5})")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 38, 2).unwrap(),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        wb.get_cell_value("Out", 39, 2).unwrap(),
        CellValue::Number(5.0)
    );

    wb.set_cell_input("Out", 38, 5, "=HSTACK({1;2}, {3})")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 38, 6).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 39, 6).unwrap(),
        CellValue::Error(ExcelError::Na)
    );

    wb.set_cell_input("Out", 41, 0, "=EXPAND({1,2}, 3, 3, \"-\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Out", 41, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 41, 2).unwrap(),
        CellValue::Text("-".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Out", 43, 2).unwrap(),
        CellValue::Text("-".to_string())
    );
}

#[test]
fn test_xlookup_xmatch_lookup_indirect_offset_address_and_volatile_dag() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap(); // A1
    wb.set_cell_input("Sheet1", 1, 0, "20").unwrap(); // A2
    wb.set_cell_input("Sheet1", 2, 0, "30").unwrap(); // A3
    wb.set_cell_input("Sheet1", 3, 0, "40").unwrap(); // A4
    wb.set_cell_input("Sheet1", 0, 1, "ten").unwrap(); // B1
    wb.set_cell_input("Sheet1", 1, 1, "twenty").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "thirty").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "forty").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "X").unwrap(); // C1
    wb.set_cell_input("Sheet1", 1, 2, "Y").unwrap(); // C2
    wb.set_cell_input("Sheet1", 2, 2, "Z").unwrap(); // C3
    wb.set_cell_input("Sheet1", 3, 2, "W").unwrap(); // C4

    // XLOOKUP exact, 2D slice return, whole-column clipping
    wb.set_cell_input("Sheet1", 0, 4, "=XLOOKUP(20, A:A, B:C)")
        .unwrap(); // E1:F1 -> "twenty", "Y"
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Text("twenty".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Text("Y".to_string())
    );

    // XLOOKUP match_mode: -1 (next smaller), 1 (next larger), 2 (wildcard), search_mode: -1, 2, -2
    wb.set_cell_input("Sheet1", 2, 4, "=XLOOKUP(25, A1:A4, B1:B4, \"nf\", -1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 3, 4, "=XLOOKUP(25, A1:A4, B1:B4, \"nf\", 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 4, "=XLOOKUP(\"th*y\", B1:B4, A1:A4, 0, 2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 4, "=XLOOKUP(25, A1:A4, B1:B4, \"nf\", -1, 2)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        6,
        4,
        "=XLOOKUP(25, {40;30;20;10}, {\"forty\";\"thirty\";\"twenty\";\"ten\"}, \"nf\", 1, -2)",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        7,
        4,
        "=XLOOKUP(\"twenty\", B1:B4, A1:A4, 0, 0, -1)",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 8, 4, "=XLOOKUP(999, A1:A4, B1:B4, \"missing\")")
        .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 4).unwrap(),
        CellValue::Text("twenty".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 4).unwrap(),
        CellValue::Text("thirty".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 4).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 4).unwrap(),
        CellValue::Text("twenty".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 4).unwrap(),
        CellValue::Text("thirty".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 4).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 4).unwrap(),
        CellValue::Text("missing".to_string())
    );

    // XMATCH & LOOKUP
    wb.set_cell_input("Sheet1", 9, 4, "=XMATCH(\"th*?\", B1:B4, 2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 10, 4, "=XMATCH(25, {40,30,20,10}, -1, -2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 11, 4, "=LOOKUP(25, A1:A4, B1:B4)")
        .unwrap();
    wb.set_cell_input("Sheet1", 12, 4, "=LOOKUP(25, {10,\"a\";20,\"b\";30,\"c\"})")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 4).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 4).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 11, 4).unwrap(),
        CellValue::Text("twenty".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 4).unwrap(),
        CellValue::Text("b".to_string())
    );

    // INDIRECT (A1, R1C1 relative [+-], cross-sheet, invalid #REF!) + volatile DAG auto-update!
    wb.add_sheet_direct("Data Sheet").unwrap();
    wb.set_cell_input("Data Sheet", 0, 0, "777").unwrap(); // A1
    wb.set_cell_input("Sheet1", 13, 4, "=INDIRECT(\"'Data Sheet'!A1\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 14, 4, "=INDIRECT(\"R[-13]C[-4]\", FALSE)")
        .unwrap(); // from E15 (row14, col4) -> R2C1 = A2 = 20
    wb.set_cell_input("Sheet1", 15, 4, "=INDIRECT(\"NoSuchSheet!A1\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 16, 4, "=INDIRECT(\"R0C1\", FALSE)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 4).unwrap(),
        CellValue::Number(777.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 4).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 15, 4).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 16, 4).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // Dynamic dependency volatility: edit 'Data Sheet'!A1 -> E14 updates automatically!
    wb.set_cell_input("Data Sheet", 0, 0, "888").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 4).unwrap(),
        CellValue::Number(888.0)
    );

    // OFFSET & ADDRESS + volatile DAG update
    wb.set_cell_input("Sheet1", 17, 4, "=SUM(OFFSET(A1, 1, 0, 2, 1))")
        .unwrap(); // A2:A3 = 50
    wb.set_cell_input("Sheet1", 18, 4, "=OFFSET(A1, -1, 0)")
        .unwrap(); // #REF!
    wb.set_cell_input("Sheet1", 19, 4, "=ADDRESS(2, 3, 1, TRUE, \"Data Sheet\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 20, 4, "=ADDRESS(2, 3, 4, FALSE)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 17, 4).unwrap(),
        CellValue::Number(50.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 18, 4).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 19, 4).unwrap(),
        CellValue::Text("'Data Sheet'!$C$2".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 20, 4).unwrap(),
        CellValue::Text("R[2]C[3]".to_string())
    );
    wb.set_cell_input("Sheet1", 1, 0, "120").unwrap(); // A2 -> 120; OFFSET SUM A2:A3 -> 150!
    assert_eq!(
        wb.get_cell_value("Sheet1", 17, 4).unwrap(),
        CellValue::Number(150.0)
    );
}

#[test]
fn test_let_lambda_isomitted_recursion_and_higher_order_helpers() {
    let mut wb = Workbook::new();

    // LET sequential bindings + DefinedName shadowing safety
    wb.set_defined_name_direct(DefinedName {
        name: "x".to_string(),
        scope: None,
        formula_or_ref: "=Sheet1!$A$1".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "=LET(x, 10, y, x+5, x*y)")
        .unwrap(); // 150 (must NOT treat x as self-cycle!)
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(150.0)
    );

    // Direct LAMBDA call + closure capture + ISOMITTED
    wb.set_cell_input(
        "Sheet1",
        0,
        1,
        "=LAMBDA(a, b, IF(ISOMITTED(b), a*10, a+b))(7)",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        0,
        2,
        "=LAMBDA(a, b, IF(ISOMITTED(b), a*10, a+b))(7, 3)",
    )
    .unwrap();
    // Passing blank cell A10 is NOT omitted
    wb.set_cell_input(
        "Sheet1",
        0,
        3,
        "=LAMBDA(a, b, IF(ISOMITTED(b), \"omitted\", \"present\"))(7, A10)",
    )
    .unwrap();
    // Uninvoked LAMBDA returns #CALC!
    wb.set_cell_input("Sheet1", 0, 4, "=LAMBDA(x, x+1)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(70.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Text("present".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 4).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );

    // Self-recursive LAMBDA in LET + DefinedName LAMBDA + depth limit (#NUM!)
    wb.set_cell_input(
        "Sheet1",
        1,
        0,
        "=LET(fact, LAMBDA(n, IF(n<=1, 1, n*fact(n-1))), fact(6))",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "=LET(inf, LAMBDA(n, inf(n+1)), inf(1))")
        .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "MyFib".to_string(),
        scope: None,
        formula_or_ref: "=LAMBDA(n, IF(n<=1, n, MyFib(n-1)+MyFib(n-2)))".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "=MyFib(7)").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(720.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Number(13.0)
    );

    // MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY
    wb.set_cell_input(
        "Sheet1",
        3,
        0,
        "=MAP({1,2;3,4}, {10,20;30,40}, LAMBDA(a, b, a+b))",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(11.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(44.0)
    );

    wb.set_cell_input(
        "Sheet1",
        3,
        3,
        "=REDUCE(100, {1,2,3,4}, LAMBDA(acc, x, acc+x))",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Number(110.0)
    );

    wb.set_cell_input("Sheet1", 3, 5, "=SCAN(0, {1,2,3}, LAMBDA(acc, x, acc+x))")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 5).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 6).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 7).unwrap(),
        CellValue::Number(6.0)
    );

    wb.set_cell_input("Sheet1", 6, 0, "=BYROW({1,2,3;4,5,6}, LAMBDA(r, SUM(r)))")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Number(6.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(15.0)
    );

    wb.set_cell_input("Sheet1", 6, 2, "=BYCOL({1,2,3;4,5,6}, LAMBDA(c, MAX(c)))")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 2).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 3).unwrap(),
        CellValue::Number(5.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 4).unwrap(),
        CellValue::Number(6.0)
    );

    wb.set_cell_input("Sheet1", 9, 0, "=MAKEARRAY(2, 3, LAMBDA(r, c, r*10+c))")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Number(11.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 2).unwrap(),
        CellValue::Number(23.0)
    );

    // Nested multi-cell array returned from MAP/BYROW/BYCOL/SCAN/MAKEARRAY -> #CALC!
    wb.set_cell_input("Sheet1", 12, 0, "=MAP({1,2}, LAMBDA(x, {1,2}))")
        .unwrap();
    wb.set_cell_input("Sheet1", 12, 1, "=BYROW({1,2;3,4}, LAMBDA(r, r*2))")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        12,
        2,
        "=MAKEARRAY(2, 2, LAMBDA(r, c, HSTACK(r, c)))",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 12, 3, "=BYCOL({1,2;3,4}, LAMBDA(c, c*2))")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        12,
        4,
        "=SCAN(0, {1,2}, LAMBDA(a, b, SEQUENCE(1, 2, a+b)))",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 0).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 1).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 2).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 3).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 4).unwrap(),
        CellValue::Error(ExcelError::Calc)
    );

    // Curried closures, REDUCE returning dynamic array, and SCAN with omitted initial_value
    wb.set_cell_input("Sheet1", 14, 0, "=LAMBDA(k, LAMBDA(x, x+k))(10)(5)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        14,
        1,
        "=LET(addk, LAMBDA(k, LAMBDA(x, x+k)), f, addk(20), f(7))",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        14,
        2,
        "=REDUCE(1, {2,3}, LAMBDA(a, b, VSTACK(a, b)))",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 14, 4, "=SCAN(, {10,20,30}, LAMBDA(a, b, a+b))")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 0).unwrap(),
        CellValue::Number(15.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 1).unwrap(),
        CellValue::Number(27.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 2).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 15, 2).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 16, 2).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 4).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 5).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 6).unwrap(),
        CellValue::Number(60.0)
    );
}

#[test]
fn test_modern_text_dbcs_currency_and_thai_parity() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "hello").unwrap(); // A1
    wb.set_cell_input("Sheet1", 1, 0, "").unwrap(); // A2 empty
    wb.set_cell_input("Sheet1", 2, 0, "world").unwrap(); // A3
    wb.set_cell_input("Sheet1", 3, 0, "123").unwrap(); // A4

    // TEXTSPLIT with row & col delimiters, ignore_empty, match_mode, pad_with
    wb.set_cell_input(
        "Sheet1",
        0,
        2,
        "=TEXTSPLIT(\"a,b;c\", \",\", \";\", FALSE, 0, \"-\")",
    )
    .unwrap(); // C1:D2
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Text("a".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Text("b".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Text("c".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Text("-".to_string())
    );

    wb.set_cell_input(
        "Sheet1",
        3,
        2,
        "=TEXTSPLIT(\"x--y-z\", {\"-\",\";\"}, , TRUE)",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 2).unwrap(),
        CellValue::Text("x".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Text("y".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 4).unwrap(),
        CellValue::Text("z".to_string())
    );

    // TEXTBEFORE / TEXTAFTER
    wb.set_cell_input("Sheet1", 5, 0, "=TEXTBEFORE(\"one-two-three\", \"-\", 2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 1, "=TEXTBEFORE(\"one-two-three\", \"-\", -1)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        5,
        2,
        "=TEXTAFTER(\"One-TWO-three\", \"-two-\", 1, 1)",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 5, 3, "=TEXTBEFORE(\"abc\", \"/\", 1, 0, 1)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        5,
        4,
        "=TEXTAFTER(\"abc\", \"/\", 1, 0, 0, \"miss\")",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Text("one-two".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Text("one-two".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 2).unwrap(),
        CellValue::Text("three".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 3).unwrap(),
        CellValue::Text("abc".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 4).unwrap(),
        CellValue::Text("miss".to_string())
    );

    // TEXTJOIN, ARRAYTOTEXT, VALUETOTEXT, NUMBERVALUE
    wb.set_cell_input("Sheet1", 6, 0, "=TEXTJOIN(\"|\", TRUE, A1:A3)")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 1, "=TEXTJOIN(\"|\", FALSE, A1:A3)")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 2, "=ARRAYTOTEXT({1,\"hi\";TRUE,2}, 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 3, "=VALUETOTEXT(\"a\"\"b\", 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 4, "=NUMBERVALUE(\"1.234,50%\", \",\", \".\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Text("hello|world".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Text("hello||world".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 2).unwrap(),
        CellValue::Text("{1,\"hi\";TRUE,2}".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 3).unwrap(),
        CellValue::Text("\"a\"\"\"\"b\"".replace("\"\"\"\"", "\"\""))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 4).unwrap(),
        CellValue::Number(12.345)
    );

    // CHAR/CODE, UNICHAR/UNICODE, REPT, REPLACE, *B, DOLLAR/USDOLLAR/FIXED, T, ASC/DBCS, PHONETIC, Thai
    let cases: Vec<(&str, CellValue)> = vec![
        ("=CHAR(65)", CellValue::Text("A".to_string())),
        ("=CODE(\"A\")", CellValue::Number(65.0)),
        ("=UNICHAR(9731)", CellValue::Text("☃".to_string())),
        ("=UNICODE(\"☃\")", CellValue::Number(9731.0)),
        ("=REPT(\"ab\", 3)", CellValue::Text("ababab".to_string())),
        (
            "=REPLACE(\"abcdef\", 2, 3, \"XY\")",
            CellValue::Text("aXYef".to_string()),
        ),
        // P36-T14: Verified against live US-English Excel 16 (`EXCEL.EXE 16.0.20326.20318`):
        // in US-English mode all 7 `*B` functions use exact UTF-16 code-unit semantics.
        ("=LENB(\"日本a\")", CellValue::Number(3.0)),
        ("=LEFTB(\"日本a\", 2)", CellValue::Text("日本".to_string())),
        ("=RIGHTB(\"日本a\", 2)", CellValue::Text("本a".to_string())),
        ("=MIDB(\"日本a\", 2, 2)", CellValue::Text("本a".to_string())),
        ("=FINDB(\"本\", \"日本a\")", CellValue::Number(2.0)),
        ("=SEARCHB(\"A\", \"日本a\")", CellValue::Number(3.0)),
        (
            "=REPLACEB(\"日本a\", 2, 1, \"X\")",
            CellValue::Text("日Xa".to_string()),
        ),
        (
            "=DOLLAR(-1234.567, 2)",
            CellValue::Text("($1,234.57)".to_string()),
        ),
        (
            "=USDOLLAR(1234.5, 0)",
            CellValue::Text("$1,235".to_string()),
        ),
        (
            "=FIXED(1234.567, 1, FALSE)",
            CellValue::Text("1,234.6".to_string()),
        ),
        ("=T(123)", CellValue::Text(String::new())),
        ("=T(\"hi\")", CellValue::Text("hi".to_string())),
        (
            "=ASC(\"ＡＢＣ　１２３\")",
            CellValue::Text("ＡＢＣ　１２３".to_string()),
        ),
        ("=DBCS(\"AB 1\")", CellValue::Text("AB 1".to_string())),
        ("=PHONETIC(A1)", CellValue::Error(ExcelError::Na)),
        (
            "=BAHTTEXT(121.50)",
            CellValue::Text("หนึ่งร้อยยี่สิบเอ็ดบาทห้าสิบสตางค์".to_string()),
        ),
        ("=BAHTTEXT(0)", CellValue::Text("ศูนย์บาทถ้วน".to_string())),
        (
            "=BAHTTEXT(-1.05)",
            CellValue::Text("ลบหนึ่งบาทห้าสตางค์".to_string()),
        ),
        ("=THAIDIGIT(\"2024\")", CellValue::Text("๒๐๒๔".to_string())),
        ("=THAINUMSTRING(123)", CellValue::Text("๑๒๓".to_string())),
        ("=THAINUMSOUND(21)", CellValue::Text("ยี่สิบเอ็ด".to_string())),
        (
            "=THAIDAYOFWEEK(DATE(2024, 1, 1))",
            CellValue::Text("วันจันทร์".to_string()),
        ),
        (
            "=THAIMONTHOFYEAR(DATE(2024, 1, 1))",
            CellValue::Text("มกราคม".to_string()),
        ),
        ("=THAIYEAR(DATE(2024, 1, 1))", CellValue::Number(2567.0)),
        ("=THAISTRINGLENGTH(\"น้ำ\")", CellValue::Number(2.0)),
    ];

    for (idx, (formula, expected)) in cases.iter().enumerate() {
        let r = 8 + (idx as u32);
        wb.set_cell_input("Sheet1", r, 0, formula).unwrap();
        let actual = wb.get_cell_value("Sheet1", r, 0).unwrap();
        assert_eq!(actual, *expected, "Mismatch for {formula}");
    }
}

#[test]
fn test_fix_round1_task2_indirect_cycle_volatile_order_overflow_clipping_and_take() {
    let mut wb = Workbook::new();

    // 1. INDIRECT DefinedName self/mutual recursion must NOT blow the stack
    wb.set_defined_name_direct(DefinedName {
        name: "LoopRef".to_string(),
        scope: None,
        formula_or_ref: "=INDIRECT(\"LoopRef\")".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "LoopA".to_string(),
        scope: None,
        formula_or_ref: "=INDIRECT(\"LoopB\")".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "LoopB".to_string(),
        scope: None,
        formula_or_ref: "=INDIRECT(\"LoopA\")".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 5, 0, "=LoopRef").unwrap();
    wb.set_cell_input("Sheet1", 5, 1, "=INDIRECT(\"LoopA\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Error(ExcelError::Name)
    );

    // 2. Volatile cells (A1 < B1 lexicographically) evaluate AFTER non-volatile dirty targets
    wb.set_cell_input("Sheet1", 0, 2, "5").unwrap(); // C1 = 5
    wb.set_cell_input("Sheet1", 0, 1, "=C1*2").unwrap(); // B1 = 10
    wb.set_cell_input("Sheet1", 0, 0, "=INDIRECT(\"B1\")")
        .unwrap(); // A1 = 10
    wb.set_cell_input("Sheet1", 0, 3, "=A1+1").unwrap(); // D1 = 11
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(11.0)
    );

    wb.set_cell_input("Sheet1", 0, 2, "10").unwrap(); // C1 -> 10 => B1 -> 20, A1 -> 20, D1 -> 21
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(21.0)
    );
    assert_eq!(wb.last_eval_count("Sheet1", 0, 0).unwrap(), 1);
    assert_eq!(wb.last_eval_count("Sheet1", 0, 1).unwrap(), 1);
    assert_eq!(wb.last_eval_count("Sheet1", 0, 3).unwrap(), 1);

    // Same ordering check for OFFSET
    wb.set_cell_input("Sheet1", 1, 2, "1").unwrap(); // C2 = 1
    wb.set_cell_input("Sheet1", 1, 1, "=C2+5").unwrap(); // B2 = 6
    wb.set_cell_input("Sheet1", 1, 0, "=OFFSET(B2, 0, 0)")
        .unwrap(); // A2 = 6
    wb.set_cell_input("Sheet1", 1, 2, "100").unwrap(); // C2 -> 100 => B2 -> 105, A2 -> 105
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(105.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(105.0)
    );

    // 3. Checked i64 overflow guards in OFFSET and INDIRECT R1C1
    wb.set_cell_input(
        "Sheet1",
        6,
        0,
        "=OFFSET(A10, 9000000000000000000, 0, 9000000000000000000, 1)",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        6,
        1,
        "=INDIRECT(\"R[9223372036854775807]C1\", FALSE)",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        6,
        2,
        "=INDIRECT(\"R[-9223372036854775808]C1\", FALSE)",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 2).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // 4. Cross-sheet partial large trailing-axis clipping parity (A2:A1048576)
    wb.add_sheet_direct("SheetA").unwrap();
    wb.add_sheet_direct("SheetB").unwrap();
    wb.set_cell_input("SheetA", 1, 0, "k1").unwrap(); // A2 (ur1 = 1)
    wb.set_cell_input("SheetB", 1, 1, "match_val").unwrap(); // B2
    wb.set_cell_input("SheetB", 4, 1, "tail_val").unwrap(); // B5 (ur1 = 4)
    wb.set_cell_input(
        "Sheet1",
        7,
        0,
        "=XLOOKUP(\"k1\", SheetA!A2:A1048576, SheetB!B2:B1048576)",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        7,
        1,
        "=FILTER(SheetB!B2:B1048576, SheetA!A2:A1048576=\"k1\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        7,
        2,
        "=XLOOKUP(\"k1\", SheetA!A1:A1048576, SheetB!B2:B1048576)",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Text("match_val".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 1).unwrap(),
        CellValue::Text("match_val".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 2).unwrap(),
        CellValue::Error(ExcelError::Value)
    );

    // 5. TAKE(array, 0) returns #VALUE! while DROP(array, 0) preserves array
    wb.set_cell_input("Sheet1", 8, 0, "=TAKE({1,2,3}, 0)")
        .unwrap();
    wb.set_cell_input("Sheet1", 8, 1, "=TAKE({1,2;3,4}, 1, 0)")
        .unwrap();
    wb.set_cell_input("Sheet1", 8, 2, "=DROP({10,20}, 0)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 1).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 3).unwrap(),
        CellValue::Number(20.0)
    );
}

#[test]
fn test_task3_minors_workday_bounds_and_matrix_dim_guard() {
    let mut wb = Workbook::new();
    // Absurd WORKDAY / WORKDAY.INTL / NETWORKDAYS / NETWORKDAYS.INTL counts return #NUM! instantly
    wb.set_cell_input("Sheet1", 0, 0, "=WORKDAY(1, 1e12)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=WORKDAY(10, -1e12)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "=WORKDAY.INTL(1, 1e12, 1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=WORKDAY(1, -9223372036854775808)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 4, "=NETWORKDAYS(1, 1e12)")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "=NETWORKDAYS.INTL(1, 1e12, 1)")
        .unwrap();

    for c in 0..=5 {
        assert_eq!(
            wb.get_cell_value("Sheet1", 0, c).unwrap(),
            CellValue::Error(ExcelError::Num),
            "expected #NUM! in col {c}"
        );
    }

    // Matrix dim guard: n > 256 returns #NUM! cleanly without stalling
    wb.set_cell_input("Sheet1", 1, 0, "=MDETERM(MUNIT(257))")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "=MINVERSE(MUNIT(257))")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "=MDETERM(MUNIT(4))")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Number(1.0)
    );
}

#[test]
fn test_auditing_trace_precedents_dependents_and_evaluate_steps() {
    let mut wb = Workbook::new();
    wb.add_sheet_direct("Inputs").unwrap();
    wb.add_sheet_direct("EmptySheet").unwrap();

    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap(); // A1 = 10
    wb.set_cell_input("Sheet1", 1, 0, "20").unwrap(); // A2 = 20
    wb.set_cell_input("Sheet1", 0, 1, "5").unwrap(); // B1 = 5
    wb.set_cell_input("Sheet1", 0, 3, "0").unwrap(); // D1 = 0
    wb.set_cell_input("Sheet1", 1, 3, "=1/D1").unwrap(); // D2 = #DIV/0!
    wb.set_cell_input("Inputs", 2, 1, "100").unwrap(); // Inputs!B3 = 100

    wb.set_defined_name_direct(DefinedName {
        name: "Rate".to_string(),
        scope: None,
        formula_or_ref: "=Inputs!$B$3".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();

    // Formula with local ref, range ref, cross-sheet Defined Name, and full-col ref
    wb.set_cell_input("Sheet1", 0, 2, "=SUM(A1:A2)+B1+Rate")
        .unwrap(); // C1
    wb.set_cell_input("Sheet1", 2, 2, "=D2+1").unwrap(); // C3 depends on error cell D2
    wb.set_cell_input("Sheet1", 3, 2, "=SUM(A:A)").unwrap(); // C4 full-col ref clipped to used_range (rows 0..=3)
    wb.set_cell_input("EmptySheet", 0, 0, "=SUM(C:C)+SUM(4:4)")
        .unwrap(); // empty sheet fallback (0,2,0,2) & (3,0,3,0)

    let c1_prec = wb.trace_precedents("Sheet1", 0, 2).unwrap();
    assert!(c1_prec.contains(&("Sheet1".to_string(), 0, 0, 1, 0, false)));
    assert!(c1_prec.contains(&("Sheet1".to_string(), 0, 1, 0, 1, false)));
    assert!(c1_prec.contains(&("Inputs".to_string(), 2, 1, 2, 1, false)));

    let c3_prec = wb.trace_precedents("Sheet1", 2, 2).unwrap();
    assert_eq!(c3_prec, vec![("Sheet1".to_string(), 1, 3, 1, 3, true)]);

    let c4_prec = wb.trace_precedents("Sheet1", 3, 2).unwrap();
    assert_eq!(c4_prec, vec![("Sheet1".to_string(), 0, 0, 3, 0, false)]);

    let empty_prec = wb.trace_precedents("EmptySheet", 0, 0).unwrap();
    assert!(empty_prec.contains(&("EmptySheet".to_string(), 0, 2, 0, 2, false)));
    assert!(empty_prec.contains(&("EmptySheet".to_string(), 3, 0, 3, 0, false)));

    // Dependents: A1 -> C1 & C4; Inputs!B3 (via Rate) -> C1; D2 -> C3 (error)
    let a1_dep = wb.trace_dependents("Sheet1", 0, 0).unwrap();
    assert!(a1_dep.contains(&("Sheet1".to_string(), 0, 2, 0, 2, false)));
    assert!(a1_dep.contains(&("Sheet1".to_string(), 3, 2, 3, 2, false)));

    let b3_dep = wb.trace_dependents("Inputs", 2, 1).unwrap();
    assert_eq!(b3_dep, vec![("Sheet1".to_string(), 0, 2, 0, 2, false)]);

    let d2_dep = wb.trace_dependents("Sheet1", 1, 3).unwrap();
    assert_eq!(d2_dep, vec![("Sheet1".to_string(), 2, 2, 2, 2, true)]);

    // Spill origin & spill ghost precedents/dependents
    wb.set_cell_input("Sheet1", 5, 0, "=SEQUENCE(3)").unwrap(); // A6:A8 spill
    wb.set_cell_input("Sheet1", 5, 1, "=A7*2").unwrap(); // B6 references ghost A7
    wb.set_cell_input("Sheet1", 5, 2, "=SUM(A6#)").unwrap(); // C6 references A6#

    let c6_prec = wb.trace_precedents("Sheet1", 5, 2).unwrap();
    assert_eq!(c6_prec, vec![("Sheet1".to_string(), 5, 0, 7, 0, false)]);

    let a6_dep = wb.trace_dependents("Sheet1", 5, 0).unwrap();
    assert!(a6_dep.contains(&("Sheet1".to_string(), 5, 1, 5, 1, false)));
    assert!(a6_dep.contains(&("Sheet1".to_string(), 5, 2, 5, 2, false)));

    let a7_dep = wb.trace_dependents("Sheet1", 6, 0).unwrap();
    assert!(a7_dep.contains(&("Sheet1".to_string(), 5, 1, 5, 1, false)));
    assert!(a7_dep.contains(&("Sheet1".to_string(), 5, 2, 5, 2, false)));

    // Manual mode unsynced dependent check
    wb.set_calc_mode(CalcMode::Manual);
    wb.set_cell_input("Sheet1", 10, 0, "7").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "=A11*3").unwrap();
    let a11_dep = wb.trace_dependents("Sheet1", 10, 0).unwrap();
    assert!(a11_dep.contains(&("Sheet1".to_string(), 10, 1, 10, 1, false)));
    wb.set_calc_mode(CalcMode::Auto);

    // Step-by-step evaluate_formula_steps
    let steps = wb.evaluate_formula_steps("Sheet1", 0, 2).unwrap();
    assert!(steps.len() >= 4, "expected >=4 steps, got {steps:?}");
    assert_eq!(steps[0].0, "=SUM(A1:A2)+B1+Rate");
    for (disp, s, e, _prev) in &steps {
        let chars: Vec<char> = disp.chars().collect();
        assert!(*s <= *e && *e <= chars.len(), "bad span {s}..{e} in {disp}");
    }
    assert_eq!(steps.last().unwrap().0, "135");
    assert_eq!(steps.last().unwrap().3, "135");

    // Parentheses & short-circuit IF + Unicode char-span safety
    wb.set_cell_input("Sheet1", 12, 0, "=IF(A1>5, (1+2)*B1, 1/0)")
        .unwrap();
    let if_steps = wb.evaluate_formula_steps("Sheet1", 12, 0).unwrap();
    assert_eq!(if_steps.last().unwrap().0, "15");

    wb.set_cell_input("Sheet1", 12, 1, "=LEN(\"héllo\")+1")
        .unwrap();
    let uni_steps = wb.evaluate_formula_steps("Sheet1", 12, 1).unwrap();
    let (d0, s0, e0, p0) = &uni_steps[0];
    let slice0: String = d0.chars().skip(*s0).take(*e0 - *s0).collect();
    assert_eq!(slice0, "LEN(\"héllo\")");
    assert_eq!(p0, "5");
    assert_eq!(uni_steps.last().unwrap().0, "6");

    // Plain constant cell returns empty steps
    assert!(wb
        .evaluate_formula_steps("Sheet1", 0, 0)
        .unwrap()
        .is_empty());
}

#[test]
fn test_fix_round1_task4_eval_steps_empty_and_ref_semantics() {
    use hms_excel_core::formula::evaluate_formula_steps;

    let mut wb = Workbook::new();
    // A1 is empty; A2 holds text "5" via formula ="5"; A3 = 10; B3 = 20
    wb.set_cell_input("Sheet1", 1, 0, "=\"5\"").unwrap(); // A2 = Text("5")
    wb.set_cell_input("Sheet1", 2, 0, "10").unwrap(); // A3 = 10
    wb.set_cell_input("Sheet1", 2, 1, "20").unwrap(); // B3 = 20

    let formulas = [
        "=IF(A1=\"\", 1, 2)",
        "=IF(A1, 1, 2)",
        "=A1&\"x\"",
        "=A1=FALSE",
        "=COUNT(A1)",
        "=COUNTA(A1)",
        "=COUNTBLANK(A1)",
        "=SUM(A2)",
        "=AVERAGE(A2, 10)",
        "=MIN(A2, 10)",
        "=MAX(A2, -5)",
        "=ISNUMBER(A1)",
        "=ISNUMBER(A2)",
        "=ISTEXT(A1)",
        "=ISTEXT(A2)",
        "=ISLOGICAL(A1)",
        "=ISNONTEXT(A1)",
        "=ISNONTEXT(A2)",
        "=ISBLANK(A1)",
        "=TYPE(A1)",
        "=N(A2)",
        "=CELL(\"type\", A1)",
        "=ISFORMULA(A2)",
        "=ROW(B3)",
        "=COLUMN(B3)",
        "=ROWS(A1:C4)",
        "=COLUMNS(A1:C4)",
        "=SUM(A3+1, A2)",
        "=LEN(A1)",
    ];

    for (idx, formula) in formulas.iter().enumerate() {
        let r = 5 + idx as u32;
        wb.set_cell_input("Sheet1", r, 0, formula).unwrap();
        let live_val = wb.get_cell_value("Sheet1", r, 0).unwrap();
        let expected_step_final = match &live_val {
            CellValue::Empty => "0".to_string(),
            CellValue::Number(n) => {
                if n.fract() == 0.0 {
                    format!("{}", *n as i64)
                } else {
                    n.to_string()
                }
            }
            CellValue::Text(s) => format!("\"{}\"", s.replace('"', "\"\"")),
            CellValue::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            CellValue::Error(e) => e.as_str().to_string(),
        };
        let steps = evaluate_formula_steps(&wb, "Sheet1", r, 0).unwrap();
        assert!(!steps.is_empty(), "expected steps for {formula}");
        let actual_final = &steps.last().unwrap().0;
        assert_eq!(
            actual_final, &expected_step_final,
            "step final mismatch for {formula}: live={live_val:?}, steps={steps:?}"
        );
    }
}

#[test]
fn test_final_review_eval_defined_name_preview_unshadowed_and_strict_scoped_dag() {
    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "5").unwrap();
    wb.set_cell_input("Sheet2", 0, 0, "100").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "7").unwrap(); // B1 = 7

    // Minor #1: workbook-scoped Foo must not be shadowed by Sheet1-scoped Foo during preview
    wb.set_defined_name_direct(DefinedName {
        name: "Foo".to_string(),
        scope: None,
        formula_or_ref: "=10".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "Foo".to_string(),
        scope: Some("Sheet1".to_string()),
        formula_or_ref: "=99".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "RelName".to_string(),
        scope: None,
        formula_or_ref: "=A1*2".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();

    assert_eq!(wb.eval_defined_name_preview("Foo", None, "Sheet1"), "10");
    assert_eq!(
        wb.eval_defined_name_preview("Foo", Some("Sheet1"), "Sheet1"),
        "99"
    );
    assert_eq!(
        wb.eval_defined_name_preview("RelName", None, "Sheet1"),
        "10"
    );
    assert_eq!(
        wb.eval_defined_name_preview("RelName", None, "Sheet2"),
        "200"
    );

    // P54-T08: Existing-sheet qualified `Sheet2!OnlyGlobal` falls back to workbook-scoped
    // `OnlyGlobal` in Excel 16 and binds DAG precedents, while missing-sheet
    // `NoSuchSheet!OnlyGlobal` returns `#NAME?` without binding DAG precedents.
    wb.set_defined_name_direct(DefinedName {
        name: "OnlyGlobal".to_string(),
        scope: None,
        formula_or_ref: "=Sheet1!$B$1".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=NoSuchSheet!OnlyGlobal")
        .unwrap(); // A3 = #NAME?
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert!(
        wb.trace_dependents("Sheet1", 0, 1).unwrap().is_empty(),
        "Sheet1!B1 must NOT have Sheet1!A3 as dependent via missing NoSuchSheet!OnlyGlobal"
    );

    wb.set_cell_input("Sheet1", 1, 0, "=Sheet2!OnlyGlobal")
        .unwrap(); // A2 = 7 (falls back to workbook-scoped OnlyGlobal)
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(7.0)
    );
    assert_eq!(
        wb.trace_dependents("Sheet1", 0, 1).unwrap(),
        vec![("Sheet1".to_string(), 1, 0, 1, 0, false)]
    );

    // P55-T12: Defining Sheet2-scoped OnlyGlobal later does NOT retroactively hijack already-compiled
    // `Sheet1!A2` (`=Sheet2!OnlyGlobal` bound to workbook scope at entry time), whereas a newly
    // entered formula `Sheet1!A4` (`=Sheet2!OnlyGlobal`) binds to the Sheet2-scoped shadow (`21.0`).
    wb.set_defined_name_direct(DefinedName {
        name: "OnlyGlobal".to_string(),
        scope: Some("Sheet2".to_string()),
        formula_or_ref: "=Sheet1!$B$1*3".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(7.0)
    );
    wb.set_cell_input("Sheet1", 3, 0, "=Sheet2!OnlyGlobal")
        .unwrap(); // A4 = 21
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(21.0)
    );
    assert_eq!(
        wb.trace_dependents("Sheet1", 0, 1).unwrap(),
        vec![
            ("Sheet1".to_string(), 1, 0, 1, 0, false),
            ("Sheet1".to_string(), 3, 0, 3, 0, false),
        ]
    );
}
