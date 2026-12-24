use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
use hms_excel_core::grid::{
    CalcMode, CellCoord, FindLookIn, FindOptions, StylePatch, Workbook, XlCellType,
};
use hms_excel_core::{MAX_COLS, MAX_ROWS};

#[test]
fn test_wildcard_find_formulas_vs_values_and_sparse_replace_all() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Style A1 and XFD1048576 so we verify Replace All preserves cell style_id
    let bold_patch = StylePatch::from_json(r#"{"font":{"bold":true},"num_format":"@"}"#).unwrap();
    let a1 = CellCoord::new(0, 0).unwrap();
    let a2 = CellCoord::new(1, 0).unwrap();
    let corner = CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap();

    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", a1, a1, bold_patch.clone())),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", corner, corner, bold_patch)),
            &mut wb,
        )
        .unwrap();

    let a1_style_before = wb.get_cell_style_id("Sheet1", 0, 0).unwrap();
    let corner_style_before = wb
        .get_cell_style_id("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
        .unwrap();
    assert_ne!(a1_style_before, 0);
    assert_eq!(a1_style_before, corner_style_before);

    wb.set_cell_input("Sheet1", 0, 0, "apple").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=UPPER(A1)").unwrap();
    wb.set_cell_input("Sheet1", MAX_ROWS - 1, MAX_COLS - 1, "apple pie")
        .unwrap();

    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 2);
    assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "APPLE");

    // Case-insensitive wildcard "*APPLE*" in Values matches A1, A2 ("APPLE"), and XFD1048576
    let val_opts = FindOptions {
        query: "*APPLE*".to_string(),
        match_case: false,
        match_entire_cell: false,
        look_in: FindLookIn::Values,
        by_columns: false,
        whole_workbook: false,
    };
    let val_matches = wb.find_cells("Sheet1", &val_opts).unwrap();
    assert_eq!(val_matches.len(), 3);
    assert_eq!(val_matches[0].coord, a1);
    assert_eq!(val_matches[1].coord, a2);
    assert_eq!(val_matches[2].coord, corner);

    // Same wildcard in Formulas skips A2 (=UPPER(A1)) -> 2 matches
    let fml_opts = FindOptions {
        look_in: FindLookIn::Formulas,
        ..val_opts.clone()
    };
    let fml_matches = wb.find_cells("Sheet1", &fml_opts).unwrap();
    assert_eq!(fml_matches.len(), 2);
    assert_eq!(fml_matches[0].coord, a1);
    assert_eq!(fml_matches[1].coord, corner);

    // Replace All "apple" -> "pear" via CommandHistory (1 atomic undoable step)
    let rep_opts = FindOptions {
        query: "apple".to_string(),
        match_case: false,
        match_entire_cell: false,
        look_in: FindLookIn::Values,
        by_columns: false,
        whole_workbook: false,
    };
    let replaced = wb
        .replace_all_with_history(&mut history, "Sheet1", &rep_opts, "pear")
        .unwrap();
    assert_eq!(replaced, 2);
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "pear");
    assert_eq!(
        wb.get_cell_display("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap(),
        "pear pie"
    );
    assert_eq!(wb.get_cell_raw("Sheet1", 1, 0).unwrap(), "=UPPER(A1)");
    assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "PEAR");
    assert_eq!(
        wb.get_cell_style_id("Sheet1", 0, 0).unwrap(),
        a1_style_before
    );
    assert_eq!(
        wb.get_cell_style_id("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap(),
        corner_style_before
    );

    // 1 undo reverts BOTH sparse cells + recalculates A2 back to "APPLE"
    assert!(history.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "apple");
    assert_eq!(
        wb.get_cell_display("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap(),
        "apple pie"
    );
    assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "APPLE");
    assert_eq!(
        wb.get_cell_style_id("Sheet1", 0, 0).unwrap(),
        a1_style_before
    );

    // 1 redo re-applies both replacements + recalculates A2 back to "PEAR"
    assert!(history.redo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "pear");
    assert_eq!(
        wb.get_cell_display("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap(),
        "pear pie"
    );
    assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "PEAR");
}

#[test]
fn test_wildcards_escapes_utf8_order_manual_calc_and_whole_workbook_undo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    wb.add_sheet_direct("Sheet2").unwrap();

    // Escaped wildcards (~*, ~?, ~~), single-char '?', UTF-8 multibyte text
    wb.set_cell_input("Sheet1", 0, 0, "a*b").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "axb").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "a?b").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "a~b").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "Café ☕ apple 🍎")
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 0, "=UPPER(A4)").unwrap();
    wb.set_cell_input("Sheet2", 0, 0, "Second apple").unwrap();
    wb.set_cell_input("Sheet2", 1, 0, "=Sheet1!A4").unwrap();

    // ~* matches literal "a*b" ONLY
    let star_lit = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "a~*b".to_string(),
                match_entire_cell: true,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(star_lit.len(), 1);
    assert_eq!(star_lit[0].coord, (0, 0));

    // ~? matches literal "a?b" ONLY
    let q_lit = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "a~?b".to_string(),
                match_entire_cell: true,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(q_lit.len(), 1);
    assert_eq!(q_lit[0].coord, (1, 0));

    // ~~ matches literal "a~b" ONLY
    let tilde_lit = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "a~~b".to_string(),
                match_entire_cell: true,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(tilde_lit.len(), 1);
    assert_eq!(tilde_lit[0].coord, (2, 0));

    // Unescaped '?' matches a*b, axb, a?b, a~b
    let q_wild = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "a?b".to_string(),
                match_entire_cell: true,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(q_wild.len(), 4);

    // By rows vs by columns order on "a*"
    let by_rows = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "a*".to_string(),
                match_entire_cell: true,
                by_columns: false,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(
        by_rows
            .iter()
            .map(|m| m.coord.as_tuple())
            .collect::<Vec<_>>(),
        vec![(0, 0), (0, 1), (1, 0), (2, 0)]
    );

    let by_cols = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "a*".to_string(),
                match_entire_cell: true,
                by_columns: true,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(
        by_cols
            .iter()
            .map(|m| m.coord.as_tuple())
            .collect::<Vec<_>>(),
        vec![(0, 0), (1, 0), (2, 0), (0, 1)]
    );

    // Whole-workbook Replace All in Manual calc mode: replaces UTF-8 cell on Sheet1 & Sheet2
    wb.set_calc_mode(CalcMode::Manual);
    let count = wb
        .replace_all_with_history(
            &mut history,
            "Sheet1",
            &FindOptions {
                query: "APPLE".to_string(),
                match_case: false,
                match_entire_cell: false,
                look_in: FindLookIn::Values,
                by_columns: false,
                whole_workbook: true,
            },
            "mango",
        )
        .unwrap();
    assert_eq!(count, 2);
    assert_eq!(
        wb.get_cell_display("Sheet1", 3, 0).unwrap(),
        "Café ☕ mango 🍎"
    );
    assert_eq!(wb.get_cell_display("Sheet2", 0, 0).unwrap(), "Second mango");
    // Manual mode defers formula recalc until recalculate()
    assert_eq!(
        wb.get_cell_display("Sheet1", 4, 0).unwrap(),
        "CAFÉ ☕ APPLE 🍎"
    );
    wb.recalculate();
    assert_eq!(
        wb.get_cell_display("Sheet1", 4, 0).unwrap(),
        "CAFÉ ☕ MANGO 🍎"
    );
    assert_eq!(
        wb.get_cell_display("Sheet2", 1, 0).unwrap(),
        "Café ☕ mango 🍎"
    );

    // 1 atomic undo reverts BOTH sheets!
    assert!(history.undo(&mut wb).unwrap());
    wb.recalculate();
    assert_eq!(
        wb.get_cell_display("Sheet1", 3, 0).unwrap(),
        "Café ☕ apple 🍎"
    );
    assert_eq!(wb.get_cell_display("Sheet2", 0, 0).unwrap(), "Second apple");
    assert_eq!(
        wb.get_cell_display("Sheet1", 4, 0).unwrap(),
        "CAFÉ ☕ APPLE 🍎"
    );

    // Look in Formulas can replace inside formula text
    wb.set_calc_mode(CalcMode::Auto);
    let fml_replaced = wb
        .replace_all_with_history(
            &mut history,
            "Sheet1",
            &FindOptions {
                query: "UPPER".to_string(),
                match_case: true,
                match_entire_cell: false,
                look_in: FindLookIn::Formulas,
                by_columns: false,
                whole_workbook: false,
            },
            "LOWER",
        )
        .unwrap();
    assert_eq!(fml_replaced, 1);
    assert_eq!(wb.get_cell_raw("Sheet1", 4, 0).unwrap(), "=LOWER(A4)");
    assert_eq!(
        wb.get_cell_display("Sheet1", 4, 0).unwrap(),
        "café ☕ apple 🍎"
    );

    // TypeLib enum round-trip parity check
    assert_eq!(FindLookIn::Formulas.to_typelib_i32(), -4123);
    assert_eq!(FindLookIn::Values.to_typelib_i32(), -4163);
    assert_eq!(FindLookIn::Comments.to_typelib_i32(), -4144);
    assert_eq!(XlCellType::Constants.to_typelib_i32(), 2);
    assert_eq!(XlCellType::Blanks.to_typelib_i32(), 4);
    assert_eq!(XlCellType::Formulas.to_typelib_i32(), -4123);
    assert_eq!(XlCellType::LastCell.to_typelib_i32(), 11);
    assert_eq!(XlCellType::Visible.to_typelib_i32(), 12);
}

#[test]
fn test_go_to_special_blanks_formulas_constants_and_last_cell() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Empty sheet checks
    assert_eq!(
        wb.go_to_special("Sheet1", None, XlCellType::LastCell)
            .unwrap(),
        vec![(0, 0)]
    );
    assert!(wb
        .go_to_special("Sheet1", None, XlCellType::Blanks)
        .unwrap()
        .is_empty());
    assert!(wb
        .go_to_special("Sheet1", None, XlCellType::Constants)
        .unwrap()
        .is_empty());
    assert!(wb
        .go_to_special("Sheet1", None, XlCellType::Formulas)
        .unwrap()
        .is_empty());

    // Mixed sheet:
    // A1="x", B1=blank, C1="=1+1"
    // A2=blank (styled-only!), B2=42, C2=blank
    // A3="=B2*2", B3=blank, C3=blank
    wb.set_cell_input("Sheet1", 0, 0, "x").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "=1+1").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "42").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=B2*2").unwrap();

    // Styled-only cell at A2 (1, 0) must still count as blank, NOT constant!
    let fill_patch =
        StylePatch::from_json(r##"{"fill":{"pattern":"solid","fg_rgb":"#FFFF00"}}"##).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(1, 0).unwrap(),
                CellCoord::new(1, 0).unwrap(),
                fill_patch,
            )),
            &mut wb,
        )
        .unwrap();

    let constants = wb
        .go_to_special("Sheet1", None, XlCellType::Constants)
        .unwrap();
    assert_eq!(constants, vec![(0, 0), (1, 1)]);

    let formulas = wb
        .go_to_special("Sheet1", None, XlCellType::Formulas)
        .unwrap();
    assert_eq!(formulas, vec![(0, 2), (2, 0)]);

    let blanks = wb
        .go_to_special("Sheet1", None, XlCellType::Blanks)
        .unwrap();
    assert_eq!(blanks, vec![(0, 1), (1, 0), (1, 2), (2, 1), (2, 2)]);

    let last = wb
        .go_to_special("Sheet1", None, XlCellType::LastCell)
        .unwrap();
    assert_eq!(last, vec![(2, 2)]);

    // Bounded range selection A1:D4 (bigger than used_range A1:C3) returns all blanks in A1:D4
    let bounded = [(CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 3).unwrap())];
    let bounded_blanks = wb
        .go_to_special("Sheet1", Some(&bounded), XlCellType::Blanks)
        .unwrap();
    assert_eq!(bounded_blanks.len(), 12);

    // Whole-column selection (0, 0)..(MAX_ROWS - 1, 0) clips cleanly to used_range without OOM!
    let full_col = [(
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(MAX_ROWS - 1, 0).unwrap(),
    )];
    let col_blanks = wb
        .go_to_special("Sheet1", Some(&full_col), XlCellType::Blanks)
        .unwrap();
    assert_eq!(col_blanks, vec![(1, 0)]);
}
