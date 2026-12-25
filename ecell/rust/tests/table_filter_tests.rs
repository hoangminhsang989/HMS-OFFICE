use std::io::{Cursor, Read, Write};

use hms_excel_core::commands::{
    ApplyColumnFilterCommand, ClearAutoFilterCommand, CommandHistory, CreateTableCommand,
    DeleteTableCommand, MergeRangeCommand, ReapplyAutoFilterCommand, RemoveDuplicatesCommand,
    ResizeAxisCommand, ResizeTableCommand, SetRangeCommand, SetStyleCommand,
    SetTableColumnTotalCommand, SheetMutCommand, ShiftRowsBelowCommand, SortRangeCommand,
    ToggleAutoFilterCommand, UpdateTableCommand,
};
use hms_excel_core::format::date_to_serial;
use hms_excel_core::formula::parser::format_structured_ref_spec;
use hms_excel_core::formula::{
    parse_formula, shift_formula, Expr, StructuredRefSection, StructuredRefSpec,
};
use hms_excel_core::grid::{
    AutoFilterOperator, CellComment, CellCoord, CellHyperlink, CellValue, CustomFilterCriterion,
    CustomFilterOp, DateGroupItem, DynamicFilterCriteria, ExcelError, FillPatch, FillPattern,
    FilterColumnRule, FilterDateGroup, FontPatch, GridError, SortKey, SortOn, SortOrder, SortSpec,
    StylePatch, StyleTable, TotalsCalculation, Workbook,
};
use hms_excel_core::ooxml::styles_xml::parse_styles_xml_with_dxfs;
use hms_excel_core::ooxml::theme::ThemePalette;
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use hms_excel_core::{MAX_COLS, MAX_ROWS};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn replace_zip_entry(zip_bytes: &[u8], target: &str, new_content: &[u8]) -> Vec<u8> {
    let mut src = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let mut out = Cursor::new(Vec::new());
    {
        let mut zw = ZipWriter::new(&mut out);
        let opts =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for i in 0..src.len() {
            let mut f = src.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut data = Vec::new();
            f.read_to_end(&mut data).unwrap();
            zw.start_file(&name, opts).unwrap();
            if name.eq_ignore_ascii_case(target) {
                zw.write_all(new_content).unwrap();
            } else {
                zw.write_all(&data).unwrap();
            }
        }
        zw.finish().unwrap();
    }
    out.into_inner()
}

fn read_zip_entry(zip_bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let mut file = archive.by_name(name).unwrap();
    let mut s = String::new();
    file.read_to_string(&mut s).unwrap();
    s
}

fn zip_has_entry(zip_bytes: &[u8], name: &str) -> bool {
    let archive = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let res = archive.file_names().any(|n| n.eq_ignore_ascii_case(name));
    res
}

fn setup_sales_sheet(wb: &mut Workbook) {
    wb.set_cell_input("Sheet1", 0, 0, "Item").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Qty").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "Price").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "Amount").unwrap();

    wb.set_cell_input("Sheet1", 1, 0, "Apple").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "3").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "2.5").unwrap();

    wb.set_cell_input("Sheet1", 2, 0, "Banana").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "4").unwrap();
    wb.set_cell_input("Sheet1", 2, 2, "1.5").unwrap();
}

#[test]
fn test_totals_calculation_typelib_and_subtotal_codes() {
    assert_eq!(TotalsCalculation::None.to_typelib_i32(), 0);
    assert_eq!(TotalsCalculation::Sum.to_typelib_i32(), 1);
    assert_eq!(TotalsCalculation::Average.to_typelib_i32(), 2);
    assert_eq!(TotalsCalculation::Count.to_typelib_i32(), 3);
    assert_eq!(TotalsCalculation::CountNums.to_typelib_i32(), 4);
    assert_eq!(TotalsCalculation::Min.to_typelib_i32(), 5);
    assert_eq!(TotalsCalculation::Max.to_typelib_i32(), 6);
    assert_eq!(TotalsCalculation::StdDev.to_typelib_i32(), 7);
    assert_eq!(TotalsCalculation::Var.to_typelib_i32(), 8);
    assert_eq!(TotalsCalculation::Custom.to_typelib_i32(), 9);

    assert_eq!(TotalsCalculation::None.subtotal_code(), None);
    assert_eq!(TotalsCalculation::Sum.subtotal_code(), Some(109));
    assert_eq!(TotalsCalculation::Average.subtotal_code(), Some(101));
    assert_eq!(TotalsCalculation::Count.subtotal_code(), Some(103));
    assert_eq!(TotalsCalculation::CountNums.subtotal_code(), Some(102));
    assert_eq!(TotalsCalculation::Max.subtotal_code(), Some(104));
    assert_eq!(TotalsCalculation::Min.subtotal_code(), Some(105));
    assert_eq!(TotalsCalculation::StdDev.subtotal_code(), Some(107));
    assert_eq!(TotalsCalculation::Var.subtotal_code(), Some(110));
    assert_eq!(TotalsCalculation::Custom.subtotal_code(), None);
}

#[test]
fn test_table_creation_disambiguation_overlaps_and_palette() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Blank header + duplicate headers -> Column2, Sales, Sales2
    wb.set_cell_input("Sheet1", 0, 0, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "20").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "30").unwrap();
    wb.set_cell_input("Sheet1", 1, 3, "40").unwrap();

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(1, 3).unwrap(),
            None,
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();

    let ws = wb.sheet("Sheet1").unwrap();
    assert_eq!(ws.tables().len(), 1);
    let t1 = &ws.tables()[0];
    assert_eq!(t1.name, "Table1");
    assert_eq!(t1.display_name, "Table1");
    assert_eq!(t1.style_name, "TableStyleMedium2");
    assert_eq!(t1.columns[0].name, "Sales");
    assert_eq!(t1.columns[1].name, "Column2");
    assert_eq!(t1.columns[2].name, "Sales2");
    assert_eq!(t1.columns[3].name, "Sales3");
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Column2".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Text("Sales2".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Text("Sales3".to_string())
    );

    // Overlap with existing table must fail
    let overlap_err = hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(1, 2).unwrap(),
            CellCoord::new(3, 4).unwrap(),
            None,
            true,
            None,
        )),
        &mut wb,
    );
    assert!(matches!(overlap_err, Err(GridError::TableOverlap { .. })));

    // Merged cell overlap must fail
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(5, 0).unwrap(),
            CellCoord::new(6, 1).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    let merge_err = hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(4, 0).unwrap(),
            CellCoord::new(7, 2).unwrap(),
            None,
            true,
            None,
        )),
        &mut wb,
    );
    assert!(matches!(
        merge_err,
        Err(GridError::TableMergeConflict { .. })
    ));

    // Merging across an existing table must also fail
    let merge_into_table = hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(0, 1).unwrap(),
        )),
        &mut wb,
    );
    assert!(merge_into_table.is_err());

    // Second sheet auto-names Table2 and rejects duplicate name case-insensitively
    wb.add_sheet_direct("Sheet2").unwrap();
    let dup_name = hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 1).unwrap(),
            Some("table1".to_string()),
            true,
            None,
        )),
        &mut wb,
    );
    assert!(matches!(dup_name, Err(GridError::DuplicateTable(_))));

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 1).unwrap(),
            None,
            true,
            Some("TableStyleDark1".to_string()),
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.sheet("Sheet2").unwrap().tables()[0].name, "Table2");

    // Visual palette verification
    let header_vis = wb
        .sheet("Sheet1")
        .unwrap()
        .table_cell_visual(0, 0)
        .expect("header visual");
    assert!(header_vis.bold);
    assert!(header_vis.fill_rgb.is_some());
    assert_eq!(header_vis.font_color_rgb, Some(0xFFFFFF));

    let row1_vis = wb
        .sheet("Sheet1")
        .unwrap()
        .table_cell_visual(1, 0)
        .expect("data visual");
    assert!(!row1_vis.bold);
    assert!(row1_vis.fill_rgb.is_some());
}

#[test]
fn test_structured_ref_lexer_parser_escapes_and_eval() {
    // Parse all structured ref forms
    let parsed = parse_formula("=SUM(Sales[Amount])").unwrap();
    assert!(matches!(parsed, Expr::Call { ref name, .. } if name == "SUM"));

    let all_col = parse_formula("=Sales[[#All],[Amount]]").unwrap();
    assert!(matches!(
        all_col,
        Expr::StructuredRef {
            table: Some(ref t),
            spec: StructuredRefSpec { ref sections, col_start: Some(ref c), col_end: None },
            ..
        } if t == "Sales" && sections == &[StructuredRefSection::All] && c == "Amount"
    ));

    let range_col = parse_formula("=Sales[[#Data],[Qty]:[Amount]]").unwrap();
    assert!(matches!(
        range_col,
        Expr::StructuredRef {
            table: Some(ref t),
            spec: StructuredRefSpec {
                ref sections,
                col_start: Some(ref c1),
                col_end: Some(ref c2),
            },
            ..
        } if t == "Sales" && sections == &[StructuredRefSection::Data] && c1 == "Qty" && c2 == "Amount"
    ));

    // Escaped special characters inside column name (`'#`, `'[`, `']`, `''`, `'@`)
    let escaped = parse_formula(
        "=Sales[['#Count]] + Sales[[@Total '[USD']]] + Sales[['@Flag]] + Sales[Bob''s]",
    )
    .unwrap();
    assert!(matches!(escaped, Expr::Binary { .. }));
    let esc_col = parse_formula("=Sales[['#Count]]").unwrap();
    assert!(matches!(
        esc_col,
        Expr::StructuredRef {
            spec: StructuredRefSpec { col_start: Some(ref c), .. },
            ..
        } if c == "#Count"
    ));

    let esc_brackets = parse_formula("=Sales[Total '[USD']]").unwrap();
    assert!(matches!(
        esc_brackets,
        Expr::StructuredRef {
            spec: StructuredRefSpec { col_start: Some(ref c), .. },
            ..
        } if c == "Total [USD]"
    ));

    let this_row = parse_formula("=[@Qty]*[@Price]").unwrap();
    assert!(matches!(this_row, Expr::Binary { .. }));

    // shift_formula leaves structured refs intact while shifting normal A1 refs
    assert_eq!(
        shift_formula("=SUM(Sales[Amount])+A1", 2, 1),
        "=SUM(Sales[Amount])+B3"
    );

    // Live evaluation test
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_sales_sheet(&mut wb);
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 3).unwrap(),
            Some("Sales".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();

    // Calculated column using [@Qty]*[@Price]
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            "=[@Qty]*[@Price]",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Number(7.5)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 3).unwrap(),
        CellValue::Number(6.0)
    );

    // Turn on totals row and configure Sum on Amount (col 3) & Count on Qty (col 1)
    hist.execute(
        Box::new(UpdateTableCommand::show_totals("Sheet1", "Sales", true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetTableColumnTotalCommand::by_name(
            "Sheet1",
            "Sales",
            "Amount",
            TotalsCalculation::Sum,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetTableColumnTotalCommand::by_name(
            "Sheet1",
            "Sales",
            "Qty",
            TotalsCalculation::Count,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();

    // Col 0 has "Total", Col 1 has Count=2, Col 3 has Sum=13.5
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Text("Total".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Number(13.5)
    );

    // Structured ref formulas outside and on another sheet
    wb.add_sheet_direct("Summary").unwrap();
    wb.set_cell_input("Summary", 0, 0, "=SUM(Sales[Amount])")
        .unwrap();
    wb.set_cell_input("Summary", 0, 1, "=Sales[[#Totals],[Amount]]")
        .unwrap();
    wb.set_cell_input("Summary", 0, 2, "=Sales[[#Headers],[Price]]")
        .unwrap();
    wb.set_cell_input("Summary", 0, 3, "=ROWS(Sales[#All])")
        .unwrap();
    wb.set_cell_input("Summary", 0, 4, "=SUM(Sales[[#Data],[Qty]:[Price]])")
        .unwrap();
    wb.set_cell_input(
        "Summary",
        0,
        5,
        "=XLOOKUP(\"Banana\",Sales[Item],Sales[Amount])",
    )
    .unwrap();
    wb.set_cell_input("Summary", 0, 6, "=Sheet1!Sales[[#Totals],[Qty]]")
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 0, "=Sales[@Amount]")
        .unwrap(); // Outside data body -> #VALUE!
    wb.set_cell_input("Summary", 0, 7, "=NoSuch[Col]").unwrap(); // compile-time syntax reject (#VALUE!)
    wb.set_cell_input("Summary", 0, 8, "=Sales[MissingCol]")
        .unwrap(); // compile-time syntax reject (#VALUE!)

    assert_eq!(
        wb.get_cell_value("Summary", 0, 0).unwrap(),
        CellValue::Number(13.5)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 1).unwrap(),
        CellValue::Number(13.5)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 2).unwrap(),
        CellValue::Text("Price".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 3).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 4).unwrap(),
        CellValue::Number(11.0)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 5).unwrap(),
        CellValue::Number(6.0)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 6).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    // P49-T03: Excel 16 rejects unknown table (`NoSuch[Col]`) and missing column
    // (`Sales[MissingCol]`) at formula compile time (`#VALUE!` / `evaluate_formula_steps` reject).
    assert_eq!(
        wb.get_cell_value("Summary", 0, 7).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 8).unwrap(),
        CellValue::Error(ExcelError::Value)
    );

    // Hide row 1 (Apple) -> SUBTOTAL(109) updates totals row & Summary!B1
    wb.set_row_hidden("Sheet1", 1, true).unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Number(6.0)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 1).unwrap(),
        CellValue::Number(6.0)
    );
}

#[test]
fn test_auto_expand_header_rename_sync_and_undo_redo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_sales_sheet(&mut wb);

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 3).unwrap(),
            Some("Sales".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            "=[@Qty]*[@Price]",
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 5).unwrap(),
            "=SUM(Sales[Amount])",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(13.5)
    );

    // 1. Auto-expand when editing row immediately below table (row 3) without totals row
    hist.execute(
        Box::new(SetRangeCommand::new(
            "Sheet1",
            vec![
                (CellCoord::new(3, 0).unwrap(), "Cherry".to_string()),
                (CellCoord::new(3, 1).unwrap(), "2".to_string()),
                (CellCoord::new(3, 2).unwrap(), "5".to_string()),
            ],
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().tables()[0].range,
        (CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 3).unwrap())
    );
    // Calculated column propagated to D4 = 2 * 5 = 10
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(23.5)
    );

    // Undo auto-expand -> reverts range & F1 back to 13.5
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().tables()[0].range,
        (CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 3).unwrap())
    );
    assert_eq!(wb.get_cell_value("Sheet1", 3, 3).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(13.5)
    );

    // Redo auto-expand
    assert!(hist.redo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(23.5)
    );

    // 2. Rename header cell D1 ("Amount" -> "Revenue") syncs TableColumn & rewrites formulas
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 3).unwrap(),
            "Revenue",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().tables()[0].columns[3].name,
        "Revenue"
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM(Sales[Revenue])")
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(23.5)
    );

    // Undo header rename restores "Amount" & formula
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().tables()[0].columns[3].name,
        "Amount"
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM(Sales[Amount])")
    );

    // 3. ResizeTableCommand shrink/grow + undo
    hist.execute(
        Box::new(ResizeTableCommand::new(
            "Sheet1",
            "Sales",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 3).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(13.5)
    );
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(23.5)
    );

    // 4. DeleteTableCommand converts to range while preserving values & explicit styles
    let blue_patch = StylePatch {
        fill: Some(Some(FillPatch {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(Some(0xFFEEAA)),
            bg_rgb: None,
            gradient_degree: None,
        })),
        ..Default::default()
    };
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(1, 0).unwrap(),
            blue_patch,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(DeleteTableCommand::new("Sheet1", "Sales")),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert!(wb.sheet("Sheet1").unwrap().tables().is_empty());
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("Apple".to_string())
    );
    assert_eq!(
        wb.get_cell_style("Sheet1", 1, 0).unwrap().fill.fg_rgb,
        Some(0xFFEEAA)
    );
    // P59-T07C: Excel 16 `ListObject.Unlist()` ("Convert to Range") rewrites structured references
    // to explicit absolute A1 references so dependent formulas keep their evaluated values.
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM($D$2:$D$4)")
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(23.5)
    );

    // Undo DeleteTableCommand restores table & original structured-reference formula in F1
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(wb.sheet("Sheet1").unwrap().tables().len(), 1);
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM(Sales[Amount])")
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(23.5)
    );
}

#[test]
fn test_ooxml_table_parts_roundtrip_and_stale_cleanup() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_sales_sheet(&mut wb);

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 3).unwrap(),
            Some("Sales".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            "=[@Qty]*[@Price]",
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(UpdateTableCommand::show_totals("Sheet1", "Sales", true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetTableColumnTotalCommand::by_name(
            "Sheet1",
            "Sales",
            "Amount",
            TotalsCalculation::Sum,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "=SUM(Sales[Amount])")
        .unwrap();
    wb.eval_if_auto();

    let xlsx_bytes = write_xlsx_bytes(&wb).unwrap();
    assert!(zip_has_entry(&xlsx_bytes, "xl/tables/table1.xml"));

    let ct_xml = read_zip_entry(&xlsx_bytes, "[Content_Types].xml");
    assert!(ct_xml.contains("/xl/tables/table1.xml"));
    assert!(
        ct_xml.contains("application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml")
    );

    let rels_xml = read_zip_entry(&xlsx_bytes, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels_xml.contains("relationships/table"));
    assert!(rels_xml.contains("../tables/table1.xml"));

    let sheet_xml = read_zip_entry(&xlsx_bytes, "xl/worksheets/sheet1.xml");
    assert!(sheet_xml.contains("<tableParts count=\"1\">"));
    assert!(sheet_xml.contains("<tablePart r:id=\""));

    let table_xml = read_zip_entry(&xlsx_bytes, "xl/tables/table1.xml");
    assert!(table_xml.contains("name=\"Sales\""));
    assert!(table_xml.contains("ref=\"A1:D4\""));
    assert!(table_xml.contains("totalsRowCount=\"1\""));
    assert!(table_xml.contains("totalsRowFunction=\"sum\""));
    assert!(table_xml.contains("<calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</calculatedColumnFormula>"));
    assert!(table_xml.contains("TableStyleMedium2"));

    // Read back and verify full table metadata & formulas
    let mut wb_rt = read_xlsx_bytes(&xlsx_bytes).unwrap();
    let rt_tables = wb_rt.sheet("Sheet1").unwrap().tables();
    assert_eq!(rt_tables.len(), 1);
    assert_eq!(rt_tables[0].name, "Sales");
    assert_eq!(rt_tables[0].totals_row_count, 1);
    assert_eq!(
        rt_tables[0].columns[3].totals_calculation,
        TotalsCalculation::Sum
    );
    assert_eq!(
        rt_tables[0].columns[3].calculated_column_formula.as_deref(),
        Some("=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]")
    );
    assert_eq!(
        wb_rt.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(13.5)
    );

    // Delete table on round-tripped workbook and re-save -> stale table1.xml, rels, and override MUST vanish
    let mut rt_hist = CommandHistory::new();
    rt_hist
        .execute(
            Box::new(DeleteTableCommand::new("Sheet1", "Sales")),
            &mut wb_rt,
        )
        .unwrap();
    let cleaned_bytes = write_xlsx_bytes(&wb_rt).unwrap();
    assert!(!zip_has_entry(&cleaned_bytes, "xl/tables/table1.xml"));
    let cleaned_ct = read_zip_entry(&cleaned_bytes, "[Content_Types].xml");
    assert!(!cleaned_ct.contains("/xl/tables/table1.xml"));
    let cleaned_sheet = read_zip_entry(&cleaned_bytes, "xl/worksheets/sheet1.xml");
    assert!(!cleaned_sheet.contains("<tableParts"));
    assert!(!zip_has_entry(
        &cleaned_bytes,
        "xl/worksheets/_rels/sheet1.xml.rels"
    ));
}

#[test]
fn test_review_regressions_header_undo_calc_col_sheet_delete_resize_redo_and_brackets() {
    // 1. Blank/duplicate header disambiguation undo & redo preserve original header
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_sales_sheet(&mut wb);
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 3).unwrap(),
            Some("Sales".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 5).unwrap(),
            "=SUM(Sales[Qty])",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(7.0)
    );

    // Edit Qty -> blank "" (disambiguates to Column2)
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 1).unwrap(),
            "",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Column2".to_string())
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("Sales")
            .unwrap()
            .columns[1]
            .name,
        "Column2"
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM(Sales[Column2])")
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(7.0)
    );

    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Qty".to_string())
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("Sales")
            .unwrap()
            .columns[1]
            .name,
        "Qty"
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM(Sales[Qty])")
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(7.0)
    );

    assert!(hist.redo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Column2".to_string())
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 0, 5).unwrap().as_deref(),
        Some("=SUM(Sales[Column2])")
    );
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();

    // Edit Qty -> duplicate "Amount" (disambiguates to Amount2), undo restores "Qty"
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 1).unwrap(),
            "Amount",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Amount2".to_string())
    );
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("Qty".to_string())
    );

    // 2. Overwriting a calculated column cell preserves prev_tables so undo restores calculated_column_formula
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            "=[@Qty]*[@Price]",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("Sales")
            .unwrap()
            .columns[3]
            .calculated_column_formula
            .as_deref(),
        Some("=[@Qty]*[@Price]")
    );

    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            "100",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("Sales")
            .unwrap()
            .columns[3]
            .calculated_column_formula,
        None
    );

    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Number(7.5)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("Sales")
            .unwrap()
            .columns[3]
            .calculated_column_formula
            .as_deref(),
        Some("=[@Qty]*[@Price]")
    );
    assert!(hist.redo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("Sales")
            .unwrap()
            .columns[3]
            .calculated_column_formula,
        None
    );
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();

    // 3. Undoing SheetMutCommand::Delete marks restored tables dirty so cross-sheet refs recover from #NAME?
    let mut wb_sheet_del = Workbook::new();
    let mut hist_del = CommandHistory::new();
    hist_del
        .execute(
            Box::new(SheetMutCommand::add("DataSheet")),
            &mut wb_sheet_del,
        )
        .unwrap();
    wb_sheet_del
        .set_cell_input("DataSheet", 0, 0, "Item")
        .unwrap();
    wb_sheet_del
        .set_cell_input("DataSheet", 0, 1, "Amount")
        .unwrap();
    wb_sheet_del.set_cell_input("DataSheet", 1, 0, "A").unwrap();
    wb_sheet_del
        .set_cell_input("DataSheet", 1, 1, "7.5")
        .unwrap();
    wb_sheet_del.set_cell_input("DataSheet", 2, 0, "B").unwrap();
    wb_sheet_del
        .set_cell_input("DataSheet", 2, 1, "6.0")
        .unwrap();
    hist_del
        .execute(
            Box::new(CreateTableCommand::new(
                "DataSheet",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(2, 1).unwrap(),
                Some("Orders".to_string()),
                true,
                None,
            )),
            &mut wb_sheet_del,
        )
        .unwrap();
    hist_del
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                "=SUM(Orders[Amount])",
            )),
            &mut wb_sheet_del,
        )
        .unwrap();
    wb_sheet_del.eval_if_auto();
    assert_eq!(
        wb_sheet_del.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(13.5)
    );

    hist_del
        .execute(
            Box::new(SheetMutCommand::delete("DataSheet")),
            &mut wb_sheet_del,
        )
        .unwrap();
    wb_sheet_del.eval_if_auto();
    assert_eq!(
        wb_sheet_del.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );

    assert!(hist_del.undo(&mut wb_sheet_del).unwrap());
    wb_sheet_del.eval_if_auto();
    assert_eq!(
        wb_sheet_del.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(13.5)
    );

    // 4. ResizeTableCommand shrink -> undo -> redo marks evicted rows in prev_table dirty
    let mut wb_resize = Workbook::new();
    let mut hist_res = CommandHistory::new();
    setup_sales_sheet(&mut wb_resize);
    wb_resize.set_cell_input("Sheet1", 3, 0, "Cherry").unwrap();
    wb_resize.set_cell_input("Sheet1", 3, 1, "5").unwrap();
    wb_resize.set_cell_input("Sheet1", 3, 2, "2").unwrap();
    hist_res
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(3, 3).unwrap(),
                Some("Sales".to_string()),
                true,
                None,
            )),
            &mut wb_resize,
        )
        .unwrap();
    hist_res
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(1, 3).unwrap(),
                "=[@Qty]*[@Price]",
            )),
            &mut wb_resize,
        )
        .unwrap();
    wb_resize.eval_if_auto();
    assert_eq!(
        wb_resize.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Number(10.0)
    );

    hist_res
        .execute(
            Box::new(ResizeTableCommand::new(
                "Sheet1",
                "Sales",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(2, 3).unwrap(),
            )),
            &mut wb_resize,
        )
        .unwrap();
    wb_resize.eval_if_auto();
    assert_eq!(
        wb_resize.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    assert!(hist_res.undo(&mut wb_resize).unwrap());
    wb_resize.eval_if_auto();
    assert_eq!(
        wb_resize.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Number(10.0)
    );

    assert!(hist_res.redo(&mut wb_resize).unwrap());
    wb_resize.eval_if_auto();
    assert_eq!(
        wb_resize.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // 5. format_structured_ref_spec quotes operators/non-ident chars in [@[...]] and round-trips
    for (col, expected) in [
        ("Qty", "[@Qty]"),
        ("Qty+Tax", "[@[Qty+Tax]]"),
        ("A&B", "[@[A&B]]"),
        ("Total [USD]", "[@[Total '[USD']]]"),
    ] {
        let spec = StructuredRefSpec {
            sections: vec![StructuredRefSection::ThisRow],
            col_start: Some(col.to_string()),
            col_end: None,
        };
        assert_eq!(format_structured_ref_spec(&spec), expected);
    }

    // Rename "Qty" -> "Qty+Tax" rewrites [@Qty] -> [@[Qty+Tax]] and still evaluates
    hist_res
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 1).unwrap(),
                "Qty+Tax",
            )),
            &mut wb_resize,
        )
        .unwrap();
    wb_resize.eval_if_auto();
    assert_eq!(
        wb_resize
            .get_cell_formula("Sheet1", 1, 3)
            .unwrap()
            .as_deref(),
        Some("=[@[Qty+Tax]]*[@Price]")
    );
    assert_eq!(
        wb_resize.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Number(7.5)
    );
}

// ============================================================================
// Phase 5 Task 2 Tests: AutoFilter, Hidden-Row Sync, Sort & OOXML Round-Trip
// ============================================================================

#[test]
fn test_filter_sort_typelib_enums() {
    assert_eq!(AutoFilterOperator::And.to_typelib_i32(), 1);
    assert_eq!(AutoFilterOperator::Or.to_typelib_i32(), 2);
    assert_eq!(AutoFilterOperator::Top10Items.to_typelib_i32(), 3);
    assert_eq!(AutoFilterOperator::Bottom10Items.to_typelib_i32(), 4);
    assert_eq!(AutoFilterOperator::Top10Percent.to_typelib_i32(), 5);
    assert_eq!(AutoFilterOperator::Bottom10Percent.to_typelib_i32(), 6);
    assert_eq!(AutoFilterOperator::FilterValues.to_typelib_i32(), 7);
    assert_eq!(AutoFilterOperator::FilterCellColor.to_typelib_i32(), 8);
    assert_eq!(AutoFilterOperator::FilterFontColor.to_typelib_i32(), 9);
    assert_eq!(AutoFilterOperator::FilterIcon.to_typelib_i32(), 10);
    assert_eq!(AutoFilterOperator::FilterDynamic.to_typelib_i32(), 11);
    assert_eq!(AutoFilterOperator::FilterNoFill.to_typelib_i32(), 12);
    assert_eq!(
        AutoFilterOperator::FilterAutomaticFontColor.to_typelib_i32(),
        13
    );
    assert_eq!(AutoFilterOperator::FilterNoIcon.to_typelib_i32(), 14);

    assert_eq!(DynamicFilterCriteria::Today.to_typelib_i32(), 1);
    assert_eq!(DynamicFilterCriteria::AboveAverage.to_typelib_i32(), 33);
    assert_eq!(DynamicFilterCriteria::BelowAverage.to_typelib_i32(), 34);
    assert_eq!(
        DynamicFilterCriteria::parse_str("xlFilterAllDatesInPeriodFebruray"),
        Some(DynamicFilterCriteria::AllDatesInPeriodFebruary)
    );
    assert_eq!(
        DynamicFilterCriteria::AllDatesInPeriodFebruary.to_typelib_i32(),
        22
    );

    assert_eq!(FilterDateGroup::Year.to_typelib_i32(), 0);
    assert_eq!(FilterDateGroup::Month.to_typelib_i32(), 1);
    assert_eq!(FilterDateGroup::Day.to_typelib_i32(), 2);

    assert_eq!(SortOrder::Ascending.to_typelib_i32(), 1);
    assert_eq!(SortOrder::Descending.to_typelib_i32(), 2);

    assert_eq!(SortOn::Values.to_typelib_i32(), 0);
    assert_eq!(SortOn::CellColor.to_typelib_i32(), 1);
    assert_eq!(SortOn::FontColor.to_typelib_i32(), 2);
    assert_eq!(SortOn::Icon.to_typelib_i32(), 3);
}

fn setup_filter_sheet(wb: &mut Workbook, hist: &mut CommandHistory) {
    let rows = [
        ("Name", "Category", "Amount", "OrderDate", "Status"),
        ("Alpha", "Fruit", "10", "46037", "Active"), // 2026-01-15
        ("Beta", "Veg", "25", "46073", "Paused"),    // 2026-02-20
        ("Alps", "Fruit", "50", "46037", "Active"),  // 2026-01-15
        ("Gamma", "Veg", "15", "45992", ""),         // 2025-12-01, blank status
        ("Delta", "Fruit", "40", "46082", "100% Done"), // 2026-03-01
        ("Echo", "Grain", "5", "46050", "Pending"),  // 2026-01-28
    ];
    for (r, row) in rows.iter().enumerate() {
        for (c, val) in [row.0, row.1, row.2, row.3, row.4].iter().enumerate() {
            if !val.is_empty() {
                wb.set_cell_input("Sheet1", r as u32, c as u16, val)
                    .unwrap();
            }
        }
    }
    // Format OrderDate column D2:D7 as yyyy-mm-dd
    let date_patch = StylePatch {
        num_format: Some(Some("yyyy-mm-dd".to_string())),
        ..Default::default()
    };
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            CellCoord::new(6, 3).unwrap(),
            date_patch,
        )),
        wb,
    )
    .unwrap();

    // Fill color on A2 & A4 (Red 0xFF0000), Font color on A3 (Blue 0x0000FF)
    let red_fill = StylePatch {
        fill: Some(Some(FillPatch {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(Some(0xFF0000)),
            bg_rgb: None,
            gradient_degree: None,
        })),
        ..Default::default()
    };
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(1, 0).unwrap(),
            red_fill.clone(),
        )),
        wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(3, 0).unwrap(),
            CellCoord::new(3, 0).unwrap(),
            red_fill,
        )),
        wb,
    )
    .unwrap();
    let blue_font = StylePatch {
        font: Some(Some(FontPatch {
            color_rgb: Some(Some(0x0000FF)),
            ..Default::default()
        })),
        ..Default::default()
    };
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(2, 0).unwrap(),
            CellCoord::new(2, 0).unwrap(),
            blue_font,
        )),
        wb,
    )
    .unwrap();

    // Summary formulas outside range
    wb.set_cell_input("Sheet1", 8, 2, "=SUBTOTAL(109, C2:C7)")
        .unwrap();
    wb.set_cell_input("Sheet1", 9, 2, "=SUBTOTAL(9, C2:C7)")
        .unwrap();
    wb.set_cell_input("Sheet1", 10, 2, "=AGGREGATE(9, 5, C2:C7)")
        .unwrap();
    wb.eval_if_auto();
}

#[test]
fn test_sheet_autofilter_criteria_subtotal_and_manual_vs_filter_hidden() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_filter_sheet(&mut wb, &mut hist);

    // Manually hide row 3 ("Alps", Amount=50) before filtering
    wb.set_row_hidden("Sheet1", 3, true).unwrap();
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_manually_hidden(3)
        .unwrap());
    assert!(!wb.sheet("Sheet1").unwrap().is_row_filter_hidden(3).unwrap());
    // SUBTOTAL(9) includes manual hidden row -> 145; SUBTOTAL(109) excludes it -> 95
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 2).unwrap(),
        CellValue::Number(145.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Number(95.0)
    );

    // Toggle AutoFilter via single cell CurrentRegion detection at (0, 0)
    hist.execute(
        Box::new(ToggleAutoFilterCommand::new(
            "Sheet1",
            Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(0, 0).unwrap())),
            None,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    let af = wb
        .sheet("Sheet1")
        .unwrap()
        .auto_filter()
        .expect("auto_filter active");
    assert_eq!(
        af.range,
        (CellCoord::new(0, 0).unwrap(), CellCoord::new(6, 4).unwrap())
    );

    // Verify get_column_filter_options metadata on Category (col_id 1), OrderDate (col_id 3), Status (col_id 4)
    let opts_date = wb.get_column_filter_options("Sheet1", 3, None).unwrap();
    assert_eq!(opts_date.date_tree.len(), 2); // 2025 & 2026
    assert_eq!(opts_date.date_tree[0].year, 2025);
    assert_eq!(opts_date.date_tree[1].year, 2026);
    let opts_status = wb.get_column_filter_options("Sheet1", 4, None).unwrap();
    assert_eq!(opts_status.blank_count, 1);
    let opts_name = wb.get_column_filter_options("Sheet1", 0, None).unwrap();
    assert_eq!(opts_name.fill_colors, vec![0xFF0000]);
    assert_eq!(opts_name.font_colors, vec![0x0000FF]);

    // 1. Values + include_blank on Status (col_id 4): keep Active + blanks (rows 1, 3, 4)
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            4,
            Some(FilterColumnRule::Values {
                values: vec!["Active".to_string()],
                include_blank: true,
                date_groups: Vec::new(),
            }),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    // Hidden by filter: rows 2, 5, 6; row 3 stays manually hidden; visible: rows 1 (10) & 4 (15)
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 3).unwrap());
    assert!(!wb.is_row_hidden("Sheet1", 4).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 5).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 6).unwrap());
    // SUBTOTAL(109) = 10 + 15 = 25; SUBTOTAL(9) ignores filter-hidden (2,5,6) and includes manually hidden (3: 50) -> 10 + 50 + 15 = 75!
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Number(25.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 2).unwrap(),
        CellValue::Number(75.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 2).unwrap(),
        CellValue::Number(25.0)
    );

    // Clear filter -> ONLY filter_hidden_rows (2, 5, 6) are revealed; row 3 remains manually hidden!
    hist.execute(
        Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert!(!wb.is_row_hidden("Sheet1", 2).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 3).unwrap());
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_manually_hidden(3)
        .unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Number(95.0)
    );

    // Undo ClearAutoFilter -> restores filter and SUBTOTAL(109)=25
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Number(25.0)
    );
    hist.execute(
        Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();

    // 2. Wildcards & Custom 2-criteria (Name starts with A* AND not "Alps", or ~% escaped wildcard)
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            0,
            Some(FilterColumnRule::Custom {
                criteria: vec![
                    CustomFilterCriterion {
                        op: CustomFilterOp::Equals,
                        val: "A*".to_string(),
                    },
                    CustomFilterCriterion {
                        op: CustomFilterOp::NotEquals,
                        val: "Alps".to_string(),
                    },
                ],
                and_mode: true,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap()); // Alpha
    assert!(wb.is_row_hidden("Sheet1", 3).unwrap()); // Alps excluded
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap()); // Beta excluded

    // 3. Date group hierarchy (2026-01 -> rows 1, 3, 6)
    hist.execute(
        Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            3,
            Some(FilterColumnRule::Values {
                values: Vec::new(),
                include_blank: false,
                date_groups: vec![DateGroupItem {
                    grouping: FilterDateGroup::Month,
                    year: 2026,
                    month: Some(1),
                    day: None,
                    hour: None,
                    minute: None,
                    second: None,
                }],
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap()); // Feb 2026
    assert!(wb.is_row_hidden("Sheet1", 4).unwrap()); // Dec 2025
    assert!(!wb.is_row_hidden("Sheet1", 6).unwrap()); // Jan 2026

    // 4. Top10 (Top 2 items on Amount -> 50 (row 3) and 40 (row 5))
    hist.execute(
        Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            2,
            Some(FilterColumnRule::Top10 {
                top: true,
                percent: false,
                val: 2.0,
                filter_val: None,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap()); // 10
    assert!(!wb.is_row_hidden("Sheet1", 5).unwrap()); // 40
    assert!(wb.is_row_hidden("Sheet1", 6).unwrap()); // 5

    // 5. Dynamic AboveAverage (avg of [10,25,50,15,40,5] = 24.166 -> keeps 25, 50, 40)
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            2,
            Some(FilterColumnRule::Dynamic {
                criteria: DynamicFilterCriteria::AboveAverage,
                val: None,
                max_val: None,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap()); // 10
    assert!(!wb.is_row_hidden("Sheet1", 2).unwrap()); // 25
    assert!(!wb.is_row_hidden("Sheet1", 5).unwrap()); // 40

    // 6. Color Filter (Red fill on Name -> rows 1 and 3; Blue font -> row 2)
    hist.execute(
        Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            0,
            Some(FilterColumnRule::Color {
                target_rgb: Some(0xFF0000),
                is_font: false,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 4).unwrap());

    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            0,
            Some(FilterColumnRule::Color {
                target_rgb: Some(0x0000FF),
                is_font: true,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap());
    assert!(!wb.is_row_hidden("Sheet1", 2).unwrap());

    // 7. ReapplyAutoFilter after modifying a cell + undo
    hist.execute(
        Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            2,
            Some(FilterColumnRule::Custom {
                criteria: vec![CustomFilterCriterion {
                    op: CustomFilterOp::GreaterEqual,
                    val: "25".to_string(),
                }],
                and_mode: true,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap()); // Amount=10 hidden
    wb.set_cell_input("Sheet1", 1, 2, "30").unwrap();
    // Row 1 still hidden until ReapplyAutoFilter runs!
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap());
    hist.execute(
        Box::new(ReapplyAutoFilterCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Number(95.0)
    );
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap());
}

#[test]
fn test_table_autofilter_overlap_guard_and_totals_sync() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_sales_sheet(&mut wb);
    wb.set_cell_input("Sheet1", 3, 0, "Cherry").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "2").unwrap();
    wb.set_cell_input("Sheet1", 3, 2, "5").unwrap();

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 3).unwrap(),
            Some("Sales".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 3).unwrap(),
            "=[@Qty]*[@Price]",
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(UpdateTableCommand::show_totals("Sheet1", "Sales", true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetTableColumnTotalCommand::by_name(
            "Sheet1",
            "Sales",
            "Amount",
            TotalsCalculation::Sum,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 3).unwrap(),
        CellValue::Number(23.5)
    );

    // Sheet-level AutoFilter overlapping table must be rejected
    let overlap_err = hist.execute(
        Box::new(ToggleAutoFilterCommand::new(
            "Sheet1",
            Some((CellCoord::new(0, 2).unwrap(), CellCoord::new(4, 5).unwrap())),
            Some(true),
            None,
        )),
        &mut wb,
    );
    assert!(matches!(
        overlap_err,
        Err(GridError::InvalidAutoFilterRange(_))
    ));

    // Filter Table "Sales" to Item == "Apple" or "Cherry"
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            Some("Sales".to_string()),
            0,
            Some(FilterColumnRule::Values {
                values: vec!["Apple".to_string(), "Cherry".to_string()],
                include_blank: false,
                date_groups: Vec::new(),
            }),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap());
    assert!(!wb.is_row_hidden("Sheet1", 4).unwrap()); // Totals row NEVER hidden!
                                                      // Totals row updates automatically: Apple (7.5) + Cherry (10.0) = 17.5
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 3).unwrap(),
        CellValue::Number(17.5)
    );

    // Undo restores all rows & 23.5
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert!(!wb.is_row_hidden("Sheet1", 2).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 3).unwrap(),
        CellValue::Number(23.5)
    );
}

#[test]
fn test_sort_range_collation_formulas_styles_comments_merges_and_undo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Header row 0 + mixed type data rows 1..=7
    wb.set_cell_input("Sheet1", 0, 0, "Key").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Sub").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "Calc").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "Anchor").unwrap();

    wb.set_cell_input("Sheet1", 1, 0, "beta").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "=B2*2").unwrap();
    wb.set_cell_input("Sheet1", 1, 3, "=B$2").unwrap();

    // Row 2: Blank key, row-level yellow style, comment, hyperlink
    wb.set_cell_input("Sheet1", 2, 1, "99").unwrap();
    wb.set_cell_input("Sheet1", 2, 2, "=B3*2").unwrap();
    let yellow_patch = StylePatch {
        fill: Some(Some(FillPatch {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(Some(0xFFFF00)),
            bg_rgb: None,
            gradient_degree: None,
        })),
        ..Default::default()
    };
    hist.execute(
        Box::new(SetStyleCommand::row_style("Sheet1", 2, yellow_patch)),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_comment(
        "Sheet1",
        2,
        1,
        Some(CellComment {
            text: "blank key row".to_string(),
            author: Some("QA".to_string()),
        }),
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "Sheet1",
        2,
        1,
        Some(CellHyperlink {
            target: "https://example.com".to_string(),
            location: None,
            display: Some("Link".to_string()),
            tooltip: None,
        }),
    )
    .unwrap();

    wb.set_cell_input("Sheet1", 3, 0, "30").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "1").unwrap();
    wb.set_cell_input("Sheet1", 3, 2, "=B4*2").unwrap();

    wb.set_cell_input("Sheet1", 4, 0, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 4, 1, "5").unwrap();
    wb.set_cell_input("Sheet1", 4, 2, "=B5*2").unwrap();

    wb.set_cell_input("Sheet1", 5, 0, "#DIV/0!").unwrap();
    wb.set_cell_input("Sheet1", 5, 1, "7").unwrap();
    wb.set_cell_input("Sheet1", 5, 2, "=B6*2").unwrap();

    wb.set_cell_input("Sheet1", 6, 0, "Alpha").unwrap();
    wb.set_cell_input("Sheet1", 6, 1, "20").unwrap();
    wb.set_cell_input("Sheet1", 6, 2, "=B7*2").unwrap();

    wb.set_cell_input("Sheet1", 7, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 7, 1, "2").unwrap();
    wb.set_cell_input("Sheet1", 7, 2, "=B8*2").unwrap();
    wb.eval_if_auto();

    // Sort Ascending: Numbers (10, 30) < Text ("Alpha", "beta") < Bools (TRUE) < Errors (#DIV/0!) < Blanks!
    hist.execute(
        Box::new(SortRangeCommand::new(
            "Sheet1",
            SortSpec {
                range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(7, 3).unwrap()),
                keys: vec![SortKey {
                    col_offset: 0,
                    order: SortOrder::Ascending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Key".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Text("Alpha".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Text("beta".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(wb.get_cell_value("Sheet1", 7, 0).unwrap(), CellValue::Empty);

    // Check formula shifting & $2 preservation on "beta" (moved row 1 -> row 4)
    assert_eq!(
        wb.get_cell_formula("Sheet1", 4, 2).unwrap().as_deref(),
        Some("=B5*2")
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 2).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 4, 3).unwrap().as_deref(),
        Some("=B$2")
    );

    // Blank key row moved row 2 -> row 7: row-level yellow style, comment, hyperlink moved with it!
    assert_eq!(
        wb.get_cell_style("Sheet1", 7, 0).unwrap().fill.fg_rgb,
        Some(0xFFFF00)
    );
    assert_eq!(
        wb.get_cell_style("Sheet1", 7, 1).unwrap().fill.fg_rgb,
        Some(0xFFFF00)
    );
    assert_eq!(
        wb.get_cell_comment("Sheet1", 7, 1).unwrap().as_deref(),
        Some("blank key row")
    );
    assert_eq!(
        wb.get_cell_hyperlink("Sheet1", 7, 1).unwrap().as_deref(),
        Some("https://example.com")
    );
    // Row 2 now has "30" (was row 3, had no yellow fill) -> should NOT inherit row 2's yellow fill!
    assert_eq!(wb.get_cell_style("Sheet1", 2, 0).unwrap().fill.fg_rgb, None);

    // Sort Descending: Errors > Bools > Text > Numbers, AND Blanks STILL LAST at row 7!
    hist.execute(
        Box::new(SortRangeCommand::new(
            "Sheet1",
            SortSpec {
                range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(7, 3).unwrap()),
                keys: vec![SortKey {
                    col_offset: 0,
                    order: SortOrder::Descending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Text("beta".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Text("Alpha".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(wb.get_cell_value("Sheet1", 7, 0).unwrap(), CellValue::Empty);

    // Undo twice restores original order cleanly
    assert!(hist.undo(&mut wb).unwrap());
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("beta".to_string())
    );
    assert_eq!(wb.get_cell_value("Sheet1", 2, 0).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_comment("Sheet1", 2, 1).unwrap().as_deref(),
        Some("blank key row")
    );
    assert_eq!(
        wb.get_cell_formula("Sheet1", 1, 2).unwrap().as_deref(),
        Some("=B2*2")
    );

    // Merged-cell overlap rejection
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(4, 3).unwrap(),
            CellCoord::new(5, 4).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    let merge_sort_err = hist.execute(
        Box::new(SortRangeCommand::new(
            "Sheet1",
            SortSpec {
                range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(7, 3).unwrap()),
                keys: vec![SortKey {
                    col_offset: 0,
                    order: SortOrder::Ascending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    );
    assert!(matches!(
        merge_sort_err,
        Err(GridError::MergeOverlap { .. })
    ));
}

#[test]
fn test_ooxml_autofilter_sortstate_and_hidden_row_reconciliation() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    setup_filter_sheet(&mut wb, &mut hist);

    // Manually hide row 3 ("Alps") AND turn on sheet AutoFilter with Custom + ColorFilter + DateGroupItem + Sort
    wb.set_row_hidden("Sheet1", 3, true).unwrap();
    hist.execute(
        Box::new(ToggleAutoFilterCommand::new(
            "Sheet1",
            Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(6, 4).unwrap())),
            Some(true),
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            0,
            Some(FilterColumnRule::Color {
                target_rgb: Some(0xFF0000),
                is_font: false,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    // Apply another sheet with Table AutoFilter + Custom + Dynamic + Top10
    wb.add_sheet_direct("Orders").unwrap();
    wb.set_cell_input("Orders", 0, 0, "Item").unwrap();
    wb.set_cell_input("Orders", 0, 1, "Qty").unwrap();
    wb.set_cell_input("Orders", 1, 0, "A").unwrap();
    wb.set_cell_input("Orders", 1, 1, "10").unwrap();
    wb.set_cell_input("Orders", 2, 0, "B").unwrap();
    wb.set_cell_input("Orders", 2, 1, "50").unwrap();
    wb.set_cell_input("Orders", 3, 0, "C").unwrap();
    wb.set_cell_input("Orders", 3, 1, "30").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Orders",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 1).unwrap(),
            Some("OrderTbl".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Orders",
            Some("OrderTbl".to_string()),
            1,
            Some(FilterColumnRule::Top10 {
                top: true,
                percent: false,
                val: 2.0,
                filter_val: None,
            }),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SortRangeCommand::new(
            "Orders",
            SortSpec {
                range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 1).unwrap()),
                keys: vec![SortKey {
                    col_offset: 1,
                    order: SortOrder::Descending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    let styles_xml = read_zip_entry(&bytes, "xl/styles.xml");
    let table1_xml = read_zip_entry(&bytes, "xl/tables/table1.xml");

    assert!(sheet1_xml.contains("<autoFilter ref=\"A1:E7\">"));
    assert!(sheet1_xml.contains("<colorFilter dxfId=\"0\""));
    // Strict ECMA-376 order: sheetData -> autoFilter
    let sd_pos = sheet1_xml.find("</sheetData>").unwrap();
    let af_pos = sheet1_xml.find("<autoFilter").unwrap();
    assert!(sd_pos < af_pos);
    assert!(styles_xml.contains("<dxfs count=\"1\">"));
    assert!(table1_xml.contains("<top10"));
    assert!(table1_xml.contains("<sortState"));

    // Reload from OOXML and check reconciliation + clear
    let mut wb_rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(wb_rt.sheet("Sheet1").unwrap().auto_filter().is_some());
    assert!(wb_rt.is_row_hidden("Sheet1", 2).unwrap());
    assert!(wb_rt.is_row_hidden("Sheet1", 3).unwrap());
    assert!(wb_rt
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(2)
        .unwrap());
    // Row 3 matched Red fill, so it was MANUALLY hidden!
    assert!(wb_rt
        .sheet("Sheet1")
        .unwrap()
        .is_row_manually_hidden(3)
        .unwrap());

    // Clearing AutoFilter on reloaded workbook reveals row 2 while preserving row 3 manual hide!
    let mut rt_hist = CommandHistory::new();
    rt_hist
        .execute(
            Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
            &mut wb_rt,
        )
        .unwrap();
    wb_rt.eval_if_auto();
    assert!(!wb_rt.is_row_hidden("Sheet1", 2).unwrap());
    assert!(wb_rt.is_row_hidden("Sheet1", 3).unwrap());

    // Table Top10 + Sort preserved on Orders
    let ord_tbl = wb_rt
        .sheet("Orders")
        .unwrap()
        .table_by_name("OrderTbl")
        .unwrap();
    assert!(ord_tbl.auto_filter.as_ref().unwrap().sort_state.is_some());
    assert_eq!(
        wb_rt.get_cell_value("Orders", 1, 1).unwrap(),
        CellValue::Number(50.0)
    );
    assert!(wb_rt.is_row_hidden("Orders", 3).unwrap()); // 10 was filtered out by Top 2
    rt_hist
        .execute(
            Box::new(ClearAutoFilterCommand::new(
                "Orders",
                Some("OrderTbl".to_string()),
            )),
            &mut wb_rt,
        )
        .unwrap();
    assert!(!wb_rt.is_row_hidden("Orders", 3).unwrap());
}

#[test]
fn test_date_groups_with_1904_calendar() {
    let mut wb = Workbook::new();
    wb.set_date_1904(true);
    let mut hist = CommandHistory::new();

    wb.set_cell_input("Sheet1", 0, 0, "D").unwrap();
    let d1 = date_to_serial(2026, 4, 10, true).unwrap();
    let d2 = date_to_serial(2026, 5, 10, true).unwrap();
    wb.set_cell_input("Sheet1", 1, 0, &d1.to_string()).unwrap();
    wb.set_cell_input("Sheet1", 2, 0, &d2.to_string()).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(2, 0).unwrap(),
            StylePatch {
                num_format: Some(Some("yyyy-mm-dd".to_string())),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();

    hist.execute(
        Box::new(ToggleAutoFilterCommand::new(
            "Sheet1",
            Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 0).unwrap())),
            Some(true),
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            0,
            Some(FilterColumnRule::Values {
                values: Vec::new(),
                include_blank: false,
                date_groups: vec![DateGroupItem {
                    grouping: FilterDateGroup::Month,
                    year: 2026,
                    month: Some(4),
                    day: None,
                    hour: None,
                    minute: None,
                    second: None,
                }],
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap());
}

#[test]
fn test_task2_review_fixes_sortstate_bounded_scans_empty_filters_ht0_and_dxfs_bgcolor() {
    // 1) [Important #1] Sub-range <sortState> col_offset relative to sortState.range.0.col
    // for both Sheet AutoFilter and Table AutoFilter
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "A").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "B").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "C").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "D").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "x").unwrap();
    wb.set_cell_input("Sheet1", 1, 3, "10").unwrap();
    wb.set_cell_input("Sheet1", 2, 2, "y").unwrap();
    wb.set_cell_input("Sheet1", 2, 3, "30").unwrap();
    hist.execute(
        Box::new(ToggleAutoFilterCommand::new(
            "Sheet1",
            Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 3).unwrap())),
            Some(true),
            None,
        )),
        &mut wb,
    )
    .unwrap();
    // Sub-range C1:D3 (cols 2..=3), key col_offset = 1 -> column D (col 3)
    hist.execute(
        Box::new(SortRangeCommand::new(
            "Sheet1",
            SortSpec {
                range: (CellCoord::new(0, 2).unwrap(), CellCoord::new(2, 3).unwrap()),
                keys: vec![SortKey {
                    col_offset: 1,
                    order: SortOrder::Descending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Number(30.0)
    );

    wb.add_sheet_direct("TblSheet").unwrap();
    wb.set_cell_input("TblSheet", 0, 1, "K").unwrap();
    wb.set_cell_input("TblSheet", 0, 2, "M").unwrap();
    wb.set_cell_input("TblSheet", 0, 3, "N").unwrap();
    wb.set_cell_input("TblSheet", 1, 2, "a").unwrap();
    wb.set_cell_input("TblSheet", 1, 3, "5").unwrap();
    wb.set_cell_input("TblSheet", 2, 2, "b").unwrap();
    wb.set_cell_input("TblSheet", 2, 3, "25").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "TblSheet",
            CellCoord::new(0, 1).unwrap(),
            CellCoord::new(2, 3).unwrap(),
            Some("SubTbl".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SortRangeCommand::new(
            "TblSheet",
            SortSpec {
                range: (CellCoord::new(0, 2).unwrap(), CellCoord::new(2, 3).unwrap()),
                keys: vec![SortKey {
                    col_offset: 1,
                    order: SortOrder::Descending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();

    let raw_sort = write_xlsx_bytes(&wb).unwrap();
    let s1_xml = read_zip_entry(&raw_sort, "xl/worksheets/sheet1.xml");
    let t1_xml = read_zip_entry(&raw_sort, "xl/tables/table1.xml");
    assert!(s1_xml.contains("<sortState ref=\"C2:D3\">"));
    assert!(s1_xml.contains("<sortCondition descending=\"1\" ref=\"D2:D3\"/>"));
    assert!(t1_xml.contains("<sortState ref=\"C2:D3\">"));
    assert!(t1_xml.contains("<sortCondition descending=\"1\" ref=\"D2:D3\"/>"));

    let wb_sort_rt = read_xlsx_bytes(&raw_sort).unwrap();
    let af_rt = wb_sort_rt.sheet("Sheet1").unwrap().auto_filter().unwrap();
    let ss_rt = af_rt.sort_state.as_ref().unwrap();
    assert_eq!(ss_rt.range.0, CellCoord::new(1, 2).unwrap());
    assert_eq!(ss_rt.keys[0].col_offset, 1);
    let tbl_ss_rt = wb_sort_rt
        .sheet("TblSheet")
        .unwrap()
        .table_by_name("SubTbl")
        .unwrap()
        .auto_filter
        .as_ref()
        .unwrap()
        .sort_state
        .as_ref()
        .unwrap();
    assert_eq!(tbl_ss_rt.range.0, CellCoord::new(1, 2).unwrap());
    assert_eq!(tbl_ss_rt.keys[0].col_offset, 1);

    // 2) [Important #2] Bounded MAX_ROWS AutoFilter & dropdown options
    let mut wb_max = Workbook::new();
    let mut hist_max = CommandHistory::new();
    // Empty sheet full-col AutoFilter stays O(1) without allocating 1M rows
    hist_max
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((
                    CellCoord::new(0, 0).unwrap(),
                    CellCoord::new(MAX_ROWS - 1, 1).unwrap(),
                )),
                Some(true),
                None,
            )),
            &mut wb_max,
        )
        .unwrap();
    let empty_opts = wb_max.get_column_filter_options("Sheet1", 0, None).unwrap();
    assert_eq!(empty_opts.total_rows, 0);
    // Add data rows 1..=3 and filter on MAX_ROWS range
    wb_max.set_cell_input("Sheet1", 0, 0, "K").unwrap();
    wb_max.set_cell_input("Sheet1", 1, 0, "One").unwrap();
    wb_max.set_cell_input("Sheet1", 2, 0, "Two").unwrap();
    wb_max.set_cell_input("Sheet1", 3, 0, "One").unwrap();
    hist_max
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Values {
                    values: vec!["One".to_string()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb_max,
        )
        .unwrap();
    assert!(!wb_max.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb_max.is_row_hidden("Sheet1", 2).unwrap());
    assert!(!wb_max.is_row_hidden("Sheet1", 4).unwrap());
    let populated_opts = wb_max.get_column_filter_options("Sheet1", 0, None).unwrap();
    assert_eq!(populated_opts.total_rows, 3);

    // 3) [Important #3] Empty <filters/> ("Select None") preserved on OOXML load & clearable
    let mut wb_none = Workbook::new();
    let mut hist_none = CommandHistory::new();
    wb_none.set_cell_input("Sheet1", 0, 0, "Item").unwrap();
    wb_none.set_cell_input("Sheet1", 1, 0, "A").unwrap();
    wb_none.set_cell_input("Sheet1", 2, 0, "B").unwrap();
    hist_none
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 0).unwrap())),
                Some(true),
                None,
            )),
            &mut wb_none,
        )
        .unwrap();
    hist_none
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Values {
                    values: Vec::new(),
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb_none,
        )
        .unwrap();
    assert!(wb_none.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb_none.is_row_hidden("Sheet1", 2).unwrap());
    let none_bytes = write_xlsx_bytes(&wb_none).unwrap();
    assert!(read_zip_entry(&none_bytes, "xl/worksheets/sheet1.xml").contains("<filters/>"));
    let mut wb_none_rt = read_xlsx_bytes(&none_bytes).unwrap();
    let af_none_rt = wb_none_rt.sheet("Sheet1").unwrap().auto_filter().unwrap();
    assert!(matches!(
        af_none_rt.columns.get(&0),
        Some(FilterColumnRule::Values { values, include_blank: false, date_groups })
            if values.is_empty() && date_groups.is_empty()
    ));
    assert!(wb_none_rt
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(1)
        .unwrap());
    assert!(wb_none_rt
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(2)
        .unwrap());
    let mut hist_none_rt = CommandHistory::new();
    hist_none_rt
        .execute(
            Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
            &mut wb_none_rt,
        )
        .unwrap();
    assert!(!wb_none_rt.is_row_hidden("Sheet1", 1).unwrap());
    assert!(!wb_none_rt.is_row_hidden("Sheet1", 2).unwrap());

    // 4) [Important #4] RowHeight = 0 syncs with manual_hidden_rows, SUBTOTAL(109) & OOXML <row ht="0">
    let mut wb_ht = Workbook::new();
    let mut hist_ht = CommandHistory::new();
    wb_ht.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb_ht.set_cell_input("Sheet1", 1, 0, "20").unwrap();
    wb_ht.set_cell_input("Sheet1", 2, 0, "30").unwrap();
    wb_ht
        .set_cell_input("Sheet1", 3, 0, "=SUBTOTAL(109, A1:A3)")
        .unwrap();
    wb_ht
        .set_cell_input("Sheet1", 4, 0, "=SUBTOTAL(9, A1:A3)")
        .unwrap();
    wb_ht.eval_if_auto();
    assert_eq!(
        wb_ht.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(60.0)
    );

    hist_ht
        .execute(
            Box::new(ResizeAxisCommand::row_height("Sheet1", 1, Some(0.0))),
            &mut wb_ht,
        )
        .unwrap();
    assert!(wb_ht.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb_ht
        .sheet("Sheet1")
        .unwrap()
        .is_row_manually_hidden(1)
        .unwrap());
    assert_eq!(
        wb_ht.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(40.0)
    );
    assert_eq!(
        wb_ht.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(60.0)
    );

    hist_ht.undo(&mut wb_ht).unwrap();
    assert!(!wb_ht.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb_ht.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(60.0)
    );

    hist_ht.redo(&mut wb_ht).unwrap();
    assert!(wb_ht.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb_ht.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(40.0)
    );

    // Pre-existing manual hide preserved on undo of RowHeight=0
    wb_ht.set_row_hidden("Sheet1", 2, true).unwrap();
    hist_ht
        .execute(
            Box::new(ResizeAxisCommand::row_height("Sheet1", 2, Some(0.0))),
            &mut wb_ht,
        )
        .unwrap();
    hist_ht.undo(&mut wb_ht).unwrap();
    assert!(wb_ht
        .sheet("Sheet1")
        .unwrap()
        .is_row_manually_hidden(2)
        .unwrap());

    // set_row_hidden(r, false) clears zero height cleanly
    wb_ht.set_row_hidden("Sheet1", 1, false).unwrap();
    assert!(!wb_ht.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb_ht.sheet("Sheet1").unwrap().get_row_height(1).unwrap() > 0.0);

    // OOXML <row ht="0" customHeight="1"/> without hidden="1" hides row manually on load
    let mut wb_ht_xml = Workbook::new();
    wb_ht_xml.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb_ht_xml.set_cell_input("Sheet1", 1, 0, "20").unwrap();
    wb_ht_xml
        .set_cell_input("Sheet1", 2, 0, "=SUBTOTAL(109, A1:A2)")
        .unwrap();
    let ht_raw = write_xlsx_bytes(&wb_ht_xml).unwrap();
    let s1_orig = read_zip_entry(&ht_raw, "xl/worksheets/sheet1.xml");
    let s1_patched = s1_orig
        .replacen(
            "<row r=\"2\"",
            "<row r=\"2\" ht=\"0\" customHeight=\"1\"",
            1,
        )
        .replacen("<v>30</v>", "", 1);
    let ht_patched = replace_zip_entry(&ht_raw, "xl/worksheets/sheet1.xml", s1_patched.as_bytes());
    let mut wb_ht_rt = read_xlsx_bytes(&ht_patched).unwrap();
    assert!(wb_ht_rt.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb_ht_rt
        .sheet("Sheet1")
        .unwrap()
        .is_row_manually_hidden(1)
        .unwrap());
    assert_eq!(
        wb_ht_rt.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(10.0)
    );
    // Restoring non-zero height unhides the ht=0 row and recalculates SUBTOTAL(109) back to 30
    let mut hist_ht_rt = CommandHistory::new();
    hist_ht_rt
        .execute(
            Box::new(ResizeAxisCommand::row_height("Sheet1", 1, Some(20.0))),
            &mut wb_ht_rt,
        )
        .unwrap();
    assert!(!wb_ht_rt.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb_ht_rt.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(30.0)
    );

    // 7) [Minor #7] SortRangeCommand past used_range is a clean no-op without mutating sort_state
    let mut wb_noop = Workbook::new();
    let mut hist_noop = CommandHistory::new();
    wb_noop
        .set_cell_input("Sheet1", 0, 0, "OnlyHeader")
        .unwrap();
    wb_noop.set_cell_input("Sheet1", 0, 1, "B").unwrap();
    hist_noop
        .execute(
            Box::new(SortRangeCommand::new(
                "Sheet1",
                SortSpec {
                    range: (
                        CellCoord::new(0, 0).unwrap(),
                        CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
                    ),
                    keys: vec![SortKey {
                        col_offset: 0,
                        order: SortOrder::Ascending,
                        sort_on: SortOn::Values,
                        target_rgb: None,
                        case_sensitive: false,
                        custom_list: None,
                    }],
                    has_header: true,
                    case_sensitive: false,
                },
            )),
            &mut wb_noop,
        )
        .unwrap();
    assert!(wb_noop.sheet("Sheet1").unwrap().sort_state().is_none());
    hist_noop
        .execute(
            Box::new(SortRangeCommand::new(
                "Sheet1",
                SortSpec {
                    range: (
                        CellCoord::new(0, 5).unwrap(),
                        CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
                    ),
                    keys: vec![SortKey {
                        col_offset: 0,
                        order: SortOrder::Ascending,
                        sort_on: SortOn::Values,
                        target_rgb: None,
                        case_sensitive: false,
                        custom_list: None,
                    }],
                    has_header: false,
                    case_sensitive: false,
                },
            )),
            &mut wb_noop,
        )
        .unwrap();
    assert!(wb_noop.sheet("Sheet1").unwrap().sort_state().is_none());

    // 8) [Minor #8] <dxfs> parser <bgColor> fallback when <fgColor> is absent
    let styles_with_bgcolor_dxf = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dxfs count="1">
    <dxf>
      <fill>
        <patternFill patternType="solid">
          <bgColor rgb="FF112233"/>
        </patternFill>
      </fill>
    </dxf>
  </dxfs>
</styleSheet>"#;
    let theme = ThemePalette::default_office();
    let mut style_tbl = StyleTable::new();
    let (_, _, dxf_colors) =
        parse_styles_xml_with_dxfs(styles_with_bgcolor_dxf, &theme, &mut style_tbl).unwrap();
    assert_eq!(dxf_colors.len(), 1);
    assert_eq!(dxf_colors[0].fill_rgb, Some(0x112233));
}

#[test]
fn test_task2_review_fixes_table_delete_undo_overlap_guards_and_left_resize_remap() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Build table on B1:D4 (cols 1..=3): C=col_id 1 ("Item"), D=col_id 2 ("Qty")
    wb.set_cell_input("Sheet1", 0, 1, "Id").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "Item").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "Qty").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "1").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "Apple").unwrap();
    wb.set_cell_input("Sheet1", 1, 3, "10").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "2").unwrap();
    wb.set_cell_input("Sheet1", 2, 2, "Pear").unwrap();
    wb.set_cell_input("Sheet1", 2, 3, "25").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "3").unwrap();
    wb.set_cell_input("Sheet1", 3, 2, "Apple").unwrap();
    wb.set_cell_input("Sheet1", 3, 3, "5").unwrap();
    // External SUBTOTAL formulas watching Qty column D2:D4
    wb.set_cell_input("Sheet1", 0, 5, "=SUBTOTAL(109, D2:D4)")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 5, "=SUBTOTAL(9, D2:D4)")
        .unwrap();

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 1).unwrap(),
            CellCoord::new(3, 3).unwrap(),
            Some("FruitTbl".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    // Sort table by Qty (col_offset 2) & filter Item (col_id 1) == "Apple"
    hist.execute(
        Box::new(SortRangeCommand::new(
            "Sheet1",
            SortSpec {
                range: (CellCoord::new(0, 1).unwrap(), CellCoord::new(3, 3).unwrap()),
                keys: vec![SortKey {
                    col_offset: 2,
                    order: SortOrder::Descending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            Some("FruitTbl".to_string()),
            1,
            Some(FilterColumnRule::Values {
                values: vec!["Apple".to_string()],
                include_blank: false,
                date_groups: Vec::new(),
            }),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(15.0)
    );
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap()); // Pear=25 sorted to row 1 and filtered out

    // [Important #5a] DeleteTableCommand undo marks hidden row visibility dirty
    hist.execute(
        Box::new(DeleteTableCommand::new("Sheet1", "FruitTbl")),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(40.0)
    );
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());

    hist.undo(&mut wb).unwrap();
    wb.eval_if_auto();
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(15.0)
    );

    // [Important #5c] Left-edge ResizeTableCommand B1:D4 -> C1:E4 shifts col_id 1 -> 0 and sort col_offset 2 -> 1
    wb.set_cell_input("Sheet1", 0, 4, "Note").unwrap();
    hist.execute(
        Box::new(ResizeTableCommand::new(
            "Sheet1",
            "FruitTbl",
            CellCoord::new(0, 2).unwrap(),
            CellCoord::new(3, 4).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    {
        let tbl = wb
            .sheet("Sheet1")
            .unwrap()
            .table_by_name("FruitTbl")
            .unwrap();
        let af = tbl.auto_filter.as_ref().unwrap();
        assert!(af.columns.contains_key(&0));
        assert!(!af.columns.contains_key(&1));
        assert_eq!(af.sort_state.as_ref().unwrap().keys[0].col_offset, 1);
    }
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(15.0)
    );

    // Shrink past filtered col 0 (resize C1:E4 -> D1:E4): drops rule, unhides row 1, updates SUBTOTAL!
    hist.execute(
        Box::new(ResizeTableCommand::new(
            "Sheet1",
            "FruitTbl",
            CellCoord::new(0, 3).unwrap(),
            CellCoord::new(3, 4).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(40.0)
    );
    hist.undo(&mut wb).unwrap();
    wb.eval_if_auto();
    assert!(wb.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(15.0)
    );
    hist.redo(&mut wb).unwrap();
    wb.eval_if_auto();
    assert!(!wb.is_row_hidden("Sheet1", 1).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(40.0)
    );

    // [Important #5b] ResizeTableCommand / UpdateTableCommand / SetTableColumnTotalCommand reject sheet AutoFilter overlap
    let mut wb_ov = Workbook::new();
    let mut hist_ov = CommandHistory::new();
    wb_ov.set_cell_input("Sheet1", 0, 0, "A").unwrap();
    wb_ov.set_cell_input("Sheet1", 1, 0, "1").unwrap();
    wb_ov.set_cell_input("Sheet1", 2, 0, "Hdr").unwrap();
    wb_ov.set_cell_input("Sheet1", 3, 0, "10").unwrap();
    wb_ov.set_cell_input("Sheet1", 4, 0, "SA").unwrap();
    wb_ov.set_cell_input("Sheet1", 5, 0, "99").unwrap();
    hist_ov
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord::new(2, 0).unwrap(),
                CellCoord::new(3, 0).unwrap(),
                Some("MidTbl".to_string()),
                true,
                None,
            )),
            &mut wb_ov,
        )
        .unwrap();
    // Sheet AutoFilter immediately below table at A5:A6
    hist_ov
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((CellCoord::new(4, 0).unwrap(), CellCoord::new(5, 0).unwrap())),
                Some(true),
                None,
            )),
            &mut wb_ov,
        )
        .unwrap();
    // Adding totals row expands A3:A4 -> A3:A5, overlapping sheet AutoFilter A5:A6!
    assert!(matches!(
        hist_ov.execute(
            Box::new(SetTableColumnTotalCommand::by_index(
                "Sheet1",
                "MidTbl",
                0,
                TotalsCalculation::Sum,
                None,
            )),
            &mut wb_ov,
        ),
        Err(GridError::InvalidAutoFilterRange(_))
    ));
    let mut upd = UpdateTableCommand::new("Sheet1", "MidTbl");
    upd.show_totals = Some(true);
    assert!(matches!(
        hist_ov.execute(Box::new(upd), &mut wb_ov),
        Err(GridError::InvalidAutoFilterRange(_))
    ));
    assert!(matches!(
        hist_ov.execute(
            Box::new(ResizeTableCommand::new(
                "Sheet1",
                "MidTbl",
                CellCoord::new(2, 0).unwrap(),
                CellCoord::new(4, 0).unwrap(),
            )),
            &mut wb_ov,
        ),
        Err(GridError::InvalidAutoFilterRange(_))
    ));
}

#[test]
fn test_shift_rows_below_table_and_sheet_autofilter_and_remove_duplicates_shrinks_af() {
    // 1. ShiftRowsBelowCommand guards & shifts ExcelTable + sheet AutoFilter + Undo/Redo
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // External structured ref formula on row 0 watching LowerTbl at rows 8..=10
    wb.set_cell_input("Sheet1", 0, 5, "=SUM(LowerTbl[Qty])")
        .unwrap();
    wb.set_cell_input("Sheet1", 8, 0, "Item").unwrap();
    wb.set_cell_input("Sheet1", 8, 1, "Qty").unwrap();
    wb.set_cell_input("Sheet1", 9, 0, "Pen").unwrap();
    wb.set_cell_input("Sheet1", 9, 1, "10").unwrap();
    wb.set_cell_input("Sheet1", 10, 0, "Book").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "25").unwrap();

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(8, 0).unwrap(),
            CellCoord::new(10, 1).unwrap(),
            Some("LowerTbl".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            Some("LowerTbl".to_string()),
            0,
            Some(FilterColumnRule::Values {
                values: vec!["Pen".to_string()],
                include_blank: false,
                date_groups: Vec::new(),
            }),
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(35.0)
    );
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());

    // Rows inserted among the data rows stretch the table, as in Excel; undo brings it back
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 9, 2)),
        &mut wb,
    )
    .unwrap();
    let lower = |wb: &Workbook| {
        let tbl = wb.sheet("Sheet1").unwrap().table_by_name("LowerTbl");
        let tbl = tbl.unwrap().clone();
        assert_eq!(tbl.auto_filter.unwrap().range, tbl.range);
        (tbl.range.0.row, tbl.range.1.row)
    };
    let hidden = |wb: &Workbook| {
        let mut rows: Vec<u32> = wb
            .sheet("Sheet1")
            .unwrap()
            .filter_hidden_rows()
            .iter()
            .copied()
            .collect();
        rows.sort_unstable();
        rows
    };
    assert_eq!((lower(&wb), hidden(&wb)), ((8, 12), vec![12]));
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!((lower(&wb), hidden(&wb)), ((8, 10), vec![10]));
    // Deleting every data row (start_row=12, delta=-3 => del_start=9..12 of 8..=10) rejects cleanly
    assert!(matches!(
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 12, -3)),
            &mut wb
        ),
        Err(GridError::InvalidDataTool(_))
    ));

    // Shift rows >= 6 down by +3 -> LowerTbl shifts to 11..=13, filter hidden row shifts 10 -> 13!
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 6, 3)),
        &mut wb,
    )
    .unwrap();
    {
        let tbl = wb
            .sheet("Sheet1")
            .unwrap()
            .table_by_name("LowerTbl")
            .unwrap();
        assert_eq!(
            tbl.range,
            (
                CellCoord::new(11, 0).unwrap(),
                CellCoord::new(13, 1).unwrap()
            )
        );
        assert_eq!(
            tbl.auto_filter.as_ref().unwrap().range,
            (
                CellCoord::new(11, 0).unwrap(),
                CellCoord::new(13, 1).unwrap()
            )
        );
    }
    assert!(!wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(13)
        .unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(35.0)
    );

    // Undo restores 8..=10 & filter hidden row 10; Redo restores 11..=13 & row 13!
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("LowerTbl")
            .unwrap()
            .range,
        (
            CellCoord::new(8, 0).unwrap(),
            CellCoord::new(10, 1).unwrap()
        )
    );
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());
    assert!(!wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(13)
        .unwrap());
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("LowerTbl")
            .unwrap()
            .range,
        (
            CellCoord::new(11, 0).unwrap(),
            CellCoord::new(13, 1).unwrap()
        )
    );
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(13)
        .unwrap());

    // 2. Worksheet-level AutoFilter + SortState guard, shift, and RemoveDuplicates shrink
    let mut wb_af = Workbook::new();
    let mut hist_af = CommandHistory::new();
    for (r, c, v) in [
        (5, 0, "Dept"),
        (5, 1, "Score"),
        (6, 0, "Eng"),
        (6, 1, "10"),
        (7, 0, "Eng"),
        (7, 1, "10"),
        (8, 0, "Sales"),
        (8, 1, "50"),
        (9, 0, "Sales"),
        (9, 1, "50"),
    ] {
        wb_af.set_cell_input("Sheet1", r, c, v).unwrap();
    }
    hist_af
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((CellCoord::new(5, 0).unwrap(), CellCoord::new(9, 1).unwrap())),
                Some(true),
                None,
            )),
            &mut wb_af,
        )
        .unwrap();
    hist_af
        .execute(
            Box::new(SortRangeCommand::new(
                "Sheet1",
                SortSpec {
                    range: (CellCoord::new(5, 0).unwrap(), CellCoord::new(9, 1).unwrap()),
                    keys: vec![SortKey {
                        col_offset: 0,
                        order: SortOrder::Ascending,
                        sort_on: SortOn::Values,
                        target_rgb: None,
                        case_sensitive: false,
                        custom_list: None,
                    }],
                    has_header: true,
                    case_sensitive: false,
                },
            )),
            &mut wb_af,
        )
        .unwrap();
    hist_af
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Values {
                    values: vec!["Eng".to_string()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb_af,
        )
        .unwrap();

    // Rows inserted or deleted inside a filtered range stretch or shrink it, as in Excel
    let af_rows = |wb: &Workbook| {
        let af = wb.sheet("Sheet1").unwrap().auto_filter().unwrap().clone();
        let sort = af.sort_state.unwrap().range;
        (af.range.0.row, af.range.1.row, sort.0.row, sort.1.row)
    };
    let hidden_before = hidden(&wb_af);
    hist_af
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 7, 2)),
            &mut wb_af,
        )
        .unwrap();
    assert_eq!(af_rows(&wb_af), (5, 11, 6, 11));
    assert!(!hidden(&wb_af).contains(&7) && !hidden(&wb_af).contains(&8));
    assert!(hist_af.undo(&mut wb_af).unwrap());
    assert_eq!(af_rows(&wb_af), (5, 9, 6, 9));
    assert_eq!(hidden(&wb_af), hidden_before);
    hist_af
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 11, -3)),
            &mut wb_af,
        )
        .unwrap();
    assert_eq!(af_rows(&wb_af), (5, 7, 6, 7));
    assert!(hist_af.undo(&mut wb_af).unwrap());
    assert_eq!(af_rows(&wb_af), (5, 9, 6, 9));
    assert_eq!(hidden(&wb_af), hidden_before);
    // Without its header row the filter is gone
    hist_af
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 6, -1)),
            &mut wb_af,
        )
        .unwrap();
    assert!(wb_af.sheet("Sheet1").unwrap().auto_filter().is_none());
    assert!(hidden(&wb_af).is_empty());
    assert!(hist_af.undo(&mut wb_af).unwrap());
    assert_eq!(hidden(&wb_af), hidden_before);

    // Shift sheet AutoFilter from 5..=9 -> 7..=11
    hist_af
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 4, 2)),
            &mut wb_af,
        )
        .unwrap();
    {
        let af = wb_af.sheet("Sheet1").unwrap().auto_filter().unwrap();
        assert_eq!(
            af.range,
            (
                CellCoord::new(7, 0).unwrap(),
                CellCoord::new(11, 1).unwrap()
            )
        );
        assert_eq!(
            af.sort_state.as_ref().unwrap().range,
            (
                CellCoord::new(8, 0).unwrap(),
                CellCoord::new(11, 1).unwrap()
            )
        );
    }
    assert!(wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());
    assert!(wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(11)
        .unwrap());

    // Partial column overhang (B8:C12 when af is A8:B12) must NOT shrink af
    let mut wb_over = wb_af.clone();
    let mut hist_over = CommandHistory::new();
    wb_over.set_cell_input("Sheet1", 8, 2, "x").unwrap();
    wb_over.set_cell_input("Sheet1", 9, 2, "x").unwrap();
    let rd_over = RemoveDuplicatesCommand::new(
        "Sheet1",
        CellCoord::new(7, 1).unwrap(),
        CellCoord::new(11, 2).unwrap(),
        vec![0, 1],
        true,
    );
    hist_over.execute(Box::new(rd_over), &mut wb_over).unwrap();
    assert_eq!(
        wb_over
            .sheet("Sheet1")
            .unwrap()
            .auto_filter()
            .unwrap()
            .range,
        (
            CellCoord::new(7, 0).unwrap(),
            CellCoord::new(11, 1).unwrap()
        )
    );

    // RemoveDuplicates on A8:B12 (0-based 7..=11) removes 2 duplicate rows -> shrinks AutoFilter 7..=11 -> 7..=9!
    let rd = RemoveDuplicatesCommand::new(
        "Sheet1",
        CellCoord::new(7, 0).unwrap(),
        CellCoord::new(11, 1).unwrap(),
        vec![0, 1],
        true,
    );
    hist_af.execute(Box::new(rd.clone()), &mut wb_af).unwrap();
    {
        let af = wb_af.sheet("Sheet1").unwrap().auto_filter().unwrap();
        assert_eq!(
            af.range,
            (CellCoord::new(7, 0).unwrap(), CellCoord::new(9, 1).unwrap())
        );
        assert_eq!(
            af.sort_state.as_ref().unwrap().range,
            (CellCoord::new(8, 0).unwrap(), CellCoord::new(9, 1).unwrap())
        );
    }
    assert!(!wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(8)
        .unwrap()); // Eng
    assert!(wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(9)
        .unwrap()); // Sales
    assert!(!wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());
    assert!(!wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(11)
        .unwrap());

    assert!(hist_af.undo(&mut wb_af).unwrap());
    assert_eq!(
        wb_af.sheet("Sheet1").unwrap().auto_filter().unwrap().range,
        (
            CellCoord::new(7, 0).unwrap(),
            CellCoord::new(11, 1).unwrap()
        )
    );
    assert!(wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());
    assert!(wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(11)
        .unwrap());

    assert!(hist_af.redo(&mut wb_af).unwrap());
    assert_eq!(
        wb_af.sheet("Sheet1").unwrap().auto_filter().unwrap().range,
        (CellCoord::new(7, 0).unwrap(), CellCoord::new(9, 1).unwrap())
    );
    assert!(wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(9)
        .unwrap());
    assert!(!wb_af
        .sheet("Sheet1")
        .unwrap()
        .is_row_filter_hidden(10)
        .unwrap());
}

#[test]
fn test_qualify_structured_refs_for_ooxml_handles_this_row_and_context() {
    use hms_excel_core::formula::qualify_structured_refs_for_ooxml;

    assert_eq!(
        qualify_structured_refs_for_ooxml("=[@Qty]*2", Some("CalcOut")),
        "=CalcOut[[#This Row],[Qty]]*2"
    );
    assert_eq!(
        qualify_structured_refs_for_ooxml("[@[Unit Price]]+SUM([Amount])", Some("Sales")),
        "Sales[[#This Row],[Unit Price]]+SUM(Sales[Amount])"
    );
    assert_eq!(
        qualify_structured_refs_for_ooxml("=SUM(CalcOut[@Qty],[@])", Some("CalcOut")),
        "=SUM(CalcOut[[#This Row],[Qty]],CalcOut[#This Row])"
    );
    assert_eq!(
        qualify_structured_refs_for_ooxml("=CalcOut[@Qty]+\"[@literal]\"", None),
        "=CalcOut[[#This Row],[Qty]]+\"[@literal]\""
    );
    assert_eq!(
        qualify_structured_refs_for_ooxml("=CalcOut[[#This Row],[Qty]]*2", Some("CalcOut")),
        "=CalcOut[[#This Row],[Qty]]*2"
    );
}
