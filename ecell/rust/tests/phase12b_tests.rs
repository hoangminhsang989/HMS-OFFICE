use std::io::{Cursor, Read};

use hms_excel_core::commands::CommandHistory;
use hms_excel_core::formula::{a1_formula_to_r1c1, r1c1_formula_to_a1};
use hms_excel_core::grid::{
    break_external_link, consolidate_ranges, create_scenario_summary_sheet, delete_scenario,
    save_scenario, set_data_table, show_scenario, CalcMode, CellCoord, CellValue,
    ConsolidationFunction, ExcelError, ScenarioInputCell, ScenarioSpec, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use zip::ZipArchive;

fn read_zip_entry(zip_bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes)).expect("open zip");
    let mut file = archive.by_name(name).expect("find zip entry");
    let mut s = String::new();
    file.read_to_string(&mut s).expect("read zip entry");
    s
}

fn num_val(wb: &Workbook, sheet: &str, r: u32, c: u16) -> f64 {
    match wb.get_cell_value(sheet, r, c).unwrap() {
        CellValue::Number(v) => v,
        other => panic!("expected Number at {sheet}!({r},{c}), got {other:?}"),
    }
}

fn text_val(wb: &Workbook, sheet: &str, r: u32, c: u16) -> String {
    match wb.get_cell_value(sheet, r, c).unwrap() {
        CellValue::Text(s) => s,
        other => panic!("expected Text at {sheet}!({r},{c}), got {other:?}"),
    }
}

#[test]
fn test_r1c1_conversion_and_calc_pr_roundtrip() {
    // At anchor B2 (1, 1)
    assert_eq!(a1_formula_to_r1c1("=A1", 1, 1), "=R[-1]C[-1]");
    assert_eq!(a1_formula_to_r1c1("=$A$1", 1, 1), "=R1C1");
    assert_eq!(a1_formula_to_r1c1("=B$1+$D2", 1, 1), "=R1C+RC4");
    assert_eq!(r1c1_formula_to_a1("=R[-1]C[-1]", 1, 1), "=A1");
    assert_eq!(r1c1_formula_to_a1("=R1C1", 1, 1), "=$A$1");
    assert_eq!(r1c1_formula_to_a1("=R1C+RC4", 1, 1), "=B$1+$D2");

    // Ranges, whole-row/col, string literals, quoted sheet & external refs
    assert_eq!(
        a1_formula_to_r1c1("=SUM(A1:C3)+LEN(\"A1\")", 1, 1),
        "=SUM(R[-1]C[-1]:R[1]C[1])+LEN(\"A1\")"
    );
    assert_eq!(
        r1c1_formula_to_a1("=SUM(R[-1]C[-1]:R[1]C[1])+LEN(\"R1C1\")", 1, 1),
        "=SUM(A1:C3)+LEN(\"R1C1\")"
    );
    assert_eq!(
        a1_formula_to_r1c1("='Sales 2026'!$B$5", 0, 0),
        "='Sales 2026'!R5C2"
    );
    assert_eq!(
        r1c1_formula_to_a1("='Sales 2026'!R5C2", 0, 0),
        "='Sales 2026'!$B$5"
    );
    assert_eq!(
        a1_formula_to_r1c1("='[Budget.xlsx]Sheet1'!A2", 1, 1),
        "='[Budget.xlsx]Sheet1'!RC[-1]"
    );

    // OOXML <calcPr refMode="R1C1"/> roundtrip
    let mut wb = Workbook::new();
    assert!(!wb.r1c1_mode());
    wb.set_r1c1_mode(true);
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = read_zip_entry(&bytes, "xl/workbook.xml");
    assert!(wb_xml.contains("refMode=\"R1C1\""), "wb_xml={wb_xml}");

    let wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert!(wb2.r1c1_mode());
}

#[test]
fn test_iterative_calculation_gauss_seidel_and_ooxml_roundtrip() {
    let mut wb = Workbook::new();
    // Converging cycle: A1 = 10; B1 = 0.5*B1 + A1 -> converges to 20.0
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=0.5*B1+A1").unwrap();
    assert!(wb.has_circular_ref("Sheet1", 0, 1).unwrap());

    // Coupled mutual cycle: C1 = 0.5*D1 + 10, D1 = 0.25*C1 + 5
    // Fixed point: C1 = 14.285714..., D1 = 8.571428...
    wb.set_cell_input("Sheet1", 0, 2, "=0.5*D1+10").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=0.25*C1+5").unwrap();

    wb.set_iterate_count(200).unwrap();
    wb.set_iterate_delta(1e-7).unwrap();
    wb.set_iterate(true);

    let b1 = num_val(&wb, "Sheet1", 0, 1);
    assert!((b1 - 20.0).abs() < 1e-4, "B1={b1}");
    let c1 = num_val(&wb, "Sheet1", 0, 2);
    let d1 = num_val(&wb, "Sheet1", 0, 3);
    assert!((c1 - (100.0 / 7.0)).abs() < 1e-4, "C1={c1}");
    assert!((d1 - (60.0 / 7.0)).abs() < 1e-4, "D1={d1}");

    // Divergent cycle is bounded strictly by iterate_count without hanging
    wb.set_iterate_count(5).unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=A2+1").unwrap();
    wb.recalculate();
    let a2 = num_val(&wb, "Sheet1", 1, 0);
    assert!(a2.is_finite() && a2 >= 1.0, "bounded cycle A2={a2}");

    // Validation bounds
    assert!(wb.set_iterate_count(0).is_err());
    assert!(wb.set_iterate_count(32_768).is_err());
    assert!(wb.set_iterate_delta(-0.1).is_err());

    // OOXML roundtrip
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = read_zip_entry(&bytes, "xl/workbook.xml");
    assert!(wb_xml.contains("iterate=\"1\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("iterateCount=\"5\""), "wb_xml={wb_xml}");
    let wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert!(wb2.iterate());
    assert_eq!(wb2.iterate_count(), 5);
    assert!((wb2.iterate_delta() - 1e-7).abs() < 1e-12);
}

#[test]
fn test_data_tables_1d_2d_undo_auto_except_tables_and_ooxml() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Base model: E1 (col_input, r=0,c=4) = 2, F1 (row_input, r=0,c=5) = 3, A1 = =E1*10 + F1
    wb.set_cell_input("Sheet1", 0, 4, "2").unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "3").unwrap();

    // 2D Data Table over A1:D4: A1 = =E1*10 + F1, row header B1:D1 = 1,2,3, col header A2:A4 = 5,6,7
    wb.set_cell_input("Sheet1", 0, 0, "=E1*10+F1").unwrap();
    for (c, v) in [(1u16, "1"), (2, "2"), (3, "3")] {
        wb.set_cell_input("Sheet1", 0, c, v).unwrap();
    }
    for (r, v) in [(1u32, "5"), (2, "6"), (3, "7")] {
        wb.set_cell_input("Sheet1", r, 0, v).unwrap();
    }
    let spec2d = set_data_table(
        &mut wb,
        &mut hist,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 3).unwrap(),
        Some(CellCoord::new(0, 5).unwrap()),
        Some(CellCoord::new(0, 4).unwrap()),
    )
    .unwrap();
    assert_eq!(spec2d.result_tl, CellCoord::new(1, 1).unwrap());
    assert_eq!(spec2d.result_br, CellCoord::new(3, 3).unwrap());
    assert_eq!(num_val(&wb, "Sheet1", 1, 1), 51.0);
    assert_eq!(num_val(&wb, "Sheet1", 2, 2), 62.0);
    assert_eq!(num_val(&wb, "Sheet1", 3, 3), 73.0);
    assert_eq!(wb.get_cell_raw("Sheet1", 1, 1).unwrap(), "{=TABLE(F1,E1)}");

    // 1-var column Data Table on Sheet2
    wb.add_sheet_direct("ColTable").unwrap();
    wb.set_cell_input("ColTable", 0, 0, "10").unwrap();
    wb.set_cell_input("ColTable", 0, 2, "=A1^2").unwrap();
    wb.set_cell_input("ColTable", 1, 1, "3").unwrap();
    wb.set_cell_input("ColTable", 2, 1, "4").unwrap();
    set_data_table(
        &mut wb,
        &mut hist,
        "ColTable",
        CellCoord::new(0, 1).unwrap(),
        CellCoord::new(2, 2).unwrap(),
        None,
        Some(CellCoord::new(0, 0).unwrap()),
    )
    .unwrap();
    assert_eq!(num_val(&wb, "ColTable", 1, 2), 9.0);
    assert_eq!(num_val(&wb, "ColTable", 2, 2), 16.0);
    assert_eq!(wb.get_cell_raw("ColTable", 1, 2).unwrap(), "{=TABLE(,A1)}");

    // Undo / Redo on 1-var ColTable
    hist.undo(&mut wb).unwrap();
    assert_eq!(
        wb.get_cell_value("ColTable", 1, 2).unwrap(),
        CellValue::Empty
    );
    hist.redo(&mut wb).unwrap();
    assert_eq!(num_val(&wb, "ColTable", 2, 2), 16.0);

    // CalcMode::AutoExceptTables defers DataTable refresh until recalculate(), persists as autoNoTable
    wb.add_sheet_direct("RowTable").unwrap();
    wb.set_cell_input("RowTable", 0, 0, "5").unwrap();
    wb.set_cell_input("RowTable", 2, 0, "=A1+B1").unwrap();
    wb.set_cell_input("RowTable", 0, 1, "100").unwrap();
    wb.set_cell_input("RowTable", 1, 1, "2").unwrap();
    wb.set_cell_input("RowTable", 1, 2, "4").unwrap();
    set_data_table(
        &mut wb,
        &mut hist,
        "RowTable",
        CellCoord::new(1, 0).unwrap(),
        CellCoord::new(2, 2).unwrap(),
        Some(CellCoord::new(0, 0).unwrap()),
        None,
    )
    .unwrap();
    assert_eq!(num_val(&wb, "RowTable", 2, 1), 102.0);
    assert_eq!(wb.get_cell_raw("RowTable", 2, 1).unwrap(), "{=TABLE(A1,)}");

    wb.set_calc_mode(CalcMode::AutoExceptTables);
    wb.set_cell_input("RowTable", 0, 1, "200").unwrap();
    // Stale before explicit recalculate()
    assert_eq!(num_val(&wb, "RowTable", 2, 1), 102.0);
    wb.recalculate();
    assert_eq!(num_val(&wb, "RowTable", 2, 1), 202.0);

    // OOXML roundtrip
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = read_zip_entry(&bytes, "xl/workbook.xml");
    assert!(
        wb_xml.contains("calcMode=\"autoNoTable\""),
        "wb_xml={wb_xml}"
    );
    let sh1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(sh1_xml.contains("t=\"dataTable\""), "sh1_xml={sh1_xml}");

    let mut wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(wb2.calc_mode(), CalcMode::AutoExceptTables);
    assert_eq!(wb2.sheet("Sheet1").unwrap().data_tables().len(), 1);
    wb2.recalculate();
    assert_eq!(num_val(&wb2, "Sheet1", 3, 3), 73.0);
}

#[test]
fn test_scenario_manager_crud_undo_summary_and_ooxml() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 1, "10").unwrap(); // B1 price
    wb.set_cell_input("Sheet1", 1, 1, "5").unwrap(); // B2 qty
    wb.set_cell_input("Sheet1", 2, 1, "=B1*B2").unwrap(); // B3 revenue

    save_scenario(
        &mut wb,
        &mut hist,
        "Sheet1",
        ScenarioSpec {
            name: "Base".to_string(),
            changing_cells: vec![
                ScenarioInputCell {
                    coord: CellCoord::new(0, 1).unwrap(),
                    value: "10".to_string(),
                },
                ScenarioInputCell {
                    coord: CellCoord::new(1, 1).unwrap(),
                    value: "5".to_string(),
                },
            ],
            comment: "Baseline assumptions".to_string(),
            user: "Tester".to_string(),
            locked: true,
            hidden: false,
        },
    )
    .unwrap();
    save_scenario(
        &mut wb,
        &mut hist,
        "Sheet1",
        ScenarioSpec {
            name: "Optimistic".to_string(),
            changing_cells: vec![
                ScenarioInputCell {
                    coord: CellCoord::new(0, 1).unwrap(),
                    value: "15".to_string(),
                },
                ScenarioInputCell {
                    coord: CellCoord::new(1, 1).unwrap(),
                    value: "8".to_string(),
                },
            ],
            comment: "Stretch target".to_string(),
            user: "Tester".to_string(),
            locked: true,
            hidden: false,
        },
    )
    .unwrap();

    show_scenario(&mut wb, &mut hist, "Sheet1", "Optimistic").unwrap();
    assert_eq!(num_val(&wb, "Sheet1", 2, 1), 120.0);

    // Undo Show restores previous input values & revenue
    hist.undo(&mut wb).unwrap();
    assert_eq!(num_val(&wb, "Sheet1", 2, 1), 50.0);
    hist.redo(&mut wb).unwrap();
    assert_eq!(num_val(&wb, "Sheet1", 2, 1), 120.0);

    // Summary sheet generation
    let res = create_scenario_summary_sheet(
        &mut wb,
        &mut hist,
        "Sheet1",
        &[CellCoord::new(2, 1).unwrap()],
    )
    .unwrap();
    assert_eq!(res.sheet_name, "Scenario Summary");
    assert_eq!(res.scenario_count, 2);
    assert_eq!(res.changing_count, 2);
    assert_eq!(res.result_count, 1);

    // OOXML roundtrip of <scenarios>
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sh1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(sh1_xml.contains("<scenarios"), "sh1_xml={sh1_xml}");
    assert!(sh1_xml.contains("Optimistic"), "sh1_xml={sh1_xml}");

    let wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(wb2.sheet("Sheet1").unwrap().scenarios().len(), 2);

    // Delete & undo delete
    delete_scenario(&mut wb, &mut hist, "Sheet1", "Base").unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().scenarios().len(), 1);
    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().scenarios().len(), 2);
}

#[test]
fn test_consolidate_labels_functions_links_and_undo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.rename_sheet_direct("Sheet1", "Jan").unwrap();
    wb.add_sheet_direct("Feb").unwrap();
    wb.add_sheet_direct("Report").unwrap();

    // Jan!A1:C3
    for (r, c, v) in [
        (0, 1, "Q1"),
        (0, 2, "Q2"),
        (1, 0, "East"),
        (1, 1, "10"),
        (1, 2, "20"),
        (2, 0, "West"),
        (2, 1, "30"),
        (2, 2, "40"),
    ] {
        wb.set_cell_input("Jan", r, c, v).unwrap();
    }
    // Feb!A1:C3 (swapped cols & extra South row)
    for (r, c, v) in [
        (0, 1, "Q2"),
        (0, 2, "Q1"),
        (1, 0, "West"),
        (1, 1, "5"),
        (1, 2, "15"),
        (2, 0, "South"),
        (2, 1, "7"),
        (2, 2, "9"),
    ] {
        wb.set_cell_input("Feb", r, c, v).unwrap();
    }

    let sources = vec![
        (
            "Jan".to_string(),
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 2).unwrap(),
        ),
        (
            "Feb".to_string(),
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 2).unwrap(),
        ),
    ];

    let sum_res = consolidate_ranges(
        &mut wb,
        &mut hist,
        "Report",
        CellCoord::new(0, 0).unwrap(),
        &sources,
        ConsolidationFunction::Sum,
        true,
        true,
        false,
    )
    .unwrap();
    assert_eq!(sum_res.dest_sheet, "Report");
    assert_eq!(text_val(&wb, "Report", 0, 1), "Q1");
    assert_eq!(text_val(&wb, "Report", 0, 2), "Q2");
    assert_eq!(text_val(&wb, "Report", 1, 0), "East");
    assert_eq!(num_val(&wb, "Report", 1, 1), 10.0); // East Q1
    assert_eq!(num_val(&wb, "Report", 2, 1), 45.0); // West Q1 = 30 + 15
    assert_eq!(num_val(&wb, "Report", 2, 2), 45.0); // West Q2 = 40 + 5
    assert_eq!(num_val(&wb, "Report", 3, 2), 7.0); // South Q2

    // Linked consolidation with outline levels
    wb.add_sheet_direct("Linked").unwrap();
    let lnk_res = consolidate_ranges(
        &mut wb,
        &mut hist,
        "Linked",
        CellCoord::new(0, 0).unwrap(),
        &sources,
        ConsolidationFunction::Average,
        true,
        true,
        true,
    )
    .unwrap();
    assert!(lnk_res.linked_formulas > 0);
    // East appears only in Jan -> AVERAGE across linked detail = 10
    assert!(!wb.sheet("Linked").unwrap().row_outline_levels().is_empty());

    // Undo restores blank Linked sheet cleanly
    hist.undo(&mut wb).unwrap();
    assert!(wb.sheet("Linked").unwrap().row_outline_levels().is_empty());
    assert_eq!(wb.get_cell_value("Linked", 0, 1).unwrap(), CellValue::Empty);
}

#[test]
fn test_external_workbook_links_ooxml_update_and_break_undo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let mut cache_cells = std::collections::HashMap::new();
    let mut sh_map = std::collections::HashMap::new();
    sh_map.insert(CellCoord::new(0, 0).unwrap(), CellValue::Number(10.0));
    sh_map.insert(CellCoord::new(1, 0).unwrap(), CellValue::Number(25.0));
    sh_map.insert(CellCoord::new(2, 0).unwrap(), CellValue::Number(15.0));
    sh_map.insert(CellCoord::new(1, 1).unwrap(), CellValue::Number(42.0));
    cache_cells.insert("Summary".to_string(), sh_map);

    wb.set_external_link_cache(
        "Budget.xlsx",
        "Budget.xlsx",
        vec!["Summary".to_string()],
        cache_cells,
    );
    wb.set_cell_input("Sheet1", 0, 0, "=[Budget.xlsx]Summary!B2+8")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=SUM('[Budget.xlsx]Summary'!A1:A3)")
        .unwrap();
    assert_eq!(num_val(&wb, "Sheet1", 0, 0), 50.0);
    assert_eq!(num_val(&wb, "Sheet1", 0, 1), 50.0);

    // OOXML save rewrites to [1] and writes externalLink1.xml + rels
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = read_zip_entry(&bytes, "xl/workbook.xml");
    assert!(wb_xml.contains("<externalReferences>"), "wb_xml={wb_xml}");
    let sh1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(sh1_xml.contains("[1]Summary!"), "sh1_xml={sh1_xml}");
    let ext_xml = read_zip_entry(&bytes, "xl/externalLinks/externalLink1.xml");
    assert!(ext_xml.contains("Summary"), "ext_xml={ext_xml}");

    // Roundtrip without external file on disk preserves cache + formulas
    let wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(num_val(&wb2, "Sheet1", 0, 0), 50.0);
    assert_eq!(num_val(&wb2, "Sheet1", 0, 1), 50.0);
    assert_eq!(
        wb2.get_cell_raw("Sheet1", 0, 0).unwrap(),
        "=[Budget.xlsx]Summary!B2+8"
    );

    // Update external link from a real temp .xlsx file
    let mut ext_src = Workbook::new();
    ext_src.rename_sheet_direct("Sheet1", "Summary").unwrap();
    ext_src.set_cell_input("Summary", 0, 0, "100").unwrap();
    ext_src.set_cell_input("Summary", 1, 0, "200").unwrap();
    ext_src.set_cell_input("Summary", 2, 0, "300").unwrap();
    ext_src.set_cell_input("Summary", 1, 1, "92").unwrap();
    let tmp_path = std::env::temp_dir().join("phase12b_ext_budget_test.xlsx");
    std::fs::write(&tmp_path, write_xlsx_bytes(&ext_src).unwrap()).unwrap();
    let loaded_cnt = wb
        .update_external_link_from_path("Budget.xlsx", tmp_path.to_str())
        .unwrap();
    let _ = std::fs::remove_file(&tmp_path);
    assert_eq!(loaded_cnt, 4);
    assert_eq!(num_val(&wb, "Sheet1", 0, 0), 100.0);
    assert_eq!(num_val(&wb, "Sheet1", 0, 1), 600.0);

    // Break external link replaces formulas with static values & supports undo/redo
    let broken = break_external_link(&mut wb, &mut hist, "Budget.xlsx").unwrap();
    assert_eq!(broken, 2);
    assert!(wb.external_links().is_empty());
    assert_eq!(wb.get_cell_formula("Sheet1", 0, 0).unwrap(), None);
    assert_eq!(num_val(&wb, "Sheet1", 0, 0), 100.0);

    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.external_links().len(), 1);
    assert_eq!(
        wb.get_cell_raw("Sheet1", 0, 0).unwrap(),
        "=[Budget.xlsx]Summary!B2+8"
    );
    hist.redo(&mut wb).unwrap();
    assert!(wb.external_links().is_empty());
}

#[test]
fn test_m365_regex_groupby_pivotby_percentof_trimrange_and_audit() {
    let mut wb = Workbook::new();
    // REGEXTEST, REGEXEXTRACT, REGEXREPLACE
    wb.set_cell_input(
        "Sheet1",
        0,
        0,
        "=REGEXTEST(\"abc-123\", \"[A-Z]+-[0-9]+\", 1)",
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        0,
        1,
        "=REGEXTEST(\"abc-123\", \"[A-Z]+-[0-9]+\", 0)",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Bool(false)
    );

    wb.set_cell_input(
        "Sheet1",
        1,
        0,
        "=REGEXEXTRACT(\"ID: 42-AB\", \"(\\d+)-([A-Z]+)\", 2)",
    )
    .unwrap();
    assert_eq!(text_val(&wb, "Sheet1", 1, 0), "42");
    assert_eq!(text_val(&wb, "Sheet1", 1, 1), "AB");

    wb.set_cell_input(
        "Sheet1",
        2,
        0,
        "=REGEXREPLACE(\"foo 12 bar 34\", \"\\d+\", \"#\", -1)",
    )
    .unwrap();
    assert_eq!(text_val(&wb, "Sheet1", 2, 0), "foo 12 bar #");

    // ReDoS safety check (completes cleanly without hang)
    wb.set_cell_input(
        "Sheet1",
        3,
        0,
        "=REGEXTEST(\"aaaaaaaaaaaaaaaaaaaaaaaa!\", \"(a+)+b\")",
    )
    .unwrap();
    assert!(matches!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Bool(false) | CellValue::Error(ExcelError::Value | ExcelError::Num)
    ));

    // TRIMRANGE, AREAS, JIS, IMAGE, PERCENTOF
    wb.add_sheet_direct("M365").unwrap();
    for (r, c, v) in [
        (0, 0, "Region"),
        (0, 1, "Product"),
        (0, 2, "Sales"),
        (1, 0, "East"),
        (1, 1, "Pen"),
        (1, 2, "10"),
        (2, 0, "West"),
        (2, 1, "Pen"),
        (2, 2, "20"),
        (3, 0, "East"),
        (3, 1, "Book"),
        (3, 2, "30"),
        (4, 0, "West"),
        (4, 1, "Book"),
        (4, 2, "40"),
    ] {
        wb.set_cell_input("M365", r, c, v).unwrap();
    }

    // GROUPBY with ETA bare SUM and headers/totals
    wb.set_cell_input("M365", 6, 0, "=GROUPBY(A1:A5, C1:C5, SUM, 3, 1)")
        .unwrap();
    assert_eq!(text_val(&wb, "M365", 6, 0), "Region");
    assert_eq!(num_val(&wb, "M365", 9, 1), 100.0); // Total row

    // PIVOTBY with PERCENTOF ETA
    wb.set_cell_input("M365", 0, 5, "=PIVOTBY(A1:A5, B1:B5, C1:C5, PERCENTOF, 3)")
        .unwrap();
    assert_eq!(text_val(&wb, "M365", 0, 5), "Region");

    // TRIMRANGE removes trailing/leading empties (keep output cell K16 outside A1:D20)
    // A1:C5 has 15 cells + GROUPBY(A7:B10) has 8 cells = 23 non-empty cells across A1:C10
    wb.set_cell_input("M365", 15, 10, "=COUNTA(TRIMRANGE(A1:D20, 3, 3))")
        .unwrap();
    assert_eq!(num_val(&wb, "M365", 15, 10), 23.0);
    wb.set_cell_input("M365", 15, 11, "=ROWS(TRIMRANGE(A1:D20, 3, 3))")
        .unwrap();
    assert_eq!(num_val(&wb, "M365", 15, 11), 10.0);
    wb.set_cell_input("M365", 15, 12, "=COLUMNS(TRIMRANGE(A1:D20, 3, 3))")
        .unwrap();
    assert_eq!(num_val(&wb, "M365", 15, 12), 3.0);

    // AREAS, DBCS/JIS, IMAGE, PERCENTOF & audit functions
    wb.set_cell_input("M365", 16, 0, "=AREAS((A1:A2,C1:C3))")
        .unwrap();
    assert_eq!(num_val(&wb, "M365", 16, 0), 2.0);
    // P42-T11 + P43-T15: `DBCS` (`iftab 215` `@ 0x02ccb114` / `0x02cd550c`) is the US-English
    // built-in name (identity pass-through on non-DBCS locales), whereas Japanese-locale `JIS`
    // is not in the US-English `iftab` catalog and evaluates to `#NAME?`.
    wb.set_cell_input("M365", 16, 1, "=DBCS(\"ABC 1\")")
        .unwrap();
    assert_eq!(text_val(&wb, "M365", 16, 1), "ABC 1");
    wb.set_cell_input("M365", 18, 1, "=JIS(\"ABC 1\")").unwrap();
    assert_eq!(
        wb.get_cell_value("M365", 18, 1).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    wb.set_cell_input(
        "M365",
        16,
        2,
        "=IMAGE(\"https://example.com/logo.png\", \"Logo\")",
    )
    .unwrap();
    assert_eq!(text_val(&wb, "M365", 16, 2), "Logo");
    wb.set_cell_input("M365", 16, 3, "=PERCENTOF(C2:C3, C2:C5)")
        .unwrap();
    assert!((num_val(&wb, "M365", 16, 3) - 0.3).abs() < 1e-9);
    wb.set_cell_input("M365", 17, 0, "=WEBSERVICE(\"https://example.com\")")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("M365", 17, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
}

#[test]
fn test_ooxml_future_functions_xlfn_qualification_and_roundtrip() {
    let mut wb = Workbook::new();
    for (i, val) in [10, 12, 14, 16, 18].iter().enumerate() {
        wb.set_cell_input("Sheet1", i as u32, 0, &(i + 1).to_string())
            .unwrap();
        wb.set_cell_input("Sheet1", i as u32, 1, &val.to_string())
            .unwrap();
    }
    wb.set_cell_input("Sheet1", 5, 0, "6").unwrap();
    wb.set_cell_input("Sheet1", 5, 2, "=FORECAST.ETS(A6,B1:B5,A1:A5,0)")
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        5,
        3,
        "=FORECAST.ETS.CONFINT(A6,B1:B5,A1:A5,0.95,0)",
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 6, 0, "=REGEXTEST(\"abc-123\",\"^[a-z]+-\\d+$\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 7, 0, "=FILTER(A1:B3,A1:A3>1)")
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("<f>_xlfn.FORECAST.ETS(A6,B1:B5,A1:A5,0)</f>"),
        "missing _xlfn.FORECAST.ETS in XML: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("<f>_xlfn.FORECAST.ETS.CONFINT(A6,B1:B5,A1:A5,0.95,0)</f>"),
        "missing _xlfn.FORECAST.ETS.CONFINT in XML: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("<f>_xlfn.REGEXTEST("),
        "missing _xlfn.REGEXTEST in XML: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("_xlfn._xlws.FILTER("),
        "missing _xlfn._xlws.FILTER in XML: {sheet_xml}"
    );

    let orig_ets = num_val(&wb, "Sheet1", 5, 2);
    let mut reloaded = read_xlsx_bytes(&bytes).unwrap();
    reloaded.recalculate();
    let got_ets = num_val(&reloaded, "Sheet1", 5, 2);
    assert!(
        (got_ets - orig_ets).abs() < 1e-12 && (got_ets - 20.0).abs() < 0.25,
        "unexpected FORECAST.ETS roundtrip value: got={got_ets}, orig={orig_ets}"
    );
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(num_val(&reloaded, "Sheet1", 7, 0), 2.0);
}

#[test]
fn test_phase12b_review_regressions_bounds_shift_and_consolidate() {
    // 1. Leading whitespace before '=' in R1C1 <-> A1 conversion
    assert_eq!(a1_formula_to_r1c1(" =A1+B2", 0, 0), "=RC+R[1]C[1]");
    assert_eq!(a1_formula_to_r1c1(" =$A$1+B2", 0, 0), "=R1C1+R[1]C[1]");
    assert_eq!(r1c1_formula_to_a1(" =RC+R[1]C[1]", 0, 0), "=A1+B2");
    assert_eq!(r1c1_formula_to_a1(" =R1C1+R[1]C[1]", 0, 0), "=$A$1+B2");

    // 2. Local row insert must NOT shift external workbook reference [Book.xlsx]Sheet1!A1
    let shifted = hms_excel_core::formula::shift_formula_structural(
        "=[Book.xlsx]Sheet1!A1+A1",
        "Sheet1",
        "Sheet1",
        Some(0),
        None,
        1,
        None,
    );
    assert_eq!(shifted, "=[Book.xlsx]Sheet1!A1+A2");

    // 3. Pathological regex nesting / backtracking returns #VALUE! cleanly without stack overflow
    let mut wb = Workbook::new();
    wb.set_cell_input(
        "Sheet1",
        0,
        0,
        "=REGEXTEST(\"aaaaaaaaaaaaaaaaaaaaaaaa!\",\"(a+)+b\")",
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    let deep = "(".repeat(90) + "a" + &")".repeat(90);
    let deep_f = format!("=REGEXTEST(\"a\",\"{deep}\")");
    wb.set_cell_input("Sheet1", 0, 1, &deep_f).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    // CPS backtracking inside capture group + O(1)-stack flat quantifier on 1500 chars
    wb.set_cell_input("Sheet1", 0, 2, "=REGEXREPLACE(\"aaaab\",\"(a+)ab\",\"$1\")")
        .unwrap();
    assert_eq!(text_val(&wb, "Sheet1", 0, 2), "aaa");
    let long_s = "x".repeat(1500);
    let long_f = format!("=REGEXTEST(\"{long_s}\",\"^x+$\")");
    wb.set_cell_input("Sheet1", 0, 3, &long_f).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Bool(true)
    );

    // 4. Two-sheet consolidate with links and identical cell coords preserves distinct sheet refs
    wb.add_sheet_direct("S1").unwrap();
    wb.add_sheet_direct("S2").unwrap();
    wb.add_sheet_direct("Dest").unwrap();
    for (sh, val) in [("S1", "10"), ("S2", "20")] {
        wb.set_cell_input(sh, 0, 0, "Item").unwrap();
        wb.set_cell_input(sh, 0, 1, "Qty").unwrap();
        wb.set_cell_input(sh, 1, 0, "Pen").unwrap();
        wb.set_cell_input(sh, 1, 1, val).unwrap();
    }
    let mut hist = CommandHistory::new();
    let res = consolidate_ranges(
        &mut wb,
        &mut hist,
        "Dest",
        CellCoord { row: 0, col: 0 },
        &[
            (
                "S1".to_string(),
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 1, col: 1 },
            ),
            (
                "S2".to_string(),
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 1, col: 1 },
            ),
        ],
        ConsolidationFunction::Sum,
        true,
        true,
        true,
    )
    .unwrap();
    assert!(res.linked_formulas >= 2);
    let f_r1 = wb.get_cell_raw("Dest", 1, 1).unwrap();
    let f_r2 = wb.get_cell_raw("Dest", 2, 1).unwrap();
    assert_ne!(f_r1, f_r2);
    assert!(f_r1.contains("S1!") || f_r2.contains("S1!"));
    assert!(f_r1.contains("S2!") || f_r2.contains("S2!"));
    assert!((num_val(&wb, "Dest", 3, 1) - 30.0).abs() < 1e-9);

    // 5. Sequential long regex does NOT blow thread stack: literals succeed, 15000 repeats return #VALUE!
    let mut wb2 = Workbook::new();
    let long_lit = "a".repeat(15_000);
    let long_pat = "a?".repeat(15_000);
    wb2.set_cell_input("Sheet1", 0, 0, &long_lit).unwrap();
    wb2.set_cell_input("Sheet1", 0, 1, &long_pat).unwrap();
    wb2.set_cell_input("Sheet1", 1, 0, "=REGEXTEST(A1, \"^\" & A1 & \"$\")")
        .unwrap();
    wb2.set_cell_input("Sheet1", 1, 1, "=REGEXTEST(A1, B1)")
        .unwrap();
    let child_handle = std::thread::Builder::new()
        .stack_size(1024 * 1024)
        .spawn(move || {
            wb2.recalculate();
            (
                wb2.get_cell_value("Sheet1", 1, 0).unwrap(),
                wb2.get_cell_value("Sheet1", 1, 1).unwrap(),
            )
        })
        .unwrap();
    let (lit_res, seq_res) = child_handle.join().unwrap();
    assert_eq!(lit_res, CellValue::Bool(true));
    assert_eq!(seq_res, CellValue::Error(ExcelError::Value));

    // 6. Empty result_tl Data Table persists <f t="dataTable"> across XLSX save/reload
    let mut wb_dt = Workbook::new();
    let mut hist_dt = CommandHistory::new();
    wb_dt.set_cell_input("Sheet1", 0, 1, "10").unwrap();
    wb_dt.set_cell_input("Sheet1", 1, 0, "20").unwrap();
    // D1 is blank so D1:E2 DataTable result_tl = (1, 4) evaluates Empty!
    set_data_table(
        &mut wb_dt,
        &mut hist_dt,
        "Sheet1",
        CellCoord { row: 0, col: 3 },
        CellCoord { row: 1, col: 4 },
        Some(CellCoord { row: 5, col: 0 }),
        None,
    )
    .unwrap();
    let dt_bytes = write_xlsx_bytes(&wb_dt).unwrap();
    let dt_xml = read_zip_entry(&dt_bytes, "xl/worksheets/sheet1.xml");
    assert!(
        dt_xml.contains("t=\"dataTable\""),
        "empty result_tl DataTable dropped from XML: {dt_xml}"
    );
    let wb_dt_re = read_xlsx_bytes(&dt_bytes).unwrap();
    assert_eq!(wb_dt_re.sheet("Sheet1").unwrap().data_tables().len(), 1);

    // 7. file:/// URI normalization + leading whitespace external/future rewrite
    assert_eq!(
        hms_excel_core::formula::rewrite_external_workbook_refs(" =[1]Sheet1!A1", |_| Some(
            "Book1.xlsx".into()
        )),
        "=[Book1.xlsx]Sheet1!A1"
    );
    assert_eq!(
        hms_excel_core::formula::qualify_ooxml_future_functions(" =FORECAST.ETS(6,B1:B5,A1:A5)"),
        "=_xlfn.FORECAST.ETS(6,B1:B5,A1:A5)"
    );

    // 8. UTF-8 char-boundary safety in file URI decoding & formula prefix stripping
    let mut wb_utf8 = Workbook::new();
    let err_non_uri = wb_utf8
        .update_external_link_from_path("Book.xlsx", Some("D:/A/m\u{1ed9}t.xlsx"))
        .unwrap_err();
    assert!(
        err_non_uri
            .to_string()
            .contains("Cannot read linked workbook"),
        "unexpected error for missing UTF-8 path: {err_non_uri}"
    );
    let err_unc = wb_utf8
        .update_external_link_from_path("Book.xlsx", Some("file://máy/m\u{1ed9}t.xlsx"))
        .unwrap_err();
    assert!(
        err_unc.to_string().contains("Cannot read linked workbook"),
        "unexpected error for UNC UTF-8 URI: {err_unc}"
    );

    let mut ext_src = Workbook::new();
    ext_src.set_cell_input("Sheet1", 0, 0, "123").unwrap();
    let ext_src_bytes = write_xlsx_bytes(&ext_src).unwrap();
    let tmp_xlsx = std::env::temp_dir().join(format!(
        "hms_p12b_{}_b\u{00e1}o c\u{00e1}o.xlsx",
        std::process::id()
    ));
    std::fs::write(&tmp_xlsx, &ext_src_bytes).unwrap();
    let raw_posix = tmp_xlsx.to_string_lossy().replace('\\', "/");
    let mut encoded_path = String::new();
    for b in raw_posix.as_bytes() {
        if b.is_ascii_alphanumeric() || matches!(b, b'/' | b':' | b'-' | b'_' | b'.') {
            encoded_path.push(*b as char);
        } else {
            encoded_path.push_str(&format!("%{:02X}", b));
        }
    }
    let file_uri = format!("FILE:///{encoded_path}");
    let updated = wb_utf8.update_external_link_from_path("Ext.xlsx", Some(&file_uri));
    let _ = std::fs::remove_file(&tmp_xlsx);
    assert_eq!(updated.unwrap(), 1);

    wb_utf8.set_cell_input("Sheet1", 0, 0, "K").unwrap();
    wb_utf8.set_cell_input("Sheet1", 0, 1, "10").unwrap();
    wb_utf8
        .set_cell_input("Sheet1", 1, 0, "=GROUPBY(A1:A1,B1:B1,abcde\u{1ed9}z)")
        .unwrap();
    wb_utf8
        .set_cell_input("Sheet1", 1, 1, "=GROUPBY(A1:A1,B1:B1,_xlfn.abcde\u{1ed9}z)")
        .unwrap();
    wb_utf8
        .set_cell_input("Sheet1", 1, 2, "=a\u{1ed3}\u{1ec7}(1)")
        .unwrap();
    wb_utf8
        .set_cell_input("Sheet1", 1, 3, "=#ab\u{1ed9}")
        .unwrap();
    wb_utf8.recalculate();
    assert!(matches!(
        wb_utf8.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Error(_)
    ));
    assert!(matches!(
        wb_utf8.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Error(_)
    ));
    assert_eq!(
        wb_utf8.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
}
