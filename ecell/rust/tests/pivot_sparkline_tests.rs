use std::collections::HashSet;
use std::io::{Cursor, Read, Write};

use hms_excel_core::commands::{
    AddCfRuleCommand, CommandHistory, CreatePivotSlicerCommand, CreatePivotTableCommand,
    CreatePivotTimelineCommand, CreateSparklineGroupCommand, CreateTableCommand,
    DeletePivotTableCommand, DeletePivotTimelineCommand, DeleteSparklineGroupCommand,
    MergeRangeCommand, RefreshPivotTableCommand, SetRangeCommand, SetStyleCommand,
    SetTimelineSelectionCommand, SheetMutCommand, ToggleSlicerSelectionCommand,
    UpdatePivotTableCommand, UpdatePivotTimelineCommand, UpdateSparklineGroupCommand,
};
use hms_excel_core::grid::{
    build_sparkline_items, evaluate_sparkline_viewport, slicer_items_snapshot, timeline_snapshot,
    AnchorKind, AnchorPlacement, AnchorPoint, CellCoord, CellValue, CfRuleKind, Cfvo,
    ChartDisplayBlanksAs, ConditionalFormatRule, ConsolidationFunction, ExcelError, GridError,
    PivotCalculatedField, PivotDataField, PivotDateGroupingKind, PivotFieldCalculation,
    PivotFieldOrientation, PivotFieldSpec, PivotGroupingSpec, PivotTableSourceType,
    PivotTableStyleInfo, PivotTableUpdate, PivotTimelineUpdate, SlicerCrossFilterType, SlicerSort,
    SparklineColors, SparklineGroup, SparklineGroupUpdate, SparklineItem, SparklineScale,
    SparklineType, StylePatch, TimelineGranularity, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn zip_entry_names(bytes: &[u8]) -> Vec<String> {
    let ar = ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..ar.len())
        .map(|i| ar.name_for_index(i).unwrap().to_string())
        .collect()
}

fn read_zip_text(bytes: &[u8], name: &str) -> String {
    let mut ar = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut f = ar.by_name(name).unwrap();
    let mut out = String::new();
    f.read_to_string(&mut out).unwrap();
    out
}

fn seed_sales_sheet(wb: &mut Workbook) {
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let rows = [
        ("Region", "Category", "Sales", "Cost", "Note"),
        ("East", "Widgets", "100", "40", "ok"),
        ("East", "Gadgets", "300", "120", "ok"),
        ("East", "Widgets", "100", "50", ""),
        ("West", "Widgets", "200", "80", "ok"),
        ("West", "Gadgets", "400", "160", "ok"),
    ];
    for (r, (reg, cat, sales, cost, note)) in rows.iter().enumerate() {
        wb.set_cell_input("Data", r as u32, 0, reg).unwrap();
        wb.set_cell_input("Data", r as u32, 1, cat).unwrap();
        wb.set_cell_input("Data", r as u32, 2, sales).unwrap();
        wb.set_cell_input("Data", r as u32, 3, cost).unwrap();
        wb.set_cell_input("Data", r as u32, 4, note).unwrap();
    }
}

fn assert_num(wb: &Workbook, sheet: &str, r: u32, c: u16, expected: f64) {
    match wb.get_cell_value(sheet, r, c).unwrap() {
        CellValue::Number(v) => assert!(
            (v - expected).abs() < 1e-6,
            "at {sheet}!({r},{c}): expected {expected}, got {v}"
        ),
        other => panic!("at {sheet}!({r},{c}): expected number {expected}, got {other:?}"),
    }
}

#[test]
fn test_pivot_range_and_table_source_all_aggregations() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Pivot")), &mut wb)
        .unwrap();

    // 1. Worksheet range source with all 13 TypeLib consolidation functions
    let funcs = [
        ConsolidationFunction::Sum,
        ConsolidationFunction::Count,
        ConsolidationFunction::Average,
        ConsolidationFunction::Max,
        ConsolidationFunction::Min,
        ConsolidationFunction::Product,
        ConsolidationFunction::CountNums,
        ConsolidationFunction::StDev,
        ConsolidationFunction::StDevP,
        ConsolidationFunction::Var,
        ConsolidationFunction::VarP,
        ConsolidationFunction::DistinctCount,
        ConsolidationFunction::Median,
    ];
    let data_fields: Vec<PivotDataField> = funcs
        .iter()
        .map(|&f| {
            let mut df = PivotDataField::new("Sales", f);
            df.caption = format!("{}_Sales", f.as_str());
            df
        })
        .collect();

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Pivot",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_name("AggPivot")
    .with_fields(vec![PivotFieldSpec::new(
        "Region",
        PivotFieldOrientation::RowField,
    )])
    .with_data_fields(data_fields);

    hist.execute(Box::new(cmd.clone()), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;
    let pt = wb.get_pivot_table(pid).unwrap();
    assert_eq!(pt.name, "AggPivot");
    let cache = wb.get_pivot_cache(pt.cache_id).unwrap();
    assert_eq!(cache.source_type, PivotTableSourceType::Database);
    assert_eq!(cache.records.len(), 5);

    // East sales = [100, 300, 100]:
    // Sum=500, Count=3, Avg=500/3, Max=300, Min=100, Product=3_000_000,
    // CountNums=3, StDev=115.4700538, StDevP=94.28090416, Var=13333.333333, VarP=8888.888889,
    // DistinctCount=2, Median=100
    // Verify via GETPIVOTDATA on pivot anchor A1!
    wb.set_cell_input(
        "Pivot",
        20,
        0,
        "=GETPIVOTDATA(\"sum_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        1,
        "=GETPIVOTDATA(\"count_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        2,
        "=GETPIVOTDATA(\"average_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        3,
        "=GETPIVOTDATA(\"max_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        4,
        "=GETPIVOTDATA(\"min_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        5,
        "=GETPIVOTDATA(\"product_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        6,
        "=GETPIVOTDATA(\"count_nums_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        7,
        "=GETPIVOTDATA(\"stdev_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        8,
        "=GETPIVOTDATA(\"stdevp_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        9,
        "=GETPIVOTDATA(\"var_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        10,
        "=GETPIVOTDATA(\"varp_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        11,
        "=GETPIVOTDATA(\"distinct_count_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        20,
        12,
        "=GETPIVOTDATA(\"median_Sales\", A1, \"Region\", \"East\")",
    )
    .unwrap();
    wb.eval_if_auto();

    assert_num(&wb, "Pivot", 20, 0, 500.0);
    assert_num(&wb, "Pivot", 20, 1, 3.0);
    assert_num(&wb, "Pivot", 20, 2, 500.0 / 3.0);
    assert_num(&wb, "Pivot", 20, 3, 300.0);
    assert_num(&wb, "Pivot", 20, 4, 100.0);
    assert_num(&wb, "Pivot", 20, 5, 3_000_000.0);
    assert_num(&wb, "Pivot", 20, 6, 3.0);
    assert_num(&wb, "Pivot", 20, 7, 115.47005383792515);
    assert_num(&wb, "Pivot", 20, 8, 94.28090415820634);
    assert_num(&wb, "Pivot", 20, 9, 40_000.0 / 3.0);
    assert_num(&wb, "Pivot", 20, 10, 80_000.0 / 9.0);
    assert_num(&wb, "Pivot", 20, 11, 2.0);
    assert_num(&wb, "Pivot", 20, 12, 100.0);

    // 2. ExcelTable structured source
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Data",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(5, 4).unwrap(),
            Some("SalesTable".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    let tbl_pivot =
        CreatePivotTableCommand::from_table("SalesTable", "Pivot", CellCoord::new(10, 0).unwrap())
            .with_name("TablePivot")
            .with_fields(vec![PivotFieldSpec::new(
                "Category",
                PivotFieldOrientation::RowField,
            )])
            .with_data_fields(vec![PivotDataField::new(
                "Sales",
                ConsolidationFunction::Sum,
            )]);
    hist.execute(Box::new(tbl_pivot), &mut wb).unwrap();
    let tpid = wb.pivot_tables()[1].id;
    let tcache = wb
        .get_pivot_cache(wb.get_pivot_table(tpid).unwrap().cache_id)
        .unwrap();
    assert_eq!(tcache.source_table.as_deref(), Some("SalesTable"));

    wb.set_cell_input(
        "Pivot",
        21,
        0,
        "=GETPIVOTDATA(\"Sum of Sales\", A11, \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Pivot", 21, 0, 400.0);
}

#[test]
fn test_pivot_all_15_show_values_as_modes() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let rows = [
        ("Reg", "Cat", "Sales"),
        ("E", "A", "10"),
        ("E", "B", "30"),
        ("W", "A", "20"),
        ("W", "B", "40"),
    ];
    for (r, (reg, cat, sales)) in rows.iter().enumerate() {
        wb.set_cell_input("Data", r as u32, 0, reg).unwrap();
        wb.set_cell_input("Data", r as u32, 1, cat).unwrap();
        wb.set_cell_input("Data", r as u32, 2, sales).unwrap();
    }

    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    let make_df =
        |caption: &str, calc: PivotFieldCalculation, bf: Option<&str>, bi: Option<&str>| {
            let mut df = PivotDataField::new("Sales", ConsolidationFunction::Sum);
            df.caption = caption.to_string();
            df.calculation = calc;
            df.base_field = bf.map(str::to_string);
            df.base_item = bi.map(str::to_string);
            df
        };

    // Row=Reg, Col=Cat: E/A=10, E/B=30 (E=40), W/A=20, W/B=40 (W=60), ColA=30, ColB=70, Grand=100
    let data_fields = vec![
        make_df("Norm", PivotFieldCalculation::Normal, None, None),
        make_df(
            "Diff",
            PivotFieldCalculation::DifferenceFrom,
            Some("Cat"),
            Some("A"),
        ),
        make_df(
            "PctOf",
            PivotFieldCalculation::PercentOf,
            Some("Cat"),
            Some("A"),
        ),
        make_df(
            "PctDiff",
            PivotFieldCalculation::PercentDifferenceFrom,
            Some("Cat"),
            Some("A"),
        ),
        make_df(
            "RunTot",
            PivotFieldCalculation::RunningTotal,
            Some("Cat"),
            None,
        ),
        make_df("PctRow", PivotFieldCalculation::PercentOfRow, None, None),
        make_df("PctCol", PivotFieldCalculation::PercentOfColumn, None, None),
        make_df("PctTot", PivotFieldCalculation::PercentOfTotal, None, None),
        make_df("Idx", PivotFieldCalculation::Index, None, None),
        make_df(
            "PctParRow",
            PivotFieldCalculation::PercentOfParentRow,
            None,
            None,
        ),
        make_df(
            "PctParCol",
            PivotFieldCalculation::PercentOfParentColumn,
            None,
            None,
        ),
        make_df(
            "PctRun",
            PivotFieldCalculation::PercentRunningTotal,
            Some("Cat"),
            None,
        ),
        make_df(
            "RankAsc",
            PivotFieldCalculation::RankAscending,
            Some("Cat"),
            None,
        ),
        make_df(
            "RankDesc",
            PivotFieldCalculation::RankDescending,
            Some("Cat"),
            None,
        ),
    ];

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 2).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![
        PivotFieldSpec::new("Reg", PivotFieldOrientation::RowField),
        PivotFieldSpec::new("Cat", PivotFieldOrientation::ColumnField),
    ])
    .with_data_fields(data_fields);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    // Check every calculation via GETPIVOTDATA for (Reg="E", Cat="B") and (Reg="E", Cat="A")
    let checks = [
        ("Norm", "E", "B", 30.0),
        ("Diff", "E", "B", 20.0),
        ("PctOf", "E", "B", 3.0),
        ("PctDiff", "E", "B", 2.0),
        ("RunTot", "E", "B", 40.0),
        ("PctRow", "E", "B", 0.75),
        ("PctCol", "E", "B", 30.0 / 70.0),
        ("PctTot", "E", "B", 0.3),
        ("Idx", "E", "B", (30.0 * 100.0) / (40.0 * 70.0)),
        ("PctParRow", "E", "B", 30.0 / 70.0),
        ("PctParCol", "E", "B", 30.0 / 40.0),
        ("PctRun", "E", "A", 0.25),
        ("PctRun", "E", "B", 1.0),
        ("RankAsc", "E", "A", 1.0),
        ("RankAsc", "E", "B", 2.0),
        ("RankDesc", "E", "A", 2.0),
        ("RankDesc", "E", "B", 1.0),
    ];
    for (idx, (cap, r, c, _exp)) in checks.iter().enumerate() {
        let f = format!("=GETPIVOTDATA(\"{cap}\", A1, \"Reg\", \"{r}\", \"Cat\", \"{c}\")");
        wb.set_cell_input("Out", 20 + idx as u32, 0, &f).unwrap();
    }
    // Also test PercentOfParent on a 2-level row hierarchy [Reg, Cat]
    let cmd2 = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 2).unwrap(),
        "Out",
        CellCoord::new(10, 0).unwrap(),
    )
    .with_fields(vec![
        PivotFieldSpec::new("Reg", PivotFieldOrientation::RowField),
        PivotFieldSpec::new("Cat", PivotFieldOrientation::RowField),
    ])
    .with_data_fields(vec![
        make_df(
            "PctPar",
            PivotFieldCalculation::PercentOfParent,
            Some("Reg"),
            None,
        ),
        make_df(
            "PctParSelf",
            PivotFieldCalculation::PercentOfParent,
            Some("Cat"),
            None,
        ),
    ]);
    hist.execute(Box::new(cmd2), &mut wb).unwrap();
    wb.set_cell_input(
        "Out",
        40,
        0,
        "=GETPIVOTDATA(\"PctPar\", A11, \"Reg\", \"E\", \"Cat\", \"B\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        41,
        0,
        "=GETPIVOTDATA(\"PctPar\", A11, \"Reg\", \"E\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        42,
        0,
        "=GETPIVOTDATA(\"PctParSelf\", A11, \"Reg\", \"E\", \"Cat\", \"B\")",
    )
    .unwrap();
    wb.eval_if_auto();

    for (idx, (_, _, _, exp)) in checks.iter().enumerate() {
        assert_num(&wb, "Out", 20 + idx as u32, 0, *exp);
    }
    assert_num(&wb, "Out", 40, 0, 0.75);
    assert_num(&wb, "Out", 41, 0, 1.0);
    assert_num(&wb, "Out", 42, 0, 1.0);
}

#[test]
fn test_pivot_date_and_numeric_grouping_calculated_fields_and_page_filter() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let date_patch = StylePatch::from_json(r#"{"num_format": "yyyy-mm-dd"}"#).unwrap();
    let headers = ["Region", "OrderDate", "Score", "Revenue", "Cost"];
    for (c, h) in headers.iter().enumerate() {
        wb.set_cell_input("Data", 0, c as u16, h).unwrap();
    }
    let records = [
        ("East", "=DATE(2025,1,15)", "12", "100", "40"),
        ("East", "=DATE(2025,2,20)", "25", "200", "90"),
        ("East", "=DATE(2025,4,10)", "37", "150", "60"),
        ("West", "=DATE(2026,1,5)", "48", "300", "100"),
    ];
    for (i, (reg, dt, score, rev, cost)) in records.iter().enumerate() {
        let r = (i + 1) as u32;
        wb.set_cell_input("Data", r, 0, reg).unwrap();
        wb.set_cell_input("Data", r, 1, dt).unwrap();
        let ws = wb.sheet_mut("Data").unwrap();
        let _ = dt;
        let _ = ws;
        wb.set_cell_input("Data", r, 2, score).unwrap();
        wb.set_cell_input("Data", r, 3, rev).unwrap();
        wb.set_cell_input("Data", r, 4, cost).unwrap();
    }
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(hms_excel_core::commands::SetStyleCommand::range(
            "Data",
            CellCoord::new(1, 1).unwrap(),
            CellCoord::new(4, 1).unwrap(),
            date_patch,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Pivot")), &mut wb)
        .unwrap();

    // Group OrderDate by [Year, Quarter, Month], Score by [0..50 by 25],
    // Page filter Region={"East"}, Calculated Field Profit = Revenue - Cost, Margin = Profit / Revenue
    let mut f_region = PivotFieldSpec::new("Region", PivotFieldOrientation::PageField);
    f_region.selected_items = Some(HashSet::from(["East".to_string()]));

    let mut f_date = PivotFieldSpec::new("OrderDate", PivotFieldOrientation::RowField);
    f_date.grouping = Some(PivotGroupingSpec::Date {
        levels: vec![
            PivotDateGroupingKind::Year,
            PivotDateGroupingKind::Quarter,
            PivotDateGroupingKind::Month,
        ],
        start_serial: None,
        end_serial: None,
    });

    let mut f_score = PivotFieldSpec::new("Score", PivotFieldOrientation::ColumnField);
    f_score.grouping = Some(PivotGroupingSpec::Numeric {
        start: Some(0.0),
        end: Some(50.0),
        by: 25.0,
    });

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 4).unwrap(),
        "Pivot",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![f_region, f_date, f_score])
    .with_calculated_fields(vec![
        PivotCalculatedField {
            name: "Profit".to_string(),
            formula: "=Revenue - Cost".to_string(),
        },
        PivotCalculatedField {
            name: "Margin".to_string(),
            formula: "=Profit / Revenue".to_string(),
        },
    ])
    .with_data_fields(vec![
        PivotDataField::new("Profit", ConsolidationFunction::Sum),
        PivotDataField::new("Margin", ConsolidationFunction::Sum),
    ]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    // With Page Region="East":
    // 2025 Qtr1 Jan Score 0-24: Rev=100, Cost=40 -> Profit=60, Margin=0.6
    // 2025 Qtr1 Feb Score 25-50: Rev=200, Cost=90 -> Profit=110, Margin=0.55
    // 2025 Qtr1 subtotal: Rev=300, Cost=130 -> Profit=170, Margin=170/300
    // 2025 Qtr2 Apr Score 25-50: Rev=150, Cost=60 -> Profit=90
    // 2026 excluded by Page filter Region="East"!
    wb.set_cell_input(
        "Pivot",
        30,
        0,
        "=GETPIVOTDATA(\"Sum of Profit\", A1, \"Years\", \"2025\", \"Quarters\", \"Qtr1\", \"Months\", \"Jan\", \"Score\", \"0-24\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Pivot",
        30,
        1,
        "=GETPIVOTDATA(\"Sum of Margin\", A1, \"Years\", \"2025\", \"Quarters\", \"Qtr1\")",
    )
    .unwrap();
    wb.set_cell_input("Pivot", 30, 2, "=GETPIVOTDATA(\"Sum of Profit\", A1)")
        .unwrap();
    wb.set_cell_input(
        "Pivot",
        30,
        3,
        "=GETPIVOTDATA(\"Sum of Profit\", A1, \"Years\", \"2026\")",
    )
    .unwrap();
    wb.eval_if_auto();

    assert_num(&wb, "Pivot", 30, 0, 60.0);
    assert_num(&wb, "Pivot", 30, 1, 170.0 / 300.0);
    assert_num(&wb, "Pivot", 30, 2, 260.0);
    assert_eq!(
        wb.get_cell_value("Pivot", 30, 3).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
}

#[test]
fn test_pivot_slicers_cascade_footprint_cleanup_overlap_undo_redo_and_ooxml() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Dash1")), &mut wb)
        .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Dash2")), &mut wb)
        .unwrap();

    // Two PivotTables on different sheets sharing one PivotCache
    hist.execute(
        Box::new(
            CreatePivotTableCommand::from_range(
                "Data",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(5, 4).unwrap(),
                "Dash1",
                CellCoord::new(0, 0).unwrap(),
            )
            .with_name("PivotA")
            .with_fields(vec![
                PivotFieldSpec::new("Region", PivotFieldOrientation::RowField),
                PivotFieldSpec::new("Category", PivotFieldOrientation::ColumnField),
            ])
            .with_data_fields(vec![PivotDataField::new(
                "Sales",
                ConsolidationFunction::Sum,
            )])
            .with_style(PivotTableStyleInfo {
                name: "PivotStyleMedium2".to_string(),
                show_row_headers: true,
                show_col_headers: true,
                show_row_stripes: true,
                show_col_stripes: false,
                show_last_column: true,
            }),
        ),
        &mut wb,
    )
    .unwrap();
    let pid1 = wb.pivot_tables()[0].id;
    let cid = wb.pivot_tables()[0].cache_id;

    hist.execute(
        Box::new(
            CreatePivotTableCommand::from_cache(cid, "Dash2", CellCoord::new(0, 0).unwrap())
                .with_name("PivotB")
                .with_fields(vec![PivotFieldSpec::new(
                    "Category",
                    PivotFieldOrientation::RowField,
                )])
                .with_data_fields(vec![PivotDataField::new(
                    "Sales",
                    ConsolidationFunction::Sum,
                )]),
        ),
        &mut wb,
    )
    .unwrap();
    let pid2 = wb.pivot_tables()[1].id;

    // Overlap guard: creating another Pivot overlapping PivotA fails cleanly without mutating Dash1
    let overlap_res = hist.execute(
        Box::new(
            CreatePivotTableCommand::from_cache(cid, "Dash1", CellCoord::new(1, 1).unwrap())
                .with_fields(vec![PivotFieldSpec::new(
                    "Region",
                    PivotFieldOrientation::RowField,
                )])
                .with_data_fields(vec![PivotDataField::new(
                    "Sales",
                    ConsolidationFunction::Sum,
                )]),
        ),
        &mut wb,
    );
    assert!(overlap_res.is_err());

    // Live GETPIVOTDATA formula watching both pivots
    wb.set_cell_input("Dash1", 15, 0, "=GETPIVOTDATA(\"Sum of Sales\", A1)")
        .unwrap();
    wb.set_cell_input(
        "Dash2",
        15,
        0,
        "=GETPIVOTDATA(\"Sum of Sales\", A1, \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Dash1", 15, 0, 1100.0);
    assert_num(&wb, "Dash2", 15, 0, 400.0);

    // Create Slicer linked to cache (cascades to both PivotA and PivotB)
    let sc_cmd = CreatePivotSlicerCommand::new(
        cid,
        "Region",
        "Dash1",
        AnchorKind::Absolute {
            x_emu: 4_000_000,
            y_emu: 100_000,
            width_emu: 1_800_000,
            height_emu: 2_200_000,
        },
    )
    .with_name("RegionSlicer")
    .with_caption("Region")
    .with_cross_filter(SlicerCrossFilterType::HideButtonsWithNoData)
    .with_sort_order(SlicerSort::Ascending);
    hist.execute(Box::new(sc_cmd.clone()), &mut wb).unwrap();
    let sid = wb.pivot_slicers()[0].id;

    // Toggle Slicer to "East" -> PivotA shrinks (West row cleared cleanly!), PivotB updates, GETPIVOTDATA recalcs!
    let prev_bounds_a = wb.get_pivot_table(pid1).unwrap().occupied_bounds.unwrap();
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid, "East", false)),
        &mut wb,
    )
    .unwrap();
    let new_bounds_a = wb.get_pivot_table(pid1).unwrap().occupied_bounds.unwrap();
    assert!(new_bounds_a.1.row < prev_bounds_a.1.row);
    // Cleared ghost cell below shrunk PivotA must be empty!
    assert_eq!(
        wb.get_cell_value("Dash1", prev_bounds_a.1.row, 0).unwrap(),
        CellValue::Empty
    );
    assert_num(&wb, "Dash1", 15, 0, 500.0);
    assert_num(&wb, "Dash2", 15, 0, 200.0); // East Widgets = 100 + 100

    // Multi-select add "West"
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid, "West", true)),
        &mut wb,
    )
    .unwrap();
    assert_num(&wb, "Dash1", 15, 0, 1100.0);
    assert_num(&wb, "Dash2", 15, 0, 400.0);

    // Undo back to "East"-only, then Undo back to All, then Redo!
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_num(&wb, "Dash1", 15, 0, 500.0);
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_num(&wb, "Dash1", 15, 0, 1100.0);
    assert!(hist.redo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_num(&wb, "Dash1", 15, 0, 500.0);

    // Clear Slicer filter cleanly
    hist.execute(Box::new(ToggleSlicerSelectionCommand::clear(sid)), &mut wb)
        .unwrap();
    assert_num(&wb, "Dash1", 15, 0, 1100.0);

    // Edit Data!C2 (East Widgets 100 -> 500) + RefreshPivotTableCommand
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Data",
            CellCoord::new(1, 2).unwrap(),
            "500",
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(RefreshPivotTableCommand::for_cache(cid)), &mut wb)
        .unwrap();
    assert_num(&wb, "Dash1", 15, 0, 1500.0);
    assert_num(&wb, "Dash2", 15, 0, 800.0);

    // Undo Refresh -> restores 1100 / 400
    assert!(hist.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_num(&wb, "Dash1", 15, 0, 1100.0);
    assert!(hist.redo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_num(&wb, "Dash1", 15, 0, 1500.0);

    // OOXML Round-trip with PivotCache + PivotTables + Slicer
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let names = zip_entry_names(&bytes);
    assert!(names.contains(&"xl/pivotCache/pivotCacheDefinition1.xml".to_string()));
    assert!(names.contains(&"xl/pivotCache/pivotCacheRecords1.xml".to_string()));
    assert!(names.contains(&"xl/pivotTables/pivotTable1.xml".to_string()));
    assert!(names.contains(&"xl/pivotTables/pivotTable2.xml".to_string()));
    assert!(names.contains(&"xl/slicerCaches/slicerCache1.xml".to_string()));
    assert!(names.contains(&"xl/slicers/slicer1.xml".to_string()));

    let wb_xml = read_zip_text(&bytes, "xl/workbook.xml");
    assert!(wb_xml.contains("<pivotCaches>"));
    let ct_xml = read_zip_text(&bytes, "[Content_Types].xml");
    assert!(ct_xml.contains("pivotCacheDefinition+xml"));
    assert!(ct_xml.contains("pivotCacheRecords+xml"));
    assert!(ct_xml.contains("pivotTable+xml"));
    assert!(ct_xml.contains("slicerCache+xml"));
    assert!(ct_xml.contains("slicer+xml"));

    let mut rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.pivot_caches().len(), 1);
    assert_eq!(rt.pivot_tables().len(), 2);
    assert_eq!(rt.pivot_slicers().len(), 1);
    assert_num(&rt, "Dash1", 15, 0, 1500.0);
    assert_num(&rt, "Dash2", 15, 0, 800.0);

    // Toggle slicer on reloaded workbook!
    let mut rt_hist = CommandHistory::new();
    let rt_sid = rt.pivot_slicers()[0].id;
    rt_hist
        .execute(
            Box::new(ToggleSlicerSelectionCommand::toggle(rt_sid, "East", false)),
            &mut rt,
        )
        .unwrap();
    assert_num(&rt, "Dash1", 15, 0, 900.0); // 500 + 300 + 100

    // SheetMutCommand::Delete restores sheet pivots & slicers on Undo!
    hist.execute(Box::new(SheetMutCommand::delete("Dash2")), &mut wb)
        .unwrap();
    assert_eq!(wb.pivot_tables().len(), 1);
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.pivot_tables().len(), 2);

    // Delete both pivots + verify stale OOXML parts are cleanly purged by build_package_plan
    hist.execute(Box::new(DeletePivotTableCommand::new(pid1)), &mut wb)
        .unwrap();
    hist.execute(Box::new(DeletePivotTableCommand::new(pid2)), &mut wb)
        .unwrap();
    assert_eq!(wb.pivot_tables().len(), 0);
    // After DeletePivotTableCommand, GETPIVOTDATA evaluates to #REF!
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Dash1", 15, 0).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
    // Undo Delete restores PivotB
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.pivot_tables().len(), 1);
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(wb.pivot_tables().len(), 0);

    // Round-trip save after deleting all pivots must purge stale pivotTable/pivotCache parts
    let mut clean_rt = read_xlsx_bytes(&bytes).unwrap();
    let mut clean_hist = CommandHistory::new();
    let all_pids: Vec<u32> = clean_rt.pivot_tables().iter().map(|p| p.id).collect();
    for id in all_pids {
        clean_hist
            .execute(Box::new(DeletePivotTableCommand::new(id)), &mut clean_rt)
            .unwrap();
    }
    let clean_bytes = write_xlsx_bytes(&clean_rt).unwrap();
    let clean_names = zip_entry_names(&clean_bytes);
    assert!(!clean_names.iter().any(|n| n.contains("pivotTable")));
    assert!(!clean_names.iter().any(|n| n.contains("pivotCache")));
    assert!(!clean_names.iter().any(|n| n.contains("slicer")));
}

#[test]
fn test_pivot_move_and_update_clears_old_footprint_and_preserves_undo() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Pivot")), &mut wb)
        .unwrap();

    hist.execute(
        Box::new(
            CreatePivotTableCommand::from_range(
                "Data",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(5, 4).unwrap(),
                "Pivot",
                CellCoord::new(0, 0).unwrap(),
            )
            .with_fields(vec![PivotFieldSpec::new(
                "Region",
                PivotFieldOrientation::RowField,
            )])
            .with_data_fields(vec![PivotDataField::new(
                "Sales",
                ConsolidationFunction::Sum,
            )]),
        ),
        &mut wb,
    )
    .unwrap();
    let pid = wb.pivot_tables()[0].id;
    let old_bounds = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    assert_eq!(
        wb.get_cell_value("Pivot", old_bounds.1.row, 1).unwrap(),
        CellValue::Number(1100.0)
    );

    let upd = PivotTableUpdate {
        top_left: Some(CellCoord::new(5, 3).unwrap()),
        ..Default::default()
    };
    hist.execute(Box::new(UpdatePivotTableCommand::patch(pid, upd)), &mut wb)
        .unwrap();
    // Old footprint cleared completely!
    assert_eq!(wb.get_cell_value("Pivot", 0, 0).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Pivot", old_bounds.1.row, 1).unwrap(),
        CellValue::Empty
    );
    // New location materialized!
    assert_eq!(
        wb.get_pivot_table(pid).unwrap().top_left,
        CellCoord::new(5, 3).unwrap()
    );
    wb.set_cell_input(
        "Pivot",
        20,
        0,
        "=GETPIVOTDATA(\"Sum of Sales\", D6, \"Region\", \"West\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Pivot", 20, 0, 600.0);

    // Undo move -> restores original location!
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.get_pivot_table(pid).unwrap().top_left,
        CellCoord::new(0, 0).unwrap()
    );
    assert_eq!(
        wb.get_cell_value("Pivot", old_bounds.1.row, 1).unwrap(),
        CellValue::Number(1100.0)
    );
    assert_eq!(wb.get_cell_value("Pivot", 5, 3).unwrap(), CellValue::Empty);
}

#[test]
fn test_pivot_previous_next_day_grouping_quoted_calc_table_overlap_and_slicer_snapshot() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Src").unwrap();
    let date_patch = StylePatch::from_json(r#"{"num_format": "yyyy-mm-dd"}"#).unwrap();
    let headers = ["Region", "ShipDate", "Unit Price", "Units"];
    for (c, h) in headers.iter().enumerate() {
        wb.set_cell_input("Src", 0, c as u16, h).unwrap();
    }
    let rows = [
        ("East", "=DATE(2025,3,1)", "10", "3"),
        ("East", "=DATE(2025,3,2)", "15", "4"),
        ("West", "=DATE(2025,3,1)", "20", "2"),
    ];
    for (i, (reg, dt, up, units)) in rows.iter().enumerate() {
        let r = (i + 1) as u32;
        wb.set_cell_input("Src", r, 0, reg).unwrap();
        wb.set_cell_input("Src", r, 1, dt).unwrap();
        wb.set_cell_input("Src", r, 2, up).unwrap();
        wb.set_cell_input("Src", r, 3, units).unwrap();
    }
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(hms_excel_core::commands::SetStyleCommand::range(
            "Src",
            CellCoord::new(1, 1).unwrap(),
            CellCoord::new(3, 1).unwrap(),
            date_patch,
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();

    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    // Multi-word quoted calculated field + Day date grouping + (previous)/(next) Show Values As
    let mut f_dt = PivotFieldSpec::new("ShipDate", PivotFieldOrientation::RowField);
    f_dt.grouping = Some(PivotGroupingSpec::Date {
        levels: vec![PivotDateGroupingKind::Day],
        start_serial: None,
        end_serial: None,
    });
    let mut df_prev = PivotDataField::new("LineTotal", ConsolidationFunction::Sum);
    df_prev.caption = "DiffPrev".to_string();
    df_prev.calculation = PivotFieldCalculation::DifferenceFrom;
    df_prev.base_field = Some("ShipDate".to_string());
    df_prev.base_item = Some("(previous)".to_string());

    let mut df_next = PivotDataField::new("LineTotal", ConsolidationFunction::Sum);
    df_next.caption = "DiffNext".to_string();
    df_next.calculation = PivotFieldCalculation::DifferenceFrom;
    df_next.base_field = Some("ShipDate".to_string());
    df_next.base_item = Some("(next)".to_string());

    let mut df_raw = PivotDataField::new("LineTotal", ConsolidationFunction::Sum);
    df_raw.caption = "RawTotal".to_string();

    let cmd = CreatePivotTableCommand::from_range(
        "Src",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 3).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![
        f_dt,
        PivotFieldSpec::new("Region", PivotFieldOrientation::ColumnField),
    ])
    .with_calculated_fields(vec![PivotCalculatedField {
        name: "LineTotal".to_string(),
        formula: "= 'Unit Price' * Units".to_string(),
    }])
    .with_data_fields(vec![df_raw, df_prev, df_next]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    let pid = wb.pivot_tables()[0].id;
    let cid = wb.pivot_tables()[0].cache_id;

    // 2025-03-01 East = 30, 2025-03-02 East = 60 -> DiffPrev = +30 on Day2; 2025-03-01 DiffNext = 30 - 60 = -30
    wb.set_cell_input(
        "Out",
        15,
        0,
        "=GETPIVOTDATA(\"RawTotal\", A1, \"ShipDate\", \"2025-03-01\", \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        15,
        1,
        "=GETPIVOTDATA(\"DiffPrev\", A1, \"ShipDate\", \"2025-03-02\", \"Region\", \"East\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        15,
        2,
        "=GETPIVOTDATA(\"DiffNext\", A1, \"ShipDate\", \"2025-03-01\", \"Region\", \"East\")",
    )
    .unwrap();
    wb.eval_if_auto();
    let assert_close = |r: u32, c: u16, expected: f64| match wb.get_cell_value("Out", r, c).unwrap()
    {
        CellValue::Number(v) => {
            assert!((v - expected).abs() < 1e-6, "got {v}, expected {expected}")
        }
        other => panic!("expected number {expected}, got {other:?}"),
    };
    assert_close(15, 0, 30.0);
    assert_close(15, 1, 30.0);
    assert_close(15, 2, -30.0);

    // Table overlap rejection against PivotTable bounds
    let tbl_err = CreateTableCommand::new(
        "Out",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(2, 2).unwrap(),
        Some("ConflictTbl".to_string()),
        true,
        None,
    );
    let err = hist.execute(Box::new(tbl_err), &mut wb).unwrap_err();
    assert!(matches!(err, GridError::PivotOverlap { .. }));

    // Slicer snapshot selected & has_data flags
    let sc_cmd = CreatePivotSlicerCommand::new(
        cid,
        "Region",
        "Out",
        AnchorKind::Absolute {
            x_emu: 3_000_000,
            y_emu: 0,
            width_emu: 1_500_000,
            height_emu: 1_500_000,
        },
    )
    .with_sort_order(SlicerSort::Descending)
    .with_cross_filter(SlicerCrossFilterType::ShowItemsWithDataAtTop);
    hist.execute(Box::new(sc_cmd), &mut wb).unwrap();
    let sid = wb.pivot_slicers()[0].id;
    let sc2_cmd = CreatePivotSlicerCommand::new(
        cid,
        "ShipDate",
        "Out",
        AnchorKind::Absolute {
            x_emu: 5_000_000,
            y_emu: 0,
            width_emu: 1_500_000,
            height_emu: 1_500_000,
        },
    );
    hist.execute(Box::new(sc2_cmd), &mut wb).unwrap();
    let sid_dt = wb.pivot_slicers()[1].id;

    // Select West in Region slicer -> ShipDate 2025-03-02 has no West rows so has_data=false!
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid, "West", false)),
        &mut wb,
    )
    .unwrap();
    let reg_items = slicer_items_snapshot(&wb, sid).unwrap();
    assert_eq!(reg_items[0].value, "West");
    assert!(reg_items[0].selected);
    assert!(!reg_items[1].selected);

    let dt_items = slicer_items_snapshot(&wb, sid_dt).unwrap();
    assert!(dt_items
        .iter()
        .any(|it| it.value == "2025-03-01" && it.has_data));
    assert!(dt_items
        .iter()
        .any(|it| it.value == "2025-03-02" && !it.has_data));
    let _ = pid;
}

#[test]
fn test_pivot_zero_matching_records_with_columns_and_data_fields() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    // Case A: Row + Col + 1 Data field, filtered to 0 records via Page filter
    let mut page_spec = PivotFieldSpec::new("Region", PivotFieldOrientation::PageField);
    let mut none_set = HashSet::new();
    none_set.insert("DoesNotExist".to_string());
    page_spec.selected_items = Some(none_set);

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![
        page_spec,
        PivotFieldSpec::new("Note", PivotFieldOrientation::RowField),
        PivotFieldSpec::new("Category", PivotFieldOrientation::ColumnField),
    ])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pt1 = &wb.pivot_tables()[0];
    assert!(pt1.occupied_bounds.is_some());
    assert!(pt1.location_bounds.is_some());

    // Case B: Multi-level Col fields + 2 Data fields (`d_eff > 1`), filtered to 0 records via Slicer
    let mut f_reg = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    f_reg.hidden_items.insert("East".to_string());
    f_reg.hidden_items.insert("West".to_string());

    let cmd2 = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Out",
        CellCoord::new(12, 0).unwrap(),
    )
    .with_fields(vec![
        f_reg,
        PivotFieldSpec::new("Category", PivotFieldOrientation::ColumnField),
        PivotFieldSpec::new("Note", PivotFieldOrientation::ColumnField),
    ])
    .with_data_fields(vec![
        PivotDataField::new("Sales", ConsolidationFunction::Sum),
        PivotDataField::new("Cost", ConsolidationFunction::Sum),
    ]);
    hist.execute(Box::new(cmd2), &mut wb).unwrap();
    let pt2 = &wb.pivot_tables()[1];
    assert!(pt2.occupied_bounds.is_some());
    assert!(pt2.location_bounds.is_some());

    // Clear hidden items and refresh -> records reappear normally
    let pid2 = pt2.id;
    let upd = UpdatePivotTableCommand::patch(
        pid2,
        PivotTableUpdate {
            fields: Some(vec![
                PivotFieldSpec::new("Region", PivotFieldOrientation::RowField),
                PivotFieldSpec::new("Category", PivotFieldOrientation::ColumnField),
                PivotFieldSpec::new("Note", PivotFieldOrientation::ColumnField),
            ]),
            ..Default::default()
        },
    );
    hist.execute(Box::new(upd), &mut wb).unwrap();
    wb.set_cell_input("Out", 25, 0, "=GETPIVOTDATA(\"Sales\", A13)")
        .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Out", 25, 0, 1100.0);
}

#[test]
fn test_pivot_percent_of_parent_hierarchies_and_disabled_totals() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let rows = [
        ("Country", "Reg", "Cat", "Amt"),
        ("US", "E", "A", "10"),
        ("US", "E", "B", "30"),
        ("US", "W", "A", "20"),
        ("US", "W", "B", "40"),
        ("CA", "N", "A", "50"),
    ];
    for (r, (co, rg, ca, amt)) in rows.iter().enumerate() {
        wb.set_cell_input("Data", r as u32, 0, co).unwrap();
        wb.set_cell_input("Data", r as u32, 1, rg).unwrap();
        wb.set_cell_input("Data", r as u32, 2, ca).unwrap();
        wb.set_cell_input("Data", r as u32, 3, amt).unwrap();
    }
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    let mut df_reg = PivotDataField::new("Amt", ConsolidationFunction::Sum);
    df_reg.caption = "PctReg".to_string();
    df_reg.calculation = PivotFieldCalculation::PercentOfParent;
    df_reg.base_field = Some("Reg".to_string());

    let mut df_co = PivotDataField::new("Amt", ConsolidationFunction::Sum);
    df_co.caption = "PctCountry".to_string();
    df_co.calculation = PivotFieldCalculation::PercentOfParent;
    df_co.base_field = Some("Country".to_string());

    let mut f_co = PivotFieldSpec::new("Country", PivotFieldOrientation::RowField);
    f_co.show_subtotals = false;
    let mut f_rg = PivotFieldSpec::new("Reg", PivotFieldOrientation::RowField);
    f_rg.show_subtotals = false;
    let f_ca = PivotFieldSpec::new("Cat", PivotFieldOrientation::RowField);

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 3).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![f_co, f_rg, f_ca])
    .with_data_fields(vec![df_reg, df_co]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;
    let upd_gt = UpdatePivotTableCommand::patch(
        pid,
        PivotTableUpdate {
            row_grand_totals: Some(false),
            col_grand_totals: Some(false),
            ..Default::default()
        },
    );
    hist.execute(Box::new(upd_gt), &mut wb).unwrap();

    // Even with all subtotals & grand totals disabled, leaf-summing fallback computes parent & country totals accurately!
    wb.set_cell_input(
        "Out",
        20,
        0,
        "=GETPIVOTDATA(\"PctReg\", A1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        21,
        0,
        "=GETPIVOTDATA(\"PctReg\", A1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"B\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        22,
        0,
        "=GETPIVOTDATA(\"PctCountry\", A1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        23,
        0,
        "=GETPIVOTDATA(\"PctCountry\", A1, \"Country\", \"CA\", \"Reg\", \"N\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Out", 20, 0, 0.25); // 10 / 40
    assert_num(&wb, "Out", 21, 0, 0.75); // 30 / 40
    assert_num(&wb, "Out", 22, 0, 0.10); // 10 / 100
    assert_num(&wb, "Out", 23, 0, 1.00); // 50 / 50

    // Row/Col matrix with disabled grand totals & parent subtotals for PercentOfRow, PercentOfColumn, PercentOfTotal, Index, PercentOfParentRow, PercentOfParentColumn
    let make_df = |cap: &str, calc: PivotFieldCalculation| {
        let mut df = PivotDataField::new("Amt", ConsolidationFunction::Sum);
        df.caption = cap.to_string();
        df.calculation = calc;
        df
    };
    let mut f_co2 = PivotFieldSpec::new("Country", PivotFieldOrientation::RowField);
    f_co2.show_subtotals = false;
    let mut f_ca2 = PivotFieldSpec::new("Cat", PivotFieldOrientation::ColumnField);
    f_ca2.show_subtotals = false;
    let cmd2 = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 3).unwrap(),
        "Out",
        CellCoord::new(0, 6).unwrap(),
    )
    .with_fields(vec![
        f_co2,
        PivotFieldSpec::new("Reg", PivotFieldOrientation::RowField),
        f_ca2,
    ])
    .with_data_fields(vec![
        make_df("PRow", PivotFieldCalculation::PercentOfRow),
        make_df("PCol", PivotFieldCalculation::PercentOfColumn),
        make_df("PTot", PivotFieldCalculation::PercentOfTotal),
        make_df("Idx", PivotFieldCalculation::Index),
        make_df("PParR", PivotFieldCalculation::PercentOfParentRow),
        make_df("PParC", PivotFieldCalculation::PercentOfParentColumn),
    ]);
    hist.execute(Box::new(cmd2), &mut wb).unwrap();
    let pid2 = wb.pivot_tables()[1].id;
    hist.execute(
        Box::new(UpdatePivotTableCommand::patch(
            pid2,
            PivotTableUpdate {
                row_grand_totals: Some(false),
                col_grand_totals: Some(false),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();

    // US/E Row=40 (A=10, B=30), Col A=80 (10+20+50), Col B=70 (30+40), Grand=150
    // US/E/A parent row under US=40 (A: US/E=10 + US/W=20 = 30), parent col = Reg US/E = 40
    wb.set_cell_input(
        "Out",
        25,
        0,
        "=GETPIVOTDATA(\"PRow\", G1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        26,
        0,
        "=GETPIVOTDATA(\"PCol\", G1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        27,
        0,
        "=GETPIVOTDATA(\"PTot\", G1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        28,
        0,
        "=GETPIVOTDATA(\"Idx\", G1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        29,
        0,
        "=GETPIVOTDATA(\"PParR\", G1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        30,
        0,
        "=GETPIVOTDATA(\"PParC\", G1, \"Country\", \"US\", \"Reg\", \"E\", \"Cat\", \"A\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Out", 25, 0, 10.0 / 40.0);
    assert_num(&wb, "Out", 26, 0, 10.0 / 80.0);
    assert_num(&wb, "Out", 27, 0, 10.0 / 150.0);
    assert_num(&wb, "Out", 28, 0, (10.0 * 150.0) / (40.0 * 80.0));
    assert_num(&wb, "Out", 29, 0, 10.0 / 30.0);
    assert_num(&wb, "Out", 30, 0, 10.0 / 40.0);
}

#[test]
fn test_pivot_rejects_calculated_field_on_axes_and_slicer() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    for orient in [
        PivotFieldOrientation::RowField,
        PivotFieldOrientation::ColumnField,
        PivotFieldOrientation::PageField,
    ] {
        let bad = CreatePivotTableCommand::from_range(
            "Data",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(5, 4).unwrap(),
            "Out",
            CellCoord::new(0, 0).unwrap(),
        )
        .with_fields(vec![PivotFieldSpec::new("Net", orient)])
        .with_calculated_fields(vec![PivotCalculatedField {
            name: "Net".to_string(),
            formula: "=Sales - Cost".to_string(),
        }])
        .with_data_fields(vec![PivotDataField::new(
            "Sales",
            ConsolidationFunction::Sum,
        )]);
        let err = hist.execute(Box::new(bad), &mut wb).unwrap_err();
        assert!(matches!(err, GridError::InvalidPivotTable(_)));
    }

    // Valid pivot with a calculated field
    let ok = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![PivotFieldSpec::new(
        "Region",
        PivotFieldOrientation::RowField,
    )])
    .with_calculated_fields(vec![PivotCalculatedField {
        name: "Net".to_string(),
        formula: "=Sales - Cost".to_string(),
    }])
    .with_data_fields(vec![PivotDataField::new("Net", ConsolidationFunction::Sum)]);
    hist.execute(Box::new(ok), &mut wb).unwrap();
    let cid = wb.pivot_tables()[0].cache_id;

    // Creating slicer targeting calculated field must fail cleanly
    let bad_slicer = CreatePivotSlicerCommand::new(
        cid,
        "Net",
        "Out",
        AnchorKind::Absolute {
            x_emu: 0,
            y_emu: 0,
            width_emu: 1_000_000,
            height_emu: 1_000_000,
        },
    );
    let err = hist.execute(Box::new(bad_slicer), &mut wb).unwrap_err();
    assert!(matches!(err, GridError::InvalidPivotTable(_)));
}

#[test]
fn test_pivot_calculated_field_error_semantics_and_no_sheet_leak() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let rows = [
        ("Region", "Sales", "Zero"),
        ("East", "100", "0"),
        ("West", "200", "0"),
    ];
    for (r, (reg, sales, z)) in rows.iter().enumerate() {
        wb.set_cell_input("Data", r as u32, 0, reg).unwrap();
        wb.set_cell_input("Data", r as u32, 1, sales).unwrap();
        wb.set_cell_input("Data", r as u32, 2, z).unwrap();
    }
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();
    // Put a number in Out!A1 to ensure A1 ref in calc field does NOT read cells!
    wb.set_cell_input("Out", 0, 0, "999").unwrap();

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(2, 2).unwrap(),
        "Out",
        CellCoord::new(2, 0).unwrap(),
    )
    .with_fields(vec![PivotFieldSpec::new(
        "Region",
        PivotFieldOrientation::RowField,
    )])
    .with_calculated_fields(vec![
        PivotCalculatedField {
            name: "BadQuoted".to_string(),
            formula: "='NoSuchField' + Sales".to_string(),
        },
        PivotCalculatedField {
            name: "CellLeak".to_string(),
            formula: "=A1 + Sales".to_string(),
        },
        PivotCalculatedField {
            name: "DivZero".to_string(),
            formula: "=Sales / Zero".to_string(),
        },
        PivotCalculatedField {
            name: "ChainDiv".to_string(),
            formula: "=DivZero + 10".to_string(),
        },
        PivotCalculatedField {
            name: "CycleA".to_string(),
            formula: "=CycleB + 1".to_string(),
        },
        PivotCalculatedField {
            name: "CycleB".to_string(),
            formula: "=CycleA + 1".to_string(),
        },
    ])
    .with_data_fields(vec![
        PivotDataField::new("BadQuoted", ConsolidationFunction::Sum),
        PivotDataField::new("CellLeak", ConsolidationFunction::Sum),
        PivotDataField::new("DivZero", ConsolidationFunction::Sum),
        PivotDataField::new("ChainDiv", ConsolidationFunction::Sum),
        PivotDataField::new("CycleA", ConsolidationFunction::Sum),
    ]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    // Check materialized values on the East row (row 3 in Out)
    // Out row 2 = headers: Region | Values... (cols 1..=5)
    assert_eq!(
        wb.get_cell_value("Out", 3, 1).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Out", 3, 2).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Out", 3, 3).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 3, 4).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.get_cell_value("Out", 3, 5).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
}

#[test]
fn test_pivot_merge_overlap_rejected_and_getpivotdata_page_alias_multiselect() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    let mut page_reg = PivotFieldSpec::new("Region", PivotFieldOrientation::PageField);
    page_reg.custom_name = Some("RegFilter".to_string());
    let mut sel = HashSet::new();
    sel.insert("East".to_string());
    sel.insert("West".to_string());
    page_reg.selected_items = Some(sel);

    let mut df = PivotDataField::new("Sales", ConsolidationFunction::Sum);
    df.caption = "TotalSales".to_string();

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![
        page_reg,
        PivotFieldSpec::new("Category", PivotFieldOrientation::RowField),
    ])
    .with_data_fields(vec![df]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;

    // Finding 6: MergeRangeCommand overlapping PivotTable bounds must fail cleanly
    let merge_err = MergeRangeCommand::merge(
        "Out",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 1).unwrap(),
    );
    let err = hist.execute(Box::new(merge_err), &mut wb).unwrap_err();
    assert!(matches!(err, GridError::PivotOverlap { .. }));
    assert!(wb.sheet("Out").unwrap().merged_ranges().is_empty());

    // Finding 7: Multi-item Page filter must NOT match "(Multiple Items)"
    wb.set_cell_input(
        "Out",
        15,
        0,
        "=GETPIVOTDATA(\"TotalSales\", A3, \"RegFilter\", \"(Multiple Items)\", \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        16,
        0,
        "=GETPIVOTDATA(\"TotalSales\", A3, \"Region\", \"(Multiple Items)\", \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Out", 15, 0).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Out", 16, 0).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // Single-item selection matches both custom_name ("RegFilter") and original cache name ("Region")
    let mut single_page = PivotFieldSpec::new("Region", PivotFieldOrientation::PageField);
    single_page.custom_name = Some("RegFilter".to_string());
    let mut sel_east = HashSet::new();
    sel_east.insert("East".to_string());
    single_page.selected_items = Some(sel_east);
    hist.execute(
        Box::new(UpdatePivotTableCommand::patch(
            pid,
            PivotTableUpdate {
                fields: Some(vec![
                    single_page,
                    PivotFieldSpec::new("Category", PivotFieldOrientation::RowField),
                ]),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();

    wb.set_cell_input(
        "Out",
        17,
        0,
        "=GETPIVOTDATA(\"TotalSales\", A3, \"RegFilter\", \"East\", \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        18,
        0,
        "=GETPIVOTDATA(\"TotalSales\", A3, \"Region\", \"East\", \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.set_cell_input(
        "Out",
        19,
        0,
        "=GETPIVOTDATA(\"TotalSales\", A3, \"RegFilter\", \"West\", \"Category\", \"Widgets\")",
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Out", 17, 0, 200.0);
    assert_num(&wb, "Out", 18, 0, 200.0);
    assert_eq!(
        wb.get_cell_value("Out", 19, 0).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );
}

#[test]
fn test_pivot_and_slicer_excel16_ooxml_attributes_and_standard_roundtrip() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let date_patch = StylePatch::from_json(r#"{"num_format": "yyyy-mm-dd"}"#).unwrap();
    let headers = ["Region", "Qty", "Ratio", "OrdDate", "Bonus", "Mixed"];
    for (c, h) in headers.iter().enumerate() {
        wb.set_cell_input("Data", 0, c as u16, h).unwrap();
    }
    let rows = [
        ("East", "10", "1.25", "=DATE(2025,1,15)", "50", "100"),
        ("West", "20", "2.50", "=DATE(2025,2,20)", "", "N/A"),
        ("North", "30", "3.75", "=DATE(2025,3,10)", "75", "300"),
    ];
    let mut hist = CommandHistory::new();
    for (i, (reg, qty, ratio, dt, bon, mix)) in rows.iter().enumerate() {
        let r = i as u32 + 1;
        wb.set_cell_input("Data", r, 0, reg).unwrap();
        wb.set_cell_input("Data", r, 1, qty).unwrap();
        wb.set_cell_input("Data", r, 2, ratio).unwrap();
        wb.set_cell_input("Data", r, 3, dt).unwrap();
        if !bon.is_empty() {
            wb.set_cell_input("Data", r, 4, bon).unwrap();
        }
        wb.set_cell_input("Data", r, 5, mix).unwrap();
    }
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Data",
            CellCoord::new(1, 3).unwrap(),
            CellCoord::new(3, 3).unwrap(),
            date_patch,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Report")), &mut wb)
        .unwrap();

    let mut df_prev = PivotDataField::new("Qty", ConsolidationFunction::Sum);
    df_prev.caption = "DiffPrev".to_string();
    df_prev.calculation = PivotFieldCalculation::DifferenceFrom;
    df_prev.base_field = Some("Region".to_string());
    df_prev.base_item = Some("(previous)".to_string());
    df_prev.num_format = Some("$#,##0.00".to_string());

    let mut df_next = PivotDataField::new("Ratio", ConsolidationFunction::Sum);
    df_next.caption = "PctNext".to_string();
    df_next.calculation = PivotFieldCalculation::PercentDifferenceFrom;
    df_next.base_field = Some("Region".to_string());
    df_next.base_item = Some("(next)".to_string());
    df_next.num_format = Some("0.00%".to_string());

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 5).unwrap(),
        "Report",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![PivotFieldSpec::new(
        "Region",
        PivotFieldOrientation::RowField,
    )])
    .with_calculated_fields(vec![PivotCalculatedField {
        name: "ScaledQty".to_string(),
        formula: "=Qty * 2".to_string(),
    }])
    .with_data_fields(vec![
        df_prev,
        df_next,
        PivotDataField::new("ScaledQty", ConsolidationFunction::Sum),
    ]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let cid = wb.pivot_tables()[0].cache_id;

    let sc_cmd = CreatePivotSlicerCommand::new(
        cid,
        "Region",
        "Report",
        AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 5,
                col_off_emu: 0,
                row: 0,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 7,
                col_off_emu: 0,
                row: 8,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::Move,
        },
    )
    .with_name("Slicer_Region")
    .with_caption("RegionFilter")
    .with_cross_filter(SlicerCrossFilterType::HideButtonsWithNoData);
    hist.execute(Box::new(sc_cmd), &mut wb).unwrap();
    let sid = wb.pivot_slicers()[0].id;
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid, "West", false)),
        &mut wb,
    )
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let names = zip_entry_names(&bytes);
    assert!(names.contains(&"xl/drawings/drawing1.xml".to_string()));

    let wb_xml = read_zip_text(&bytes, "xl/workbook.xml");
    assert!(wb_xml.contains("{BBE1A952-AA13-448e-AADC-164F8A28A991}"));
    assert!(wb_xml.contains(">#N/A</definedName>"));
    assert!(!wb_xml.contains("hidden=\"1\">#N/A</definedName>"));

    let pt_xml = read_zip_text(&bytes, "xl/pivotTables/pivotTable1.xml");
    assert!(!pt_xml.contains("mc:Ignorable=\"xr\""));
    assert!(pt_xml.contains("baseItem=\"1048828\""));
    assert!(pt_xml.contains("baseItem=\"1048829\""));
    assert!(pt_xml.contains("numFmtId=\"10\"")); // 0.00%
    assert!(pt_xml.contains("numFmtId=\"165\"")); // custom $#,##0.00 (164 is yyyy-mm-dd)

    let pc_xml = read_zip_text(&bytes, "xl/pivotCache/pivotCacheDefinition1.xml");
    assert!(pc_xml.contains("pivotCacheId=\"1\""));
    assert!(pc_xml.contains("containsInteger=\"1\""));
    assert!(pc_xml.contains("minDate=\"2025-01-15T00:00:00\""));
    assert!(pc_xml.contains("containsSemiMixedTypes=\"0\" containsNonDate=\"0\" containsDate=\"1\" containsString=\"0\""));
    assert!(pc_xml.contains(
        "<cacheField name=\"ScaledQty\" numFmtId=\"0\" formula=\"Qty * 2\" databaseField=\"0\"/>"
    ));

    let sc_xml = read_zip_text(&bytes, "xl/slicerCaches/slicerCache1.xml");
    assert!(sc_xml.contains("x15:slicerCacheHideItemsWithNoData"));
    assert!(!sc_xml.contains("crossFilter="));
    assert!(sc_xml.contains("<i x=\"0\"/>") || sc_xml.contains("<i x=\"1\"/>"));
    assert!(sc_xml.contains("s=\"1\""));

    let drw_xml = read_zip_text(&bytes, "xl/drawings/drawing1.xml");
    assert!(drw_xml.contains("sle:slicer"));
    assert!(drw_xml.contains("name=\"Slicer_Region\""));

    let ws_xml = read_zip_text(&bytes, "xl/worksheets/sheet2.xml");
    assert!(ws_xml.contains("<drawing r:id="));

    // Strip all HMS extension blocks (`urn:hms-ecell:pivot`) to verify pure standard OOXML round-trip!
    let strip_hms_ext = |s: &str| -> String {
        let mut out = s.to_string();
        for (start_pat, end_pat) in [
            (
                "<x:ext uri=\"{9A7D6C5B-4E3F-4A2B-8C1D-0F1E2D3C4B5A}\"",
                "</x:ext>",
            ),
            (
                "<x:ext uri=\"{3C4D5E6F-7A8B-4C9D-8E0F-1A2B3C4D5E60}\"",
                "</x:ext>",
            ),
            (
                "<x:ext uri=\"{8B6C5D4E-3F2A-4109-9B8C-7D6E5F4A3B2C}\"",
                "</x:ext>",
            ),
            (
                "<ext uri=\"{9A7D6C5B-4E3F-4A2B-8C1D-0F1E2D3C4B5A}\"",
                "</ext>",
            ),
            (
                "<ext uri=\"{3C4D5E6F-7A8B-4C9D-8E0F-1A2B3C4D5E60}\"",
                "</ext>",
            ),
            (
                "<ext uri=\"{8B6C5D4E-3F2A-4109-9B8C-7D6E5F4A3B2C}\"",
                "</ext>",
            ),
        ] {
            while let Some(st) = out.find(start_pat) {
                if let Some(rel_end) = out[st..].find(end_pat) {
                    out.replace_range(st..st + rel_end + end_pat.len(), "");
                } else {
                    break;
                }
            }
        }
        out
    };
    let mut stripped_buf = Vec::new();
    {
        let mut ar = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut zw = ZipWriter::new(Cursor::new(&mut stripped_buf));
        for i in 0..ar.len() {
            let mut f = ar.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut content = Vec::new();
            f.read_to_end(&mut content).unwrap();
            let final_bytes = if name.ends_with(".xml") {
                strip_hms_ext(&String::from_utf8_lossy(&content)).into_bytes()
            } else {
                content
            };
            zw.start_file(&name, SimpleFileOptions::default()).unwrap();
            zw.write_all(&final_bytes).unwrap();
        }
        zw.finish().unwrap();
    }

    let wb2 = read_xlsx_bytes(&stripped_buf).unwrap();
    // Helper hidden=#N/A slicer definedName must NOT pollute wb.defined_names()
    assert!(wb2.defined_names().is_empty());
    assert_eq!(wb2.pivot_tables().len(), 1);
    let pt2 = &wb2.pivot_tables()[0];
    assert_eq!(pt2.data_fields[0].base_item.as_deref(), Some("(previous)"));
    assert_eq!(pt2.data_fields[0].num_format.as_deref(), Some("$#,##0.00"));
    assert_eq!(pt2.data_fields[1].base_item.as_deref(), Some("(next)"));
    assert_eq!(pt2.data_fields[1].num_format.as_deref(), Some("0.00%"));
    assert_eq!(pt2.calculated_fields.len(), 1);
    assert_eq!(pt2.calculated_fields[0].name, "ScaledQty");
    assert_eq!(pt2.calculated_fields[0].formula, "Qty * 2");
    assert_eq!(wb2.pivot_slicers().len(), 1);
    let sl2 = &wb2.pivot_slicers()[0];
    assert_eq!(
        sl2.cross_filter,
        SlicerCrossFilterType::HideButtonsWithNoData
    );
    assert_eq!(
        sl2.selected_items.as_ref().expect("selected_items"),
        &HashSet::from(["West".to_string()])
    );
    match &sl2.anchor {
        AnchorKind::TwoCell { from, to, edit_as } => {
            assert_eq!(from.col, 5);
            assert_eq!(to.col, 7);
            assert_eq!(*edit_as, AnchorPlacement::Move);
        }
        other => panic!("expected TwoCell anchor from drawing1.xml, got {other:?}"),
    }
}

#[test]
fn test_sparkline_crud_scaling_hidden_blanks_undo_and_sheet_ops() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Metrics").unwrap();
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Dash")), &mut wb)
        .unwrap();

    // Metrics: A1:D1 = [10, 20, -5, 30], A2:D2 = [5, "", 15, 10]
    let edits = [
        (0, 0, "10"),
        (0, 1, "20"),
        (0, 2, "-5"),
        (0, 3, "30"),
        (1, 0, "5"),
        (1, 2, "15"),
        (1, 3, "10"),
    ];
    for (r, c, v) in edits {
        wb.set_cell_input("Metrics", r, c, v).unwrap();
    }

    let items = build_sparkline_items(
        "Metrics",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(1, 3).unwrap(),
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(1, 0).unwrap(),
        None,
    )
    .unwrap();
    assert_eq!(items.len(), 2);

    let mut grp = SparklineGroup::new(items, SparklineType::Line);
    grp.min_axis_type = SparklineScale::Group;
    grp.max_axis_type = SparklineScale::Group;
    grp.display_blanks_as = ChartDisplayBlanksAs::Zero;
    grp.show_high = true;
    grp.show_low = true;
    grp.show_first = true;
    grp.show_last = true;
    grp.show_negative = true;
    grp.show_markers = true;
    grp.colors = SparklineColors {
        series_rgb: 0x112233,
        high_rgb: 0x00AA00,
        low_rgb: 0xAA0000,
        first_rgb: 0x0000FF,
        last_rgb: 0xFF00FF,
        negative_rgb: 0xCC3300,
        markers_rgb: 0x222222,
        axis_rgb: 0x000000,
    };

    hist.execute(
        Box::new(CreateSparklineGroupCommand::new("Dash", grp)),
        &mut wb,
    )
    .unwrap();
    let gid = wb.sheet("Dash").unwrap().sparkline_groups()[0].id;

    // Evaluate Dash viewport (A1:A2) -> Group scaling shares min=-5, max=30 across both rows
    let vis = evaluate_sparkline_viewport(&wb, "Dash", 0, 0, 5, 5).unwrap();
    assert_eq!(vis.len(), 2);
    let r0 = &vis[&(0, 0)];
    let r1 = &vis[&(1, 0)];
    assert_eq!(r0.spark_type, SparklineType::Line);
    assert_eq!(r0.display_blanks_as, ChartDisplayBlanksAs::Zero);
    assert!((r0.y_min - (-5.0)).abs() < 1e-9);
    assert!((r0.y_max - 30.0).abs() < 1e-9);
    assert!((r1.y_min - (-5.0)).abs() < 1e-9);
    assert!((r1.y_max - 30.0).abs() < 1e-9);
    assert!(r0.points[3].is_high);
    assert!(r0.points[2].is_low);
    assert!(r0.points[2].is_negative);
    assert!(r0.points[0].is_first);
    assert!(r0.points[3].is_last);
    assert_eq!(r0.colors.high_rgb, 0x00AA00);
    assert!(r1.points[1].value.is_none());

    // Switch to Individual + Custom max + Column type + hide col B in Metrics
    wb.sheet_mut("Metrics")
        .unwrap()
        .set_col_hidden(1, true)
        .unwrap();
    let vis_hid = evaluate_sparkline_viewport(&wb, "Dash", 0, 0, 5, 5).unwrap();
    assert_eq!(vis_hid[&(0, 0)].points.len(), 3); // col B excluded when display_hidden == false

    let upd = SparklineGroupUpdate {
        spark_type: Some(SparklineType::Column),
        min_axis_type: Some(SparklineScale::Individual),
        max_axis_type: Some(SparklineScale::Custom),
        manual_max: Some(Some(50.0)),
        display_hidden: Some(true),
        display_blanks_as: Some(ChartDisplayBlanksAs::Interpolated),
        ..Default::default()
    };
    hist.execute(
        Box::new(UpdateSparklineGroupCommand::new("Dash", gid, upd)),
        &mut wb,
    )
    .unwrap();
    let vis_upd = evaluate_sparkline_viewport(&wb, "Dash", 0, 0, 5, 5).unwrap();
    assert_eq!(vis_upd[&(0, 0)].spark_type, SparklineType::Column);
    assert_eq!(vis_upd[&(0, 0)].points.len(), 4); // hidden col B included now
    assert!((vis_upd[&(0, 0)].y_max - 50.0).abs() < 1e-9);

    // Rename Metrics -> SalesData rewrites sparkline data formulas with undo/redo!
    hist.execute(
        Box::new(SheetMutCommand::rename("Metrics", "SalesData")),
        &mut wb,
    )
    .unwrap();
    assert!(wb.sheet("Dash").unwrap().sparkline_groups()[0].items[0]
        .data_formula
        .starts_with("SalesData!"));
    assert_eq!(
        evaluate_sparkline_viewport(&wb, "Dash", 0, 0, 5, 5).unwrap()[&(0, 0)]
            .points
            .len(),
        4
    );

    // Delete Dash sheet -> undo restores sparklines cleanly!
    hist.execute(Box::new(SheetMutCommand::delete("Dash")), &mut wb)
        .unwrap();
    assert!(wb.sheet("Dash").is_err());
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Dash").unwrap().sparkline_groups().len(), 1);

    // Delete sparkline via range & undo/redo
    hist.execute(
        Box::new(DeleteSparklineGroupCommand::in_range(
            "Dash",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(0, 0).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.sheet("Dash").unwrap().sparkline_groups()[0].items.len(),
        1
    );
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Dash").unwrap().sparkline_groups()[0].items.len(),
        2
    );

    // Stacked (Win/Loss) check
    let mut wl_grp = SparklineGroup::new(
        vec![SparklineItem {
            location: CellCoord::new(3, 0).unwrap(),
            data_formula: "SalesData!A1:D1".to_string(),
        }],
        SparklineType::Stacked,
    );
    wl_grp.display_hidden = true;
    hist.execute(
        Box::new(CreateSparklineGroupCommand::new("Dash", wl_grp)),
        &mut wb,
    )
    .unwrap();
    let vis_wl = evaluate_sparkline_viewport(&wb, "Dash", 0, 0, 5, 5).unwrap();
    assert_eq!(vis_wl[&(3, 0)].spark_type, SparklineType::Stacked);
    assert!((vis_wl[&(3, 0)].y_min - (-1.0)).abs() < 1e-9);
    assert!((vis_wl[&(3, 0)].y_max - 1.0).abs() < 1e-9);
}

#[test]
fn test_sparkline_ooxml_unified_extlst_coexistence() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let rows = [
        ["Cat", "Q1", "Q2", "Q3", "Q4"],
        ["A", "10", "25", "-5", "40"],
        ["B", "20", "15", "30", "10"],
    ];
    for (r, row) in rows.iter().enumerate() {
        for (c, val) in row.iter().enumerate() {
            wb.set_cell_input("Sheet1", r as u32, c as u16, val)
                .unwrap();
        }
    }

    // 1. Add CF DataBar requiring x14:conditionalFormattings
    let cf_rule = ConditionalFormatRule {
        id: 0,
        sqref: vec![(CellCoord::new(1, 1).unwrap(), CellCoord::new(2, 4).unwrap())],
        priority: 1,
        stop_if_true: false,
        kind: CfRuleKind::DataBar {
            min_cfvo: Cfvo::min(),
            max_cfvo: Cfvo::max(),
            color_rgb: 0x638EC6,
            negative_color_rgb: Some(0xFF0000),
            gradient: false,
            show_value: true,
            border_color_rgb: Some(0x336699),
        },
    };
    hist.execute(Box::new(AddCfRuleCommand::new("Sheet1", cf_rule)), &mut wb)
        .unwrap();

    // 2. Add PivotTable + Slicer on the SAME worksheet requiring x14:slicerList
    let pt_cmd = CreatePivotTableCommand::from_range(
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(2, 4).unwrap(),
        "Sheet1",
        CellCoord::new(6, 0).unwrap(),
    )
    .with_fields(vec![PivotFieldSpec::new(
        "Cat",
        PivotFieldOrientation::RowField,
    )])
    .with_data_fields(vec![PivotDataField::new("Q1", ConsolidationFunction::Sum)]);
    hist.execute(Box::new(pt_cmd), &mut wb).unwrap();
    let cid = wb.pivot_tables()[0].cache_id;
    let sc_cmd = CreatePivotSlicerCommand::new(
        cid,
        "Cat",
        "Sheet1",
        AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 6,
                col_off_emu: 0,
                row: 0,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 8,
                col_off_emu: 0,
                row: 6,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::Move,
        },
    );
    hist.execute(Box::new(sc_cmd), &mut wb).unwrap();

    // 3. Add SparklineGroup requiring x14:sparklineGroups on the SAME worksheet!
    let sp_items = build_sparkline_items(
        "Sheet1",
        CellCoord::new(1, 1).unwrap(),
        CellCoord::new(2, 4).unwrap(),
        CellCoord::new(1, 5).unwrap(),
        CellCoord::new(2, 5).unwrap(),
        None,
    )
    .unwrap();
    let mut sp_grp = SparklineGroup::new(sp_items, SparklineType::Column);
    sp_grp.min_axis_type = SparklineScale::Custom;
    sp_grp.manual_min = Some(-10.0);
    sp_grp.max_axis_type = SparklineScale::Group;
    sp_grp.show_high = true;
    sp_grp.show_negative = true;
    sp_grp.display_hidden = true;
    sp_grp.line_weight_pt = 1.25;
    sp_grp.colors.series_rgb = 0x2F5597;
    sp_grp.colors.high_rgb = 0x00B050;
    hist.execute(
        Box::new(CreateSparklineGroupCommand::new("Sheet1", sp_grp)),
        &mut wb,
    )
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let ws_xml = read_zip_text(&bytes, "xl/worksheets/sheet1.xml");

    // Strictly ONE top-level <extLst> inside <worksheet> (plus 1 inside <cfRule> for dataBar)
    // Verify <x14:conditionalFormattings>, <x14:sparklineGroups>, and <x14:slicerList> sit together inside ONE <extLst>!
    assert!(ws_xml.contains("<x14:conditionalFormattings>"));
    assert!(ws_xml.contains("<x14:sparklineGroups"));
    assert!(ws_xml.contains("<x14:slicerList>"));
    let tail_ext_start = ws_xml
        .rfind("<drawing")
        .or_else(|| ws_xml.rfind("</conditionalFormatting>"))
        .unwrap_or(0);
    let after_pm = &ws_xml[tail_ext_start..];
    assert_eq!(after_pm.matches("<extLst>").count(), 1);
    assert_eq!(after_pm.matches("</extLst>").count(), 1);
    assert!(after_pm.contains("<x14:conditionalFormattings>"));
    assert!(after_pm.contains("<x14:sparklineGroups"));
    assert!(after_pm.contains("<x14:slicerList>"));

    // Round-trip read & re-verify all 3 features survived intact!
    let wb2 = read_xlsx_bytes(&bytes).unwrap();
    let ws2 = wb2.sheet("Sheet1").unwrap();
    assert_eq!(ws2.cf_rules().len(), 1);
    assert_eq!(wb2.pivot_slicers().len(), 1);
    assert_eq!(ws2.sparkline_groups().len(), 1);
    let sp2 = &ws2.sparkline_groups()[0];
    assert_eq!(sp2.spark_type, SparklineType::Column);
    assert_eq!(sp2.min_axis_type, SparklineScale::Custom);
    assert_eq!(sp2.manual_min, Some(-10.0));
    assert_eq!(sp2.max_axis_type, SparklineScale::Group);
    assert!(sp2.show_high && sp2.show_negative && sp2.display_hidden);
    assert_eq!(sp2.colors.series_rgb, 0x2F5597);
    assert_eq!(sp2.colors.high_rgb, 0x00B050);
    assert_eq!(sp2.items.len(), 2);
}

#[test]
fn test_pivot_grouped_ooxml_items_and_pure_roundtrip() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let date_patch = StylePatch::from_json(r#"{"num_format": "yyyy-mm-dd"}"#).unwrap();
    for (c, h) in ["OrdDate", "Score", "Amt"].iter().enumerate() {
        wb.set_cell_input("Data", 0, c as u16, h).unwrap();
    }
    let rows = [
        ("=DATE(2024,1,15)", "10", "100"),
        ("=DATE(2024,5,20)", "35", "200"),
        ("=DATE(2025,2,10)", "60", "300"),
        ("=DATE(2025,8,25)", "85", "400"),
    ];
    let mut hist = CommandHistory::new();
    for (i, (dt, sc, amt)) in rows.iter().enumerate() {
        let r = i as u32 + 1;
        wb.set_cell_input("Data", r, 0, dt).unwrap();
        wb.set_cell_input("Data", r, 1, sc).unwrap();
        wb.set_cell_input("Data", r, 2, amt).unwrap();
    }
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Data",
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(4, 0).unwrap(),
            date_patch,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Pivot")), &mut wb)
        .unwrap();

    let mut f_date = PivotFieldSpec::new("OrdDate", PivotFieldOrientation::RowField);
    f_date.grouping = Some(PivotGroupingSpec::Date {
        levels: vec![
            PivotDateGroupingKind::Year,
            PivotDateGroupingKind::Quarter,
            PivotDateGroupingKind::Month,
        ],
        start_serial: None,
        end_serial: None,
    });
    let mut f_score = PivotFieldSpec::new("Score", PivotFieldOrientation::ColumnField);
    f_score.grouping = Some(PivotGroupingSpec::Numeric {
        start: Some(0.0),
        end: Some(100.0),
        by: 25.0,
    });
    f_score.hidden_items.insert("<0".to_string());

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 2).unwrap(),
        "Pivot",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![f_date, f_score])
    .with_data_fields(vec![PivotDataField::new("Amt", ConsolidationFunction::Sum)]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let pc_xml = read_zip_text(&bytes, "xl/pivotCache/pivotCacheDefinition1.xml");
    assert!(pc_xml.contains("<fieldGroup par="));
    assert!(pc_xml.contains("databaseField=\"0\""));
    assert!(pc_xml.contains("groupBy=\"years\""));
    assert!(pc_xml.contains("groupBy=\"quarters\""));
    assert!(pc_xml.contains("groupBy=\"months\""));
    assert!(pc_xml.contains("startNum=\"0\" endNum=\"100\" groupInterval=\"25\""));
    assert!(pc_xml.contains("<groupItems"));
    assert!(pc_xml.contains("<s v=\"0-24\"/>"));
    assert!(pc_xml.contains("<s v=\"2024\"/>"));
    assert!(pc_xml.contains("<s v=\"Qtr1\"/>"));

    let pt_xml = read_zip_text(&bytes, "xl/pivotTables/pivotTable1.xml");
    assert!(pt_xml.contains("firstDataCol=\"3\""));
    assert!(pt_xml.contains("<rowFields count=\"3\">"));
    assert!(pt_xml.contains("<colFields count=\"1\">"));
    assert!(pt_xml.contains("<rowItems "));
    assert!(!pt_xml.contains("<rowItems count=\"0\""));
    assert!(pt_xml.contains("<colItems "));
    assert!(!pt_xml.contains("<colItems count=\"0\""));
    assert!(pt_xml.contains("<item t=\"default\"/>"));
    assert!(pt_xml.contains("t=\"default\""));
    assert!(pt_xml.contains("h=\"1\""));

    // Strip hms:* extensions to verify pure OOXML round-trip reconstruction
    let strip_hms_ext = |s: &str| -> String {
        let mut out = s.to_string();
        for (start_pat, end_pat) in [
            (
                "<ext uri=\"{9A7D6C5B-4E3F-4A2B-8C1D-0F1E2D3C4B5A}\"",
                "</ext>",
            ),
            (
                "<ext uri=\"{3C4D5E6F-7A8B-4C9D-8E0F-1A2B3C4D5E60}\"",
                "</ext>",
            ),
        ] {
            while let Some(st) = out.find(start_pat) {
                if let Some(rel_end) = out[st..].find(end_pat) {
                    out.replace_range(st..st + rel_end + end_pat.len(), "");
                } else {
                    break;
                }
            }
        }
        out
    };
    let mut stripped_buf = Vec::new();
    {
        let mut ar = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut zw = ZipWriter::new(Cursor::new(&mut stripped_buf));
        for i in 0..ar.len() {
            let mut f = ar.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut content = Vec::new();
            f.read_to_end(&mut content).unwrap();
            let final_bytes = if name.ends_with(".xml") {
                strip_hms_ext(&String::from_utf8_lossy(&content)).into_bytes()
            } else {
                content
            };
            zw.start_file(&name, SimpleFileOptions::default()).unwrap();
            zw.write_all(&final_bytes).unwrap();
        }
        zw.finish().unwrap();
    }

    let wb2 = read_xlsx_bytes(&stripped_buf).unwrap();
    let cache2 = &wb2.pivot_caches()[0];
    assert_eq!(cache2.fields.len(), 3);
    assert!(matches!(
        &cache2.fields[0].grouping,
        Some(PivotGroupingSpec::Date { levels, .. })
            if levels == &[
                PivotDateGroupingKind::Year,
                PivotDateGroupingKind::Quarter,
                PivotDateGroupingKind::Month,
            ]
    ));
    assert!(matches!(
        &cache2.fields[1].grouping,
        Some(PivotGroupingSpec::Numeric { start: Some(0.0), end: Some(100.0), by })
            if (*by - 25.0).abs() < 1e-9
    ));
    let pt2 = &wb2.pivot_tables()[0];
    let row_f = pt2
        .fields
        .iter()
        .find(|f| f.name == "OrdDate" && f.orientation == PivotFieldOrientation::RowField)
        .unwrap();
    assert!(matches!(
        &row_f.grouping,
        Some(PivotGroupingSpec::Date { levels, .. }) if levels.len() == 3
    ));
    let col_f = pt2
        .fields
        .iter()
        .find(|f| f.name == "Score" && f.orientation == PivotFieldOrientation::ColumnField)
        .unwrap();
    assert!(col_f.hidden_items.contains("<0"));
}

#[test]
fn test_pivot_zero_record_filtered_ooxml_row_col_items() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Out")), &mut wb)
        .unwrap();

    let mut page_spec = PivotFieldSpec::new("Region", PivotFieldOrientation::PageField);
    page_spec.selected_items = Some(HashSet::from(["NoSuchRegion".to_string()]));

    let mut f_note = PivotFieldSpec::new("Note", PivotFieldOrientation::RowField);
    f_note.hidden_items.insert("R1".to_string());

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Out",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![
        page_spec,
        f_note,
        PivotFieldSpec::new("Category", PivotFieldOrientation::ColumnField),
    ])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    let pt = &wb.pivot_tables()[0];
    let (loc_tl, loc_br) = pt.location_bounds.unwrap();
    // As in Excel only the totals are left, without a number.
    assert_eq!(loc_br.row, loc_tl.row + pt.first_data_row);

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let pt_xml = read_zip_text(&bytes, "xl/pivotTables/pivotTable1.xml");
    assert!(pt_xml.contains("<rowItems count=\"1\"><i t=\"grand\"><x/></i></rowItems>"));
    assert!(pt_xml.contains("<colItems count=\"1\"><i t=\"grand\"><x/></i></colItems>"));
}

#[test]
fn test_sheet_delete_cross_sheet_slicer_refreshes_surviving_pivot_and_undo_redo() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Pivot1")), &mut wb)
        .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Pivot2")), &mut wb)
        .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Slicers")), &mut wb)
        .unwrap();

    // Pivot1 on Pivot1 sheet (filtered explicitly via target_pivot_ids)
    let cmd1 = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Pivot1",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![PivotFieldSpec::new(
        "Region",
        PivotFieldOrientation::RowField,
    )])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(cmd1), &mut wb).unwrap();
    let pid1 = wb.pivot_tables()[0].id;
    let cid = wb.pivot_tables()[0].cache_id;

    // Pivot2 on Pivot2 sheet sharing cache_id (filtered via empty target_pivot_ids slicer)
    let cmd2 = CreatePivotTableCommand::from_cache(cid, "Pivot2", CellCoord::new(0, 0).unwrap())
        .with_fields(vec![PivotFieldSpec::new(
            "Category",
            PivotFieldOrientation::RowField,
        )])
        .with_data_fields(vec![PivotDataField::new(
            "Sales",
            ConsolidationFunction::Sum,
        )]);
    hist.execute(Box::new(cmd2), &mut wb).unwrap();

    // GETPIVOTDATA formula on Pivot1!A10 referencing Pivot1!A1
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Pivot1",
            CellCoord::new(9, 0).unwrap(),
            "=GETPIVOTDATA(\"Sum of Sales\", A1)",
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_num(&wb, "Pivot1", 9, 0, 1100.0);

    let default_anchor = AnchorKind::Absolute {
        x_emu: 100_000,
        y_emu: 100_000,
        width_emu: 1_500_000,
        height_emu: 1_800_000,
    };

    // Slicers on Slicers sheet targeting surviving Pivot1 (explicit) and Pivot2 (shared cache)
    let sl1_cmd = CreatePivotSlicerCommand::new(cid, "Region", "Slicers", default_anchor.clone())
        .with_target_pivots(vec![pid1]);
    hist.execute(Box::new(sl1_cmd), &mut wb).unwrap();
    let sid1 = wb.pivot_slicers()[0].id;

    let sl2_cmd = CreatePivotSlicerCommand::new(cid, "Category", "Slicers", default_anchor);
    hist.execute(Box::new(sl2_cmd), &mut wb).unwrap();
    let sid2 = wb.pivot_slicers()[1].id;

    // Filter SL1="East" -> Pivot1 = 500; Filter SL2="Widgets" -> Pivot1 = 200, Pivot2 = 300
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid1, "East", false)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid2, "Widgets", false)),
        &mut wb,
    )
    .unwrap();
    assert_num(&wb, "Pivot1", 9, 0, 200.0);
    // Pivot2 has Widgets only (100 + 100 + 200 = 400? Wait: East Widgets=100+100, West Widgets=200 => 400, Gadgets filtered out)
    // Pivot2 rows: Header(0), Widgets(1), Grand Total(2) -> (2,1) == 400
    assert_num(&wb, "Pivot2", 2, 1, 400.0);

    // Delete Slicers sheet -> both surviving PivotTables must unfilter immediately!
    hist.execute(Box::new(SheetMutCommand::delete("Slicers")), &mut wb)
        .unwrap();
    assert!(wb.sheet("Slicers").is_err());
    assert!(wb.pivot_slicers().is_empty());
    assert_num(&wb, "Pivot1", 9, 0, 1100.0);
    // Pivot2 now has Gadgets(0->row1), Widgets(row2), Grand Total(row3) == 1100
    assert_num(&wb, "Pivot2", 3, 1, 1100.0);

    // Undo -> restores Slicers sheet + slicers AND re-filters Pivot1 & Pivot2 + GETPIVOTDATA!
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.sheet("Slicers").is_ok());
    assert_eq!(wb.pivot_slicers().len(), 2);
    assert_num(&wb, "Pivot1", 9, 0, 200.0);
    assert_num(&wb, "Pivot2", 2, 1, 400.0);

    // Redo -> deletes Slicers sheet again AND unfilters Pivot1 & Pivot2 + GETPIVOTDATA!
    assert!(hist.redo(&mut wb).unwrap());
    assert!(wb.sheet("Slicers").is_err());
    assert!(wb.pivot_slicers().is_empty());
    assert_num(&wb, "Pivot1", 9, 0, 1100.0);
    assert_num(&wb, "Pivot2", 3, 1, 1100.0);
}

#[test]
fn test_ooxml_shared_slicer_cache_name_deduplicated_and_conflicting_disambiguated() {
    let mut wb = Workbook::new();
    seed_sales_sheet(&mut wb);
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Dash1")), &mut wb)
        .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("Dash2")), &mut wb)
        .unwrap();

    let cmd1 = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 4).unwrap(),
        "Dash1",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_fields(vec![PivotFieldSpec::new(
        "Region",
        PivotFieldOrientation::RowField,
    )])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(cmd1), &mut wb).unwrap();
    let pid1 = wb.pivot_tables()[0].id;
    let cid = wb.pivot_tables()[0].cache_id;

    let cmd2 = CreatePivotTableCommand::from_cache(cid, "Dash2", CellCoord::new(0, 0).unwrap())
        .with_fields(vec![PivotFieldSpec::new(
            "Region",
            PivotFieldOrientation::RowField,
        )])
        .with_data_fields(vec![PivotDataField::new(
            "Sales",
            ConsolidationFunction::Sum,
        )]);
    hist.execute(Box::new(cmd2), &mut wb).unwrap();
    let pid2 = wb.pivot_tables()[1].id;

    let default_anchor = AnchorKind::Absolute {
        x_emu: 100_000,
        y_emu: 100_000,
        width_emu: 1_500_000,
        height_emu: 1_800_000,
    };

    hist.execute(
        Box::new(
            CreatePivotSlicerCommand::new(cid, "Region", "Dash1", default_anchor.clone())
                .with_target_pivots(vec![pid1]),
        ),
        &mut wb,
    )
    .unwrap();
    let sid1 = wb.pivot_slicers()[0].id;
    hist.execute(
        Box::new(
            CreatePivotSlicerCommand::new(cid, "Region", "Dash2", default_anchor)
                .with_target_pivots(vec![pid2]),
        ),
        &mut wb,
    )
    .unwrap();
    let sid2 = wb.pivot_slicers()[1].id;
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid1, "East", false)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid2, "East", false)),
        &mut wb,
    )
    .unwrap();

    let orig_bytes = write_xlsx_bytes(&wb).unwrap();
    let orig_c1 = wb.pivot_slicers()[0].cache_name.clone();
    let orig_c2 = wb.pivot_slicers()[1].cache_name.clone();
    assert_ne!(orig_c1, orig_c2);

    // Rewrite ZIP so both slicers share one imported cache_name ("Slicer_SharedReg") and strip hms:* extensions
    let mut shared_in_buf = Vec::new();
    {
        let mut ar = ZipArchive::new(Cursor::new(&orig_bytes)).unwrap();
        let mut zw = ZipWriter::new(Cursor::new(&mut shared_in_buf));
        let mut sc1_xml = read_zip_text(&orig_bytes, "xl/slicerCaches/slicerCache1.xml");
        sc1_xml = sc1_xml.replace(&orig_c1, "Slicer_SharedReg");
        let pt2_name = &wb.pivot_tables()[1].name;
        if !sc1_xml.contains(pt2_name) {
            sc1_xml = sc1_xml.replace(
                "</pivotTables>",
                &format!("<pivotTable tabId=\"3\" name=\"{pt2_name}\"/></pivotTables>"),
            );
        }
        // Strip hms:* ext elements
        let strip_hms = |mut s: String| -> String {
            for pat in [
                "<x:ext uri=\"{9A7D6C5B-4E3F-4A2B-8C1D-0F1E2D3C4B5A}\"",
                "<ext uri=\"{9A7D6C5B-4E3F-4A2B-8C1D-0F1E2D3C4B5A}\"",
            ] {
                while let Some(st) = s.find(pat) {
                    let close = if pat.starts_with("<x:ext") {
                        "</x:ext>"
                    } else {
                        "</ext>"
                    };
                    if let Some(rel_e) = s[st..].find(close) {
                        s.replace_range(st..st + rel_e + close.len(), "");
                    } else {
                        break;
                    }
                }
            }
            s
        };
        sc1_xml = strip_hms(sc1_xml);

        for i in 0..ar.len() {
            let mut f = ar.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut content = Vec::new();
            f.read_to_end(&mut content).unwrap();
            if name == "xl/slicerCaches/slicerCache2.xml" {
                continue;
            }
            let out_bytes = if name == "xl/slicerCaches/slicerCache1.xml" {
                sc1_xml.as_bytes().to_vec()
            } else if name == "xl/slicers/slicer1.xml" {
                let s = strip_hms(
                    String::from_utf8_lossy(&content).replace(&orig_c1, "Slicer_SharedReg"),
                );
                s.into_bytes()
            } else if name == "xl/slicers/slicer2.xml" {
                let s = strip_hms(
                    String::from_utf8_lossy(&content).replace(&orig_c2, "Slicer_SharedReg"),
                );
                s.into_bytes()
            } else if name == "xl/workbook.xml" {
                let mut s = String::from_utf8_lossy(&content).to_string();
                s = s.replace(&orig_c1, "Slicer_SharedReg");
                s = s.replace(
                    &format!("<definedName name=\"{orig_c2}\">#N/A</definedName>"),
                    "",
                );
                // Remove second x14:slicerCache element pointing to rId of slicerCache2
                let wb_rels = read_zip_text(&orig_bytes, "xl/_rels/workbook.xml.rels");
                if let Some(pos) = wb_rels.find("Target=\"slicerCaches/slicerCache2.xml\"") {
                    let prefix = &wb_rels[..pos];
                    if let Some(id_pos) = prefix.rfind("Id=\"") {
                        let id_rest = &prefix[id_pos + 4..];
                        if let Some(q_end) = id_rest.find('"') {
                            let rid2 = &id_rest[..q_end];
                            s = s.replace(&format!("<x14:slicerCache r:id=\"{rid2}\"/>"), "");
                        }
                    }
                }
                s.into_bytes()
            } else {
                content
            };
            zw.start_file(&name, SimpleFileOptions::default()).unwrap();
            zw.write_all(&out_bytes).unwrap();
        }
        zw.finish().unwrap();
    }

    // 1. Compatible shared cache_name: must emit ONLY ONE slicerCache1.xml + ONE x14:slicerCache + ONE definedName!
    let mut imported = read_xlsx_bytes(&shared_in_buf).unwrap();
    assert_eq!(imported.pivot_slicers().len(), 2);
    assert_eq!(imported.pivot_slicers()[0].cache_name, "Slicer_SharedReg");
    assert_eq!(imported.pivot_slicers()[1].cache_name, "Slicer_SharedReg");

    let dedup_bytes = write_xlsx_bytes(&imported).unwrap();
    let dedup_names = zip_entry_names(&dedup_bytes);
    let sc_parts: Vec<&String> = dedup_names
        .iter()
        .filter(|n| n.starts_with("xl/slicerCaches/slicerCache"))
        .collect();
    assert_eq!(sc_parts, vec!["xl/slicerCaches/slicerCache1.xml"]);

    let dedup_wb_xml = read_zip_text(&dedup_bytes, "xl/workbook.xml");
    assert_eq!(dedup_wb_xml.matches("<x14:slicerCache ").count(), 1);
    assert_eq!(dedup_wb_xml.matches("name=\"Slicer_SharedReg\"").count(), 1);

    let dedup_rels = read_zip_text(&dedup_bytes, "xl/_rels/workbook.xml.rels");
    assert_eq!(dedup_rels.matches("/slicerCache\"").count(), 1);

    let dedup_ct = read_zip_text(&dedup_bytes, "[Content_Types].xml");
    assert_eq!(dedup_ct.matches("slicerCache+xml").count(), 1);

    let dedup_sc_xml = read_zip_text(&dedup_bytes, "xl/slicerCaches/slicerCache1.xml");
    assert!(dedup_sc_xml.contains(&format!("name=\"{}\"", wb.pivot_tables()[0].name)));
    assert!(dedup_sc_xml.contains(&format!(
        "name=\"{pt2_name}\"",
        pt2_name = wb.pivot_tables()[1].name
    )));

    let rt_dedup = read_xlsx_bytes(&dedup_bytes).unwrap();
    assert_eq!(rt_dedup.pivot_slicers().len(), 2);
    assert_eq!(rt_dedup.pivot_slicers()[0].cache_name, "Slicer_SharedReg");
    assert_eq!(rt_dedup.pivot_slicers()[1].cache_name, "Slicer_SharedReg");

    // 2. Conflicting selections on same cache_name: must disambiguate to 2 unique cache names!
    let mut imp_hist = CommandHistory::new();
    let imp_sid2 = imported.pivot_slicers()[1].id;
    imp_hist
        .execute(
            Box::new(ToggleSlicerSelectionCommand::toggle(
                imp_sid2, "West", false,
            )),
            &mut imported,
        )
        .unwrap();

    let conflict_bytes = write_xlsx_bytes(&imported).unwrap();
    let conflict_names = zip_entry_names(&conflict_bytes);
    let conflict_sc_parts: Vec<&String> = conflict_names
        .iter()
        .filter(|n| n.starts_with("xl/slicerCaches/slicerCache"))
        .collect();
    assert_eq!(conflict_sc_parts.len(), 2);

    let sc1_text = read_zip_text(&conflict_bytes, "xl/slicerCaches/slicerCache1.xml");
    let sc2_text = read_zip_text(&conflict_bytes, "xl/slicerCaches/slicerCache2.xml");
    assert!(sc1_text.contains("name=\"Slicer_SharedReg\""));
    assert!(!sc2_text.contains("name=\"Slicer_SharedReg\""));
    assert!(sc2_text.contains("name=\"Slicer_SharedReg_2\""));

    let conflict_wb_xml = read_zip_text(&conflict_bytes, "xl/workbook.xml");
    assert_eq!(conflict_wb_xml.matches("<x14:slicerCache ").count(), 2);
    assert_eq!(
        conflict_wb_xml.matches("name=\"Slicer_SharedReg\"").count(),
        1
    );
    assert_eq!(
        conflict_wb_xml
            .matches("name=\"Slicer_SharedReg_2\"")
            .count(),
        1
    );

    let rt_conflict = read_xlsx_bytes(&conflict_bytes).unwrap();
    assert_eq!(rt_conflict.pivot_slicers().len(), 2);
    let s1_rt = rt_conflict
        .pivot_slicers()
        .iter()
        .find(|s| s.sheet == "Dash1")
        .unwrap();
    let s2_rt = rt_conflict
        .pivot_slicers()
        .iter()
        .find(|s| s.sheet == "Dash2")
        .unwrap();
    assert!(s1_rt.allows_item("East") && !s1_rt.allows_item("West"));
    assert!(s2_rt.allows_item("West") && !s2_rt.allows_item("East"));
}

#[test]
fn test_phase11c_pivot_timeline_granularity_range_crossfilter_undo_and_ooxml_roundtrip() {
    let mut wb = Workbook::new();
    let date_patch = StylePatch::from_json(r#"{"num_format":"yyyy-mm-dd"}"#).unwrap();
    let rows: &[(f64, &str, f64)] = &[
        (45337.0, "North", 100.0),
        (45422.0, "South", 250.0),
        (45524.0, "West", 400.0),
        (45669.0, "North", 150.0),
    ];
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_value(
            CellCoord::new(0, 0).unwrap(),
            CellValue::Text("OrderDate".to_string()),
        );
        ws.set_value(
            CellCoord::new(0, 1).unwrap(),
            CellValue::Text("Region".to_string()),
        );
        ws.set_value(
            CellCoord::new(0, 2).unwrap(),
            CellValue::Text("Sales".to_string()),
        );
        for (idx, &(serial, region, sales)) in rows.iter().enumerate() {
            let r = (idx + 1) as u32;
            ws.set_value(CellCoord::new(r, 0).unwrap(), CellValue::Number(serial));
            ws.set_value(
                CellCoord::new(r, 1).unwrap(),
                CellValue::Text(region.to_string()),
            );
            ws.set_value(CellCoord::new(r, 2).unwrap(), CellValue::Number(sales));
        }
    }

    let mut history = CommandHistory::new();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(1, 0).unwrap(),
                CellCoord::new(4, 0).unwrap(),
                date_patch,
            )),
            &mut wb,
        )
        .unwrap();

    history
        .execute(
            Box::new(
                CreatePivotTableCommand::from_range(
                    "Sheet1",
                    CellCoord::new(0, 0).unwrap(),
                    CellCoord::new(4, 2).unwrap(),
                    "Sheet1",
                    CellCoord::new(0, 5).unwrap(),
                )
                .with_name("SalesByRegion")
                .with_fields(vec![PivotFieldSpec::new(
                    "Region",
                    PivotFieldOrientation::RowField,
                )])
                .with_data_fields(vec![PivotDataField::new(
                    "Sales",
                    ConsolidationFunction::Sum,
                )]),
            ),
            &mut wb,
        )
        .unwrap();

    let pt = wb.pivot_tables().first().cloned().unwrap();
    let cache_id = pt.cache_id;

    // Sibling Slicer on Region so we can verify Timeline cross-filtering updates has_data.
    history
        .execute(
            Box::new(
                CreatePivotSlicerCommand::new(
                    cache_id,
                    "Region",
                    "Sheet1",
                    AnchorKind::OneCell {
                        from: AnchorPoint {
                            col: 8,
                            col_off_emu: 0,
                            row: 0,
                            row_off_emu: 0,
                        },
                        width_emu: 1_500_000,
                        height_emu: 1_500_000,
                    },
                )
                .with_name("RegionSlicer"),
            ),
            &mut wb,
        )
        .unwrap();
    let slicer_id = wb.pivot_slicers()[0].id;

    history
        .execute(
            Box::new(
                CreatePivotTimelineCommand::new(
                    cache_id,
                    "OrderDate",
                    "Sheet1",
                    AnchorKind::OneCell {
                        from: AnchorPoint {
                            col: 5,
                            col_off_emu: 0,
                            row: 10,
                            row_off_emu: 0,
                        },
                        width_emu: 2_500_000,
                        height_emu: 1_200_000,
                    },
                )
                .with_name("OrderTimeline")
                .with_caption("Order Date Filter")
                .with_granularity(TimelineGranularity::Quarters),
            ),
            &mut wb,
        )
        .unwrap();
    let tl_id = wb.pivot_timelines()[0].id;

    // 1. Quarter granularity snapshot checks
    let snap_q = timeline_snapshot(&wb, tl_id).unwrap();
    assert_eq!(snap_q.granularity, TimelineGranularity::Quarters);
    assert!(snap_q
        .buckets
        .iter()
        .any(|b| b.label == "2024 Q1" && b.has_data));
    assert!(snap_q
        .buckets
        .iter()
        .any(|b| b.label == "2024 Q2" && b.has_data));
    assert!(snap_q
        .buckets
        .iter()
        .any(|b| b.label == "2024 Q3" && b.has_data));
    assert!(snap_q
        .buckets
        .iter()
        .any(|b| b.label == "2024 Q4" && !b.has_data));
    assert!(snap_q
        .buckets
        .iter()
        .any(|b| b.label == "2025 Q1" && b.has_data));

    // Switch to Years / Months / Days snapshots
    let snap_y = {
        history
            .execute(
                Box::new(SetTimelineSelectionCommand::new(
                    tl_id,
                    None,
                    None,
                    Some(TimelineGranularity::Years),
                )),
                &mut wb,
            )
            .unwrap();
        timeline_snapshot(&wb, tl_id).unwrap()
    };
    assert_eq!(
        snap_y
            .buckets
            .iter()
            .map(|b| b.label.as_str())
            .collect::<Vec<_>>(),
        vec!["2024", "2025"]
    );

    // 2. Apply Q2..Q3 2024 date range filter (South 250 + West 400; excludes North!)
    history
        .execute(
            Box::new(SetTimelineSelectionCommand::new(
                tl_id,
                Some((2024, 4, 1)),
                Some((2024, 9, 30)),
                Some(TimelineGranularity::Months),
            )),
            &mut wb,
        )
        .unwrap();

    let snap_m = timeline_snapshot(&wb, tl_id).unwrap();
    assert_eq!(snap_m.granularity, TimelineGranularity::Months);
    assert_eq!(snap_m.start_date.as_deref(), Some("2024-04-01"));
    assert_eq!(snap_m.end_date.as_deref(), Some("2024-09-30"));
    assert_eq!(snap_m.buckets.iter().filter(|b| b.selected).count(), 6);

    // PivotTable values after filtering: only South (250) and West (400), Grand Total = 650
    let mut labels = Vec::new();
    let mut grand_total = None;
    for r in 0..=8u32 {
        if let Ok(CellValue::Text(t)) = wb.get_cell_value("Sheet1", r, 5) {
            if let Ok(CellValue::Number(v)) = wb.get_cell_value("Sheet1", r, 6) {
                if t == "Grand Total" {
                    grand_total = Some(v);
                } else {
                    labels.push((t, v));
                }
            }
        }
    }
    assert_eq!(grand_total, Some(650.0), "labels found: {labels:?}");
    assert!(!labels.iter().any(|(l, _)| l == "North"));
    assert!(labels.contains(&("South".to_string(), 250.0)));
    assert!(labels.contains(&("West".to_string(), 400.0)));

    // Cross-filtering: North has_data must be false in Region slicer while South/West are true
    let slicer_items = slicer_items_snapshot(&wb, slicer_id).unwrap();
    let north = slicer_items.iter().find(|it| it.value == "North").unwrap();
    let south = slicer_items.iter().find(|it| it.value == "South").unwrap();
    assert!(!north.has_data);
    assert!(south.has_data);

    // 3. OOXML roundtrip checks
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let names = zip_entry_names(&bytes);
    assert!(names.iter().any(|n| n == "xl/timelines/timeline1.xml"));
    assert!(names
        .iter()
        .any(|n| n == "xl/timelineCaches/timelineCache1.xml"));

    let wb_xml = read_zip_text(&bytes, "xl/workbook.xml");
    assert!(wb_xml.contains("<x15:timelineCacheRefs>"));
    assert!(wb_xml.contains("<x15:timelineCacheRef "));
    let sh_xml = read_zip_text(&bytes, "xl/worksheets/sheet1.xml");
    assert!(sh_xml.contains("<x15:timelineRefs>"));
    assert!(sh_xml.contains("<x15:timelineRef "));
    let dr_xml = read_zip_text(&bytes, "xl/drawings/drawing1.xml");
    assert!(dr_xml.contains("<tsle:timeslicer "));
    let tc_xml = read_zip_text(&bytes, "xl/timelineCaches/timelineCache1.xml");
    assert!(tc_xml.contains("sourceName=\"OrderDate\""));
    assert!(tc_xml.contains("startDate=\"2024-04-01T00:00:00\""));
    assert!(tc_xml.contains("endDate=\"2024-09-30T00:00:00\""));
    let tl_xml = read_zip_text(&bytes, "xl/timelines/timeline1.xml");
    assert!(tl_xml.contains("name=\"OrderTimeline\""));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(
        rt.defined_names().is_empty(),
        "Timeline/Slicer cache definedNames must not leak as user defined names: {:?}",
        rt.defined_names()
    );
    assert_eq!(rt.pivot_timelines().len(), 1);
    let tl_rt = &rt.pivot_timelines()[0];
    assert_eq!(tl_rt.name, "OrderTimeline");
    assert_eq!(tl_rt.caption, "Order Date Filter");
    assert_eq!(tl_rt.granularity, TimelineGranularity::Months);
    assert_eq!(tl_rt.start_date, Some((2024, 4, 1)));
    assert_eq!(tl_rt.end_date, Some((2024, 9, 30)));

    // 4. Undo/Redo + DeleteTimeline restores full 900.0 Grand Total
    history
        .execute(
            Box::new(UpdatePivotTimelineCommand::new(
                tl_id,
                PivotTimelineUpdate {
                    caption: Some("Updated Caption".to_string()),
                    granularity: Some(TimelineGranularity::Days),
                    ..Default::default()
                },
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.get_pivot_timeline(tl_id).unwrap().caption,
        "Updated Caption"
    );
    history.undo(&mut wb).unwrap();
    assert_eq!(
        wb.get_pivot_timeline(tl_id).unwrap().caption,
        "Order Date Filter"
    );

    history
        .execute(Box::new(DeletePivotTimelineCommand::new(tl_id)), &mut wb)
        .unwrap();
    assert!(wb.pivot_timelines().is_empty());
    let mut restored_total = None;
    for r in 0..=8u32 {
        if let Ok(CellValue::Text(t)) = wb.get_cell_value("Sheet1", r, 5) {
            if t == "Grand Total" {
                if let Ok(CellValue::Number(v)) = wb.get_cell_value("Sheet1", r, 6) {
                    restored_total = Some(v);
                }
            }
        }
    }
    assert_eq!(restored_total, Some(900.0));

    history.undo(&mut wb).unwrap();
    assert_eq!(wb.pivot_timelines().len(), 1);
}
