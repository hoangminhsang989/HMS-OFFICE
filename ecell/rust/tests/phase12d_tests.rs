use std::collections::HashMap;
use std::io::{Cursor, Read, Write};

use hms_excel_core::commands::{
    AddDaxCalcColumnCommand, AddRelationshipCommand, CommandHistory, CreateChartCommand,
    CreatePivotSlicerCommand, CreatePivotTableCommand, CreatePivotTimelineCommand,
    DrillDownPivotCommand, ImportDataModelTableCommand, SetDaxMeasureCommand,
    SetTimelineSelectionCommand, SheetMutCommand, ToggleSlicerSelectionCommand,
    UpdatePivotTableCommand,
};
use hms_excel_core::grid::{
    evaluate_chart_snapshot, AnchorKind, AnchorPlacement, AnchorPoint, CellCoord, CellValue,
    ChartSeries, ChartSpec, ChartType, ConsolidationFunction, DataModelRelationship,
    DataModelTable, DataModelValue, DaxMeasure, PivotCalculatedItem, PivotChartSource,
    PivotDataField, PivotFieldFilter, PivotFieldOrientation, PivotFieldSpec, PivotFilterType,
    PivotReportLayout, PivotTableUpdate, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn approx_eq(a: f64, b: f64) {
    assert!((a - b).abs() < 1e-6, "expected {b}, got {a}");
}

fn dm_s(v: &str) -> DataModelValue {
    DataModelValue::Text(v.to_string())
}

fn dm_n(v: f64) -> DataModelValue {
    DataModelValue::Number(v)
}

fn read_zip_text_opt(bytes: &[u8], name: &str) -> Option<String> {
    let mut ar = ZipArchive::new(Cursor::new(bytes)).ok()?;
    let mut f = ar.by_name(name).ok()?;
    let mut out = String::new();
    f.read_to_string(&mut out).ok()?;
    Some(out)
}

fn cell_text(wb: &Workbook, sheet: &str, row: u32, col: u16) -> String {
    match wb
        .get_cell_value(sheet, row, col)
        .unwrap_or(CellValue::Empty)
    {
        CellValue::Text(s) => s,
        CellValue::Number(n) => format!("{n}"),
        CellValue::Bool(b) => format!("{b}"),
        _ => String::new(),
    }
}

fn cell_num(wb: &Workbook, sheet: &str, row: u32, col: u16) -> Option<f64> {
    match wb
        .get_cell_value(sheet, row, col)
        .unwrap_or(CellValue::Empty)
    {
        CellValue::Number(n) => Some(n),
        _ => None,
    }
}

fn seed_pivot_sales_wb() -> (Workbook, CommandHistory) {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Data").unwrap();
    let rows = [
        ("Region", "Category", "Item", "Sales", "Cost"),
        ("East", "Widgets", "W1", "100", "40"),
        ("East", "Widgets", "W2", "200", "80"),
        ("East", "Gadgets", "G1", "150", "60"),
        ("West", "Widgets", "W1", "300", "110"),
        ("West", "Gadgets", "G1", "250", "90"),
        ("North", "Gadgets", "G2", "400", "140"),
    ];
    for (r, (reg, cat, item, sales, cost)) in rows.iter().enumerate() {
        wb.set_cell_input("Data", r as u32, 0, reg).unwrap();
        wb.set_cell_input("Data", r as u32, 1, cat).unwrap();
        wb.set_cell_input("Data", r as u32, 2, item).unwrap();
        wb.set_cell_input("Data", r as u32, 3, sales).unwrap();
        wb.set_cell_input("Data", r as u32, 4, cost).unwrap();
    }
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("Pivot")), &mut wb)
        .unwrap();
    (wb, hist)
}

#[test]
fn test_pivot_report_layouts_repeat_labels_and_blank_rows() {
    let (mut wb, mut hist) = seed_pivot_sales_wb();

    let mut reg_f = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    reg_f.position = 0;
    let mut cat_f = PivotFieldSpec::new("Category", PivotFieldOrientation::RowField);
    cat_f.position = 1;

    // 1. Compact layout
    let cmd_compact = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 6, col: 4 },
        "Pivot",
        CellCoord { row: 0, col: 0 },
    )
    .with_fields(vec![reg_f, cat_f])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )])
    .with_report_layout(PivotReportLayout::Compact);
    hist.execute(Box::new(cmd_compact), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;

    // Compact places both Region and Category under a single "Row Labels" column with indentation
    assert_eq!(cell_text(&wb, "Pivot", 0, 0), "Row Labels");
    assert_eq!(cell_text(&wb, "Pivot", 0, 1), "Sum of Sales");
    let mut found_east = false;
    let mut found_indented_widgets = false;
    let bounds = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    for r in 1..=bounds.1.row {
        let lbl = cell_text(&wb, "Pivot", r, 0);
        if lbl == "East" {
            found_east = true;
            approx_eq(cell_num(&wb, "Pivot", r, 1).unwrap(), 450.0);
        }
        if lbl == "Widgets" {
            let indent = wb
                .get_cell_style("Pivot", r, 0)
                .map(|s| s.alignment.indent)
                .unwrap_or(0);
            if indent >= 1 {
                found_indented_widgets = true;
            }
        }
    }
    assert!(found_east && found_indented_widgets);

    // Check OOXML compact="1"
    let bytes_compact = write_xlsx_bytes(&wb).unwrap();
    let pxml_compact = read_zip_text_opt(&bytes_compact, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(pxml_compact.contains("compact=\"1\"") && pxml_compact.contains("outline=\"1\""));

    // 2. Tabular layout without repeating labels + blank rows
    hist.execute(
        Box::new(UpdatePivotTableCommand::patch(
            pid,
            PivotTableUpdate {
                report_layout: Some(PivotReportLayout::Tabular),
                compact_layout: Some(false),
                repeat_all_labels: Some(false),
                insert_blank_rows: Some(true),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(cell_text(&wb, "Pivot", 0, 0), "Region");
    assert_eq!(cell_text(&wb, "Pivot", 0, 1), "Category");
    let bounds_tab = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    let mut east_count = 0usize;
    let mut blank_spacer_seen = false;
    for r in 1..=bounds_tab.1.row {
        let c0 = cell_text(&wb, "Pivot", r, 0);
        let c1 = cell_text(&wb, "Pivot", r, 1);
        let c2 = wb
            .sheet("Pivot")
            .unwrap()
            .get_value(CellCoord { row: r, col: 2 });
        if c0 == "East" {
            east_count += 1;
        }
        if c0.is_empty() && c1.is_empty() && matches!(c2, CellValue::Empty) {
            blank_spacer_seen = true;
        }
    }
    assert_eq!(
        east_count, 1,
        "repeat_all_labels=false should show outer label once per block"
    );
    assert!(
        blank_spacer_seen,
        "insert_blank_rows=true should emit empty spacer rows"
    );

    let bytes_tab = write_xlsx_bytes(&wb).unwrap();
    let pxml_tab = read_zip_text_opt(&bytes_tab, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(pxml_tab.contains("compact=\"0\"") && pxml_tab.contains("insertBlankRow=\"1\""));

    // 3. Repeat All Labels = true + Outline layout + OOXML fillDownLabels roundtrip
    hist.execute(
        Box::new(UpdatePivotTableCommand::patch(
            pid,
            PivotTableUpdate {
                report_layout: Some(PivotReportLayout::Outline),
                compact_layout: Some(false),
                repeat_all_labels: Some(true),
                insert_blank_rows: Some(false),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    let bytes_out = write_xlsx_bytes(&wb).unwrap();
    let pxml_out = read_zip_text_opt(&bytes_out, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(pxml_out.contains("outline=\"1\"") && pxml_out.contains("fillDownLabels=\"1\""));
    let reloaded = read_xlsx_bytes(&bytes_out).unwrap();
    let pt_rt = &reloaded.pivot_tables()[0];
    assert_eq!(pt_rt.report_layout, PivotReportLayout::Outline);
    assert!(pt_rt.repeat_all_labels);
}

#[test]
fn test_pivot_expand_collapse_and_ooxml_sd_roundtrip() {
    let (mut wb, mut hist) = seed_pivot_sales_wb();
    let mut reg_f = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    reg_f.position = 0;
    let mut cat_f = PivotFieldSpec::new("Category", PivotFieldOrientation::RowField);
    cat_f.position = 1;

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 6, col: 4 },
        "Pivot",
        CellCoord { row: 0, col: 0 },
    )
    .with_fields(vec![reg_f, cat_f])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )])
    .with_report_layout(PivotReportLayout::Outline);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;

    // Collapse "East"
    let mut collapsed_fields = wb.get_pivot_table(pid).unwrap().fields.clone();
    collapsed_fields[0]
        .collapsed_items
        .insert("East".to_string());
    hist.execute(
        Box::new(UpdatePivotTableCommand::patch(
            pid,
            PivotTableUpdate {
                fields: Some(collapsed_fields),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();

    let pt = wb.get_pivot_table(pid).unwrap();
    let east_btn = pt
        .expand_buttons
        .iter()
        .find(|b| b.field_name == "Region" && b.item_label == "East")
        .expect("expand button for collapsed East must exist");
    assert!(east_btn.collapsed);
    approx_eq(
        cell_num(&wb, "Pivot", east_btn.coord.row, 2).unwrap(),
        450.0,
    );

    // Ensure no child rows directly under collapsed East
    let bounds = pt.occupied_bounds.unwrap();
    let mut child_rows_with_east = 0;
    for r in 1..=bounds.1.row {
        if cell_text(&wb, "Pivot", r, 0) == "East" && !cell_text(&wb, "Pivot", r, 1).is_empty() {
            child_rows_with_east += 1;
        }
    }
    assert_eq!(child_rows_with_east, 0);

    // OOXML roundtrip preserves sd="0"
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let pxml = read_zip_text_opt(&bytes, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(pxml.contains("sd=\"0\""));
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(rt.pivot_tables()[0].fields[0]
        .collapsed_items
        .iter()
        .any(|s| s.eq_ignore_ascii_case("East")));
}

#[test]
fn test_pivot_drilldown_creates_detail_table_with_undo_redo() {
    let (mut wb, mut hist) = seed_pivot_sales_wb();
    let mut reg_f = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    reg_f.position = 0;
    let mut cat_f = PivotFieldSpec::new("Category", PivotFieldOrientation::ColumnField);
    cat_f.position = 0;

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 6, col: 4 },
        "Pivot",
        CellCoord { row: 0, col: 0 },
    )
    .with_fields(vec![reg_f, cat_f])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;
    let bounds = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();

    // Locate cell intersecting Row=East & Col=Widgets (value = 300)
    let mut target_coord = None;
    let mut widgets_col = None;
    for c in 1..=bounds.1.col {
        if cell_text(&wb, "Pivot", 1, c) == "Widgets" {
            widgets_col = Some(c);
        }
    }
    let wc = widgets_col.expect("Widgets column header");
    for r in 2..=bounds.1.row {
        if cell_text(&wb, "Pivot", r, 0) == "East" {
            target_coord = Some(CellCoord { row: r, col: wc });
            break;
        }
    }
    let coord = target_coord.expect("East/Widgets intersection coord");
    approx_eq(cell_num(&wb, "Pivot", coord.row, coord.col).unwrap(), 300.0);

    let dd_cmd = DrillDownPivotCommand::new(pid, coord);
    hist.execute(Box::new(dd_cmd), &mut wb).unwrap();
    let sheet_cnt = wb.sheet_count();
    let detail_name = wb.sheet_names()[sheet_cnt - 1].to_string();
    assert!(detail_name.starts_with("Detail"));
    assert_eq!(wb.sheet(&detail_name).unwrap().tables().len(), 1);
    assert_eq!(
        wb.sheet(&detail_name).unwrap().tables()[0].style_name,
        "TableStyleMedium9"
    );
    // East + Widgets has 2 records (W1=100, W2=200)
    assert_eq!(cell_text(&wb, &detail_name, 0, 0), "Region");
    assert_eq!(cell_text(&wb, &detail_name, 1, 2), "W1");
    assert_eq!(cell_text(&wb, &detail_name, 2, 2), "W2");
    assert_eq!(cell_text(&wb, &detail_name, 3, 2), "");

    // Undo removes Detail sheet; Redo restores it
    hist.undo(&mut wb).unwrap();
    assert!(wb.sheet(&detail_name).is_err());
    hist.redo(&mut wb).unwrap();
    assert!(wb.sheet(&detail_name).is_ok());
    assert_eq!(cell_text(&wb, &detail_name, 2, 2), "W2");
}

#[test]
fn test_pivot_calculated_items_and_filters_ooxml_roundtrip() {
    let (mut wb, mut hist) = seed_pivot_sales_wb();
    let mut reg_f = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    reg_f.position = 0;

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 6, col: 4 },
        "Pivot",
        CellCoord { row: 0, col: 0 },
    )
    .with_fields(vec![reg_f])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )])
    .with_calculated_items(vec![
        PivotCalculatedItem {
            field_name: "Region".into(),
            name: "EastPlusWest".into(),
            formula: "=East + West".into(),
        },
        PivotCalculatedItem {
            field_name: "Region".into(),
            name: "CoastMargin".into(),
            formula: "=EastPlusWest - North".into(),
        },
    ]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;
    let bounds = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    let mut row_vals = HashMap::new();
    for r in 1..=bounds.1.row {
        let lbl = cell_text(&wb, "Pivot", r, 0);
        if let Some(v) = cell_num(&wb, "Pivot", r, 1) {
            row_vals.insert(lbl, v);
        }
    }
    // East=450, West=550, North=400 => EastPlusWest=1000, CoastMargin=600
    approx_eq(row_vals["EastPlusWest"], 1000.0);
    approx_eq(row_vals["CoastMargin"], 600.0);

    // Apply Top 2 filter by Sum of Sales
    let mut fields = wb.get_pivot_table(pid).unwrap().fields.clone();
    fields[0].filters = vec![PivotFieldFilter {
        filter_type: PivotFilterType::TopCount,
        data_field: Some("Sum of Sales".into()),
        value1: "2".into(),
        value2: None,
    }];
    hist.execute(
        Box::new(UpdatePivotTableCommand::patch(
            pid,
            PivotTableUpdate {
                fields: Some(fields),
                calculated_items: Some(Vec::new()),
                ..Default::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    let b2 = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    let labels: Vec<String> = (1..=b2.1.row)
        .map(|r| cell_text(&wb, "Pivot", r, 0))
        .filter(|s| s != "Grand Total" && !s.is_empty())
        .collect();
    // Top 2 regions by Sales are West (550) and East (450); North (400) filtered out!
    assert_eq!(labels.len(), 2);
    assert!(labels.contains(&"West".to_string()) && labels.contains(&"East".to_string()));

    // Verify OOXML <filters count="..."> roundtrip
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let pxml = read_zip_text_opt(&bytes, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(pxml.contains("<filters") && pxml.contains("type=\"count\""));
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.pivot_tables()[0].fields[0].filters.len(), 1);
    assert_eq!(
        rt.pivot_tables()[0].fields[0].filters[0].filter_type,
        PivotFilterType::TopCount
    );
}

#[test]
fn test_pivot_chart_two_way_slicer_sync_and_ooxml_roundtrip() {
    let (mut wb, mut hist) = seed_pivot_sales_wb();
    let mut reg_f = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    reg_f.position = 0;

    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 6, col: 4 },
        "Pivot",
        CellCoord { row: 0, col: 0 },
    )
    .with_name("SalesPivot")
    .with_fields(vec![reg_f])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;

    let mut chart = ChartSpec::new("Pivot", ChartType::ColumnClustered);
    chart.title = Some("Regional Sales".into());
    chart.pivot_source = Some(PivotChartSource {
        pivot_table_id: pid,
        pivot_name: "SalesPivot".into(),
        fmt_id: 0,
    });
    let anchor = AnchorKind::TwoCell {
        from: AnchorPoint::default(),
        to: AnchorPoint {
            col: 8,
            col_off_emu: 0,
            row: 12,
            row_off_emu: 0,
        },
        edit_as: AnchorPlacement::MoveAndSize,
    };
    hist.execute(
        Box::new(CreateChartCommand::new("Pivot", chart, anchor)),
        &mut wb,
    )
    .unwrap();
    let cid = wb.charts()[0].id;
    let snap1 = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert_eq!(snap1.series.len(), 1);
    assert_eq!(snap1.series[0].categories.len(), 3);

    // Add Slicer on Region targeting pivot and select ["East", "North"] (filtering out "West")
    let sl_anchor = AnchorKind::TwoCell {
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
        edit_as: AnchorPlacement::MoveAndSize,
    };
    let cid_cache = wb.get_pivot_table(pid).unwrap().cache_id;
    hist.execute(
        Box::new(
            CreatePivotSlicerCommand::new(cid_cache, "Region", "Pivot", sl_anchor)
                .with_target_pivots(vec![pid]),
        ),
        &mut wb,
    )
    .unwrap();
    let sid = wb.pivot_slicers()[0].id;
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid, "East", false)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleSlicerSelectionCommand::toggle(sid, "North", true)),
        &mut wb,
    )
    .unwrap();

    // PivotChart automatically reflects remaining categories!
    let snap2 = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert_eq!(snap2.series[0].categories.len(), 2);
    assert!(!snap2.series[0].categories.contains(&"West".to_string()));

    // Save -> inspect <c:pivotSource> -> reload & relink
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let cxml = read_zip_text_opt(&bytes, "xl/charts/chart1.xml").unwrap();
    assert!(cxml.contains("<c:pivotSource>") && cxml.contains("SalesPivot"));
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(
        rt.charts()[0]
            .pivot_source
            .as_ref()
            .map(|p| p.pivot_table_id),
        Some(rt.pivot_tables()[0].id)
    );
}

fn seed_time_intel_wb() -> (Workbook, CommandHistory) {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "FactSales").unwrap();
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("DimDate")), &mut wb)
        .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("DimProduct")), &mut wb)
        .unwrap();

    // DimDate covering 2025-01..2026-06
    let dates = [
        ("2025-01-15", 2025, 1, 1),
        ("2025-02-15", 2025, 1, 2),
        ("2025-03-15", 2025, 1, 3),
        ("2025-07-15", 2025, 3, 7),
        ("2026-01-15", 2026, 1, 1),
        ("2026-02-15", 2026, 1, 2),
        ("2026-03-15", 2026, 1, 3),
        ("2026-04-15", 2026, 2, 4),
    ];
    let date_tbl = DataModelTable::new(
        "DimDate",
        vec![
            "Date".into(),
            "Year".into(),
            "Quarter".into(),
            "Month".into(),
        ],
        dates
            .iter()
            .map(|(d, y, q, m)| vec![dm_s(d), dm_n(*y as f64), dm_n(*q as f64), dm_n(*m as f64)])
            .collect(),
        None,
        None,
    )
    .unwrap();
    let prod_tbl = DataModelTable::new(
        "DimProduct",
        vec!["ProdId".into(), "Category".into(), "Price".into()],
        vec![
            vec![dm_s("P1"), dm_s("Bikes"), dm_n(500.0)],
            vec![dm_s("P2"), dm_s("Helmets"), dm_n(50.0)],
            vec![dm_s("P3"), dm_s("Jackets"), dm_n(120.0)],
        ],
        None,
        None,
    )
    .unwrap();
    let fact_tbl = DataModelTable::new(
        "FactSales",
        vec![
            "OrderId".into(),
            "ProdId".into(),
            "OrderDate".into(),
            "ShipDate".into(),
            "Amount".into(),
        ],
        vec![
            vec![
                dm_s("1"),
                dm_s("P1"),
                dm_s("2025-01-15"),
                dm_s("2025-02-15"),
                dm_n(100.0),
            ],
            vec![
                dm_s("2"),
                dm_s("P2"),
                dm_s("2025-03-15"),
                dm_s("2025-03-15"),
                dm_n(200.0),
            ],
            vec![
                dm_s("3"),
                dm_s("P1"),
                dm_s("2025-07-15"),
                dm_s("2025-07-15"),
                dm_n(400.0),
            ],
            vec![
                dm_s("4"),
                dm_s("P1"),
                dm_s("2026-01-15"),
                dm_s("2026-02-15"),
                dm_n(300.0),
            ],
            vec![
                dm_s("5"),
                dm_s("P2"),
                dm_s("2026-02-15"),
                dm_s("2026-03-15"),
                dm_n(150.0),
            ],
            vec![
                dm_s("6"),
                dm_s("P3"),
                dm_s("2026-03-15"),
                dm_s("2026-04-15"),
                dm_n(250.0),
            ],
            vec![
                dm_s("7"),
                dm_s("P1"),
                dm_s("2026-04-15"),
                dm_s("2026-04-15"),
                dm_n(600.0),
            ],
        ],
        None,
        None,
    )
    .unwrap();

    for tbl in [date_tbl, prod_tbl, fact_tbl] {
        hist.execute(
            Box::new(ImportDataModelTableCommand::from_table(tbl)),
            &mut wb,
        )
        .unwrap();
    }
    for rel in [
        DataModelRelationship {
            from_table: "FactSales".into(),
            from_column: "OrderDate".into(),
            to_table: "DimDate".into(),
            to_column: "Date".into(),
            active: true,
        },
        DataModelRelationship {
            from_table: "FactSales".into(),
            from_column: "ShipDate".into(),
            to_table: "DimDate".into(),
            to_column: "Date".into(),
            active: false,
        },
        DataModelRelationship {
            from_table: "FactSales".into(),
            from_column: "ProdId".into(),
            to_table: "DimProduct".into(),
            to_column: "ProdId".into(),
            active: true,
        },
    ] {
        hist.execute(Box::new(AddRelationshipCommand::new(rel)), &mut wb)
            .unwrap();
    }

    hist.execute(
        Box::new(SetDaxMeasureCommand::new(DaxMeasure {
            name: "Total Sales".into(),
            table: "FactSales".into(),
            expression: "SUM(FactSales[Amount])".into(),
            num_format: Some("$#,##0".into()),
        })),
        &mut wb,
    )
    .unwrap();

    (wb, hist)
}

#[test]
fn test_dax_time_intelligence_ytd_qtd_mtd_sply_dateadd_datesbetween() {
    let (wb, _) = seed_time_intel_wb();
    let dm = wb.data_model();

    let mar_2026 = vec![
        ("DimDate".into(), "Year".into(), vec![dm_n(2026.0)]),
        ("DimDate".into(), "Month".into(), vec![dm_n(3.0)]),
    ];
    let feb_2026 = vec![
        ("DimDate".into(), "Year".into(), vec![dm_n(2026.0)]),
        ("DimDate".into(), "Month".into(), vec![dm_n(2.0)]),
    ];
    let apr_2026 = vec![
        ("DimDate".into(), "Year".into(), vec![dm_n(2026.0)]),
        ("DimDate".into(), "Month".into(), vec![dm_n(4.0)]),
    ];

    // TOTALYTD in March 2026 => Jan (300) + Feb (150) + Mar (250) = 700
    approx_eq(
        dm.evaluate_dax(
            "TOTALYTD([Total Sales], DimDate[Date])",
            Some("FactSales"),
            &mar_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        700.0,
    );
    // Fiscal TOTALYTD ending 6/30 evaluated at Feb 2026 => July 2025 (400) + Jan 2026 (300) + Feb 2026 (150) = 850
    approx_eq(
        dm.evaluate_dax(
            "TOTALYTD([Total Sales], DimDate[Date], \"6/30\")",
            Some("FactSales"),
            &feb_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        850.0,
    );
    // TOTALQTD in Apr 2026 (Q2 starts Apr 1) => 600; in Mar 2026 (Q1) => 700
    approx_eq(
        dm.evaluate_dax(
            "TOTALQTD([Total Sales], DimDate[Date])",
            Some("FactSales"),
            &apr_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        600.0,
    );
    approx_eq(
        dm.evaluate_dax(
            "TOTALQTD([Total Sales], DimDate[Date])",
            Some("FactSales"),
            &mar_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        700.0,
    );
    // TOTALMTD in Mar 2026 => 250
    approx_eq(
        dm.evaluate_dax(
            "TOTALMTD([Total Sales], DimDate[Date])",
            Some("FactSales"),
            &mar_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        250.0,
    );
    // SAMEPERIODLASTYEAR in Mar 2026 => Mar 2025 = 200
    approx_eq(
        dm.evaluate_dax(
            "CALCULATE([Total Sales], SAMEPERIODLASTYEAR(DimDate[Date]))",
            Some("FactSales"),
            &mar_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        200.0,
    );
    // DATEADD(-1, MONTH) from Mar 2026 => Feb 2026 = 150
    approx_eq(
        dm.evaluate_dax(
            "CALCULATE([Total Sales], DATEADD(DimDate[Date], -1, MONTH))",
            Some("FactSales"),
            &mar_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        150.0,
    );
    // DATESBETWEEN with DATE(y, m, d) & string
    approx_eq(
        dm.evaluate_dax(
            "CALCULATE([Total Sales], DATESBETWEEN(DimDate[Date], DATE(2025, 1, 1), \"2025-07-31\"))",
            Some("FactSales"),
            &[],
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        700.0,
    );
}

#[test]
fn test_dax_userelationship_summarize_addcolumns_topn_rankx_earlier_scope_format() {
    let (mut wb, mut hist) = seed_time_intel_wb();
    let dm = wb.data_model();

    // USERELATIONSHIP switches OrderDate -> ShipDate (Apr 2026 shipped: order6 (250) + order7 (600) = 850)
    let apr_2026 = vec![
        ("DimDate".into(), "Year".into(), vec![dm_n(2026.0)]),
        ("DimDate".into(), "Month".into(), vec![dm_n(4.0)]),
    ];
    approx_eq(
        dm.evaluate_dax(
            "CALCULATE([Total Sales], USERELATIONSHIP(FactSales[ShipDate], DimDate[Date]))",
            Some("FactSales"),
            &apr_2026,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        850.0,
    );

    // USERELATIONSHIP + RELATED inside iterator
    approx_eq(
        dm.evaluate_dax(
            "CALCULATE(SUMX(FactSales, IF(RELATED(DimDate[Month]) = 2, FactSales[Amount], 0)), USERELATIONSHIP(FactSales[ShipDate], DimDate[Date]))",
            Some("FactSales"),
            &[],
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        400.0, // Order1 (100) + Order4 (300) shipped in Feb
    );

    // SUMMARIZE + ISINSCOPE + TOPN (Bikes=1400, Helmets=350, Jackets=250 -> Top 2 = 1750)
    approx_eq(
        dm.evaluate_dax(
            "SUMX(TOPN(2, SUMMARIZE(FactSales, DimProduct[Category], \"Rev\", [Total Sales], \"Scoped\", ISINSCOPE(DimProduct[Category])), [Rev], DESC), IF([Scoped], [Rev], 0))",
            Some("FactSales"),
            &[],
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        1750.0,
    );

    // ADDCOLUMNS + EARLIER
    // DimProduct prices: 500, 50, 120 -> counts of strictly cheaper items: P1=2, P2=0, P3=1 -> sum = 3
    approx_eq(
        dm.evaluate_dax(
            "SUMX(ADDCOLUMNS(DimProduct, \"CheaperCnt\", COUNTROWS(FILTER(DimProduct, DimProduct[Price] < EARLIER(DimProduct[Price])))), [CheaperCnt])",
            Some("DimProduct"),
            &[],
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        3.0,
    );

    // RANKX with omitted 3rd value arg, DESC vs ASC, SKIP vs DENSE
    // Product sales by Category: Bikes=1400, Helmets=350, Jackets=250
    let helmets_flt = vec![(
        "DimProduct".into(),
        "Category".into(),
        vec![dm_s("Helmets")],
    )];
    approx_eq(
        dm.evaluate_dax(
            "RANKX(ALL(DimProduct[Category]), [Total Sales], , DESC, SKIP)",
            Some("FactSales"),
            &helmets_flt,
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        2.0,
    );
    // Custom population with tie [100, 100, 50] via RANKX value=50 SKIP=3 vs DENSE=2
    approx_eq(
        dm.evaluate_dax(
            "RANKX(ADDCOLUMNS(DimProduct, \"Score\", IF(DimProduct[Price] >= 120, 100, 50)), [Score], 50, DESC, SKIP)",
            Some("DimProduct"),
            &[],
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        3.0,
    );
    approx_eq(
        dm.evaluate_dax(
            "RANKX(ADDCOLUMNS(DimProduct, \"Score\", IF(DimProduct[Price] >= 120, 100, 50)), [Score], 50, DESC, DENSE)",
            Some("DimProduct"),
            &[],
        )
        .unwrap()
        .as_f64()
        .unwrap(),
        2.0,
    );

    // HASONEVALUE & SELECTEDVALUE & ISINSCOPE
    assert_eq!(
        dm.evaluate_dax("HASONEVALUE(DimProduct[Category])", None, &[])
            .unwrap(),
        DataModelValue::Bool(false)
    );
    assert_eq!(
        dm.evaluate_dax(
            "SELECTEDVALUE(DimProduct[Category], \"All Categories\")",
            None,
            &[]
        )
        .unwrap(),
        dm_s("All Categories")
    );
    assert_eq!(
        dm.evaluate_dax(
            "SELECTEDVALUE(DimProduct[Category], \"All Categories\")",
            None,
            &helmets_flt
        )
        .unwrap(),
        dm_s("Helmets")
    );
    assert_eq!(
        dm.evaluate_dax_with_scope(
            "ISINSCOPE(DimProduct[Category])",
            None,
            &helmets_flt,
            &[("DimProduct".into(), "Category".into())],
        )
        .unwrap(),
        DataModelValue::Bool(true)
    );

    // FORMAT (number, percent, date string)
    assert_eq!(
        dm.evaluate_dax("FORMAT(1234.5, \"#,##0.00\")", None, &[])
            .unwrap(),
        dm_s("1,234.50")
    );
    assert_eq!(
        dm.evaluate_dax("FORMAT(0.256, \"0.0%\")", None, &[])
            .unwrap(),
        dm_s("25.6%")
    );
    assert_eq!(
        dm.evaluate_dax("FORMAT(\"2026-03-15\", \"yyyy-mm\")", None, &[])
            .unwrap(),
        dm_s("2026-03")
    );

    // Verify ISINSCOPE inside a real PivotTable (returns sales when Category in scope, -1 at Grand Total)
    hist.execute(
        Box::new(SetDaxMeasureCommand::new(DaxMeasure {
            name: "CategoryScope".into(),
            table: "FactSales".into(),
            expression: "IF(ISINSCOPE(DimProduct[Category]), [Total Sales], -1)".into(),
            num_format: None,
        })),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("PivotDAX")), &mut wb)
        .unwrap();
    let mut cat_f = PivotFieldSpec::new("DimProduct[Category]", PivotFieldOrientation::RowField);
    cat_f.position = 0;
    let mut df = PivotDataField::new("CategoryScope", ConsolidationFunction::Sum);
    df.measure_name = Some("CategoryScope".into());
    hist.execute(
        Box::new(
            CreatePivotTableCommand::from_data_model(
                "FactSales",
                "PivotDAX",
                CellCoord { row: 0, col: 0 },
            )
            .with_fields(vec![cat_f])
            .with_data_fields(vec![df]),
        ),
        &mut wb,
    )
    .unwrap();
    let pid = wb.pivot_tables().last().unwrap().id;
    let b = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    let mut grand_total_val = None;
    let mut bikes_val = None;
    for r in 1..=b.1.row {
        let lbl = cell_text(&wb, "PivotDAX", r, 0);
        if lbl == "Grand Total" {
            grand_total_val = cell_num(&wb, "PivotDAX", r, 1);
        } else if lbl == "Bikes" {
            bikes_val = cell_num(&wb, "PivotDAX", r, 1);
        }
    }
    assert_eq!(bikes_val, Some(1400.0));
    assert_eq!(grand_total_val, Some(-1.0));

    // Calculated column with EARLIER
    hist.execute(
        Box::new(AddDaxCalcColumnCommand::new(
            "DimProduct",
            "PriceRank",
            "COUNTROWS(FILTER(DimProduct, DimProduct[Price] > EARLIER(DimProduct[Price]))) + 1",
        )),
        &mut wb,
    )
    .unwrap();
    let prod = wb.data_model().table("DimProduct").unwrap();
    approx_eq(prod.get(0, "PriceRank").unwrap().as_f64().unwrap(), 1.0); // 500
    approx_eq(prod.get(1, "PriceRank").unwrap().as_f64().unwrap(), 3.0); // 50
    approx_eq(prod.get(2, "PriceRank").unwrap().as_f64().unwrap(), 2.0); // 120
}

fn strip_pivot_hms_extensions(xlsx_bytes: &[u8]) -> Vec<u8> {
    let mut reader = ZipArchive::new(Cursor::new(xlsx_bytes)).unwrap();
    let mut out_buf = Cursor::new(Vec::new());
    {
        let mut writer = ZipWriter::new(&mut out_buf);
        for i in 0..reader.len() {
            let mut f = reader.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut data = Vec::new();
            f.read_to_end(&mut data).unwrap();
            let opts =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
            if name.starts_with("xl/pivotTables/pivotTable")
                || name.starts_with("xl/pivotCache/pivotCacheDefinition")
            {
                let mut s = String::from_utf8(data).unwrap();
                if let Some(pos) = s.find("<extLst><ext uri=\"{962EF5D1") {
                    if let Some(end_off) = s[pos..].find("</extLst>") {
                        s.replace_range(pos..pos + end_off + 9, "");
                    }
                } else if let Some(pos) = s.find("<extLst>") {
                    if let Some(end_off) = s[pos..].find("</extLst>") {
                        if s[pos..pos + end_off].contains("hms:") {
                            s.replace_range(pos..pos + end_off + 9, "");
                        }
                    }
                }
                data = s.into_bytes();
            }
            writer.start_file(&name, opts).unwrap();
            writer.write_all(&data).unwrap();
        }
        writer.finish().unwrap();
    }
    out_buf.into_inner()
}

#[test]
fn test_phase12d_review_fixes_utf8_calc_item_and_external_ooxml_fallback() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "2026 Sales").unwrap();
    let rows = [
        ("SảnPhẩm", "Vùng", "DoanhThu"),
        ("Café", "Bắc", "120"),
        ("Trà", "Bắc", "80"),
        ("Đơn vị", "Nam", "50"),
    ];
    for (r, (p, v, s)) in rows.iter().enumerate() {
        wb.set_cell_input("2026 Sales", r as u32, 0, p).unwrap();
        wb.set_cell_input("2026 Sales", r as u32, 1, v).unwrap();
        wb.set_cell_input("2026 Sales", r as u32, 2, s).unwrap();
    }
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("PivotSheet")), &mut wb)
        .unwrap();

    let mut pf0 = PivotFieldSpec::new("SảnPhẩm", PivotFieldOrientation::RowField);
    pf0.position = 0;
    pf0.filters.push(PivotFieldFilter {
        filter_type: PivotFilterType::LabelNotContains,
        data_field: None,
        value1: "Đơn".to_string(),
        value2: None,
    });
    let mut pf1 = PivotFieldSpec::new("Vùng", PivotFieldOrientation::RowField);
    pf1.position = 1;

    let cmd = CreatePivotTableCommand::from_range(
        "2026 Sales",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 3, col: 2 },
        "PivotSheet",
        CellCoord { row: 0, col: 0 },
    )
    .with_fields(vec![pf0, pf1])
    .with_data_fields(vec![PivotDataField::new(
        "DoanhThu",
        ConsolidationFunction::Sum,
    )])
    .with_report_layout(PivotReportLayout::Outline)
    .with_insert_blank_rows(true)
    .with_calculated_items(vec![PivotCalculatedItem {
        field_name: "SảnPhẩm".to_string(),
        name: "ĐồUống".to_string(),
        formula: "=Café + Trà".to_string(),
    }]);
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let pdef = read_zip_text_opt(&bytes, "xl/pivotCache/pivotCacheDefinition1.xml").unwrap();
    assert!(
        pdef.contains("SảnPhẩm[Café] + SảnPhẩm[Trà]"),
        "unexpected pdef: {pdef}"
    );
    let pt_xml = read_zip_text_opt(&bytes, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(pt_xml.contains("stringValue1=\"Đơn\""));
    assert!(pt_xml.contains("operator=\"notEqual\""));
    assert!(pt_xml.contains("val=\"*Đơn*\""));
    assert_eq!(pt_xml.matches("insertBlankRow=\"1\"").count(), 1);

    // Strip HMS custom extensions and reload via standard OOXML fallback
    let ext_only = strip_pivot_hms_extensions(&bytes);
    let rt = read_xlsx_bytes(&ext_only).unwrap();
    let pt_rt = &rt.pivot_tables()[0];
    assert_eq!(pt_rt.calculated_items.len(), 1);
    assert_eq!(pt_rt.calculated_items[0].name, "ĐồUống");
    let flts: Vec<_> = pt_rt.fields.iter().flat_map(|f| f.filters.iter()).collect();
    assert_eq!(flts.len(), 1);
    assert_eq!(flts[0].filter_type, PivotFilterType::LabelNotContains);
    assert_eq!(flts[0].value1, "Đơn");

    // Verify 2026 sheet name gets single-quoted in chart c:pivotSource
    let pid = wb.pivot_tables()[0].id;
    let pt_name = wb.pivot_tables()[0].name.clone();
    let mut ch = ChartSpec::new("2026 Sales", ChartType::ColumnClustered);
    ch.title = Some("Pivot Chart".to_string());
    ch.pivot_source = Some(PivotChartSource {
        pivot_table_id: pid,
        pivot_name: pt_name.clone(),
        fmt_id: 0,
    });
    let anchor = AnchorKind::TwoCell {
        from: AnchorPoint {
            col: 0,
            col_off_emu: 0,
            row: 5,
            row_off_emu: 0,
        },
        to: AnchorPoint {
            col: 5,
            col_off_emu: 0,
            row: 15,
            row_off_emu: 0,
        },
        edit_as: AnchorPlacement::MoveAndSize,
    };
    hist.execute(
        Box::new(CreateChartCommand::new("2026 Sales", ch, anchor.clone())),
        &mut wb,
    )
    .unwrap();
    let bytes2 = write_xlsx_bytes(&wb).unwrap();
    let chart_xml = read_zip_text_opt(&bytes2, "xl/charts/chart1.xml").unwrap();
    assert!(
        chart_xml.contains("[Book1.xlsx]PivotSheet!"),
        "expected valid sheet prefix in pivotSource: {chart_xml}"
    );
    // Test leading-digit sheet quoting on pivot_table.sheet too
    let mut ch_wb = wb.clone();
    let mut h_ren = CommandHistory::new();
    h_ren
        .execute(
            Box::new(SheetMutCommand::rename("PivotSheet", "2026 Pivot")),
            &mut ch_wb,
        )
        .unwrap();
    let bytes3 = write_xlsx_bytes(&ch_wb).unwrap();
    let chart_xml3 = read_zip_text_opt(&bytes3, "xl/charts/chart1.xml").unwrap();
    assert!(
        chart_xml3.contains("[Book1.xlsx]&apos;2026 Pivot&apos;!")
            || chart_xml3.contains("[Book1.xlsx]'2026 Pivot'!"),
        "expected quoted leading-digit sheet prefix: {chart_xml3}"
    );
}

#[test]
fn test_phase12d_review_fixes_outline_blank_parent_drill_timeline_dax_and_charts() {
    // 1. Outline repeat_all_labels=false + show_subtotals=false blank parent skipped by PivotChart
    let (mut wb, mut hist) = seed_pivot_sales_wb();
    let mut reg_f = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    reg_f.position = 0;
    reg_f.show_subtotals = false;
    let mut cat_f = PivotFieldSpec::new("Category", PivotFieldOrientation::RowField);
    cat_f.position = 1;
    let cmd = CreatePivotTableCommand::from_range(
        "Data",
        CellCoord { row: 0, col: 0 },
        CellCoord { row: 6, col: 4 },
        "Pivot",
        CellCoord { row: 0, col: 0 },
    )
    .with_fields(vec![reg_f, cat_f])
    .with_data_fields(vec![PivotDataField::new(
        "Sales",
        ConsolidationFunction::Sum,
    )])
    .with_report_layout(PivotReportLayout::Outline)
    .with_repeat_all_labels(false);
    hist.execute(Box::new(cmd), &mut wb).unwrap();
    let pid = wb.pivot_tables()[0].id;
    let pt_name = wb.pivot_tables()[0].name.clone();
    let bounds = wb.get_pivot_table(pid).unwrap().occupied_bounds.unwrap();
    // Row 1 is East parent header (show_subtotals=false -> col 2 empty). Row 2 is first child under East:
    // col 0 MUST be blank (not repeating East)!
    assert_eq!(cell_text(&wb, "Pivot", 1, 0), "East");
    assert!(cell_num(&wb, "Pivot", 1, 2).is_none());
    assert_eq!(cell_text(&wb, "Pivot", 2, 0), "");
    assert_ne!(cell_text(&wb, "Pivot", 2, 1), "");

    // Add PivotChart and verify blank parent header is NOT emitted as empty category/point
    let mut ch = ChartSpec::new("Pivot", ChartType::ColumnClustered);
    ch.series = vec![ChartSeries {
        bubble_sizes_formula: Some("=Data!$D$2:$D$7".to_string()),
        values_formula: "=Data!$D$2:$D$7".to_string(),
        ..Default::default()
    }];
    ch.pivot_source = Some(PivotChartSource {
        pivot_table_id: pid,
        pivot_name: pt_name,
        fmt_id: 0,
    });
    let ch_anchor = AnchorKind::TwoCell {
        from: AnchorPoint {
            col: 0,
            col_off_emu: 0,
            row: bounds.1.row + 2,
            row_off_emu: 0,
        },
        to: AnchorPoint {
            col: 5,
            col_off_emu: 0,
            row: bounds.1.row + 12,
            row_off_emu: 0,
        },
        edit_as: AnchorPlacement::MoveAndSize,
    };
    hist.execute(
        Box::new(CreateChartCommand::new("Pivot", ch, ch_anchor)),
        &mut wb,
    )
    .unwrap();
    let cid = wb.charts()[0].id;
    let snap = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert!(!snap.series[0].categories.iter().any(|c| c == "East"));

    // Rename sheet updates bubble_sizes_formula too
    hist.execute(
        Box::new(SheetMutCommand::rename("Data", "Sales Data")),
        &mut wb,
    )
    .unwrap();
    let ch_after = wb.charts().iter().find(|c| c.id == cid).unwrap();
    assert_eq!(
        ch_after.series[0].bubble_sizes_formula.as_deref(),
        Some("='Sales Data'!$D$2:$D$7")
    );

    // 2. Drill-down on Row Label cell (col 0 on row 2) + redo marks table dirty for structured formulas
    let dcmd = DrillDownPivotCommand::new(pid, CellCoord { row: 2, col: 0 });
    hist.execute(Box::new(dcmd), &mut wb).unwrap();
    let d_sh = wb.sheet_names().last().unwrap().to_string();
    assert_eq!(wb.sheet(&d_sh).unwrap().tables().len(), 1);
    let dtbl = wb.sheet(&d_sh).unwrap().tables()[0].name.clone();
    wb.set_cell_input("Pivot", 20, 0, &format!("=ROWS({dtbl}[#All])"))
        .unwrap();
    wb.recalculate();
    let cnt_before = cell_num(&wb, "Pivot", 20, 0).unwrap();
    assert!(cnt_before >= 2.0);
    hist.undo(&mut wb).unwrap();
    assert!(wb.sheet(&d_sh).is_err());
    wb.recalculate();
    assert!(cell_num(&wb, "Pivot", 20, 0).is_none());
    hist.redo(&mut wb).unwrap();
    assert!(wb.sheet(&d_sh).is_ok());
    wb.recalculate();
    assert_eq!(cell_num(&wb, "Pivot", 20, 0), Some(cnt_before));

    // 3. Single active relationship per table pair + DAX virtual SUMMARIZE & ADDCOLUMNS & TOTALYTD
    let mut wb_dm = Workbook::new();
    let mut h_dm = CommandHistory::new();
    let fact = DataModelTable::new(
        "Fact",
        vec![
            "OrderDate".into(),
            "ShipDate".into(),
            "Cat".into(),
            "Amt".into(),
        ],
        vec![
            vec![
                dm_s("2026-01-10"),
                dm_s("2026-01-12"),
                dm_s("Alpha"),
                dm_n(10.0),
            ],
            vec![
                dm_s("2026-02-15"),
                dm_s("2026-02-18"),
                dm_s("Beta"),
                dm_n(20.0),
            ],
            vec![
                dm_s("2026-03-20"),
                dm_s("2026-03-25"),
                dm_s("Alpha"),
                dm_n(30.0),
            ],
        ],
        None,
        None,
    )
    .unwrap();
    let dim = DataModelTable::new(
        "DimCal",
        vec!["Date".into(), "Month".into()],
        vec![
            vec![dm_s("2026-01-10"), dm_n(1.0)],
            vec![dm_s("2026-01-12"), dm_n(1.0)],
            vec![dm_s("2026-02-15"), dm_n(2.0)],
            vec![dm_s("2026-02-18"), dm_n(2.0)],
            vec![dm_s("2026-03-20"), dm_n(3.0)],
            vec![dm_s("2026-03-25"), dm_n(3.0)],
        ],
        None,
        None,
    )
    .unwrap();
    h_dm.execute(
        Box::new(ImportDataModelTableCommand::from_table(fact)),
        &mut wb_dm,
    )
    .unwrap();
    h_dm.execute(
        Box::new(ImportDataModelTableCommand::from_table(dim)),
        &mut wb_dm,
    )
    .unwrap();
    h_dm.execute(
        Box::new(AddRelationshipCommand::new(DataModelRelationship {
            from_table: "Fact".into(),
            from_column: "OrderDate".into(),
            to_table: "DimCal".into(),
            to_column: "Date".into(),
            active: true,
        })),
        &mut wb_dm,
    )
    .unwrap();
    h_dm.execute(
        Box::new(AddRelationshipCommand::new(DataModelRelationship {
            from_table: "Fact".into(),
            from_column: "ShipDate".into(),
            to_table: "DimCal".into(),
            to_column: "Date".into(),
            active: true,
        })),
        &mut wb_dm,
    )
    .unwrap();
    let rels = &wb_dm.data_model().relationships;
    assert_eq!(rels.iter().filter(|r| r.active).count(), 1);
    assert!(
        rels.iter()
            .find(|r| r.from_column == "ShipDate")
            .unwrap()
            .active
    );
    assert!(
        !rels
            .iter()
            .find(|r| r.from_column == "OrderDate")
            .unwrap()
            .active
    );

    // SUMMARIZE over ADDCOLUMNS virtual table + ADDCOLUMNS overwrite keeps col_origins aligned
    let dm = wb_dm.data_model();
    let v_res = dm
        .evaluate_dax(
            "SUMX(SUMMARIZE(ADDCOLUMNS(ADDCOLUMNS(Fact, \"Amt\", Fact[Amt] * 2), \"Extra\", 1), Fact[Cat], \"S\", SUM(Fact[Amt])), [S])",
            None,
            &[],
        )
        .unwrap();
    approx_eq(v_res.as_f64().unwrap(), 60.0);

    // TOTALYTD with dynamic 3rd arg variable (year_end_date)
    let ytd_var = dm
        .evaluate_dax(
            "VAR ye = \"6/30\" RETURN TOTALYTD(SUM(Fact[Amt]), DimCal[Date], ye)",
            None,
            &[("DimCal".to_string(), "Month".to_string(), vec![dm_n(2.0)])],
        )
        .unwrap();
    approx_eq(ytd_var.as_f64().unwrap(), 30.0);

    // Pivot on Data Model with Timeline + Row Label Filter verifying DAX Grand Total respects both
    h_dm.execute(Box::new(SheetMutCommand::add("DmPivot")), &mut wb_dm)
        .unwrap();
    h_dm.execute(
        Box::new(SetDaxMeasureCommand::new(DaxMeasure {
            name: "TotAmt".into(),
            table: "Fact".into(),
            expression: "SUM(Fact[Amt])".into(),
            num_format: None,
        })),
        &mut wb_dm,
    )
    .unwrap();
    let mut cat_rf = PivotFieldSpec::new("Cat", PivotFieldOrientation::RowField);
    cat_rf.filters.push(PivotFieldFilter {
        filter_type: PivotFilterType::LabelEquals,
        data_field: None,
        value1: "Alpha".into(),
        value2: None,
    });
    let mut df_m = PivotDataField::new("TotAmt", ConsolidationFunction::Sum);
    df_m.measure_name = Some("TotAmt".into());
    h_dm.execute(
        Box::new(
            CreatePivotTableCommand::from_data_model(
                "Fact",
                "DmPivot",
                CellCoord { row: 0, col: 0 },
            )
            .with_fields(vec![cat_rf])
            .with_data_fields(vec![df_m]),
        ),
        &mut wb_dm,
    )
    .unwrap();
    let dm_pid = wb_dm.pivot_tables()[0].id;
    let tl_anchor = AnchorKind::TwoCell {
        from: AnchorPoint {
            col: 4,
            col_off_emu: 0,
            row: 0,
            row_off_emu: 0,
        },
        to: AnchorPoint {
            col: 8,
            col_off_emu: 0,
            row: 4,
            row_off_emu: 0,
        },
        edit_as: AnchorPlacement::MoveAndSize,
    };
    let tl_cmd = CreatePivotTimelineCommand::new(
        wb_dm.pivot_tables()[0].cache_id,
        "OrderDate",
        "DmPivot",
        tl_anchor,
    )
    .with_target_pivots(vec![dm_pid]);
    h_dm.execute(Box::new(tl_cmd), &mut wb_dm).unwrap();
    let tl_id = wb_dm.pivot_timelines()[0].id;
    h_dm.execute(
        Box::new(SetTimelineSelectionCommand::new(
            tl_id,
            Some((2026, 2, 1)),
            Some((2026, 3, 31)),
            None,
        )),
        &mut wb_dm,
    )
    .unwrap();
    // Only row matching Cat="Alpha" AND OrderDate in Feb-Mar is row 2 (30.0)
    let dm_pt = wb_dm.get_pivot_table(dm_pid).unwrap();
    let dm_b = dm_pt.occupied_bounds.unwrap();
    let mut gt_val = None;
    for r in 1..=dm_b.1.row {
        if cell_text(&wb_dm, "DmPivot", r, 0) == "Grand Total" {
            gt_val = cell_num(&wb_dm, "DmPivot", r, 1);
        }
    }
    assert_eq!(gt_val, Some(30.0));

    // 4. relink_pivot_charts prioritizes name match when two PivotTables collide on ID
    let (mut rwb, mut rh) = seed_pivot_sales_wb();
    let pf_a = PivotFieldSpec::new("Region", PivotFieldOrientation::RowField);
    rh.execute(
        Box::new(
            CreatePivotTableCommand::from_range(
                "Data",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 6, col: 4 },
                "Pivot",
                CellCoord { row: 0, col: 0 },
            )
            .with_name("PivotTableA")
            .with_fields(vec![pf_a])
            .with_data_fields(vec![PivotDataField::new(
                "Sales",
                ConsolidationFunction::Sum,
            )]),
        ),
        &mut rwb,
    )
    .unwrap();
    let pf_b = PivotFieldSpec::new("Category", PivotFieldOrientation::RowField);
    rh.execute(
        Box::new(
            CreatePivotTableCommand::from_range(
                "Data",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 6, col: 4 },
                "Pivot",
                CellCoord { row: 0, col: 5 },
            )
            .with_name("PivotTableB")
            .with_fields(vec![pf_b])
            .with_data_fields(vec![PivotDataField::new(
                "Sales",
                ConsolidationFunction::Sum,
            )]),
        ),
        &mut rwb,
    )
    .unwrap();
    let id_a = rwb.pivot_tables()[0].id;
    let id_b = rwb.pivot_tables()[1].id;
    let mut rc = ChartSpec::new("Pivot", ChartType::ColumnClustered);
    rc.pivot_source = Some(PivotChartSource {
        pivot_table_id: id_a,
        pivot_name: "PivotTableB".into(),
        fmt_id: 0,
    });
    let r_anchor = AnchorKind::TwoCell {
        from: AnchorPoint::default(),
        to: AnchorPoint {
            col: 5,
            col_off_emu: 0,
            row: 10,
            row_off_emu: 0,
        },
        edit_as: AnchorPlacement::MoveAndSize,
    };
    rh.execute(
        Box::new(CreateChartCommand::new("Pivot", rc, r_anchor)),
        &mut rwb,
    )
    .unwrap();
    rwb.relink_pivot_charts();
    assert_eq!(
        rwb.charts()[0]
            .pivot_source
            .as_ref()
            .unwrap()
            .pivot_table_id,
        id_b
    );
}
