use hms_excel_core::commands::{
    AddDaxCalcColumnCommand, AddRelationshipCommand, CommandHistory, CreatePivotTableCommand,
    ImportDataModelTableCommand, RemoveDataModelTableCommand, RemoveDaxMeasureCommand,
    RemoveRelationshipCommand, SetDaxMeasureCommand, SheetMutCommand,
};
use hms_excel_core::grid::{
    CellCoord, CellValue, DataModelRelationship, DataModelTable, DataModelValue, DaxMeasure,
    PivotDataField, PivotFieldOrientation, PivotFieldSpec, PivotTableSourceType, Workbook,
    HMS_DATA_MODEL_PART,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};

fn approx_eq(a: f64, b: f64) {
    assert!((a - b).abs() < 1e-6, "expected {b}, got {a}");
}

fn seed_star_schema_workbook() -> (Workbook, CommandHistory) {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "FactSales").unwrap();
    let mut hist = CommandHistory::new();
    hist.execute(Box::new(SheetMutCommand::add("DimProduct")), &mut wb)
        .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("DimCustomer")), &mut wb)
        .unwrap();

    // FactSales: A1:D6
    let fact = [
        ("OrderId", "ProdId", "CustId", "Qty", "Price"),
        ("1", "P1", "C1", "2", "50"),
        ("2", "P2", "C1", "1", "120"),
        ("3", "P1", "C2", "3", "50"),
        ("4", "P3", "C2", "5", "20"),
        ("5", "P2", "C3", "2", "120"),
    ];
    for (r, (oid, pid, cid, qty, price)) in fact.iter().enumerate() {
        wb.set_cell_input("FactSales", r as u32, 0, oid).unwrap();
        wb.set_cell_input("FactSales", r as u32, 1, pid).unwrap();
        wb.set_cell_input("FactSales", r as u32, 2, cid).unwrap();
        wb.set_cell_input("FactSales", r as u32, 3, qty).unwrap();
        wb.set_cell_input("FactSales", r as u32, 4, price).unwrap();
    }

    // DimProduct: A1:C4
    let prods = [
        ("ProdId", "Category", "UnitCost"),
        ("P1", "Audio", "30"),
        ("P2", "Video", "70"),
        ("P3", "Cables", "8"),
    ];
    for (r, (pid, cat, cost)) in prods.iter().enumerate() {
        wb.set_cell_input("DimProduct", r as u32, 0, pid).unwrap();
        wb.set_cell_input("DimProduct", r as u32, 1, cat).unwrap();
        wb.set_cell_input("DimProduct", r as u32, 2, cost).unwrap();
    }

    // DimCustomer: A1:B4
    let custs = [
        ("CustId", "Region"),
        ("C1", "East"),
        ("C2", "West"),
        ("C3", "East"),
    ];
    for (r, (cid, reg)) in custs.iter().enumerate() {
        wb.set_cell_input("DimCustomer", r as u32, 0, cid).unwrap();
        wb.set_cell_input("DimCustomer", r as u32, 1, reg).unwrap();
    }

    hist.execute(
        Box::new(ImportDataModelTableCommand::from_range(
            "FactSales",
            "FactSales",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(5, 4).unwrap(),
            true,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ImportDataModelTableCommand::from_range(
            "DimProduct",
            "DimProduct",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 2).unwrap(),
            true,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ImportDataModelTableCommand::from_range(
            "DimCustomer",
            "DimCustomer",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 1).unwrap(),
            true,
        )),
        &mut wb,
    )
    .unwrap();

    hist.execute(
        Box::new(AddRelationshipCommand::new(DataModelRelationship {
            from_table: "FactSales".into(),
            from_column: "ProdId".into(),
            to_table: "DimProduct".into(),
            to_column: "ProdId".into(),
            active: true,
        })),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(AddRelationshipCommand::new(DataModelRelationship {
            from_table: "FactSales".into(),
            from_column: "CustId".into(),
            to_table: "DimCustomer".into(),
            to_column: "CustId".into(),
            active: true,
        })),
        &mut wb,
    )
    .unwrap();

    (wb, hist)
}

#[test]
fn test_relationship_unique_key_and_cycle_validation() {
    let mut wb = Workbook::new();
    let tbl_dup = DataModelTable::new(
        "DupDim",
        vec!["Key".into(), "Label".into()],
        vec![
            vec![
                DataModelValue::Text("A".into()),
                DataModelValue::Number(1.0),
            ],
            vec![
                DataModelValue::Text("A".into()),
                DataModelValue::Number(2.0),
            ],
        ],
        None,
        None,
    )
    .unwrap();
    let tbl_fact = DataModelTable::new(
        "Facts",
        vec!["Key".into(), "Val".into()],
        vec![vec![
            DataModelValue::Text("A".into()),
            DataModelValue::Number(10.0),
        ]],
        None,
        None,
    )
    .unwrap();
    wb.data_model_mut().upsert_table(tbl_dup).unwrap();
    wb.data_model_mut().upsert_table(tbl_fact).unwrap();

    let err = wb
        .data_model_mut()
        .add_relationship(DataModelRelationship {
            from_table: "Facts".into(),
            from_column: "Key".into(),
            to_table: "DupDim".into(),
            to_column: "Key".into(),
            active: true,
        })
        .unwrap_err();
    assert!(err.to_string().contains("unique"));

    // Cycle check: A -> B, B -> A rejected
    let tbl_a = DataModelTable::new(
        "A",
        vec!["Id".into()],
        vec![vec![DataModelValue::Number(1.0)]],
        None,
        None,
    )
    .unwrap();
    let tbl_b = DataModelTable::new(
        "B",
        vec!["Id".into()],
        vec![vec![DataModelValue::Number(1.0)]],
        None,
        None,
    )
    .unwrap();
    wb.data_model_mut().upsert_table(tbl_a).unwrap();
    wb.data_model_mut().upsert_table(tbl_b).unwrap();
    wb.data_model_mut()
        .add_relationship(DataModelRelationship {
            from_table: "A".into(),
            from_column: "Id".into(),
            to_table: "B".into(),
            to_column: "Id".into(),
            active: true,
        })
        .unwrap();
    let cyc = wb
        .data_model_mut()
        .add_relationship(DataModelRelationship {
            from_table: "B".into(),
            from_column: "Id".into(),
            to_table: "A".into(),
            to_column: "Id".into(),
            active: true,
        })
        .unwrap_err();
    assert!(cyc.to_string().contains("cycle") || cyc.to_string().contains("ambiguous"));
}

#[test]
fn test_dax_functions_calc_columns_and_measures() {
    let (mut wb, mut hist) = seed_star_schema_workbook();

    // Calculated column using RELATED across M:1 relationship
    hist.execute(
        Box::new(AddDaxCalcColumnCommand::new(
            "FactSales",
            "LineProfit",
            "FactSales[Qty] * (FactSales[Price] - RELATED(DimProduct[UnitCost]))",
        )),
        &mut wb,
    )
    .unwrap();

    // Verify row profits:
    // Row0 P1: 2 * (50 - 30) = 40
    // Row1 P2: 1 * (120 - 70) = 50
    // Row2 P1: 3 * (50 - 30) = 60
    // Row3 P3: 5 * (20 - 8) = 60
    // Row4 P2: 2 * (120 - 70) = 100
    // Total Profit = 310, Total Revenue = 2*50 + 1*120 + 3*50 + 5*20 + 2*120 = 100+120+150+100+240 = 710
    let fact = wb.data_model().table("FactSales").unwrap();
    approx_eq(fact.get(0, "LineProfit").unwrap().as_f64().unwrap(), 40.0);
    approx_eq(fact.get(4, "LineProfit").unwrap().as_f64().unwrap(), 100.0);

    for m in [
        DaxMeasure {
            name: "Total Revenue".into(),
            table: "FactSales".into(),
            expression: "SUMX(FactSales, FactSales[Qty] * FactSales[Price])".into(),
            num_format: Some("$#,##0".into()),
        },
        DaxMeasure {
            name: "Total Profit".into(),
            table: "FactSales".into(),
            expression: "SUM(FactSales[LineProfit])".into(),
            num_format: Some("$#,##0".into()),
        },
        DaxMeasure {
            name: "Profit Margin".into(),
            table: "FactSales".into(),
            expression: "VAR rev = [Total Revenue] VAR prof = [Total Profit] RETURN DIVIDE(prof, rev, 0)".into(),
            num_format: Some("0.0%".into()),
        },
        DaxMeasure {
            name: "All Regions Revenue".into(),
            table: "FactSales".into(),
            expression: "CALCULATE([Total Revenue], ALL(DimCustomer[Region]))".into(),
            num_format: None,
        },
        DaxMeasure {
            name: "Revenue Share".into(),
            table: "FactSales".into(),
            expression: "DIVIDE([Total Revenue], [All Regions Revenue])".into(),
            num_format: None,
        },
        DaxMeasure {
            name: "Distinct Buyers".into(),
            table: "FactSales".into(),
            expression: "DISTINCTCOUNT(FactSales[CustId])".into(),
            num_format: None,
        },
        DaxMeasure {
            name: "East High Orders".into(),
            table: "FactSales".into(),
            expression: "CALCULATE(COUNTROWS(FactSales), DimCustomer[Region] = \"East\", FILTER(FactSales, FactSales[Qty] >= 2))".into(),
            num_format: None,
        },
    ] {
        hist.execute(Box::new(SetDaxMeasureCommand::new(m)), &mut wb)
            .unwrap();
    }

    let rev = wb
        .data_model()
        .evaluate_measure("Total Revenue", &[])
        .unwrap();
    approx_eq(rev.as_f64().unwrap(), 710.0);

    let prof = wb
        .data_model()
        .evaluate_measure("Total Profit", &[])
        .unwrap();
    approx_eq(prof.as_f64().unwrap(), 310.0);

    let margin = wb
        .data_model()
        .evaluate_measure("Profit Margin", &[])
        .unwrap();
    approx_eq(margin.as_f64().unwrap(), 310.0 / 710.0);

    let east_filter = vec![(
        "DimCustomer".to_string(),
        "Region".to_string(),
        vec![DataModelValue::Text("East".into())],
    )];
    // East orders: Order1 (100), Order2 (120), Order5 (240) => 460; buyers C1, C3 => 2
    let east_rev = wb
        .data_model()
        .evaluate_measure("Total Revenue", &east_filter)
        .unwrap();
    approx_eq(east_rev.as_f64().unwrap(), 460.0);

    let share = wb
        .data_model()
        .evaluate_measure("Revenue Share", &east_filter)
        .unwrap();
    approx_eq(share.as_f64().unwrap(), 460.0 / 710.0);

    let buyers = wb
        .data_model()
        .evaluate_measure("Distinct Buyers", &east_filter)
        .unwrap();
    approx_eq(buyers.as_f64().unwrap(), 2.0);

    let east_high = wb
        .data_model()
        .evaluate_measure("East High Orders", &[])
        .unwrap();
    approx_eq(east_high.as_f64().unwrap(), 2.0); // Order1 (Qty=2) + Order5 (Qty=2)

    // Conditional + scalar functions
    let sw = wb
        .data_model()
        .evaluate_dax(
            "IF([Total Revenue] > 700, ROUND([Profit Margin] * 100, 1), 0)",
            Some("FactSales"),
            &[],
        )
        .unwrap();
    approx_eq(
        sw.as_f64().unwrap(),
        ((310.0_f64 / 710.0) * 1000.0).round() / 10.0,
    );
}

#[test]
fn test_star_schema_pivot_table_dax_undo_and_ooxml_roundtrip() {
    let (mut wb, mut hist) = seed_star_schema_workbook();
    hist.execute(
        Box::new(SetDaxMeasureCommand::new(DaxMeasure {
            name: "Total Revenue".into(),
            table: "FactSales".into(),
            expression: "SUMX(FactSales, FactSales[Qty] * FactSales[Price])".into(),
            num_format: Some("$#,##0".into()),
        })),
        &mut wb,
    )
    .unwrap();

    hist.execute(Box::new(SheetMutCommand::add("ModelPivot")), &mut wb)
        .unwrap();

    let f_cat = PivotFieldSpec::new("DimProduct[Category]", PivotFieldOrientation::RowField);
    let f_reg = PivotFieldSpec::new("DimCustomer[Region]", PivotFieldOrientation::ColumnField);
    let df_rev = PivotDataField::new_measure("Total Revenue");

    let cmd = CreatePivotTableCommand::from_data_model(
        "FactSales",
        "ModelPivot",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_name("StarPivot")
    .with_fields(vec![f_cat, f_reg])
    .with_data_fields(vec![df_rev]);

    hist.execute(Box::new(cmd), &mut wb).unwrap();
    assert_eq!(wb.pivot_tables().len(), 1);
    assert_eq!(wb.pivot_caches().len(), 1);
    assert_eq!(
        wb.pivot_caches()[0].source_type,
        PivotTableSourceType::External
    );
    assert_eq!(
        wb.pivot_caches()[0].source_model_table.as_deref(),
        Some("FactSales")
    );

    // Check materialized table values on ModelPivot!
    // Row categories sorted alphabetically: Audio, Cables, Video, Grand Total
    // Col regions sorted alphabetically: East, West, Grand Total
    // Audio: East=100, West=150, Total=250
    // Cables: East=Empty, West=100, Total=100
    // Video: East=360, West=Empty, Total=360
    // Grand Total: East=460, West=250, GrandTotal=710
    assert_eq!(
        wb.get_cell_value("ModelPivot", 2, 0).unwrap(),
        CellValue::Text("Audio".into())
    );
    approx_eq(
        match wb.get_cell_value("ModelPivot", 2, 1).unwrap() {
            CellValue::Number(v) => v,
            other => panic!("expected East/Audio revenue, got {other:?}"),
        },
        100.0,
    );
    approx_eq(
        match wb.get_cell_value("ModelPivot", 4, 3).unwrap() {
            CellValue::Number(v) => v,
            other => panic!("expected Video Total, got {other:?}"),
        },
        360.0,
    );
    approx_eq(
        match wb.get_cell_value("ModelPivot", 5, 3).unwrap() {
            CellValue::Number(v) => v,
            other => panic!("expected Grand Total, got {other:?}"),
        },
        710.0,
    );

    // Save to XLSX and confirm Data Model XML lives in HMS_DATA_MODEL_PART and round-trips cleanly
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let loaded = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(loaded.data_model().tables.len(), 3);
    assert_eq!(loaded.data_model().relationships.len(), 2);
    assert_eq!(loaded.data_model().measures.len(), 1);
    assert_eq!(loaded.pivot_caches().len(), 1);
    assert_eq!(
        loaded.pivot_caches()[0].source_model_table.as_deref(),
        Some("FactSales")
    );
    let rev_loaded = loaded
        .data_model()
        .evaluate_measure("Total Revenue", &[])
        .unwrap();
    approx_eq(rev_loaded.as_f64().unwrap(), 710.0);

    // Reserved path cannot be overwritten via raw set_custom_part
    let mut wb_sec = wb.clone();
    assert!(wb_sec
        .set_custom_part(HMS_DATA_MODEL_PART, b"<bad/>".to_vec(), None, None)
        .is_err());

    // Undo / redo on Data Model operations
    hist.execute(
        Box::new(RemoveRelationshipCommand::new(
            "FactSales",
            "CustId",
            "DimCustomer",
            "CustId",
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.data_model().relationships.len(), 1);
    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.data_model().relationships.len(), 2);
    hist.redo(&mut wb).unwrap();
    assert_eq!(wb.data_model().relationships.len(), 1);
    hist.undo(&mut wb).unwrap();

    hist.execute(
        Box::new(RemoveDaxMeasureCommand::new("Total Revenue")),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.data_model().measures.len(), 0);
    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.data_model().measures.len(), 1);

    hist.execute(
        Box::new(RemoveDataModelTableCommand::new("DimCustomer")),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.data_model().tables.len(), 2);
    assert_eq!(wb.data_model().relationships.len(), 1); // cascading cleanup verified!
    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.data_model().tables.len(), 3);
    assert_eq!(wb.data_model().relationships.len(), 2);
}

#[test]
fn test_phase10c_review_blocker_regressions() {
    use hms_excel_core::commands::{CreatePivotSlicerCommand, ToggleSlicerSelectionCommand};
    use hms_excel_core::grid::{AnchorKind, ChartType, DataModel};

    // 1. ChartType::parse_flexible distinguishes 3D stacked 100%
    assert_eq!(
        ChartType::parse_flexible("column_3d_stacked100").unwrap(),
        ChartType::Column3DStacked100
    );

    // 2. Re-upserting a non-last table preserves its calculated columns on THAT table
    let mut wb = Workbook::new();
    let t_sales = DataModelTable::new(
        "Sales",
        vec!["Qty".into()],
        vec![
            vec![DataModelValue::Number(4.0)],
            vec![DataModelValue::Number(-9.0)],
        ],
        None,
        None,
    )
    .unwrap();
    let t_last = DataModelTable::new(
        "LastTbl",
        vec!["Id".into()],
        vec![vec![DataModelValue::Number(1.0)]],
        None,
        None,
    )
    .unwrap();
    let dm = wb.data_model_mut();
    dm.upsert_table(t_sales).unwrap();
    dm.upsert_table(t_last).unwrap();
    dm.add_calculated_column("Sales", "SafeSqrt", "SQRT(Sales[Qty])")
        .unwrap();
    assert_eq!(
        dm.table("Sales").unwrap().get(1, "SafeSqrt"),
        Some(&DataModelValue::Error("#NUM!".into()))
    );
    // Re-import Sales (not the last table) without SafeSqrt; it must stay on Sales, not jump to LastTbl
    let t_sales_v2 = DataModelTable::new(
        "Sales",
        vec!["Qty".into()],
        vec![
            vec![DataModelValue::Number(16.0)],
            vec![DataModelValue::Number(-1.0)],
        ],
        None,
        None,
    )
    .unwrap();
    dm.upsert_table(t_sales_v2).unwrap();
    assert_eq!(
        dm.table("Sales").unwrap().get(0, "SafeSqrt"),
        Some(&DataModelValue::Number(4.0))
    );
    assert_eq!(
        dm.table("Sales").unwrap().get(1, "SafeSqrt"),
        Some(&DataModelValue::Error("#NUM!".into()))
    );
    assert!(dm
        .table("LastTbl")
        .unwrap()
        .column_index("SafeSqrt")
        .is_none());

    // 3. 0-arg scalar DAX functions & unterminated quote return Err instead of panicking
    for bad in [
        "ISBLANK()",
        "ROUND()",
        "ABS()",
        "SQRT()",
        "'Unterminated[Col]",
    ] {
        assert!(
            dm.evaluate_dax(bad, Some("Sales"), &[]).is_err(),
            "expected Err for {bad}"
        );
    }

    // 4. NaN/Error in calc column round-trips safely via OOXML XML, while corrupt model XML fails loud
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let loaded = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(
        loaded
            .data_model()
            .table("Sales")
            .unwrap()
            .get(1, "SafeSqrt"),
        Some(&DataModelValue::Error("#NUM!".into()))
    );
    assert!(DataModel::from_xml_bytes(b"<not valid model xml").is_err());

    // 5. Row axis filter & multi-value slicer on same field intersect rather than overwrite
    let mut wb2 = Workbook::new();
    let mut hist2 = CommandHistory::new();
    let orders = DataModelTable::new(
        "Orders",
        vec!["Region".into(), "Rev".into()],
        vec![
            vec![
                DataModelValue::Text("East".into()),
                DataModelValue::Number(100.0),
            ],
            vec![
                DataModelValue::Text("West".into()),
                DataModelValue::Number(250.0),
            ],
            vec![
                DataModelValue::Text("North".into()),
                DataModelValue::Number(400.0),
            ],
        ],
        None,
        None,
    )
    .unwrap();
    wb2.data_model_mut().upsert_table(orders).unwrap();
    wb2.data_model_mut()
        .upsert_measure(DaxMeasure {
            name: "SumRev".into(),
            table: "Orders".into(),
            expression: "SUM(Orders[Rev])".into(),
            num_format: Some("#,##0".into()),
        })
        .unwrap();
    hist2
        .execute(Box::new(SheetMutCommand::add("Out")), &mut wb2)
        .unwrap();
    let pt_cmd =
        CreatePivotTableCommand::from_data_model("Orders", "Out", CellCoord::new(0, 0).unwrap())
            .with_name("PV_Overlap")
            .with_fields(vec![PivotFieldSpec::new(
                "Region",
                PivotFieldOrientation::RowField,
            )])
            .with_data_fields(vec![PivotDataField::new_measure("SumRev")]);
    hist2.execute(Box::new(pt_cmd), &mut wb2).unwrap();
    let cid = wb2.pivot_caches()[0].id;
    let pid = wb2.pivot_tables()[0].id;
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
    .with_target_pivots(vec![pid]);
    hist2.execute(Box::new(sc_cmd), &mut wb2).unwrap();
    let sid = wb2.pivot_slicers()[0].id;
    // Toggle off "East" so slicer selects {West, North} (2 items); toggling twice or starting multi-select:
    // Verify toggling "North" leaves East=100, West=250 (if single-select clears others, test multi-select via ctrl=true)
    hist2
        .execute(
            Box::new(ToggleSlicerSelectionCommand::toggle(sid, "East", false)),
            &mut wb2,
        )
        .unwrap();
    hist2
        .execute(
            Box::new(ToggleSlicerSelectionCommand::toggle(sid, "West", true)),
            &mut wb2,
        )
        .unwrap();
    // Now slicer selects {East, West} (2 items!). Row 1 = East -> 100.0 (not 350!), Row 2 = West -> 250.0, Grand Total -> 350.0
    assert_eq!(
        wb2.get_cell_value("Out", 1, 0).unwrap(),
        CellValue::Text("East".into())
    );
    assert_eq!(
        wb2.get_cell_value("Out", 1, 1).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb2.get_cell_value("Out", 2, 0).unwrap(),
        CellValue::Text("West".into())
    );
    assert_eq!(
        wb2.get_cell_value("Out", 2, 1).unwrap(),
        CellValue::Number(250.0)
    );
    assert_eq!(
        wb2.get_cell_value("Out", 3, 1).unwrap(),
        CellValue::Number(350.0)
    );
}
