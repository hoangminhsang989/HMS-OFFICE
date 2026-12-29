use hms_excel_core::commands::{
    render_actions_to_python, AddCfRuleCommand, AddDrawingCommand, ApplyColumnFilterCommand,
    BatchCommand, ClearAutoFilterCommand, ClearCfRulesCommand, CommandHistory, CreateChartCommand,
    CreateTableCommand, DeleteDefinedNameCommand, DeleteTableCommand, FreezePanesCommand,
    MacroActionKind, MergeRangeCommand, ProtectSheetCommand, ReplaceAllCommand, ResizeAxisCommand,
    ResizeTableCommand, SetCommentCommand, SetDefinedNameCommand, SetPrintAreaCommand,
    SetPrintTitlesCommand, SetRangeCommand, SetStyleCommand, SheetMutCommand, SortRangeCommand,
    ToggleAutoFilterCommand, UnprotectSheetCommand, UpdatePageSetupCommand,
};
use hms_excel_core::grid::{
    AnchorKind, AnchorPlacement, AnchorPoint, BorderLineStyle, BorderWeight, CellComment,
    CellCoord, CfOperator, CfRuleKind, ChartSpec, ChartType, ConditionalFormatRule, DefinedName,
    DrawingKind, DrawingObject, DxfFill, DxfStyle, FillPattern, FilterColumnRule, PageOrientation,
    PageSetupSpec, PaperSize, PrintTitlesSpec, ShapePreset, ShapeStyle, SheetProtection, SortKey,
    SortOn, SortOrder, SortSpec, StylePatch, Workbook,
};

#[test]
fn test_macro_recorder_lifecycle_protection_and_undo_redo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    assert!(!history.is_macro_recording());
    assert!(history.recorded_macro_actions().is_empty());

    // Pre-recording mutation must not be recorded
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                "Before",
            )),
            &mut wb,
        )
        .unwrap();
    assert!(history.recorded_macro_actions().is_empty());

    // Start recording
    history.start_macro_recording();
    assert!(history.is_macro_recording());

    // Execute two commands
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 1).unwrap(),
                "42",
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 2).unwrap(),
                "=B1*2",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(history.recorded_macro_actions().len(), 2);

    // Undo second command while recording -> pops its recorded action
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(history.recorded_macro_actions().len(), 1);
    assert_eq!(
        history.recorded_macro_actions()[0].target.as_deref(),
        Some("B1")
    );

    // Redo second command while recording -> restores its recorded action
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(history.recorded_macro_actions().len(), 2);
    assert_eq!(
        history.recorded_macro_actions()[1].target.as_deref(),
        Some("C1")
    );

    // Undo group cancelled -> rolled back from recorder too
    history.begin_group("Canceled Group");
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(1, 0).unwrap(),
                "Transient",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(history.recorded_macro_actions().len(), 3);
    assert_eq!(history.cancel_group(&mut wb).unwrap(), 1);
    assert_eq!(history.recorded_macro_actions().len(), 2);

    // Protect sheet and verify rejected edits are NEVER recorded
    history
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection::default(),
            )),
            &mut wb,
        )
        .unwrap();
    let count_after_protect = history.recorded_macro_actions().len();
    assert_eq!(count_after_protect, 3);

    let err = history.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(2, 0).unwrap(),
            "Blocked",
        )),
        &mut wb,
    );
    assert!(err.is_err());
    assert_eq!(history.recorded_macro_actions().len(), count_after_protect);

    let style_err = history.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(0, 0).unwrap(),
            StylePatch::from_json(r#"{"font":{"bold":true}}"#).unwrap(),
        )),
        &mut wb,
    );
    assert!(style_err.is_err());
    assert_eq!(history.recorded_macro_actions().len(), count_after_protect);

    // Stop recording returns runnable Python script
    let script = history.stop_macro_recording();
    assert!(!history.is_macro_recording());
    assert!(script.contains("ws.Range(\"B1\").Value = 42"));
    assert!(script.contains("=B1*2"));
    assert!(!script.contains("Transient"));
    assert!(!script.contains("Blocked"));

    // Clear recorded macro
    history.clear_recorded_macro();
    assert!(history.recorded_macro_actions().is_empty());
}

#[test]
fn test_macro_recorder_covers_all_major_commands_and_python_script_rendering() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    history.start_macro_recording();

    // 1. SetRange + ReplaceAll + Batch
    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![
                    (CellCoord::new(0, 0).unwrap(), "Item".to_string()),
                    (CellCoord::new(0, 1).unwrap(), "Amount".to_string()),
                    (CellCoord::new(1, 0).unwrap(), "Alpha".to_string()),
                    (CellCoord::new(1, 1).unwrap(), "100".to_string()),
                    (CellCoord::new(2, 0).unwrap(), "Beta".to_string()),
                    (CellCoord::new(2, 1).unwrap(), "250".to_string()),
                ],
            )),
            &mut wb,
        )
        .unwrap();

    history
        .execute(
            Box::new(ReplaceAllCommand::new(vec![(
                "Sheet1".to_string(),
                vec![(
                    CellCoord::new(2, 0).unwrap(),
                    "Gamma \"Quoted\"\nLine2".to_string(),
                )],
            )])),
            &mut wb,
        )
        .unwrap();

    // 2. SetStyle (font, fill, borders, alignment, num_format, protection)
    let patch = StylePatch::from_json(
        r##"{
            "font": {"name": "Arial", "size": 12, "bold": true, "italic": true, "underline": "single", "strikethrough": true, "color_rgb": "#1F4E79"},
            "fill": {"pattern": "solid", "fg_rgb": "#FFE699"},
            "borders": {"bottom": {"line_style": "continuous", "weight": "medium", "color_rgb": "#FF0000"}},
            "alignment": {"horizontal": "center", "vertical": "center", "wrap_text": true},
            "num_format": "$#,##0.00",
            "protection": {"locked": false, "hidden": true}
        }"##,
    )
    .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(0, 1).unwrap(),
                patch,
            )),
            &mut wb,
        )
        .unwrap();

    // 3. Merge / Unmerge
    history
        .execute(
            Box::new(MergeRangeCommand::merge(
                "Sheet1",
                CellCoord::new(4, 0).unwrap(),
                CellCoord::new(4, 1).unwrap(),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(MergeRangeCommand::unmerge(
                "Sheet1",
                CellCoord::new(4, 0).unwrap(),
                CellCoord::new(4, 1).unwrap(),
            )),
            &mut wb,
        )
        .unwrap();

    // 4. ResizeAxis
    history
        .execute(
            Box::new(ResizeAxisCommand::row_height("Sheet1", 0, Some(28.0))),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ResizeAxisCommand::col_width("Sheet1", 1, Some(120.0))),
            &mut wb,
        )
        .unwrap();

    // 5. Defined names + Freeze panes
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "TaxRate".to_string(),
                scope: None,
                formula_or_ref: "=0.08".to_string(),
                comment: "Sales tax".to_string(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(DeleteDefinedNameCommand::new("TaxRate", None)),
            &mut wb,
        )
        .unwrap();
    history
        .execute(Box::new(FreezePanesCommand::new("Sheet1", 1, 0)), &mut wb)
        .unwrap();

    // 6. Tables (Create, Resize, Delete)
    history
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(2, 1).unwrap(),
                Some("SalesTbl".to_string()),
                true,
                None,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ResizeTableCommand::new(
                "Sheet1",
                "SalesTbl",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(3, 1).unwrap(),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(DeleteTableCommand::new("Sheet1", "SalesTbl")),
            &mut wb,
        )
        .unwrap();

    // 7. Sort + AutoFilter
    history
        .execute(
            Box::new(SortRangeCommand::new(
                "Sheet1",
                SortSpec {
                    range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 1).unwrap()),
                    has_header: true,
                    case_sensitive: false,
                    keys: vec![SortKey {
                        col_offset: 1,
                        order: SortOrder::Descending,
                        sort_on: SortOn::Values,
                        target_rgb: None,
                        case_sensitive: false,
                        custom_list: None,
                    }],
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 1).unwrap())),
                Some(true),
                None,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Values {
                    values: vec!["Alpha".to_string()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ClearAutoFilterCommand::new("Sheet1", None)),
            &mut wb,
        )
        .unwrap();

    // 8. Conditional Formatting
    let dxf_id = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFCCCC),
            bg_rgb: None,
        }),
        ..DxfStyle::default()
    });
    history
        .execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: vec![(CellCoord::new(1, 1).unwrap(), CellCoord::new(2, 1).unwrap())],
                    priority: 0,
                    stop_if_true: false,
                    kind: CfRuleKind::CellIs {
                        operator: CfOperator::Greater,
                        formula1: "150".to_string(),
                        formula2: None,
                        dxf_id: Some(dxf_id),
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(Box::new(ClearCfRulesCommand::all("Sheet1")), &mut wb)
        .unwrap();

    // 9. Drawings, Comments, Charts
    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                DrawingObject {
                    source: None,
                    id: 0,
                    name: "NoteBox".to_string(),
                    anchor: AnchorKind::Absolute {
                        x_emu: 914400,
                        y_emu: 914400,
                        width_emu: 914400,
                        height_emu: 457200,
                    },
                    z_order: 0,
                    rotation_deg: 0.0,
                    hidden: false,
                    locked: false,
                    kind: DrawingKind::Shape {
                        preset: ShapePreset::Rect,
                        text: "Hello".to_string(),
                        style: ShapeStyle::default(),
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetCommentCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellComment {
                    text: "Header note".to_string(),
                    author: Some("Tester".to_string()),
                },
            )),
            &mut wb,
        )
        .unwrap();
    let mut chart = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    chart.title = Some("Sales".to_string());
    chart.source_range = Some("Sheet1!A1:B3".to_string());
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                chart,
                AnchorKind::TwoCell {
                    from: AnchorPoint {
                        col: 3,
                        col_off_emu: 0,
                        row: 0,
                        row_off_emu: 0,
                    },
                    to: AnchorPoint {
                        col: 8,
                        col_off_emu: 0,
                        row: 12,
                        row_off_emu: 0,
                    },
                    edit_as: AnchorPlacement::MoveAndSize,
                },
            )),
            &mut wb,
        )
        .unwrap();

    // 10. PageSetup, PrintArea, PrintTitles, Sheet Protect/Unprotect
    let ps = PageSetupSpec {
        orientation: PageOrientation::Landscape,
        paper_size: PaperSize::A4,
        ..PageSetupSpec::default()
    };
    history
        .execute(Box::new(UpdatePageSetupCommand::new("Sheet1", ps)), &mut wb)
        .unwrap();
    history
        .execute(
            Box::new(SetPrintAreaCommand::new(
                "Sheet1",
                Some(vec![(
                    CellCoord::new(0, 0).unwrap(),
                    CellCoord::new(2, 1).unwrap(),
                )]),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetPrintTitlesCommand::new(
                "Sheet1",
                PrintTitlesSpec {
                    row_range: Some((0, 0)),
                    col_range: None,
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection::default(),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(UnprotectSheetCommand::new("Sheet1", None)),
            &mut wb,
        )
        .unwrap();

    // 11. Sheet ops (Add, Rename with apostrophe, Delete) + BatchCommand
    history
        .execute(Box::new(SheetMutCommand::add("O'Brien Data")), &mut wb)
        .unwrap();
    history
        .execute(
            Box::new(SheetMutCommand::rename("O'Brien Data", "Data2")),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(BatchCommand::new(
                "Batch",
                vec![Box::new(SetRangeCommand::single(
                    "Data2",
                    CellCoord::new(0, 0).unwrap(),
                    "99",
                ))],
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(Box::new(SheetMutCommand::delete("Data2")), &mut wb)
        .unwrap();

    let actions = history.recorded_macro_actions().to_vec();
    assert!(actions
        .iter()
        .any(|a| matches!(a.kind, MacroActionKind::SetStyle { .. })));
    assert!(actions
        .iter()
        .any(|a| matches!(a.kind, MacroActionKind::CreateTable { .. })));
    assert!(actions
        .iter()
        .any(|a| matches!(a.kind, MacroActionKind::CreateChart { .. })));

    let script = render_actions_to_python(&actions);
    assert!(script.contains("wb = app.ActiveWorkbook"));
    assert!(script.contains(".Font.Bold = True"));
    assert!(script.contains(".Font.Italic = True"));
    assert!(script.contains(".Font.Strikethrough = True"));
    assert!(script.contains(".NumberFormat = \"$#,##0.00\""));
    assert!(script.contains(".Merge()"));
    assert!(script.contains(".UnMerge()"));
    assert!(script.contains("ListObjects.Add"));
    assert!(script.contains(".Sort("));
    assert!(script.contains(".AutoFilter("));
    assert!(script.contains("ChartObjects.Add"));
    assert!(script.contains("PageSetup"));
    assert!(script.contains("O\\'Brien Data") || script.contains("O'Brien Data"));
    assert!(script.contains("\\nLine2"));

    // Verify helper enums referenced without unused import warnings
    let _ = (BorderLineStyle::Continuous, BorderWeight::Medium);
}

#[test]
fn test_macro_recorder_phase8_review_fixes_regression() {
    use hms_excel_core::commands::{
        DeleteChartCommand, MacroAction, ResizeAxisRangeCommand, SetTableColumnTotalCommand,
        UpdateChartCommand,
    };
    use hms_excel_core::grid::{
        CfIconSetType, CfTextOperator, CfTimePeriod, Cfvo, ChartUpdate, CustomFilterCriterion,
        CustomFilterOp, DynamicFilterCriteria, TotalsCalculation,
    };
    use hms_excel_core::{MAX_COLS, MAX_ROWS};

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    history.start_macro_recording();

    // 1. ResizeAxisRangeCommand sparse whole-sheet row height & undo
    history
        .execute(
            Box::new(ResizeAxisRangeCommand::row_height_range(
                "Sheet1",
                0,
                MAX_ROWS - 1,
                Some(25.0),
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(500_000).unwrap(),
        25.0
    );
    assert!(wb.sheet("Sheet1").unwrap().row_heights().len() <= 2);

    // 2. ApplyColumnFilter on custom range B2:D4 (must capture exact range & emit COM args, zero RuleJson)
    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![
                    (CellCoord::new(1, 1).unwrap(), "Dept".to_string()),
                    (CellCoord::new(1, 2).unwrap(), "Amt".to_string()),
                    (CellCoord::new(1, 3).unwrap(), "Flag".to_string()),
                    (CellCoord::new(2, 1).unwrap(), "Sales".to_string()),
                    (CellCoord::new(2, 2).unwrap(), "20".to_string()),
                    (CellCoord::new(2, 3).unwrap(), "A".to_string()),
                    (CellCoord::new(3, 1).unwrap(), "Ops".to_string()),
                    (CellCoord::new(3, 2).unwrap(), "45".to_string()),
                    (CellCoord::new(3, 3).unwrap(), "B".to_string()),
                ],
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((CellCoord::new(1, 1).unwrap(), CellCoord::new(3, 3).unwrap())),
                Some(true),
                None,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                1,
                Some(FilterColumnRule::Custom {
                    criteria: vec![
                        CustomFilterCriterion {
                            op: CustomFilterOp::GreaterEqual,
                            val: "10".to_string(),
                        },
                        CustomFilterCriterion {
                            op: CustomFilterOp::LessEqual,
                            val: "50".to_string(),
                        },
                    ],
                    and_mode: true,
                }),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Dynamic {
                    criteria: DynamicFilterCriteria::AboveAverage,
                    val: None,
                    max_val: None,
                }),
            )),
            &mut wb,
        )
        .unwrap();

    // 3. Table total Sum + Custom formula
    history
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord::new(5, 0).unwrap(),
                CellCoord::new(7, 1).unwrap(),
                Some("SalesTbl".to_string()),
                true,
                Some("TableStyleMedium2".to_string()),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetTableColumnTotalCommand::by_index(
                "Sheet1",
                "SalesTbl",
                0,
                TotalsCalculation::Sum,
                None,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetTableColumnTotalCommand::by_index(
                "Sheet1",
                "SalesTbl",
                1,
                TotalsCalculation::Custom,
                Some("=SUM(B7:B7)*2".to_string()),
            )),
            &mut wb,
        )
        .unwrap();

    // 4. Cross-sheet chart with explicit drawing_name
    history
        .execute(Box::new(SheetMutCommand::add("Data Sheet")), &mut wb)
        .unwrap();
    let mut ch = ChartSpec::new("Sheet1", ChartType::Line);
    ch.title = Some("Trend".to_string());
    ch.source_range = Some("'Data Sheet'!$A$1:$B$3".to_string());
    history
        .execute(
            Box::new(
                CreateChartCommand::new(
                    "Sheet1",
                    ch,
                    AnchorKind::Absolute {
                        x_emu: 0,
                        y_emu: 0,
                        width_emu: 914400,
                        height_emu: 914400,
                    },
                )
                .with_drawing_name("RevChart"),
            ),
            &mut wb,
        )
        .unwrap();
    let cid = wb.charts()[0].id;
    let upd = ChartUpdate {
        title: Some(Some("Trend 2".to_string())),
        ..Default::default()
    };
    history
        .execute(Box::new(UpdateChartCommand::patch(cid, upd)), &mut wb)
        .unwrap();
    history
        .execute(Box::new(DeleteChartCommand::new(cid)), &mut wb)
        .unwrap();

    // 5. All CF rule types in AddCfRuleCommand::describe_macro
    for kind in [
        CfRuleKind::TextRule {
            op: CfTextOperator::ContainsText,
            text: "foo".to_string(),
            dxf_id: None,
        },
        CfRuleKind::TopBottom {
            bottom: false,
            percent: true,
            rank: 15,
            dxf_id: None,
        },
        CfRuleKind::Blanks {
            invert: false,
            dxf_id: None,
        },
        CfRuleKind::Errors {
            invert: true,
            dxf_id: None,
        },
        CfRuleKind::TimePeriod {
            period: CfTimePeriod::Last7Days,
            dxf_id: None,
        },
        CfRuleKind::AboveAverage {
            above: true,
            equal_average: true,
            std_dev: None,
            dxf_id: None,
        },
        CfRuleKind::UniqueDuplicate {
            unique: true,
            dxf_id: None,
        },
        CfRuleKind::DataBar {
            min_cfvo: Cfvo::min(),
            max_cfvo: Cfvo::max(),
            color_rgb: 0x3366CC,
            negative_color_rgb: None,
            gradient: true,
            show_value: true,
            border_color_rgb: None,
        },
        CfRuleKind::ColorScale {
            points: vec![(Cfvo::min(), 0xFF0000), (Cfvo::max(), 0x00FF00)],
        },
        CfRuleKind::IconSet {
            icon_set: CfIconSetType::TrafficLights1_3,
            thresholds: CfIconSetType::TrafficLights1_3.default_thresholds(),
            reverse: false,
            show_value: true,
        },
    ] {
        history
            .execute(
                Box::new(AddCfRuleCommand::new(
                    "Sheet1",
                    ConditionalFormatRule {
                        id: 0,
                        sqref: vec![
                            (CellCoord::new(0, 0).unwrap(), CellCoord::new(4, 0).unwrap()),
                            (CellCoord::new(0, 2).unwrap(), CellCoord::new(4, 2).unwrap()),
                        ],
                        priority: 0,
                        stop_if_true: false,
                        kind,
                    },
                )),
                &mut wb,
            )
            .unwrap();
    }

    let script = history.stop_macro_recording();
    assert!(
        !script.contains("RuleJson="),
        "unexpected RuleJson in:\n{script}"
    );
    assert!(
        script.contains("ws.Cells.RowHeight = 25.0"),
        "missing RowHeight in:\n{script}"
    );
    assert!(
        script.contains("ws.Range(\"B2:D4\").AutoFilter(Field=2, Criteria1=\">=10\", Operator=1, Criteria2=\"<=50\")"),
        "missing COM AutoFilter custom range in:\n{script}"
    );
    assert!(
        script.contains("ws.Range(\"B2:D4\").AutoFilter(Field=1, Criteria1=33, Operator=11)"),
        "missing COM AutoFilter dynamic rule in:\n{script}"
    );
    assert!(
        script.contains(".TotalsCalculation = 1"),
        "missing TotalsCalculation = 1 in:\n{script}"
    );
    assert!(
        script.contains(".TotalsCalculation = 9")
            && script.contains(".Total.Formula = \"=SUM(B7:B7)*2\""),
        "missing custom TotalsCalculation in:\n{script}"
    );
    assert!(
        script.contains("co.Name = \"RevChart\""),
        "missing co.Name in:\n{script}"
    );
    assert!(
        script.contains("'Data Sheet'!$A$1:$B$3"),
        "missing cross-sheet source in:\n{script}"
    );
    assert!(
        script.contains("ws.ChartObjects(\"RevChart\").Chart.ChartTitle = \"Trend 2\""),
        "missing named chart update in:\n{script}"
    );
    assert!(
        script.contains("ws.ChartObjects(\"RevChart\").Delete()"),
        "missing named chart delete in:\n{script}"
    );
    assert!(
        script.contains("FormatConditions.AddDatabar("),
        "missing AddDatabar in:\n{script}"
    );
    assert!(
        script.contains("FormatConditions.AddColorScale("),
        "missing AddColorScale in:\n{script}"
    );
    assert!(
        script.contains("FormatConditions.AddIconSetCondition("),
        "missing AddIconSetCondition in:\n{script}"
    );
    assert!(
        script.contains("Type=9, Operator=0, Formula1=\"foo\""),
        "missing text CF in:\n{script}"
    );

    // 6. MoveSheet forward & backward rendering
    let move_script = render_actions_to_python(&[
        MacroAction::new(
            MacroActionKind::MoveSheet {
                sheet: "S1".to_string(),
                old_index: 0,
                new_index: 2,
            },
            Some("S1".to_string()),
            None,
            "Forward",
        ),
        MacroAction::new(
            MacroActionKind::MoveSheet {
                sheet: "S3".to_string(),
                old_index: 2,
                new_index: 0,
            },
            Some("S3".to_string()),
            None,
            "Backward",
        ),
    ]);
    assert!(move_script.contains("wb.Worksheets(\"S1\").Move(After=wb.Worksheets(3))"));
    assert!(move_script.contains("wb.Worksheets(\"S3\").Move(Before=wb.Worksheets(1))"));
    assert_eq!(wb.sheet("Sheet1").unwrap().col_widths().len(), 0);
    let _ = MAX_COLS;
}

#[test]
fn test_update_cf_rule_records_real_format_conditions_mutations() {
    use hms_excel_core::commands::UpdateCfRuleCommand;
    use hms_excel_core::grid::{Cfvo, DxfFont};

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let sq = vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(4, 0).unwrap())];
    history
        .execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: sq.clone(),
                    priority: 0,
                    stop_if_true: false,
                    kind: CfRuleKind::CellIs {
                        operator: CfOperator::Greater,
                        formula1: "10".to_string(),
                        formula2: None,
                        dxf_id: None,
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: vec![(CellCoord::new(0, 1).unwrap(), CellCoord::new(4, 1).unwrap())],
                    priority: 0,
                    stop_if_true: false,
                    kind: CfRuleKind::DataBar {
                        min_cfvo: Cfvo::min(),
                        max_cfvo: Cfvo::max(),
                        color_rgb: 0x638EC6,
                        negative_color_rgb: None,
                        gradient: true,
                        show_value: true,
                        border_color_rgb: None,
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();

    let id1 = wb.sheet("Sheet1").unwrap().cf_rules()[0].id;
    let id2 = wb.sheet("Sheet1").unwrap().cf_rules()[1].id;
    let dxf_id = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            color_rgb: Some(0xAA0000),
            ..DxfFont::default()
        }),
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0x00FF00),
            bg_rgb: None,
        }),
        ..DxfStyle::default()
    });

    history.start_macro_recording();
    history
        .execute(
            Box::new(UpdateCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: id1,
                    sqref: sq,
                    priority: 2,
                    stop_if_true: true,
                    kind: CfRuleKind::CellIs {
                        operator: CfOperator::GreaterEqual,
                        formula1: "25".to_string(),
                        formula2: None,
                        dxf_id: Some(dxf_id),
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(UpdateCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: id2,
                    sqref: vec![(CellCoord::new(0, 1).unwrap(), CellCoord::new(4, 1).unwrap())],
                    priority: 1,
                    stop_if_true: false,
                    kind: CfRuleKind::DataBar {
                        min_cfvo: Cfvo::min(),
                        max_cfvo: Cfvo::max(),
                        color_rgb: 0x112233,
                        negative_color_rgb: None,
                        gradient: true,
                        show_value: false,
                        border_color_rgb: None,
                    },
                },
            )),
            &mut wb,
        )
        .unwrap();
    let script = history.stop_macro_recording();
    assert!(
        !script.contains("# Update conditional format rule"),
        "got stub:\n{script}"
    );
    assert!(
        script.contains("ws.Range(\"A1:A5\").FormatConditions(1)"),
        "missing FC(1):\n{script}"
    );
    assert!(
        script.contains("fc.Operator = 7"),
        "missing Operator:\n{script}"
    );
    assert!(
        script.contains("fc.Formula1 = \"25\""),
        "missing Formula1:\n{script}"
    );
    assert!(
        script.contains("fc.Priority = 2"),
        "missing Priority:\n{script}"
    );
    assert!(
        script.contains("fc.StopIfTrue = True"),
        "missing StopIfTrue:\n{script}"
    );
    assert!(
        script.contains("fc.Font.Bold = True"),
        "missing Font.Bold:\n{script}"
    );
    assert!(
        script.contains("fc.Interior.Color = "),
        "missing Interior.Color:\n{script}"
    );
    assert!(
        script.contains("ws.Range(\"B1:B5\").FormatConditions(2)"),
        "missing FC(2):\n{script}"
    );
    assert!(
        script.contains("fc.BarColor.Color = "),
        "missing BarColor:\n{script}"
    );
    assert!(
        script.contains("fc.ShowValue = False"),
        "missing ShowValue:\n{script}"
    );
}

#[test]
fn test_macro_recorder_resets_baseline_on_clear_undo_redo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Two pre-recording commands raise undo depth to 2
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                "Pre1",
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 1).unwrap(),
                "Pre2",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(history.undo_len(), 2);

    // Start recording (base_undo_depth = 2), then execute one recorded edit
    history.start_macro_recording();
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(1, 0).unwrap(),
                "BeforeBulk",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(history.recorded_macro_actions().len(), 1);

    // Simulate set_cells_bulk clearing undo/redo history while recording remains active
    wb.set_cells_bulk("Sheet1", &[(2, 0, "BulkCell")]).unwrap();
    history.clear_undo_redo();
    assert_eq!(history.undo_len(), 0);
    assert!(history.is_macro_recording());
    assert_eq!(history.recorded_macro_actions().len(), 1);

    // New recorded edit after bulk clear sits at undo depth 1
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(3, 0).unwrap(),
                "AfterBulk",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(history.recorded_macro_actions().len(), 2);

    // Undoing post-bulk edit MUST pop "AfterBulk" from recorded actions while preserving "BeforeBulk"
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(history.recorded_macro_actions().len(), 1);
    assert_eq!(
        history.recorded_macro_actions()[0].target.as_deref(),
        Some("A2")
    );

    // Redoing restores "AfterBulk"
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(history.recorded_macro_actions().len(), 2);
    assert_eq!(
        history.recorded_macro_actions()[1].target.as_deref(),
        Some("A4")
    );
}
