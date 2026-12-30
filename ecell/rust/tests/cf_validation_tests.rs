use std::io::{Cursor, Read};

use hms_excel_core::commands::{
    AddCfRuleCommand, ClearCfRulesCommand, CommandHistory, DeleteCfRuleCommand,
    ReorderCfRulesCommand, UpdateCfRuleCommand,
};
use hms_excel_core::format::today_serial;
use hms_excel_core::grid::{
    evaluate_cf_viewport, BorderLineStyle, BorderWeight, CellCoord, CfIconSetType, CfOperator,
    CfRuleKind, CfTextOperator, CfTimePeriod, CfType, Cfvo, CfvoType, ConditionalFormatRule,
    DxfBorderEdge, DxfBorders, DxfFill, DxfFont, DxfStyle, FillPattern, UnderlineStyle, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use hms_excel_core::MAX_ROWS;
use zip::ZipArchive;

fn read_zip_entry(zip_bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let mut file = archive.by_name(name).unwrap();
    let mut s = String::new();
    file.read_to_string(&mut s).unwrap();
    s
}

#[test]
fn test_cf_typelib_enums_and_dxf_interning() {
    assert_eq!(CfType::CellValue.to_typelib_i32(), 1);
    assert_eq!(CfType::Expression.to_typelib_i32(), 2);
    assert_eq!(CfType::ColorScale.to_typelib_i32(), 3);
    assert_eq!(CfType::DataBar.to_typelib_i32(), 4);
    assert_eq!(CfType::Top10.to_typelib_i32(), 5);
    assert_eq!(CfType::IconSets.to_typelib_i32(), 6);
    assert_eq!(CfType::UniqueValues.to_typelib_i32(), 8);
    assert_eq!(CfType::TextString.to_typelib_i32(), 9);
    assert_eq!(CfType::Blanks.to_typelib_i32(), 10);
    assert_eq!(CfType::TimePeriod.to_typelib_i32(), 11);
    assert_eq!(CfType::AboveAverage.to_typelib_i32(), 12);
    assert_eq!(CfType::NoBlanks.to_typelib_i32(), 13);
    assert_eq!(CfType::Errors.to_typelib_i32(), 16);
    assert_eq!(CfType::NoErrors.to_typelib_i32(), 17);

    assert_eq!(CfOperator::Between.to_typelib_i32(), 1);
    assert_eq!(CfOperator::NotBetween.to_typelib_i32(), 2);
    assert_eq!(CfOperator::Equal.to_typelib_i32(), 3);
    assert_eq!(CfOperator::NotEqual.to_typelib_i32(), 4);
    assert_eq!(CfOperator::Greater.to_typelib_i32(), 5);
    assert_eq!(CfOperator::Less.to_typelib_i32(), 6);
    assert_eq!(CfOperator::GreaterEqual.to_typelib_i32(), 7);
    assert_eq!(CfOperator::LessEqual.to_typelib_i32(), 8);

    assert_eq!(CfIconSetType::Arrows3.to_typelib_i32(), 1);
    assert_eq!(CfIconSetType::TrafficLights1_3.to_typelib_i32(), 4);
    assert_eq!(CfIconSetType::Rating4.to_typelib_i32(), 12);
    assert_eq!(CfIconSetType::Quarters5.to_typelib_i32(), 17);

    assert_eq!(CfvoType::Num.to_typelib_i32(), 0);
    assert_eq!(CfvoType::Min.to_typelib_i32(), 1);
    assert_eq!(CfvoType::Max.to_typelib_i32(), 2);
    assert_eq!(CfvoType::Percent.to_typelib_i32(), 3);
    assert_eq!(CfvoType::Formula.to_typelib_i32(), 4);
    assert_eq!(CfvoType::Percentile.to_typelib_i32(), 5);
    assert_eq!(CfvoType::AutoMin.to_typelib_i32(), 6);
    assert_eq!(CfvoType::AutoMax.to_typelib_i32(), 7);

    let mut wb = Workbook::new();
    let dxf1 = DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            italic: Some(false),
            underline: Some(UnderlineStyle::Single),
            strikethrough: Some(true),
            color_rgb: Some(0x9C0006),
            ..Default::default()
        }),
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFC7CE),
            bg_rgb: None,
        }),
        borders: Some(DxfBorders {
            left: Some(DxfBorderEdge {
                line_style: Some(BorderLineStyle::Continuous),
                weight: Some(BorderWeight::Thin),
                color_rgb: Some(0xFF0000),
            }),
            ..Default::default()
        }),
        num_fmt: Some("0.00".to_string()),
    };
    let id_a = wb.intern_dxf(dxf1.clone());
    let id_b = wb.intern_dxf(dxf1.clone());
    assert_eq!(id_a, 0);
    assert_eq!(id_b, 0);
    assert_eq!(wb.get_dxf(0), Some(&dxf1));
    assert_eq!(wb.dxfs().len(), 1);
}

#[test]
fn test_cf_cell_is_expression_text_blanks_errors_and_time_period() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Seed numeric, text, blank, error, and date serial cells
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "25").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "50").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "75").unwrap();

    // Reference column B for expression shifting
    wb.set_cell_input("Sheet1", 0, 1, "20").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "20").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "60").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "70").unwrap();

    // Text column C
    wb.set_cell_input("Sheet1", 0, 2, "Apple").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "Apricot").unwrap();
    wb.set_cell_input("Sheet1", 2, 2, "Banana").unwrap();
    wb.set_cell_input("Sheet1", 3, 2, "Cherry").unwrap();

    // Blanks & Errors column D: D1=ok, D2=empty, D3==1/0, D4="   "
    wb.set_cell_input("Sheet1", 0, 3, "ok").unwrap();
    wb.set_cell_input("Sheet1", 2, 3, "=1/0").unwrap();
    wb.set_cell_input("Sheet1", 3, 3, "   ").unwrap();

    // Dates column E
    let today = today_serial(false);
    wb.set_cell_input("Sheet1", 0, 4, &today.to_string())
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 4, &(today - 1).to_string())
        .unwrap();
    wb.set_cell_input("Sheet1", 2, 4, &(today + 1).to_string())
        .unwrap();
    wb.set_cell_input("Sheet1", 3, 4, &(today - 5).to_string())
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 4, &(today - 20).to_string())
        .unwrap();

    let dxf_red = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFC7CE),
            bg_rgb: None,
        }),
        ..Default::default()
    });
    let dxf_bold = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            color_rgb: Some(0x006100),
            ..Default::default()
        }),
        ..Default::default()
    });
    let dxf_blue = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xBDD7EE),
            bg_rgb: None,
        }),
        ..Default::default()
    });

    // CellIs Between [20, 60] on A1:A4
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 0).unwrap())],
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Between,
                    formula1: "20".to_string(),
                    formula2: Some("60".to_string()),
                    dxf_id: Some(dxf_red),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // Relative expression: =A1>B1 on A1:A4 (anchor A1)
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 0).unwrap())],
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::Expression {
                    formula: "=A1>B1".to_string(),
                    dxf_id: Some(dxf_bold),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // TextRule BeginsWith "ap" on C1:C4
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 2).unwrap(), CellCoord::new(3, 2).unwrap())],
                priority: 3,
                stop_if_true: false,
                kind: CfRuleKind::TextRule {
                    op: CfTextOperator::BeginsWith,
                    text: "ap".to_string(),
                    dxf_id: Some(dxf_blue),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // Blanks on D1:D4
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 3).unwrap(), CellCoord::new(3, 3).unwrap())],
                priority: 4,
                stop_if_true: false,
                kind: CfRuleKind::Blanks {
                    invert: false,
                    dxf_id: Some(dxf_blue),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // Errors on D1:D4
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 3).unwrap(), CellCoord::new(3, 3).unwrap())],
                priority: 5,
                stop_if_true: false,
                kind: CfRuleKind::Errors {
                    invert: false,
                    dxf_id: Some(dxf_red),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // TimePeriod Last7Days on E1:E5
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 4).unwrap(), CellCoord::new(4, 4).unwrap())],
                priority: 6,
                stop_if_true: false,
                kind: CfRuleKind::TimePeriod {
                    period: CfTimePeriod::Last7Days,
                    dxf_id: Some(dxf_bold),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    let visuals = evaluate_cf_viewport(&wb, "Sheet1", 0, 0, 5, 5).unwrap();
    // A1=10: not between 20..60, 10>20 false -> none
    assert!(!visuals.contains_key(&(0, 0)));
    // A2=25: between 20..60 (red) AND 25>20 (bold green font) -> both layered!
    let a2 = visuals.get(&(1, 0)).unwrap();
    assert_eq!(a2.fill_fg_rgb, Some(0xFFC7CE));
    assert_eq!(a2.font_bold, Some(true));
    assert_eq!(a2.font_color_rgb, Some(0x006100));
    // A3=50: between 20..60 (red), 50>60 false
    assert_eq!(visuals.get(&(2, 0)).unwrap().fill_fg_rgb, Some(0xFFC7CE));
    assert_eq!(visuals.get(&(2, 0)).unwrap().font_bold, None);
    // A4=75: 75>70 true -> bold
    assert_eq!(visuals.get(&(3, 0)).unwrap().font_bold, Some(true));

    // Text C1=Apple, C2=Apricot match; C3=Banana, C4=Cherry do not
    assert_eq!(visuals.get(&(0, 2)).unwrap().fill_fg_rgb, Some(0xBDD7EE));
    assert_eq!(visuals.get(&(1, 2)).unwrap().fill_fg_rgb, Some(0xBDD7EE));
    assert!(!visuals.contains_key(&(2, 2)));
    assert!(!visuals.contains_key(&(3, 2)));

    // D1=ok (none), D2=empty (blank->blue), D3=#DIV/0! (error->red), D4="   " (blank->blue)
    assert!(!visuals.contains_key(&(0, 3)));
    assert_eq!(visuals.get(&(1, 3)).unwrap().fill_fg_rgb, Some(0xBDD7EE));
    assert_eq!(visuals.get(&(2, 3)).unwrap().fill_fg_rgb, Some(0xFFC7CE));
    assert_eq!(visuals.get(&(3, 3)).unwrap().fill_fg_rgb, Some(0xBDD7EE));

    // E1=today (in last7days), E2=today-1 (in last7days), E3=today+1 (future -> NOT in last7days), E4=today-5 (in), E5=today-20 (out)
    assert_eq!(visuals.get(&(0, 4)).unwrap().font_bold, Some(true));
    assert_eq!(visuals.get(&(1, 4)).unwrap().font_bold, Some(true));
    assert!(!visuals.contains_key(&(2, 4)));
    assert_eq!(visuals.get(&(3, 4)).unwrap().font_bold, Some(true));
    assert!(!visuals.contains_key(&(4, 4)));
}

#[test]
fn test_cf_priority_stop_if_true_and_whole_column_clipping() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    for r in 0..5u32 {
        wb.set_cell_input("Sheet1", r, 0, &((r + 1) * 10).to_string())
            .unwrap();
    }

    let dxf1 = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFF0000),
            bg_rgb: None,
        }),
        ..Default::default()
    });
    let dxf2 = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            ..Default::default()
        }),
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0x00FF00),
            bg_rgb: None,
        }),
        ..Default::default()
    });

    // Whole column A:A rule 1: > 30, priority 1, stop_if_true = true
    let whole_col = (
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(MAX_ROWS - 1, 0).unwrap(),
    );
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![whole_col],
                priority: 1,
                stop_if_true: true,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Greater,
                    formula1: "30".to_string(),
                    formula2: None,
                    dxf_id: Some(dxf1),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // Whole column A:A rule 2: Top 2, priority 2
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![whole_col],
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::TopBottom {
                    bottom: false,
                    percent: false,
                    rank: 2,
                    dxf_id: Some(dxf2),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // A4=40, A5=50 match rule 1 (stop_if_true=true), so rule 2's bold MUST NOT apply!
    let vis = evaluate_cf_viewport(&wb, "Sheet1", 0, 0, 10, 1).unwrap();
    assert_eq!(vis.get(&(3, 0)).unwrap().fill_fg_rgb, Some(0xFF0000));
    assert_eq!(vis.get(&(3, 0)).unwrap().font_bold, None);
    assert_eq!(vis.get(&(4, 0)).unwrap().fill_fg_rgb, Some(0xFF0000));
    assert_eq!(vis.get(&(4, 0)).unwrap().font_bold, None);

    // Whole column Top10 on A:A must clip to used_range (5 cells, not 1M!) -> Top 2 is 40, 50.
    // Lower rule 1 threshold to > 45 and verify A4=40 gets rule 2 (green+bold), A5=50 stops at rule 1!
    let r1_id = wb.sheet("Sheet1").unwrap().cf_rules()[0].id;
    let mut updated = wb.sheet("Sheet1").unwrap().cf_rules()[0].clone();
    updated.kind = CfRuleKind::CellIs {
        operator: CfOperator::Greater,
        formula1: "45".to_string(),
        formula2: None,
        dxf_id: Some(dxf1),
    };
    hist.execute(
        Box::new(UpdateCfRuleCommand::new("Sheet1", updated)),
        &mut wb,
    )
    .unwrap();

    let vis2 = evaluate_cf_viewport(&wb, "Sheet1", 0, 0, 10, 1).unwrap();
    assert_eq!(vis2.get(&(3, 0)).unwrap().fill_fg_rgb, Some(0x00FF00));
    assert_eq!(vis2.get(&(3, 0)).unwrap().font_bold, Some(true));
    assert_eq!(vis2.get(&(4, 0)).unwrap().fill_fg_rgb, Some(0xFF0000));
    assert_eq!(vis2.get(&(4, 0)).unwrap().font_bold, None);
    let _ = r1_id;
}

#[test]
fn test_cf_above_average_unique_duplicate_databar_colorscale_iconset() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Col A: [10, 20, 30, 40, 50] -> mean=30, stdev.s≈15.811
    for (r, v) in [10, 20, 30, 40, 50].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, &v.to_string())
            .unwrap();
    }
    // Col B: [-10, 0, 25, 50] for DataBar with negative axis
    for (r, v) in [-10, 0, 25, 50].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 1, &v.to_string())
            .unwrap();
    }
    // Col C: ["Apple", "Banana", "apple", "Cherry"] -> Apple/apple duplicate; Banana/Cherry unique
    for (r, s) in ["Apple", "Banana", "apple", "Cherry"]
        .into_iter()
        .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 2, s).unwrap();
    }
    // Col D: [0, 33, 67, 100] for IconSet with gte=false & reverse
    for (r, v) in [0, 33, 67, 100].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 3, &v.to_string())
            .unwrap();
    }

    let dxf_avg = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            ..Default::default()
        }),
        ..Default::default()
    });
    let dxf_dup = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFCCFF),
            bg_rgb: None,
        }),
        ..Default::default()
    });

    // AboveAverage: above + 1 stdDev on A1:A5 -> only 50 (> 45.811)
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(4, 0).unwrap())],
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::AboveAverage {
                    above: true,
                    equal_average: false,
                    std_dev: Some(1),
                    dxf_id: Some(dxf_avg),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // 3-ColorScale on A1:A5: Red (0xFF0000) -> Yellow (0xFFFF00) -> Green (0x00FF00)
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(4, 0).unwrap())],
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::ColorScale {
                    points: vec![
                        (Cfvo::min(), 0xFF0000),
                        (Cfvo::percentile(50.0), 0xFFFF00),
                        (Cfvo::max(), 0x00FF00),
                    ],
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // DataBar on B1:B4 with negative color
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 1).unwrap(), CellCoord::new(3, 1).unwrap())],
                priority: 3,
                stop_if_true: false,
                kind: CfRuleKind::DataBar {
                    min_cfvo: Cfvo::min(),
                    max_cfvo: Cfvo::max(),
                    color_rgb: 0x638EC6,
                    negative_color_rgb: Some(0xFF0000),
                    gradient: false,
                    show_value: false,
                    border_color_rgb: Some(0x000000),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // UniqueDuplicate (duplicates) on C1:C4
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 2).unwrap(), CellCoord::new(3, 2).unwrap())],
                priority: 4,
                stop_if_true: false,
                kind: CfRuleKind::UniqueDuplicate {
                    unique: false,
                    dxf_id: Some(dxf_dup),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // IconSet on D1:D4 with gte=false on 67% and reverse=true
    let mut t2 = Cfvo::percent(67.0);
    t2.gte = false;
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 3).unwrap(), CellCoord::new(3, 3).unwrap())],
                priority: 5,
                stop_if_true: false,
                kind: CfRuleKind::IconSet {
                    icon_set: CfIconSetType::Arrows3,
                    thresholds: vec![Cfvo::percent(0.0), Cfvo::percent(33.0), t2],
                    reverse: true,
                    show_value: false,
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    let vis = evaluate_cf_viewport(&wb, "Sheet1", 0, 0, 5, 4).unwrap();

    // Col A AboveAvg 1 StdDev + ColorScale
    assert_eq!(vis.get(&(3, 0)).unwrap().font_bold, None);
    assert_eq!(vis.get(&(4, 0)).unwrap().font_bold, Some(true));
    assert_eq!(vis.get(&(0, 0)).unwrap().color_scale_rgb, Some(0xFF0000));
    assert_eq!(vis.get(&(2, 0)).unwrap().color_scale_rgb, Some(0xFFFF00)); // 30 == 50th pct
    assert_eq!(vis.get(&(4, 0)).unwrap().color_scale_rgb, Some(0x00FF00));
    // Midpoint between 10 (0xFF0000) and 30 (0xFFFF00) -> 20 is 0xFF8000 (or 0xFF7F00/8000)
    let c20 = vis.get(&(1, 0)).unwrap().color_scale_rgb.unwrap();
    assert_eq!(c20 >> 16, 0xFF);
    assert!(((c20 >> 8) & 0xFF) >= 0x7F && ((c20 >> 8) & 0xFF) <= 0x80);
    assert_eq!(c20 & 0xFF, 0x00);

    // Col B DataBar: [-10, 0, 25, 50], axis_ratio = 10/60
    let db_neg = vis.get(&(0, 1)).unwrap();
    assert!(!db_neg.show_value);
    let b0 = db_neg.data_bar.as_ref().unwrap();
    assert!(b0.is_negative);
    assert_eq!(b0.color_rgb, 0xFF0000);
    assert!((b0.axis_ratio - (10.0 / 60.0)).abs() < 1e-6);
    assert!((b0.ratio - 1.0).abs() < 1e-6);

    let b2 = vis.get(&(2, 1)).unwrap().data_bar.as_ref().unwrap();
    assert!(!b2.is_negative);
    assert_eq!(b2.color_rgb, 0x638EC6);
    assert!((b2.ratio - 0.5).abs() < 1e-6);

    // Col C UniqueDuplicate
    assert_eq!(vis.get(&(0, 2)).unwrap().fill_fg_rgb, Some(0xFFCCFF));
    assert!(!vis.contains_key(&(1, 2)));
    assert_eq!(vis.get(&(2, 2)).unwrap().fill_fg_rgb, Some(0xFFCCFF));
    assert!(!vis.contains_key(&(3, 2)));

    // Col D IconSet: [0, 33, 67, 100], thresholds [0, 33(>=), 67(>)] reversed!
    // unreversed: 0->0, 33->1, 67->1 (gte=false!), 100->2
    // reversed:   0->2, 33->1, 67->1, 100->0
    assert!(!vis.get(&(0, 3)).unwrap().show_value);
    assert_eq!(
        vis.get(&(0, 3))
            .unwrap()
            .icon_set
            .as_ref()
            .unwrap()
            .icon_index,
        2
    );
    assert_eq!(
        vis.get(&(1, 3))
            .unwrap()
            .icon_set
            .as_ref()
            .unwrap()
            .icon_index,
        1
    );
    assert_eq!(
        vis.get(&(2, 3))
            .unwrap()
            .icon_set
            .as_ref()
            .unwrap()
            .icon_index,
        1
    );
    assert_eq!(
        vis.get(&(3, 3))
            .unwrap()
            .icon_set
            .as_ref()
            .unwrap()
            .icon_index,
        0
    );
}

#[test]
fn test_cf_commands_undo_redo_and_ooxml_roundtrip() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "50").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "20").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "80").unwrap();

    let dxf_a = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            italic: Some(true),
            underline: Some(UnderlineStyle::Single),
            strikethrough: Some(true),
            color_rgb: Some(0x9C0006),
            ..Default::default()
        }),
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFC7CE),
            bg_rgb: None,
        }),
        borders: Some(DxfBorders {
            bottom: Some(DxfBorderEdge {
                line_style: Some(BorderLineStyle::Continuous),
                weight: Some(BorderWeight::Medium),
                color_rgb: Some(0x0000FF),
            }),
            ..Default::default()
        }),
        num_fmt: Some("0.0%".to_string()),
    });

    // Multi-range sqref A1:A2 C1:C2
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![
                    (CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap()),
                    (CellCoord::new(0, 2).unwrap(), CellCoord::new(1, 2).unwrap()),
                ],
                priority: 1,
                stop_if_true: true,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Greater,
                    formula1: "30".to_string(),
                    formula2: None,
                    dxf_id: Some(dxf_a),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap())],
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::DataBar {
                    min_cfvo: Cfvo::min(),
                    max_cfvo: Cfvo::max(),
                    color_rgb: 0x008000,
                    negative_color_rgb: Some(0xCC0000),
                    gradient: false,
                    show_value: true,
                    border_color_rgb: Some(0x003300),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    let id1 = wb.sheet("Sheet1").unwrap().cf_rules()[0].id;
    let id2 = wb.sheet("Sheet1").unwrap().cf_rules()[1].id;

    // Reorder rules [id2, id1] + Undo/Redo
    hist.execute(
        Box::new(ReorderCfRulesCommand::new("Sheet1", vec![id2, id1])),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules()[0].id, id2);
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules()[0].priority, 1);
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules()[1].id, id1);
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules()[1].priority, 2);

    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules()[0].id, id1);
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules()[0].id, id2);

    // OOXML round-trip + strict ECMA-376 placement check (<mergeCells> -> <conditionalFormatting> -> <hyperlinks>)
    wb.sheet_mut("Sheet1").unwrap().set_hyperlink(
        CellCoord::new(5, 0).unwrap(),
        Some(hms_excel_core::grid::CellHyperlink {
            target: "https://example.com".to_string(),
            location: None,
            display: Some("Link".to_string()),
            tooltip: None,
        }),
    );
    hist.execute(
        Box::new(hms_excel_core::commands::MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(4, 0).unwrap(),
            CellCoord::new(4, 1).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let styles_xml = read_zip_entry(&bytes, "xl/styles.xml");
    let sheet1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(styles_xml.contains("<dxfs count=\"1\">"));
    assert!(sheet1_xml.contains("<conditionalFormatting sqref=\"A1:A2 C1:C2\">"));
    assert!(sheet1_xml.contains("type=\"cellIs\""));
    assert!(sheet1_xml.contains("type=\"dataBar\""));
    let merge_pos = sheet1_xml.find("</mergeCells>").unwrap();
    let cf_pos = sheet1_xml.find("<conditionalFormatting").unwrap();
    let hl_pos = sheet1_xml.find("<hyperlinks>").unwrap();
    assert!(merge_pos < cf_pos && cf_pos < hl_pos);

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rt_rules = rt.sheet("Sheet1").unwrap().cf_rules();
    assert_eq!(rt_rules.len(), 2);
    let rt_vis = evaluate_cf_viewport(&rt, "Sheet1", 0, 0, 2, 3).unwrap();
    // C2=80 > 30 matches multi-range rule
    assert_eq!(rt_vis.get(&(1, 2)).unwrap().font_bold, Some(true));
    assert_eq!(rt_vis.get(&(1, 2)).unwrap().fill_fg_rgb, Some(0xFFC7CE));
    assert_eq!(
        rt_vis.get(&(1, 2)).unwrap().num_fmt.as_deref(),
        Some("0.0%")
    );
    // DataBar negative color / gradient preserved
    let db = rt_vis.get(&(1, 0)).unwrap().data_bar.as_ref().unwrap();
    assert!(!db.gradient);
    assert_eq!(db.border_color_rgb, Some(0x003300));

    // Delete & Clear commands + Undo
    hist.execute(Box::new(DeleteCfRuleCommand::new("Sheet1", id2)), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules().len(), 1);
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules().len(), 2);

    hist.execute(Box::new(ClearCfRulesCommand::all("Sheet1")), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules().len(), 0);
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().cf_rules().len(), 2);
}

#[test]
fn test_cf_clear_range_clip_ooxml_all_kinds_and_theme_dxfs() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let dxf_id = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            color_rgb: Some(0x112233),
            ..Default::default()
        }),
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFE699),
            bg_rgb: None,
        }),
        ..Default::default()
    });

    for (r, v) in [10, 20, 30, 40].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, &v.to_string())
            .unwrap();
    }
    wb.set_cell_input("Sheet1", 0, 1, "Alpha").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "Beta").unwrap();

    // Test ClearCfRulesCommand::range rectangle subtraction (B1:D4 minus B2:C3 leaves top/bottom/right strips).
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 1).unwrap(), CellCoord::new(3, 3).unwrap())],
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::TextRule {
                    op: CfTextOperator::BeginsWith,
                    text: "Al".to_string(),
                    dxf_id: Some(dxf_id),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ClearCfRulesCommand::range(
            "Sheet1",
            CellCoord::new(1, 1).unwrap(),
            CellCoord::new(2, 2).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    let clipped_rule = &wb.sheet("Sheet1").unwrap().cf_rules()[0];
    assert!(clipped_rule.contains(0, 1));
    assert!(!clipped_rule.contains(1, 1));
    assert!(clipped_rule.contains(1, 3));
    assert!(clipped_rule.contains(3, 1));
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().cf_rules()[0].contains(1, 1));

    // Add diverse rule variants and verify full OOXML round-trip.
    let a1_a4 = vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 0).unwrap())];
    for kind in [
        CfRuleKind::Expression {
            formula: "=A1>15".to_string(),
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::TextRule {
            op: CfTextOperator::NotContains,
            text: "Z".to_string(),
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::Blanks {
            invert: true,
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::Errors {
            invert: false,
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::TimePeriod {
            period: CfTimePeriod::ThisWeek,
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::TopBottom {
            bottom: true,
            percent: true,
            rank: 25,
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::AboveAverage {
            above: false,
            equal_average: true,
            std_dev: Some(1),
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::UniqueDuplicate {
            unique: true,
            dxf_id: Some(dxf_id),
        },
        CfRuleKind::ColorScale {
            points: vec![
                (Cfvo::min(), 0xFF0000),
                (Cfvo::percentile(50.0), 0xFFFF00),
                (Cfvo::max(), 0x00FF00),
            ],
        },
        CfRuleKind::IconSet {
            icon_set: CfIconSetType::Arrows4,
            thresholds: vec![
                Cfvo {
                    cfvo_type: CfvoType::Percent,
                    val: Some("0".to_string()),
                    gte: true,
                },
                Cfvo {
                    cfvo_type: CfvoType::Percent,
                    val: Some("25".to_string()),
                    gte: false,
                },
                Cfvo {
                    cfvo_type: CfvoType::Percent,
                    val: Some("50".to_string()),
                    gte: true,
                },
                Cfvo {
                    cfvo_type: CfvoType::Percent,
                    val: Some("75".to_string()),
                    gte: true,
                },
            ],
            reverse: true,
            show_value: false,
        },
    ] {
        hist.execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: a1_a4.clone(),
                    priority: 0,
                    stop_if_true: false,
                    kind,
                },
            )),
            &mut wb,
        )
        .unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.sheet("Sheet1").unwrap().cf_rules().len(), 11);
    let rt_icon = rt
        .sheet("Sheet1")
        .unwrap()
        .cf_rules()
        .iter()
        .find_map(|r| match &r.kind {
            CfRuleKind::IconSet {
                icon_set,
                thresholds,
                reverse,
                show_value,
            } => Some((*icon_set, thresholds.clone(), *reverse, *show_value)),
            _ => None,
        })
        .unwrap();
    assert_eq!(rt_icon.0, CfIconSetType::Arrows4);
    assert!(!rt_icon.1[1].gte);
    assert!(rt_icon.2);
    assert!(!rt_icon.3);

    // Also parse theme+tint & indexed colors directly via parse_styles_xml_full helper.
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dxfs count="2">
    <dxf><fill><patternFill><bgColor theme="4" tint="0.5"/></patternFill></fill></dxf>
    <dxf><font><color indexed="10"/></font></dxf>
  </dxfs>
</styleSheet>"#;
    let mut style_tbl = hms_excel_core::grid::StyleTable::default();
    let (_, _, parsed_dxfs) = hms_excel_core::ooxml::styles_xml::parse_styles_xml_full(
        styles_xml.as_bytes(),
        &hms_excel_core::ooxml::theme::ThemePalette::default_office(),
        &mut style_tbl,
    )
    .unwrap();
    assert_eq!(parsed_dxfs.len(), 2);
    assert!(parsed_dxfs[0].effective_fill_rgb().is_some());
    assert!(parsed_dxfs[1].effective_font_color_rgb().is_some());
}

#[test]
fn test_cf_review_empty_tags_optional_dxf_xm_f_and_numfmt_unescape() {
    use std::io::Write;
    use zip::write::SimpleFileOptions;
    use zip::ZipWriter;

    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
  <dxfs count="1">
    <dxf><numFmt formatCode="&quot;USD&quot;_x0020_0.00"/><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>"#;

    let sheet1_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
           xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>5</v></c><c r="B1"><v>20</v></c><c r="D1"><v>100</v></c></row>
    <row r="2"><c r="A2"><v>25</v></c><c r="B2"><v>50</v></c></row>
    <extLst/>
  </sheetData>
  <conditionalFormatting sqref="Z1"/>
  <extLst><x14:conditionalFormattings/></extLst>
  <conditionalFormatting sqref="A1:A2">
    <cfRule type="cellIs" operator="greaterThan" priority="1"><formula>10</formula></cfRule>
    <cfRule type="expression" dxfId="99" priority="2"><formula>A1&gt;5</formula></cfRule>
    <cfRule type="dataBar" priority="3">
      <dataBar><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF4F81BD"/></dataBar>
      <extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{11111111-1111-4000-8000-000000000001}</x14:id></ext></extLst>
    </cfRule>
  </conditionalFormatting>
  <hyperlinks><hyperlink ref="C1" r:id="rId1" display="Example"/></hyperlinks>
  <tableParts count="1"><tablePart r:id="rId2"/></tableParts>
  <extLst>
    <ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}">
      <x14:conditionalFormattings>
        <x14:conditionalFormatting>
          <x14:cfRule type="dataBar" id="{11111111-1111-4000-8000-000000000001}">
            <x14:dataBar gradient="0" border="1">
              <x14:cfvo type="num"><xm:f>0</xm:f></x14:cfvo>
              <x14:cfvo type="formula"><xm:f>Sheet1!$D$1</xm:f></x14:cfvo>
              <x14:borderColor rgb="FF112233"/>
            </x14:dataBar>
            <xm:sqref>A1:A2</xm:sqref>
          </x14:cfRule>
        </x14:conditionalFormatting>
      </x14:conditionalFormattings>
    </ext>
  </extLst>
</worksheet>"#;

    let sheet1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org" TargetMode="External"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#;

    let table1_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="TblEmpty" displayName="TblEmpty" ref="A1:B2" totalsRowShown="0">
  <tableColumns count="2">
    <tableColumn id="1" name="Col1"/>
    <tableColumn id="2" name="Col2"/>
  </tableColumns>
</table>"#;

    let ct_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"#;

    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;

    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;

    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;

    let mut raw = Vec::new();
    {
        let mut zw = ZipWriter::new(std::io::Cursor::new(&mut raw));
        let opts = SimpleFileOptions::default();
        for (path, body) in [
            ("[Content_Types].xml", ct_xml),
            ("_rels/.rels", root_rels),
            ("xl/workbook.xml", wb_xml),
            ("xl/_rels/workbook.xml.rels", wb_rels),
            ("xl/styles.xml", styles_xml),
            ("xl/worksheets/sheet1.xml", sheet1_xml),
            ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
            ("xl/tables/table1.xml", table1_xml),
        ] {
            zw.start_file(path, opts).unwrap();
            zw.write_all(body.as_bytes()).unwrap();
        }
        zw.finish().unwrap();
    }

    let wb = read_xlsx_bytes(&raw).unwrap();
    // Minor #2: unescaped <dxf><numFmt formatCode="..._x0020_..."/>
    assert_eq!(
        wb.get_dxf(0).unwrap().num_fmt.as_deref(),
        Some("\"USD\" 0.00")
    );

    // Critical #1: trailing hyperlink & tableParts MUST survive self-closing <extLst/> and <conditionalFormatting/>!
    let ws = wb.sheet("Sheet1").unwrap();
    assert_eq!(ws.tables().len(), 1);
    assert_eq!(ws.tables()[0].name, "TblEmpty");
    assert!(ws.hyperlinks().contains_key(&CellCoord::new(0, 2).unwrap()));

    let rules = ws.cf_rules();
    assert_eq!(rules.len(), 3);
    // Important #1: omitted and out-of-range dxfId map to None, never fabricated 0
    assert_eq!(rules[0].kind.dxf_id(), None);
    assert_eq!(rules[1].kind.dxf_id(), None);
    // Minor #2: <x14:cfvo><xm:f>Sheet1!$D$1</xm:f> merged onto DataBar max_cfvo!
    match &rules[2].kind {
        CfRuleKind::DataBar {
            max_cfvo,
            gradient,
            border_color_rgb,
            ..
        } => {
            assert_eq!(max_cfvo.cfvo_type, CfvoType::Formula);
            assert_eq!(max_cfvo.val.as_deref(), Some("Sheet1!$D$1"));
            assert!(!*gradient);
            assert_eq!(*border_color_rgb, Some(0x112233));
        }
        other => panic!("expected DataBar, got {other:?}"),
    }

    // Evaluating viewport must NOT apply dxfs[0] yellow fill to A2 from dxf_id=None rules, AND DataBar uses $D$1=100 (ratio=0.25)
    let vis = evaluate_cf_viewport(&wb, "Sheet1", 0, 0, 3, 2).unwrap();
    let a2_vis = vis.get(&(1, 0)).unwrap();
    assert_eq!(a2_vis.fill_fg_rgb, None);
    assert!((a2_vis.data_bar.as_ref().unwrap().ratio - 0.25).abs() < 1e-6);

    // Re-saving must NOT emit dxfId="..." on rules whose dxf_id is None!
    let saved = write_xlsx_bytes(&wb).unwrap();
    let saved_sheet1 = read_zip_entry(&saved, "xl/worksheets/sheet1.xml");
    assert!(!saved_sheet1.contains("dxfId="));
}

#[test]
fn test_cf_review_clear_anchor_shift_shadowed_show_value_and_solid_filter_dxf() {
    use hms_excel_core::commands::ApplyColumnFilterCommand;
    use hms_excel_core::grid::{AutoFilterState, FilterColumnRule};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let dxf_bold = wb.intern_dxf(DxfStyle {
        font: Some(DxfFont {
            bold: Some(true),
            ..Default::default()
        }),
        ..Default::default()
    });
    // Patterned two-color fill for Minor #3 test (fg=0xFF0000, bg=0x00FF00, Gray25)
    let dxf_pat = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Gray25),
            fg_rgb: Some(0xFF0000),
            bg_rgb: Some(0x00FF00),
        }),
        ..Default::default()
    });

    // Grid for ClearCfRulesCommand anchor shift (Important #2):
    // A2..C4 = rows 1..=3, cols 0..=2. Put values in col 1 (B2=20, B3=5, B4=30) & col 2 (C2=10, C3=10, C4=10).
    for r in 1..=3u32 {
        wb.set_cell_input("Sheet1", r, 0, "100").unwrap();
        wb.set_cell_input("Sheet1", r, 2, "10").unwrap();
    }
    wb.set_cell_input("Sheet1", 1, 1, "20").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "5").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "30").unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "100").unwrap(); // F1=100

    let sq = vec![(CellCoord::new(1, 0).unwrap(), CellCoord::new(3, 2).unwrap())]; // A2:C4, anchor A2=(1,0)
                                                                                   // Rule 1: Expression "=A2>C2" -> after clipping A2:A4, anchor becomes B2=(1,1) => "=B2>D2"
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: sq.clone(),
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::Expression {
                    formula: "=A2>C2".to_string(),
                    dxf_id: Some(dxf_bold),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();
    // Rule 2: CellIs formula1="C2*1.5" (no leading '=') & DataBar with formula cfvo "=$F$1"
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: sq.clone(),
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Greater,
                    formula1: "C2*1.5".to_string(),
                    formula2: None,
                    dxf_id: Some(dxf_pat),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: sq,
                priority: 3,
                stop_if_true: false,
                kind: CfRuleKind::DataBar {
                    min_cfvo: Cfvo::formula("=A2-A2"),
                    max_cfvo: Cfvo::formula("=$F$1"),
                    color_rgb: 0x1155CC,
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

    // Clip A2:A4 -> remaining is B2:C4, anchor moves from A2=(1,0) to B2=(1,1) (dr=0, dc=+1)
    hist.execute(
        Box::new(ClearCfRulesCommand::range(
            "Sheet1",
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(3, 0).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();

    let after_clip = wb.sheet("Sheet1").unwrap().cf_rules();
    assert_eq!(after_clip[0].anchor(), CellCoord::new(1, 1).unwrap());
    match &after_clip[0].kind {
        CfRuleKind::Expression { formula, .. } => assert_eq!(formula, "=B2>D2"),
        other => panic!("expected Expression, got {other:?}"),
    }
    match &after_clip[1].kind {
        CfRuleKind::CellIs { formula1, .. } => assert_eq!(formula1, "D2*1.5"),
        other => panic!("expected CellIs, got {other:?}"),
    }
    match &after_clip[2].kind {
        CfRuleKind::DataBar {
            min_cfvo, max_cfvo, ..
        } => {
            assert_eq!(min_cfvo.val.as_deref(), Some("=B2-B2"));
            assert_eq!(max_cfvo.val.as_deref(), Some("=$F$1"));
        }
        other => panic!("expected DataBar, got {other:?}"),
    }

    // Undo restores original anchor & unshifted formulas
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().cf_rules()[0].anchor(),
        CellCoord::new(1, 0).unwrap()
    );
    match &wb.sheet("Sheet1").unwrap().cf_rules()[0].kind {
        CfRuleKind::Expression { formula, .. } => assert_eq!(formula, "=A2>C2"),
        other => panic!("expected Expression, got {other:?}"),
    }

    // Minor #1: Shadowed lower-priority DataBar(show_value=false) / IconSet(show_value=false) MUST NOT clobber show_value=true!
    let mut wb2 = Workbook::new();
    wb2.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb2.set_cell_input("Sheet1", 1, 0, "50").unwrap();
    let r_a1_a2 = vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap())];
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: r_a1_a2.clone(),
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::DataBar {
                    min_cfvo: Cfvo::min(),
                    max_cfvo: Cfvo::max(),
                    color_rgb: 0x008000,
                    negative_color_rgb: None,
                    gradient: true,
                    show_value: true,
                    border_color_rgb: None,
                },
            },
        )),
        &mut wb2,
    )
    .unwrap();
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: r_a1_a2.clone(),
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::DataBar {
                    min_cfvo: Cfvo::min(),
                    max_cfvo: Cfvo::max(),
                    color_rgb: 0xFF0000,
                    negative_color_rgb: None,
                    gradient: false,
                    show_value: false,
                    border_color_rgb: None,
                },
            },
        )),
        &mut wb2,
    )
    .unwrap();
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: r_a1_a2.clone(),
                priority: 3,
                stop_if_true: false,
                kind: CfRuleKind::IconSet {
                    icon_set: CfIconSetType::Arrows3,
                    thresholds: CfIconSetType::Arrows3.default_thresholds(),
                    reverse: false,
                    show_value: true,
                },
            },
        )),
        &mut wb2,
    )
    .unwrap();
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: r_a1_a2,
                priority: 4,
                stop_if_true: false,
                kind: CfRuleKind::IconSet {
                    icon_set: CfIconSetType::TrafficLights1_3,
                    thresholds: CfIconSetType::TrafficLights1_3.default_thresholds(),
                    reverse: true,
                    show_value: false,
                },
            },
        )),
        &mut wb2,
    )
    .unwrap();
    let vis2 = evaluate_cf_viewport(&wb2, "Sheet1", 0, 0, 2, 1).unwrap();
    assert!(vis2.get(&(1, 0)).unwrap().show_value);
    assert_eq!(
        vis2.get(&(1, 0))
            .unwrap()
            .data_bar
            .as_ref()
            .unwrap()
            .color_rgb,
        0x008000
    );
    assert_eq!(
        vis2.get(&(1, 0))
            .unwrap()
            .icon_set
            .as_ref()
            .unwrap()
            .icon_set,
        CfIconSetType::Arrows3
    );

    // Minor #3: AutoFilter colorFilter(0xFF0000) MUST NOT collide with patterned CF fill (Gray25 fg=0xFF0000, bg=0x00FF00)
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_auto_filter(Some(AutoFilterState::new(
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 2).unwrap(),
        )));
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
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let styles_xml = read_zip_entry(&bytes, "xl/styles.xml");
    // 2 workbook dxfs (bold, Gray25 pattern) + 1 fresh solid 0xFF0000 dxf for AutoFilter colorFilter = 3!
    assert!(
        styles_xml.contains("<dxfs count=\"3\">"),
        "styles_xml: {styles_xml}"
    );
}

#[test]
fn test_data_validation_all_8_types_dropdown_invalid_circles_and_ooxml() {
    use hms_excel_core::commands::{
        CreateTableCommand, DeleteValidationCommand, SetDefinedNameCommand, SetValidationCommand,
    };
    use hms_excel_core::grid::{
        find_invalid_cells, get_validation_dropdown_items, validate_cell_input, CellHyperlink,
        DefinedName, ValidationAlertStyle, ValidationRule, ValidationType,
    };

    assert_eq!(ValidationType::Any.to_typelib_i32(), 0);
    assert_eq!(ValidationType::Whole.to_typelib_i32(), 1);
    assert_eq!(ValidationType::Decimal.to_typelib_i32(), 2);
    assert_eq!(ValidationType::List.to_typelib_i32(), 3);
    assert_eq!(ValidationType::Date.to_typelib_i32(), 4);
    assert_eq!(ValidationType::Time.to_typelib_i32(), 5);
    assert_eq!(ValidationType::TextLength.to_typelib_i32(), 6);
    assert_eq!(ValidationType::Custom.to_typelib_i32(), 7);
    assert_eq!(ValidationAlertStyle::Stop.to_typelib_i32(), 1);
    assert_eq!(ValidationAlertStyle::Warning.to_typelib_i32(), 2);
    assert_eq!(ValidationAlertStyle::Information.to_typelib_i32(), 3);

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Lookup list in E1:E3, Defined Name, Table column, and Dynamic Array spill
    wb.set_cell_input("Sheet1", 0, 4, "Red").unwrap();
    wb.set_cell_input("Sheet1", 1, 4, "Green").unwrap();
    wb.set_cell_input("Sheet1", 2, 4, "Blue").unwrap();
    hist.execute(
        Box::new(SetDefinedNameCommand::new(DefinedName {
            name: "Colors".to_string(),
            scope: None,
            formula_or_ref: "=Sheet1!$E$1:$E$3".to_string(),
            comment: String::new(),
            hidden: false,
        })),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "Status").unwrap();
    wb.set_cell_input("Sheet1", 1, 5, "Open").unwrap();
    wb.set_cell_input("Sheet1", 2, 5, "Closed").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 5).unwrap(),
            CellCoord::new(2, 5).unwrap(),
            Some("Tickets".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "=SEQUENCE(3,1,100,10)")
        .unwrap();

    // 1. Any (InputOnly) on A1
    let mut r_any = ValidationRule::new(vec![(
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(0, 0).unwrap(),
    )]);
    r_any.dv_type = ValidationType::Any;
    r_any.input_title = "Note".to_string();
    r_any.input_message = "Any value allowed".to_string();
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_any)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(0, 0).unwrap(), "anything")
            .unwrap()
            .valid
    );

    // 2. Whole (between 10 and 20) on A2, allow_blank = false
    let mut r_whole = ValidationRule::new(vec![(
        CellCoord::new(1, 0).unwrap(),
        CellCoord::new(1, 0).unwrap(),
    )]);
    r_whole.dv_type = ValidationType::Whole;
    r_whole.operator = CfOperator::Between;
    r_whole.formula1 = Some("10".to_string());
    r_whole.formula2 = Some("20".to_string());
    r_whole.allow_blank = false;
    r_whole.alert_style = ValidationAlertStyle::Stop;
    r_whole.error_title = "Whole Error".to_string();
    r_whole.error_message = "Enter 10..20".to_string();
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_whole)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(1, 0).unwrap(), "15")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(1, 0).unwrap(), "15.5")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(1, 0).unwrap(), "")
            .unwrap()
            .valid
    );

    // 3. Decimal (> 1.5) on A3 with Warning alert
    let mut r_dec = ValidationRule::new(vec![(
        CellCoord::new(2, 0).unwrap(),
        CellCoord::new(2, 0).unwrap(),
    )]);
    r_dec.dv_type = ValidationType::Decimal;
    r_dec.operator = CfOperator::Greater;
    r_dec.formula1 = Some("1.5".to_string());
    r_dec.alert_style = ValidationAlertStyle::Warning;
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_dec)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(2, 0).unwrap(), "2.25")
            .unwrap()
            .valid
    );
    let dec_bad = validate_cell_input(&wb, "Sheet1", CellCoord::new(2, 0).unwrap(), "1.5").unwrap();
    assert!(!dec_bad.valid);
    assert_eq!(dec_bad.alert_style, ValidationAlertStyle::Warning);

    // 4. List inline CSV (B1: show_dropdown = true, B2: show_dropdown = false) + Range + Name + Table + Spill
    let mut r_csv_show = ValidationRule::new(vec![(
        CellCoord::new(0, 1).unwrap(),
        CellCoord::new(0, 1).unwrap(),
    )]);
    r_csv_show.dv_type = ValidationType::List;
    r_csv_show.show_dropdown = true;
    r_csv_show.formula1 = Some("\"Yes,No,Maybe\"".to_string());
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_csv_show)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        get_validation_dropdown_items(&wb, "Sheet1", CellCoord::new(0, 1).unwrap()).unwrap(),
        vec!["Yes", "No", "Maybe"]
    );
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(0, 1).unwrap(), "No")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(0, 1).unwrap(), "Nope")
            .unwrap()
            .valid
    );

    let mut r_csv_hide = ValidationRule::new(vec![(
        CellCoord::new(1, 1).unwrap(),
        CellCoord::new(1, 1).unwrap(),
    )]);
    r_csv_hide.dv_type = ValidationType::List;
    r_csv_hide.show_dropdown = false;
    r_csv_hide.formula1 = Some("Alpha,Beta".to_string());
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_csv_hide)),
        &mut wb,
    )
    .unwrap();

    for (row, src) in [
        (2u32, "=$E$1:$E$3"),
        (3u32, "=Colors"),
        (4u32, "=Tickets[Status]"),
        (5u32, "=G1#"),
    ] {
        let mut r_list = ValidationRule::new(vec![(
            CellCoord::new(row, 1).unwrap(),
            CellCoord::new(row, 1).unwrap(),
        )]);
        r_list.dv_type = ValidationType::List;
        r_list.formula1 = Some(src.to_string());
        hist.execute(
            Box::new(SetValidationCommand::new("Sheet1", r_list)),
            &mut wb,
        )
        .unwrap();
    }
    assert_eq!(
        get_validation_dropdown_items(&wb, "Sheet1", CellCoord::new(2, 1).unwrap()).unwrap(),
        vec!["Red", "Green", "Blue"]
    );
    assert_eq!(
        get_validation_dropdown_items(&wb, "Sheet1", CellCoord::new(3, 1).unwrap()).unwrap(),
        vec!["Red", "Green", "Blue"]
    );
    assert_eq!(
        get_validation_dropdown_items(&wb, "Sheet1", CellCoord::new(4, 1).unwrap()).unwrap(),
        vec!["Open", "Closed"]
    );
    assert_eq!(
        get_validation_dropdown_items(&wb, "Sheet1", CellCoord::new(5, 1).unwrap()).unwrap(),
        vec!["100", "110", "120"]
    );

    // 5. Date (between 2025-01-01 and 2025-12-31) on A4
    let mut r_date = ValidationRule::new(vec![(
        CellCoord::new(3, 0).unwrap(),
        CellCoord::new(3, 0).unwrap(),
    )]);
    r_date.dv_type = ValidationType::Date;
    r_date.operator = CfOperator::Between;
    r_date.formula1 = Some("2025-01-01".to_string());
    r_date.formula2 = Some("2025-12-31".to_string());
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_date)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(3, 0).unwrap(), "2025-06-15")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(3, 0).unwrap(), "2024-12-31")
            .unwrap()
            .valid
    );

    // 6. Time (09:00 .. 17:00) on A5
    let mut r_time = ValidationRule::new(vec![(
        CellCoord::new(4, 0).unwrap(),
        CellCoord::new(4, 0).unwrap(),
    )]);
    r_time.dv_type = ValidationType::Time;
    r_time.operator = CfOperator::Between;
    r_time.formula1 = Some("09:00".to_string());
    r_time.formula2 = Some("17:00".to_string());
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_time)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(4, 0).unwrap(), "12:30")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(4, 0).unwrap(), "18:00")
            .unwrap()
            .valid
    );

    // 7. TextLength (<= 5) on A6 with Information alert
    let mut r_tlen = ValidationRule::new(vec![(
        CellCoord::new(5, 0).unwrap(),
        CellCoord::new(5, 0).unwrap(),
    )]);
    r_tlen.dv_type = ValidationType::TextLength;
    r_tlen.operator = CfOperator::LessEqual;
    r_tlen.formula1 = Some("5".to_string());
    r_tlen.alert_style = ValidationAlertStyle::Information;
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_tlen)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(5, 0).unwrap(), "hello")
            .unwrap()
            .valid
    );
    let tlen_bad =
        validate_cell_input(&wb, "Sheet1", CellCoord::new(5, 0).unwrap(), "toolong").unwrap();
    assert!(!tlen_bad.valid);
    assert_eq!(tlen_bad.alert_style, ValidationAlertStyle::Information);

    // 8. Custom on C1:C3 anchored at C1 (`=LEN(C1)>=3`) -> C2 shifts to LEN(C2)>=3
    let mut r_custom = ValidationRule::new(vec![(
        CellCoord::new(0, 2).unwrap(),
        CellCoord::new(2, 2).unwrap(),
    )]);
    r_custom.dv_type = ValidationType::Custom;
    r_custom.formula1 = Some("=LEN(C1)>=3".to_string());
    hist.execute(
        Box::new(SetValidationCommand::new("Sheet1", r_custom)),
        &mut wb,
    )
    .unwrap();
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(1, 2).unwrap(), "abcd")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(1, 2).unwrap(), "xy")
            .unwrap()
            .valid
    );

    // Partial delete of C1 splits C1:C3 -> C2:C3 and shifts anchor C1 -> C2 (`=LEN(C2)>=3`)
    hist.execute(
        Box::new(DeleteValidationCommand::range(
            "Sheet1",
            CellCoord::new(0, 2).unwrap(),
            CellCoord::new(0, 2).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb
        .sheet("Sheet1")
        .unwrap()
        .validation_rule_at(0, 2)
        .is_none());
    let shifted_custom = wb
        .sheet("Sheet1")
        .unwrap()
        .validation_rule_at(1, 2)
        .unwrap();
    assert_eq!(shifted_custom.formula1.as_deref(), Some("=LEN(C2)>=3"));
    assert!(
        validate_cell_input(&wb, "Sheet1", CellCoord::new(2, 2).unwrap(), "xyz")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&wb, "Sheet1", CellCoord::new(2, 2).unwrap(), "a")
            .unwrap()
            .valid
    );
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .validation_rule_at(0, 2)
            .unwrap()
            .formula1
            .as_deref(),
        Some("=LEN(C1)>=3")
    );
    assert!(hist.redo(&mut wb).unwrap());

    // Populate invalid cells + hyperlink to test XML ordering & find_invalid_cells
    wb.set_cell_input("Sheet1", 1, 0, "99").unwrap(); // invalid Whole (10..20)
    wb.set_cell_input("Sheet1", 1, 2, "ok").unwrap(); // invalid Custom LEN>=3
    wb.set_cell_hyperlink(
        "Sheet1",
        0,
        0,
        Some(CellHyperlink {
            target: "https://example.com".to_string(),
            location: None,
            display: None,
            tooltip: None,
        }),
    )
    .unwrap();
    let invalid = find_invalid_cells(&wb, "Sheet1").unwrap();
    assert!(invalid.contains(&CellCoord::new(1, 0).unwrap()));
    assert!(invalid.contains(&CellCoord::new(1, 2).unwrap()));

    // Add a CF rule so we can verify <conditionalFormatting> precedes <dataValidations> precedes <hyperlinks>
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(0, 0).unwrap())],
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::Blanks {
                    invert: true,
                    dxf_id: None,
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    let pos_cf = sheet_xml.find("<conditionalFormatting").unwrap();
    let pos_dv = sheet_xml.find("<dataValidations").unwrap();
    let pos_hl = sheet_xml.find("<hyperlinks>").unwrap();
    assert!(
        pos_cf < pos_dv && pos_dv < pos_hl,
        "XML element order wrong: {sheet_xml}"
    );
    // B2 has show_dropdown=false -> showDropDown="1"; B1 has show_dropdown=true -> omitted!
    assert!(sheet_xml.contains("sqref=\"B2\""), "sheet_xml: {sheet_xml}");
    assert!(
        sheet_xml.contains("showDropDown=\"1\""),
        "sheet_xml: {sheet_xml}"
    );

    let wb_rt = read_xlsx_bytes(&bytes).unwrap();
    let b1_rt = wb_rt
        .sheet("Sheet1")
        .unwrap()
        .validation_rule_at(0, 1)
        .unwrap();
    let b2_rt = wb_rt
        .sheet("Sheet1")
        .unwrap()
        .validation_rule_at(1, 1)
        .unwrap();
    assert!(b1_rt.show_dropdown, "B1 show_dropdown must round-trip true");
    assert!(
        !b2_rt.show_dropdown,
        "B2 show_dropdown must round-trip false"
    );
}

#[test]
fn test_data_tools_remove_duplicates_flash_fill_goal_seek_outline_and_subtotals() {
    use hms_excel_core::commands::{
        GroupOutlineCommand, MergeRangeCommand, RemoveDuplicatesCommand, ShowOutlineLevelCommand,
        ToggleOutlineGroupCommand,
    };
    use hms_excel_core::grid::{
        flash_fill, goal_seek, insert_subtotal_groups, CellComment, TotalsCalculation,
    };

    // 1. Remove Duplicates
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let rows = [
        ("Region", "Rep", "Sales"),
        ("North", "Alice", "100"),
        ("north", "Alice", "999"), // dup on Region+Rep (case-insensitive)
        ("South", "Bob", "200"),
        ("North", "Alice", "300"), // dup
        ("East", "Carol", "=10+50"),
    ];
    for (r, (a, b, c)) in rows.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, a).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, b).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, c).unwrap();
    }
    wb.set_cell_comment(
        "Sheet1",
        5,
        2,
        Some(CellComment {
            text: "Keep me".to_string(),
            author: None,
        }),
    )
    .unwrap();
    let rd_cmd = RemoveDuplicatesCommand::new(
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(5, 2).unwrap(),
        vec![0, 1],
        true,
    );
    hist.execute(Box::new(rd_cmd), &mut wb).unwrap();
    // Wait: check counts via query/stats
    assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "North");
    assert_eq!(wb.get_cell_display("Sheet1", 2, 0).unwrap(), "South");
    assert_eq!(wb.get_cell_display("Sheet1", 3, 0).unwrap(), "East");
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 2).unwrap().as_number(),
        Some(60.0)
    );
    assert_eq!(
        wb.get_cell_comment("Sheet1", 3, 2).unwrap().as_deref(),
        Some("Keep me")
    );
    assert_eq!(wb.get_cell_display("Sheet1", 4, 0).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 5, 0).unwrap(), "");
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_display("Sheet1", 5, 0).unwrap(), "East");
    assert!(hist.redo(&mut wb).unwrap());

    // Partial merge overlap rejected
    wb.set_cell_input("Sheet1", 8, 0, "X").unwrap();
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(8, 0).unwrap(),
            CellCoord::new(9, 1).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    let bad_rd = RemoveDuplicatesCommand::new(
        "Sheet1",
        CellCoord::new(8, 0).unwrap(),
        CellCoord::new(10, 0).unwrap(),
        vec![0],
        false,
    );
    assert!(hist.execute(Box::new(bad_rd), &mut wb).is_err());

    // 2. Flash Fill
    let mut wb_ff = Workbook::new();
    let mut hist_ff = CommandHistory::new();
    for (r, (first, last)) in [("alice", "smith"), ("bob", "jones"), ("carol", "white")]
        .iter()
        .enumerate()
    {
        wb_ff.set_cell_input("Sheet1", r as u32, 0, first).unwrap();
        wb_ff.set_cell_input("Sheet1", r as u32, 1, last).unwrap();
    }
    wb_ff.set_cell_input("Sheet1", 0, 2, "Alice SMITH").unwrap();
    let applied = flash_fill(
        &mut wb_ff,
        &mut hist_ff,
        "Sheet1",
        CellCoord::new(0, 2).unwrap(),
        CellCoord::new(2, 2).unwrap(),
    )
    .unwrap();
    assert_eq!(applied.len(), 2);
    assert_eq!(wb_ff.get_cell_display("Sheet1", 1, 2).unwrap(), "Bob JONES");
    assert_eq!(
        wb_ff.get_cell_display("Sheet1", 2, 2).unwrap(),
        "Carol WHITE"
    );
    assert!(hist_ff.undo(&mut wb_ff).unwrap());
    assert_eq!(wb_ff.get_cell_display("Sheet1", 1, 2).unwrap(), "");

    // Delimiter extraction
    wb_ff.set_cell_input("Sheet1", 0, 3, "SKU-101").unwrap();
    wb_ff.set_cell_input("Sheet1", 1, 3, "SKU-202").unwrap();
    wb_ff.set_cell_input("Sheet1", 2, 3, "SKU-303").unwrap();
    wb_ff.set_cell_input("Sheet1", 0, 4, "101").unwrap();
    flash_fill(
        &mut wb_ff,
        &mut hist_ff,
        "Sheet1",
        CellCoord::new(0, 4).unwrap(),
        CellCoord::new(2, 4).unwrap(),
    )
    .unwrap();
    assert_eq!(wb_ff.get_cell_display("Sheet1", 1, 4).unwrap(), "202");
    assert_eq!(wb_ff.get_cell_display("Sheet1", 2, 4).unwrap(), "303");

    // 3. Goal Seek (Secant + Brent fallback)
    let mut wb_gs = Workbook::new();
    let mut hist_gs = CommandHistory::new();
    wb_gs.set_cell_input("Sheet1", 0, 0, "2").unwrap();
    wb_gs.set_cell_input("Sheet1", 0, 1, "=A1^3+A1-30").unwrap();
    let gs_res = goal_seek(
        &mut wb_gs,
        &mut hist_gs,
        "Sheet1",
        CellCoord::new(0, 1).unwrap(),
        0.0,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
    )
    .unwrap();
    assert!(gs_res.converged);
    assert!(gs_res.iterations <= 200);
    assert!((gs_res.input_value - 3.0).abs() < 1e-6);
    assert!((gs_res.achieved_value - 0.0).abs() < 1e-6);
    assert!(
        (wb_gs
            .get_cell_value("Sheet1", 0, 0)
            .unwrap()
            .as_number()
            .unwrap()
            - 3.0)
            .abs()
            < 1e-6
    );
    assert!(hist_gs.undo(&mut wb_gs).unwrap());
    assert_eq!(
        wb_gs.get_cell_value("Sheet1", 0, 0).unwrap().as_number(),
        Some(2.0)
    );

    // 4. Outlines + SUBTOTAL(9) vs SUBTOTAL(109) + OOXML + insert_subtotal_groups
    let mut wb_sub = Workbook::new();
    let mut hist_sub = CommandHistory::new();
    let data = [
        ("Dept", "Amt"),
        ("Eng", "10"),
        ("Eng", "20"),
        ("Sales", "30"),
        ("Sales", "40"),
    ];
    for (r, (d, a)) in data.iter().enumerate() {
        wb_sub.set_cell_input("Sheet1", r as u32, 0, d).unwrap();
        wb_sub.set_cell_input("Sheet1", r as u32, 1, a).unwrap();
    }
    let sub_info = insert_subtotal_groups(
        &mut wb_sub,
        &mut hist_sub,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 1).unwrap(),
        0,
        TotalsCalculation::Sum,
        &[1],
        true,
        true,
    )
    .unwrap();
    assert_eq!(sub_info.groups_inserted, 2);
    // Rows: 0=Header, 1=Eng(10), 2=Eng(20), 3=Eng Total(=SUBTOTAL(9,B2:B3)=30),
    //       4=Sales(30), 5=Sales(40), 6=Sales Total(=SUBTOTAL(9,B5:B6)=70),
    //       7=Grand Total(=SUBTOTAL(9,B2:B7)=100)
    assert_eq!(
        wb_sub.get_cell_display("Sheet1", 3, 0).unwrap(),
        "Eng Total"
    );
    assert_eq!(
        wb_sub.get_cell_value("Sheet1", 3, 1).unwrap().as_number(),
        Some(30.0)
    );
    assert_eq!(
        wb_sub.get_cell_display("Sheet1", 6, 0).unwrap(),
        "Sales Total"
    );
    assert_eq!(
        wb_sub.get_cell_value("Sheet1", 6, 1).unwrap().as_number(),
        Some(70.0)
    );
    assert_eq!(
        wb_sub.get_cell_display("Sheet1", 7, 0).unwrap(),
        "Grand Total"
    );
    assert_eq!(
        wb_sub.get_cell_value("Sheet1", 7, 1).unwrap().as_number(),
        Some(100.0)
    );
    assert_eq!(wb_sub.sheet("Sheet1").unwrap().get_row_outline_level(1), 2);
    assert_eq!(wb_sub.sheet("Sheet1").unwrap().get_row_outline_level(3), 1);

    // Collapse Eng group via level 2 -> rows 1..=2 hidden, SUBTOTAL(9) Grand Total STILL 100!
    hist_sub
        .execute(
            Box::new(ToggleOutlineGroupCommand::row("Sheet1", 3, true)),
            &mut wb_sub,
        )
        .unwrap();
    assert!(wb_sub.is_row_hidden("Sheet1", 1).unwrap());
    assert!(wb_sub.is_row_hidden("Sheet1", 2).unwrap());
    assert!(!wb_sub.is_row_hidden("Sheet1", 3).unwrap());
    assert_eq!(
        wb_sub.get_cell_value("Sheet1", 7, 1).unwrap().as_number(),
        Some(100.0)
    );

    // Also verify column outline + OOXML round-trip
    hist_sub
        .execute(
            Box::new(GroupOutlineCommand::cols("Sheet1", 0, 1, true)),
            &mut wb_sub,
        )
        .unwrap();
    hist_sub
        .execute(
            Box::new(ShowOutlineLevelCommand::rows("Sheet1", 2)),
            &mut wb_sub,
        )
        .unwrap();
    let sub_bytes = write_xlsx_bytes(&wb_sub).unwrap();
    let sub_xml = read_zip_entry(&sub_bytes, "xl/worksheets/sheet1.xml");
    assert!(sub_xml.contains("outlineLevel=\"2\""), "sub_xml: {sub_xml}");
    assert!(
        sub_xml.contains("outlineLevelRow=\"2\""),
        "sub_xml: {sub_xml}"
    );
    let sub_rt = read_xlsx_bytes(&sub_bytes).unwrap();
    assert_eq!(sub_rt.sheet("Sheet1").unwrap().get_row_outline_level(1), 2);
    assert_eq!(sub_rt.sheet("Sheet1").unwrap().get_col_outline_level(0), 1);

    // Undo back to clean pre-subtotal state
    assert!(hist_sub.undo(&mut wb_sub).unwrap());
    assert!(hist_sub.undo(&mut wb_sub).unwrap());
    assert!(hist_sub.undo(&mut wb_sub).unwrap());
    assert!(hist_sub.undo(&mut wb_sub).unwrap());
    assert_eq!(wb_sub.get_cell_display("Sheet1", 3, 0).unwrap(), "Sales");
}

#[test]
fn test_task4_review_regressions_rust_core() {
    use hms_excel_core::commands::{CreateTableCommand, SetValidationCommand, UpdateTableCommand};
    use hms_excel_core::grid::{
        goal_seek, insert_subtotal_groups, remove_duplicates, validate_cell_input, CalcMode,
        TotalsCalculation, ValidationRule, ValidationType,
    };

    // Finding 1: OOXML `<dataValidation type="textLength">` round-trip must NOT degrade to `Any`!
    let mut wb_tl = Workbook::new();
    let mut hist_tl = CommandHistory::new();
    let mut rule_tl = ValidationRule::new(vec![(
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(2, 0).unwrap(),
    )]);
    rule_tl.dv_type = ValidationType::TextLength;
    rule_tl.operator = CfOperator::Between;
    rule_tl.formula1 = Some("3".to_string());
    rule_tl.formula2 = Some("6".to_string());
    hist_tl
        .execute(
            Box::new(SetValidationCommand::new("Sheet1", rule_tl)),
            &mut wb_tl,
        )
        .unwrap();
    let tl_bytes = write_xlsx_bytes(&wb_tl).unwrap();
    let tl_xml = read_zip_entry(&tl_bytes, "xl/worksheets/sheet1.xml");
    assert!(tl_xml.contains("type=\"textLength\""), "xml: {tl_xml}");
    let tl_rt = read_xlsx_bytes(&tl_bytes).unwrap();
    let rt_rule = tl_rt
        .sheet("Sheet1")
        .unwrap()
        .validation_rules()
        .first()
        .expect("rt validation rule");
    assert_eq!(rt_rule.dv_type, ValidationType::TextLength);
    assert!(
        validate_cell_input(&tl_rt, "Sheet1", CellCoord::new(0, 0).unwrap(), "abcd")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&tl_rt, "Sheet1", CellCoord::new(0, 0).unwrap(), "ab")
            .unwrap()
            .valid
    );
    assert!(
        !validate_cell_input(&tl_rt, "Sheet1", CellCoord::new(0, 0).unwrap(), "abcdefg")
            .unwrap()
            .valid
    );

    // Finding 5: RemoveDuplicates with MAX_ROWS-1 clipping, Table show_totals move & mark_table_dirty!
    let mut wb_rd = Workbook::new();
    let mut hist_rd = CommandHistory::new();
    let tbl_seed = [
        (0, 0, "Item"),
        (0, 1, "Amt"),
        (1, 0, "Pen"),
        (1, 1, "10"),
        (2, 0, "Pen"),
        (2, 1, "10"),
        (3, 0, "Book"),
        (3, 1, "20"),
    ];
    for (r, c, v) in tbl_seed {
        wb_rd.set_cell_input("Sheet1", r, c, v).unwrap();
    }
    hist_rd
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(3, 1).unwrap(),
                Some("Sales".to_string()),
                true,
                None,
            )),
            &mut wb_rd,
        )
        .unwrap();
    let upd_tot = UpdateTableCommand::show_totals("Sheet1", "Sales", true);
    hist_rd.execute(Box::new(upd_tot), &mut wb_rd).unwrap();
    // Set subtotal total on col 1 & external structured ref formula D1 = SUM(Sales[Amt])
    wb_rd
        .set_cell_input("Sheet1", 4, 1, "=SUBTOTAL(109,Sales[Amt])")
        .unwrap();
    wb_rd
        .set_cell_input("Sheet1", 0, 3, "=SUM(Sales[Amt])")
        .unwrap();
    assert_eq!(
        wb_rd.get_cell_value("Sheet1", 0, 3).unwrap().as_number(),
        Some(40.0)
    );

    // Part A: Full-column selection (MAX_ROWS-1) clips to used_range without 1M scan & updates table dirty!
    // Part B: Dedup A1:B4 (excluding Totals Row at row 4) moves Totals Row from row 4 -> row 3!
    let rd_res = remove_duplicates(
        &mut wb_rd,
        &mut hist_rd,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 1).unwrap(),
        vec![0, 1],
        true,
    )
    .unwrap();
    assert_eq!(rd_res.removed_count, 1);
    assert_eq!(rd_res.remaining_count, 2);
    let tbl_after = &wb_rd.sheet("Sheet1").unwrap().tables()[0];
    assert_eq!(tbl_after.range.1.row, 3);
    assert_eq!(tbl_after.totals_row(), Some(3));
    assert_eq!(wb_rd.get_cell_display("Sheet1", 3, 0).unwrap(), "Total");
    assert_eq!(
        wb_rd.get_cell_value("Sheet1", 3, 1).unwrap().as_number(),
        Some(30.0)
    );
    assert_eq!(wb_rd.get_cell_raw("Sheet1", 4, 0).unwrap(), "");
    assert_eq!(wb_rd.get_cell_raw("Sheet1", 4, 1).unwrap(), "");
    assert_eq!(
        wb_rd.get_cell_value("Sheet1", 0, 3).unwrap().as_number(),
        Some(30.0)
    );

    // Undo restores row 4 Totals Row & external SUM(Sales[Amt]) = 40!
    assert!(hist_rd.undo(&mut wb_rd).unwrap());
    assert_eq!(wb_rd.sheet("Sheet1").unwrap().tables()[0].range.1.row, 4);
    assert_eq!(
        wb_rd.get_cell_value("Sheet1", 4, 1).unwrap().as_number(),
        Some(40.0)
    );
    assert_eq!(
        wb_rd.get_cell_value("Sheet1", 0, 3).unwrap().as_number(),
        Some(40.0)
    );

    // Redo moves Totals Row back up cleanly!
    assert!(hist_rd.redo(&mut wb_rd).unwrap());
    assert_eq!(wb_rd.sheet("Sheet1").unwrap().tables()[0].range.1.row, 3);
    assert_eq!(
        wb_rd.get_cell_value("Sheet1", 0, 3).unwrap().as_number(),
        Some(30.0)
    );

    // Full-column unclipped selection (MAX_ROWS - 1) on sparse sheet must complete cleanly!
    wb_rd.set_cell_input("Sheet1", 0, 6, "Hdr").unwrap();
    wb_rd.set_cell_input("Sheet1", 1, 6, "Dup").unwrap();
    wb_rd.set_cell_input("Sheet1", 2, 6, "Dup").unwrap();
    let rd_full = remove_duplicates(
        &mut wb_rd,
        &mut hist_rd,
        "Sheet1",
        CellCoord::new(0, 6).unwrap(),
        CellCoord::new(MAX_ROWS - 1, 6).unwrap(),
        vec![0],
        true,
    )
    .unwrap();
    assert_eq!(rd_full.removed_count, 1);

    // Finding 8: insert_subtotal_groups shifts existing rows below br.row & handles replace_existing!
    let mut wb_sub2 = Workbook::new();
    let mut hist_sub2 = CommandHistory::new();
    for (r, c, v) in [
        (0, 0, "Dept"),
        (0, 1, "Val"),
        (1, 0, "Eng"),
        (1, 1, "10"),
        (2, 0, "Eng"),
        (2, 1, "30"),
        (3, 0, "Sales"),
        (3, 1, "50"),
        (6, 0, "Footer"),
        (6, 1, "777"),
        (7, 1, "=B7+23"),
    ] {
        wb_sub2.set_cell_input("Sheet1", r, c, v).unwrap();
    }
    let s1 = insert_subtotal_groups(
        &mut wb_sub2,
        &mut hist_sub2,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 1).unwrap(),
        0,
        TotalsCalculation::Sum,
        &[1],
        false,
        true,
    )
    .unwrap();
    // 2 groups + 1 grand total = 3 inserted rows -> new_end_row = 6, so old row 6 ("Footer") shifted +3 to row 9!
    assert_eq!(s1.new_end_row, 6);
    assert_eq!(wb_sub2.get_cell_display("Sheet1", 9, 0).unwrap(), "Footer");
    assert_eq!(
        wb_sub2.get_cell_value("Sheet1", 9, 1).unwrap().as_number(),
        Some(777.0)
    );
    assert_eq!(
        wb_sub2.get_cell_value("Sheet1", 10, 1).unwrap().as_number(),
        Some(800.0)
    );

    // Re-run with replace_existing = true -> strips 3 prior subtotal rows before recomputing Average!
    let s2 = insert_subtotal_groups(
        &mut wb_sub2,
        &mut hist_sub2,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(6, 1).unwrap(),
        0,
        TotalsCalculation::Average,
        &[1],
        true,
        true,
    )
    .unwrap();
    assert_eq!(s2.groups_inserted, 2);
    assert_eq!(s2.new_end_row, 6);
    assert_eq!(
        wb_sub2.get_cell_display("Sheet1", 3, 0).unwrap(),
        "Eng Average"
    );
    assert_eq!(
        wb_sub2.get_cell_value("Sheet1", 3, 1).unwrap().as_number(),
        Some(20.0)
    );
    assert_eq!(wb_sub2.get_cell_display("Sheet1", 9, 0).unwrap(), "Footer");

    // Undo twice restores original Footer at row 6 cleanly!
    assert!(hist_sub2.undo(&mut wb_sub2).unwrap());
    assert!(hist_sub2.undo(&mut wb_sub2).unwrap());
    assert_eq!(wb_sub2.get_cell_display("Sheet1", 6, 0).unwrap(), "Footer");
    assert_eq!(
        wb_sub2.get_cell_value("Sheet1", 7, 1).unwrap().as_number(),
        Some(800.0)
    );

    // Finding 11: Goal Seek in CalcMode::Manual returns true achieved_value & keeps CalcMode::Manual!
    let mut wb_man = Workbook::new();
    let mut hist_man = CommandHistory::new();
    wb_man.set_cell_input("Sheet1", 0, 0, "1").unwrap();
    wb_man.set_cell_input("Sheet1", 0, 1, "=A1*10").unwrap();
    wb_man.set_calc_mode(CalcMode::Manual);
    let gs_man = goal_seek(
        &mut wb_man,
        &mut hist_man,
        "Sheet1",
        CellCoord::new(0, 1).unwrap(),
        75.0,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
    )
    .unwrap();
    assert!(gs_man.converged);
    assert!((gs_man.input_value - 7.5).abs() < 1e-6);
    assert!((gs_man.achieved_value - 75.0).abs() < 1e-6);
    assert_eq!(wb_man.calc_mode(), CalcMode::Manual);
    assert!(
        (wb_man
            .get_cell_value("Sheet1", 0, 1)
            .unwrap()
            .as_number()
            .unwrap()
            - 75.0)
            .abs()
            < 1e-6
    );
}

#[test]
fn test_task4_re_review_shift_rows_cross_sheet_ranges_and_shrink_outlines() {
    use hms_excel_core::commands::{
        GroupOutlineCommand, MergeRangeCommand, ShiftRowsBelowCommand, ToggleOutlineGroupCommand,
    };
    use hms_excel_core::formula::shift_formula_rows_ge;
    use hms_excel_core::grid::{insert_subtotal_groups, TotalsCalculation};

    // 1. Cross-sheet range RHS must NOT shift in shift_formula_rows_ge, while local refs >= min_row DO shift!
    assert_eq!(
        shift_formula_rows_ge("=SUM(Sheet2!A10:B20)", 5, 3),
        "=SUM(Sheet2!A10:B20)"
    );
    assert_eq!(
        shift_formula_rows_ge(
            "=SUM('My Sheet'!A10:B20)+SUM(Sheet2!A10:Sheet2!B20)+B12",
            10,
            -2
        ),
        "=SUM('My Sheet'!A10:B20)+SUM(Sheet2!A10:Sheet2!B20)+B10"
    );
    assert_eq!(
        shift_formula_rows_ge("=SUM(Sheet2!A10#)+A12", 10, 4),
        "=SUM(Sheet2!A10#)+A16"
    );

    // 2. ShiftRowsBelowCommand with delta < 0:
    //    - Removes a merge inside the deleted zone (del_start..start_row) with it
    //    - Drops row metadata in del_start..start_row instead of colliding or leaking onto shifted-up rows
    //    - Preserves shifted-up rows' outline levels, heights, manual hidden flags, merges >= start_row + full Undo
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.set_cell_input("Sheet2", 9, 0, "100").unwrap();
    wb.set_cell_input("Sheet2", 19, 1, "200").unwrap();

    // Deleted zone row 3 (del_start=2, start_row=4, delta=-2): has merge & old metadata on row 2
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(2, 3).unwrap(),
            CellCoord::new(3, 4).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    // As in Excel, a merge that lies wholly in the deleted rows goes with them; undo restores it.
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 4, -2)),
        &mut wb,
    )
    .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().merged_ranges().is_empty());
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges().len(), 1);
    assert!(hist.undo(&mut wb).unwrap()); // remove deleted-zone merge for clean positive test

    // Deleted zone for start_row=5, delta=-2 is rows 3..5 (3, 4); test row 3 specifically!
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_height(3, Some(42.0))
        .unwrap();
    wb.set_row_hidden("Sheet1", 3, true).unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "StaleInDeletedZone")
        .unwrap();
    hist.execute(
        Box::new(GroupOutlineCommand::rows("Sheet1", 3, 3, true)),
        &mut wb,
    )
    .unwrap();
    // Rows below start_row=5: row 5 -> height 28, outline level 2; row 6 -> cross-sheet + local formula
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_height(5, Some(28.0))
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 1, "MovedVal").unwrap();
    wb.set_cell_input("Sheet1", 6, 1, "=SUM(Sheet2!A10:B20)+B6")
        .unwrap();
    hist.execute(
        Box::new(GroupOutlineCommand::rows("Sheet1", 5, 5, true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(GroupOutlineCommand::rows("Sheet1", 5, 5, true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(7, 2).unwrap(),
            CellCoord::new(8, 3).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();

    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 5, -2)),
        &mut wb,
    )
    .unwrap();
    // Row 5 moved to row 3; row 6 moved to row 4; deleted zone rows 3..5 dropped cleanly!
    assert_eq!(wb.get_cell_display("Sheet1", 3, 0).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 3, 1).unwrap(), "MovedVal");
    assert_eq!(wb.sheet("Sheet1").unwrap().get_row_height(3).unwrap(), 28.0);
    assert_eq!(wb.sheet("Sheet1").unwrap().get_row_outline_level(3), 2);
    assert!(!wb.is_row_hidden("Sheet1", 3).unwrap());
    // Formula on row 6 (moved to row 4) preserved Sheet2!A10:B20 while shifting B6 -> B4!
    assert_eq!(
        wb.get_cell_formula("Sheet1", 4, 1).unwrap().as_deref(),
        Some("=SUM(Sheet2!A10:B20)+B4")
    );
    // Merge at rows 7..8 shifted cleanly to 5..6
    assert!(wb.sheet("Sheet1").unwrap().merge_containing(5, 2).is_some());
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.get_cell_display("Sheet1", 3, 0).unwrap(),
        "StaleInDeletedZone"
    );
    assert_eq!(wb.sheet("Sheet1").unwrap().get_row_height(5).unwrap(), 28.0);
    assert!(wb.sheet("Sheet1").unwrap().merge_containing(7, 2).is_some());

    // 3. Shrinking `replace_existing` subtotal preserves outline levels of rows strictly below `r1`!
    let mut wb_shr = Workbook::new();
    let mut hist_shr = CommandHistory::new();
    for (r, c, v) in [
        (0, 0, "Dept"),
        (0, 1, "Val"),
        (1, 0, "A"),
        (1, 1, "10"),
        (2, 0, "B"),
        (2, 1, "20"),
        (3, 0, "C"),
        (3, 1, "30"),
        (4, 0, "A"),
        (4, 1, "40"),
    ] {
        wb_shr.set_cell_input("Sheet1", r, c, v).unwrap();
    }
    // Lower independent outline block strictly below initial data (start at row 6..=7, summary row 8)
    wb_shr.set_cell_input("Sheet1", 6, 0, "Lower1").unwrap();
    wb_shr.set_cell_input("Sheet1", 7, 0, "Lower2").unwrap();
    wb_shr.set_cell_input("Sheet1", 8, 0, "LowerSum").unwrap();
    hist_shr
        .execute(
            Box::new(GroupOutlineCommand::rows("Sheet1", 6, 7, true)),
            &mut wb_shr,
        )
        .unwrap();

    // First subtotal creates 4 groups (A, B, C, A) + 1 grand = 5 inserted rows => new_end_row=9; lower block shifts +5 -> rows 11..12!
    let sub1 = insert_subtotal_groups(
        &mut wb_shr,
        &mut hist_shr,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 1).unwrap(),
        0,
        TotalsCalculation::Sum,
        &[1],
        false,
        true,
    )
    .unwrap();
    assert_eq!(sub1.new_end_row, 9);
    assert_eq!(wb_shr.get_cell_display("Sheet1", 11, 0).unwrap(), "Lower1");
    assert_eq!(wb_shr.sheet("Sheet1").unwrap().get_row_outline_level(11), 1);

    // Collapse rows 11..12 before shrinking!
    hist_shr
        .execute(
            Box::new(ToggleOutlineGroupCommand::row("Sheet1", 13, true)),
            &mut wb_shr,
        )
        .unwrap();
    assert!(wb_shr.is_row_hidden("Sheet1", 11).unwrap());

    // Change one value so adjacent A/B become fewer groups? Even cleaner: overwrite row 1..4 inside range?
    // Or put uniform Key in col 0 at rows 1..=9? Simpler: group by col 0? Wait: edit row 3 ("C" -> "B") and row 2? Wait:
    // Notice if we call replace_existing=true on a range where 1 group changed (change D2/B -> A? Edit row 2..7 directly):
    wb_shr.set_cell_input("Sheet1", 3, 0, "A").unwrap();
    wb_shr.set_cell_input("Sheet1", 5, 0, "A").unwrap();
    wb_shr.set_cell_input("Sheet1", 7, 0, "A").unwrap();
    // Now all 4 detail rows (rows 1, 3, 5, 7) have "A" -> 1 group + 1 grand total = 6 rows (new_end_row = 6 < r1 = 9, net_delta = -3!)
    let sub2 = insert_subtotal_groups(
        &mut wb_shr,
        &mut hist_shr,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(9, 1).unwrap(),
        0,
        TotalsCalculation::Sum,
        &[1],
        true,
        true,
    )
    .unwrap();
    assert_eq!(sub2.new_end_row, 6);
    // Old rows 11..12 shifted UP by -3 -> rows 8..9, and MUST retain outline level 1 & hidden state!
    assert_eq!(wb_shr.get_cell_display("Sheet1", 8, 0).unwrap(), "Lower1");
    assert_eq!(wb_shr.sheet("Sheet1").unwrap().get_row_outline_level(8), 1);
    assert!(wb_shr.is_row_hidden("Sheet1", 8).unwrap());
    // Subtotal grand total at row 6 has outline 0, old row 7/8 inside (new_end_row+1..=r1) shifted up cleanly!
    assert_eq!(wb_shr.sheet("Sheet1").unwrap().get_row_outline_level(6), 0);
    // Full Undo restores sub1 at row 11!
    assert!(hist_shr.undo(&mut wb_shr).unwrap());
    assert_eq!(wb_shr.get_cell_display("Sheet1", 11, 0).unwrap(), "Lower1");
    assert_eq!(wb_shr.sheet("Sheet1").unwrap().get_row_outline_level(11), 1);
}

#[test]
fn test_subtotal_and_shift_rows_below_updates_cf_dv_and_tables_with_undo_redo() {
    use hms_excel_core::commands::{
        CreateTableCommand, SetValidationCommand, ShiftRowsBelowCommand,
    };
    use hms_excel_core::grid::{
        insert_subtotal_groups, CellValue, TotalsCalculation, ValidationAlertStyle, ValidationRule,
        ValidationType,
    };
    use hms_excel_core::MAX_COLS;

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Subtotal block on A1:B5 (rows 0..=4): groups "A" and "B" => +3 rows inserted, shift start_row=5, delta=+3
    for (r, c, v) in [
        (0, 0, "Dept"),
        (0, 1, "Val"),
        (1, 0, "A"),
        (1, 1, "10"),
        (2, 0, "A"),
        (2, 1, "20"),
        (3, 0, "B"),
        (3, 1, "30"),
        (4, 0, "B"),
        (4, 1, "40"),
        // Lower block starting at row 7 (1-based row 8)
        (7, 0, "6"),
        (7, 1, "5"),
        (7, 2, "4"),
        (8, 0, "2"),
        (8, 1, "12"),
        (8, 2, "10"),
        // Lower Excel Table at D8:E10 (rows 7..=9) + external SUM at G1
        (7, 3, "Item"),
        (7, 4, "Amt"),
        (8, 3, "X"),
        (8, 4, "11"),
        (9, 3, "Y"),
        (9, 4, "19"),
        (0, 6, "=SUM(LowerTbl[Amt])"),
    ] {
        wb.set_cell_input("Sheet1", r, c, v).unwrap();
    }

    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(7, 3).unwrap(),
            CellCoord::new(9, 4).unwrap(),
            Some("LowerTbl".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();

    let dxf_id = wb.intern_dxf(DxfStyle {
        fill: Some(DxfFill {
            pattern: Some(FillPattern::Solid),
            fg_rgb: Some(0xFFC7CE),
            bg_rgb: None,
        }),
        ..Default::default()
    });

    // CF1: strictly >= start_row=5 (A8:A9) -> anchor shifts from A8 to A11, formula shifts =A8>C8 -> =A11>C11
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(7, 0).unwrap(), CellCoord::new(8, 0).unwrap())],
                priority: 1,
                stop_if_true: false,
                kind: CfRuleKind::Expression {
                    formula: "=A8>C8".to_string(),
                    dxf_id: Some(dxf_id),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // CF2: CellIs strictly >= 5 (B8:B9) with relative formula1 "=C8"
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(7, 1).unwrap(), CellCoord::new(8, 1).unwrap())],
                priority: 2,
                stop_if_true: false,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Greater,
                    formula1: "=C8".to_string(),
                    formula2: None,
                    dxf_id: Some(dxf_id),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // CF3: DataBar with CfvoType::Formula on B8:B9
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(7, 1).unwrap(), CellCoord::new(8, 1).unwrap())],
                priority: 3,
                stop_if_true: false,
                kind: CfRuleKind::DataBar {
                    min_cfvo: Cfvo::num(0.0),
                    max_cfvo: Cfvo::formula("=C8"),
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

    // CF4: Multi-rect A1:A2 A8:A9 -> second rect shifts, overall anchor A1 stays fixed so formula does NOT shift!
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![
                    (CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap()),
                    (CellCoord::new(7, 0).unwrap(), CellCoord::new(8, 0).unwrap()),
                ],
                priority: 4,
                stop_if_true: false,
                kind: CfRuleKind::Expression {
                    formula: "=A1>0".to_string(),
                    dxf_id: Some(dxf_id),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // CF5: Whole-column straddling rule C:C must stay intact without error/overflow
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(
                    CellCoord::new(0, 2).unwrap(),
                    CellCoord::new(MAX_ROWS - 1, 2).unwrap(),
                )],
                priority: 5,
                stop_if_true: false,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Greater,
                    formula1: "0".to_string(),
                    formula2: None,
                    dxf_id: Some(dxf_id),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();

    // DV1: Custom validation on B8:B9 -> shifts to B11:B12 and =B8>C8 -> =B11>C11
    let mut dv1 = ValidationRule::new(vec![(
        CellCoord::new(7, 1).unwrap(),
        CellCoord::new(8, 1).unwrap(),
    )]);
    dv1.dv_type = ValidationType::Custom;
    dv1.formula1 = Some("=B8>C8".to_string());
    dv1.alert_style = ValidationAlertStyle::Stop;
    hist.execute(Box::new(SetValidationCommand::new("Sheet1", dv1)), &mut wb)
        .unwrap();

    // DV2: Multi-rect validation A1:A2 A8:A9 -> anchor A1 unchanged, formula =A1<>"" stays unchanged!
    let mut dv2 = ValidationRule::new(vec![
        (CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap()),
        (CellCoord::new(7, 0).unwrap(), CellCoord::new(8, 0).unwrap()),
    ]);
    dv2.dv_type = ValidationType::Custom;
    dv2.formula1 = Some("=A1<>\"\"".to_string());
    hist.execute(Box::new(SetValidationCommand::new("Sheet1", dv2)), &mut wb)
        .unwrap();

    // Execute Subtotal on A1:B5 => shifts rows >= 5 down by +3
    let sub_res = insert_subtotal_groups(
        &mut wb,
        &mut hist,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 1).unwrap(),
        0,
        TotalsCalculation::Sum,
        &[1],
        false,
        true,
    )
    .unwrap();
    assert_eq!(sub_res.total_rows_inserted, 3);
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 6).unwrap(),
        CellValue::Number(30.0)
    );

    {
        let ws = wb.sheet("Sheet1").unwrap();
        let tbl = ws.table_by_name("LowerTbl").unwrap();
        assert_eq!(
            tbl.range,
            (
                CellCoord::new(10, 3).unwrap(),
                CellCoord::new(12, 4).unwrap()
            )
        );

        let cfs = ws.cf_rules();
        assert_eq!(
            cfs[0].sqref,
            vec![(
                CellCoord::new(10, 0).unwrap(),
                CellCoord::new(11, 0).unwrap()
            )]
        );
        assert!(
            matches!(&cfs[0].kind, CfRuleKind::Expression { formula, .. } if formula == "=A11>C11")
        );

        assert_eq!(
            cfs[1].sqref,
            vec![(
                CellCoord::new(10, 1).unwrap(),
                CellCoord::new(11, 1).unwrap()
            )]
        );
        assert!(matches!(&cfs[1].kind, CfRuleKind::CellIs { formula1, .. } if formula1 == "=C11"));

        assert_eq!(
            cfs[2].sqref,
            vec![(
                CellCoord::new(10, 1).unwrap(),
                CellCoord::new(11, 1).unwrap()
            )]
        );
        assert!(
            matches!(&cfs[2].kind, CfRuleKind::DataBar { max_cfvo, .. } if max_cfvo.val.as_deref() == Some("=C11"))
        );

        assert_eq!(
            cfs[3].sqref,
            vec![
                (CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap()),
                (
                    CellCoord::new(10, 0).unwrap(),
                    CellCoord::new(11, 0).unwrap()
                ),
            ]
        );
        assert!(
            matches!(&cfs[3].kind, CfRuleKind::Expression { formula, .. } if formula == "=A1>0")
        );

        assert_eq!(
            cfs[4].sqref,
            vec![(
                CellCoord::new(0, 2).unwrap(),
                CellCoord::new(MAX_ROWS - 1, 2).unwrap()
            )]
        );

        let dvs = ws.validation_rules();
        assert_eq!(
            dvs[0].sqref,
            vec![(
                CellCoord::new(10, 1).unwrap(),
                CellCoord::new(11, 1).unwrap()
            )]
        );
        assert_eq!(dvs[0].formula1.as_deref(), Some("=B11>C11"));
        assert_eq!(
            dvs[1].sqref,
            vec![
                (CellCoord::new(0, 0).unwrap(), CellCoord::new(1, 0).unwrap()),
                (
                    CellCoord::new(10, 0).unwrap(),
                    CellCoord::new(11, 0).unwrap()
                ),
            ]
        );
        assert_eq!(dvs[1].formula1.as_deref(), Some("=A1<>\"\""));
    }

    // Undo Subtotal -> restores exact original Table, CF, DV rules and formulas!
    assert!(hist.undo(&mut wb).unwrap());
    {
        let ws = wb.sheet("Sheet1").unwrap();
        assert_eq!(
            ws.table_by_name("LowerTbl").unwrap().range,
            (CellCoord::new(7, 3).unwrap(), CellCoord::new(9, 4).unwrap())
        );
        assert!(
            matches!(&ws.cf_rules()[0].kind, CfRuleKind::Expression { formula, .. } if formula == "=A8>C8")
        );
        assert_eq!(ws.validation_rules()[0].formula1.as_deref(), Some("=B8>C8"));
    }

    // Redo Subtotal -> re-shifts identically!
    assert!(hist.redo(&mut wb).unwrap());
    {
        let ws = wb.sheet("Sheet1").unwrap();
        assert_eq!(
            ws.table_by_name("LowerTbl").unwrap().range,
            (
                CellCoord::new(10, 3).unwrap(),
                CellCoord::new(12, 4).unwrap()
            )
        );
        assert!(
            matches!(&ws.cf_rules()[0].kind, CfRuleKind::Expression { formula, .. } if formula == "=A11>C11")
        );
        assert_eq!(
            ws.validation_rules()[0].formula1.as_deref(),
            Some("=B11>C11")
        );
    }

    // Negative delta ShiftRowsBelowCommand drops rules wholly inside deleted zone (rows 8..10, start=10, delta=-2)
    hist.execute(
        Box::new(AddCfRuleCommand::new(
            "Sheet1",
            ConditionalFormatRule {
                id: 0,
                sqref: vec![(CellCoord::new(8, 5).unwrap(), CellCoord::new(9, 5).unwrap())],
                priority: 6,
                stop_if_true: false,
                kind: CfRuleKind::CellIs {
                    operator: CfOperator::Greater,
                    formula1: "1".to_string(),
                    formula2: None,
                    dxf_id: Some(dxf_id),
                },
            },
        )),
        &mut wb,
    )
    .unwrap();
    let count_before_del = wb.sheet("Sheet1").unwrap().cf_rules().len();
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 10, -2)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().cf_rules().len(),
        count_before_del - 1
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("LowerTbl")
            .unwrap()
            .range,
        (
            CellCoord::new(8, 3).unwrap(),
            CellCoord::new(10, 4).unwrap()
        )
    );
    assert!(
        matches!(&wb.sheet("Sheet1").unwrap().cf_rules()[0].kind, CfRuleKind::Expression { formula, .. } if formula == "=A9>C9")
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().validation_rules()[0]
            .formula1
            .as_deref(),
        Some("=B9>C9")
    );
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().cf_rules().len(),
        count_before_del
    );
    let _ = MAX_COLS;
}

#[test]
fn test_remove_duplicates_full_table_clamps_totals_and_shift_prevalidates_filter_hidden() {
    use hms_excel_core::commands::{
        ApplyColumnFilterCommand, CreateTableCommand, RemoveDuplicatesCommand,
        SetTableColumnTotalCommand, ShiftRowsBelowCommand, SortRangeCommand,
        ToggleAutoFilterCommand, UpdateTableCommand,
    };
    use hms_excel_core::grid::{
        CellValue, FilterColumnRule, SortKey, SortOn, SortOrder, SortSpec, TotalsCalculation,
    };

    // 1. Explicit full-table RemoveDuplicates selection spanning Totals Row clamps to exclude Totals Row & shifts it up
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    for (r, (k, v)) in [
        ("Item", "Amt"),
        ("Pen", "10"),
        ("Pen", "10"),
        ("Book", "25"),
    ]
    .into_iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 0, k).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, v).unwrap();
    }
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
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
        Box::new(UpdateTableCommand::show_totals("Sheet1", "OrderTbl", true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetTableColumnTotalCommand::by_name(
            "Sheet1",
            "OrderTbl",
            "Amt",
            TotalsCalculation::Sum,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(45.0)
    );

    // Select full table A1:B5 (rows 0..=4, explicitly including Totals Row 4!)
    hist.execute(
        Box::new(RemoveDuplicatesCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(4, 1).unwrap(),
            vec![0, 1],
            true,
        )),
        &mut wb,
    )
    .unwrap();
    let tbl = wb
        .sheet("Sheet1")
        .unwrap()
        .table_by_name("OrderTbl")
        .unwrap();
    assert_eq!(
        tbl.range,
        (CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 1).unwrap())
    );
    assert_eq!(tbl.totals_row(), Some(3));
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(35.0)
    );
    assert_eq!(wb.get_cell_value("Sheet1", 4, 1).unwrap(), CellValue::Empty);

    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("OrderTbl")
            .unwrap()
            .totals_row(),
        Some(4)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(45.0)
    );

    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .table_by_name("OrderTbl")
            .unwrap()
            .totals_row(),
        Some(3)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(35.0)
    );

    // 2. Sheet SortState shrinks cleanly on sheet RemoveDuplicates + undo/redo
    let mut wb_ss = Workbook::new();
    let mut hist_ss = CommandHistory::new();
    for (r, (k, v)) in [("Tag", "Val"), ("B", "1"), ("B", "1"), ("A", "2")]
        .into_iter()
        .enumerate()
    {
        wb_ss.set_cell_input("Sheet1", r as u32, 0, k).unwrap();
        wb_ss.set_cell_input("Sheet1", r as u32, 1, v).unwrap();
    }
    hist_ss
        .execute(
            Box::new(SortRangeCommand::new(
                "Sheet1",
                SortSpec {
                    range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 1).unwrap()),
                    has_header: true,
                    case_sensitive: false,
                    keys: vec![SortKey {
                        col_offset: 0,
                        order: SortOrder::Ascending,
                        sort_on: SortOn::Values,
                        target_rgb: None,
                        case_sensitive: false,
                        custom_list: None,
                    }],
                },
            )),
            &mut wb_ss,
        )
        .unwrap();
    hist_ss
        .execute(
            Box::new(RemoveDuplicatesCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(3, 1).unwrap(),
                vec![0, 1],
                true,
            )),
            &mut wb_ss,
        )
        .unwrap();
    assert_eq!(
        wb_ss.sheet("Sheet1").unwrap().sort_state().unwrap().range,
        (CellCoord::new(1, 0).unwrap(), CellCoord::new(2, 1).unwrap())
    );
    assert!(hist_ss.undo(&mut wb_ss).unwrap());
    assert_eq!(
        wb_ss.sheet("Sheet1").unwrap().sort_state().unwrap().range,
        (CellCoord::new(1, 0).unwrap(), CellCoord::new(3, 1).unwrap())
    );
    assert!(hist_ss.redo(&mut wb_ss).unwrap());
    assert_eq!(
        wb_ss.sheet("Sheet1").unwrap().sort_state().unwrap().range,
        (CellCoord::new(1, 0).unwrap(), CellCoord::new(2, 1).unwrap())
    );

    // 3. ShiftRowsBelowCommand pre-validates filter_hidden_rows bounds BEFORE any worksheet mutation
    let mut wb_flt = Workbook::new();
    let mut hist_flt = CommandHistory::new();
    wb_flt.set_cell_input("Sheet1", 0, 0, "Hdr").unwrap();
    wb_flt.set_cell_input("Sheet1", 1, 0, "Keep").unwrap();
    wb_flt.set_cell_input("Sheet1", 2, 0, "Hide").unwrap();
    wb_flt
        .set_cell_input("Sheet1", MAX_ROWS - 1, 0, "HideBottom")
        .unwrap();
    hist_flt
        .execute(
            Box::new(ToggleAutoFilterCommand::new(
                "Sheet1",
                Some((
                    CellCoord::new(0, 0).unwrap(),
                    CellCoord::new(MAX_ROWS - 1, 0).unwrap(),
                )),
                Some(true),
                None,
            )),
            &mut wb_flt,
        )
        .unwrap();
    hist_flt
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(FilterColumnRule::Values {
                    values: vec!["Keep".to_string()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb_flt,
        )
        .unwrap();
    assert!(wb_flt
        .sheet("Sheet1")
        .unwrap()
        .filter_hidden_rows()
        .contains(&(MAX_ROWS - 1)));
    let err = hist_flt.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 1, 1)),
        &mut wb_flt,
    );
    assert!(err.is_err());
    // Must not have mutated cell row 1 or row 2 before failing!
    assert_eq!(
        wb_flt.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("Keep".into())
    );
    assert_eq!(
        wb_flt.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Hide".into())
    );
}

#[test]
fn test_shift_rows_below_and_outline_diff_with_row_bands() {
    use hms_excel_core::commands::{
        GroupOutlineCommand, ResizeAxisRangeCommand, ShiftRowsBelowCommand,
        ToggleOutlineGroupCommand,
    };
    use hms_excel_core::grid::CellValue;

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "=SUBTOTAL(109, A2:A450)")
        .unwrap();
    wb.set_cell_input("Sheet1", 10, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 20, 0, "100").unwrap();

    hist.execute(
        Box::new(ResizeAxisRangeCommand::row_height_range(
            "Sheet1",
            10,
            410,
            Some(34.0),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_rows_hidden_range("Sheet1", 15, 350, true).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );

    // Shift down by +5 starting at row 12 -> 10..11 unshifted, 12..410 -> 17..415, hidden 15..350 -> 20..355
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 12, 5)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(11).unwrap(),
        34.0
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(13).unwrap(),
        20.0
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(17).unwrap(),
        34.0
    );
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(415).unwrap(),
        34.0
    );
    assert!(!wb.is_row_hidden("Sheet1", 15).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 20).unwrap());
    assert!(wb.is_row_hidden("Sheet1", 355).unwrap());
    assert!(!wb.is_row_hidden("Sheet1", 356).unwrap());

    // Undo restores original bands cleanly
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(410).unwrap(),
        34.0
    );
    assert!(wb.is_row_hidden("Sheet1", 15).unwrap());
    assert!(!wb.is_row_hidden("Sheet1", 355).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );

    // Redo re-applies shifted bands
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(415).unwrap(),
        34.0
    );
    assert!(wb.is_row_hidden("Sheet1", 355).unwrap());

    // Delete rows 17..27 (delta = -10 at start_row = 27) clips deleted section & shifts remainder up
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 27, -10)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_row_height(405).unwrap(),
        34.0
    );
    assert!(wb.is_row_hidden("Sheet1", 345).unwrap());
    assert!(!wb.is_row_hidden("Sheet1", 346).unwrap());

    // Outline toggle on already band-hidden rows must not break or drop band-hidden flags
    hist.execute(
        Box::new(GroupOutlineCommand::rows("Sheet1", 20, 22, true)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleOutlineGroupCommand::row("Sheet1", 23, true)),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_row_hidden("Sheet1", 21).unwrap());

    // Finite band overflow near MAX_ROWS errors cleanly without partial mutation
    let mut wb_ov = Workbook::new();
    let mut h_ov = CommandHistory::new();
    h_ov.execute(
        Box::new(ResizeAxisRangeCommand::row_height_range(
            "Sheet1",
            MAX_ROWS - 400,
            MAX_ROWS - 2,
            Some(30.0),
        )),
        &mut wb_ov,
    )
    .unwrap();
    assert!(h_ov
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 5, 10)),
            &mut wb_ov
        )
        .is_err());
    assert_eq!(
        wb_ov
            .sheet("Sheet1")
            .unwrap()
            .get_row_height(MAX_ROWS - 2)
            .unwrap(),
        30.0
    );

    // Full-sheet height band (0..=MAX_ROWS-1) permits Insert Rows without RowOutOfBounds
    let mut wb_full = Workbook::new();
    let mut h_full = CommandHistory::new();
    wb_full.set_cell_input("Sheet1", 5, 0, "Data").unwrap();
    h_full
        .execute(
            Box::new(ResizeAxisRangeCommand::row_height_range(
                "Sheet1",
                0,
                MAX_ROWS - 1,
                Some(27.5),
            )),
            &mut wb_full,
        )
        .unwrap();
    h_full
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, 3)),
            &mut wb_full,
        )
        .unwrap();
    assert_eq!(
        wb_full.get_cell_value("Sheet1", 8, 0).unwrap(),
        CellValue::Text("Data".into())
    );
    assert_eq!(
        wb_full.sheet("Sheet1").unwrap().get_row_height(8).unwrap(),
        27.5
    );
}

fn list_rule(formula: &str) -> hms_excel_core::grid::validation::ValidationRule {
    use hms_excel_core::grid::validation::{ValidationRule, ValidationType};
    let a1 = CellCoord { row: 0, col: 0 };
    let mut rule = ValidationRule::new(vec![(a1, a1)]);
    rule.dv_type = ValidationType::List;
    rule.formula1 = Some(formula.into());
    rule
}

/// A list from a name or a formula must not become typed text when a file is saved again.
#[test]
fn lists_from_names_and_formulas_stay_formulas() {
    use hms_excel_core::commands::SetValidationCommand;
    for (typed, in_file, read) in [
        ("=Ds", "Ds", "=Ds"),
        ("=INDIRECT(B1)", "INDIRECT(B1)", "=INDIRECT(B1)"),
        (
            "=OFFSET($H$1,0,0,2,1)",
            "OFFSET($H$1,0,0,2,1)",
            "=OFFSET($H$1,0,0,2,1)",
        ),
        ("=H1", "H1", "=H1"),
        ("\"a,b\"", "\"a,b\"", "\"a,b\""),
        ("có,không", "\"có,không\"", "\"có,không\""),
    ] {
        let mut wb = Workbook::new();
        let mut h = CommandHistory::new();
        let one = SetValidationCommand::new("Sheet1", list_rule(typed));
        h.execute(Box::new(one), &mut wb).unwrap();
        for _ in 0..2 {
            let bytes = write_xlsx_bytes(&wb).unwrap();
            let xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
            let want = format!("<formula1>{in_file}</formula1>");
            assert!(xml.replace("&quot;", "\"").contains(&want), "{xml}");
            wb = read_xlsx_bytes(&bytes).unwrap();
            let rule = &wb.sheet("Sheet1").unwrap().validation_rules()[0];
            assert_eq!(rule.formula1.as_deref(), Some(read));
        }
    }
}

/// Files store limits without `=`; those that are cells shift, all others stay.
#[test]
fn limits_that_are_cells_shift() {
    use hms_excel_core::grid::validation::ValidationType;
    for (kind, f, after) in [
        (ValidationType::Whole, "B1", "D4"),
        (ValidationType::Decimal, "$B1+1", "$B4+1"),
        (ValidationType::Whole, "=B1", "=D4"),
        (ValidationType::Whole, "5", "5"),
        (ValidationType::Time, "10:30", "10:30"),
        (ValidationType::Time, "10:30 AM", "10:30 AM"),
        (ValidationType::Date, "2026-01-05", "2026-01-05"),
        (ValidationType::Custom, "B1>0", "D4>0"),
        (ValidationType::List, "B1,B2", "B1,B2"),
    ] {
        let mut rule = list_rule(f);
        rule.dv_type = kind;
        rule.shift_relative_formulas(3, 2);
        assert_eq!(rule.formula1.as_deref(), Some(after), "{kind:?} {f}");
    }
}
