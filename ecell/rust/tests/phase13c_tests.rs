use std::io::{Cursor, Read, Write};

use std::sync::{Arc, Mutex};

use hms_excel_core::commands::{
    CommandHistory, CreateChartCommand, RunVbaMacroCommand, VbaMacroOutput,
};
use hms_excel_core::formula::EvalValue;
use hms_excel_core::grid::{
    evaluate_chart_snapshot, AnchorKind, AnchorPoint, CellCoord, CellValue, ChartAxisGroup,
    ChartAxisSpec, ChartAxisType, ChartSeries, ChartSpec, ChartType, Workbook, XlCellType,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use hms_excel_core::vba::VbaModuleKind;
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn replace_zip_entry(xlsx_bytes: &[u8], target: &str, new_data: &[u8]) -> Vec<u8> {
    let mut ar = ZipArchive::new(Cursor::new(xlsx_bytes)).unwrap();
    let mut out = Cursor::new(Vec::new());
    {
        let mut zw = ZipWriter::new(&mut out);
        let opts = SimpleFileOptions::default();
        for i in 0..ar.len() {
            let mut f = ar.by_index(i).unwrap();
            let name = f.name().to_string();
            zw.start_file(&name, opts).unwrap();
            if name == target {
                zw.write_all(new_data).unwrap();
            } else {
                let mut buf = Vec::new();
                f.read_to_end(&mut buf).unwrap();
                zw.write_all(&buf).unwrap();
            }
        }
        zw.finish().unwrap();
    }
    out.into_inner()
}

fn read_zip_entry(xlsx_bytes: &[u8], target: &str) -> String {
    let mut ar = ZipArchive::new(Cursor::new(xlsx_bytes)).unwrap();
    let mut f = ar.by_name(target).unwrap();
    let mut s = String::new();
    f.read_to_string(&mut s).unwrap();
    s
}

#[test]
fn test_phase13c_special_cells_value_mask_filtering() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Header").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "#DIV/0!").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=5*4").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "=\"ok\"").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "=1=1").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "=1/0").unwrap();
    wb.recalculate();

    let scope = [(CellCoord { row: 0, col: 0 }, CellCoord { row: 3, col: 1 })];

    // XlSpecialCellsValue: xlNumbers=1, xlTextValues=2, xlLogical=4, xlErrors=16
    let const_nums = wb
        .go_to_special_filtered("Sheet1", Some(&scope), XlCellType::Constants, Some(1))
        .unwrap();
    assert_eq!(const_nums, vec![CellCoord { row: 1, col: 0 }]);

    let const_text = wb
        .go_to_special_filtered("Sheet1", Some(&scope), XlCellType::Constants, Some(2))
        .unwrap();
    assert_eq!(const_text, vec![CellCoord { row: 0, col: 0 }]);

    let const_bool_err = wb
        .go_to_special_filtered("Sheet1", Some(&scope), XlCellType::Constants, Some(4 | 16))
        .unwrap();
    assert_eq!(
        const_bool_err,
        vec![CellCoord { row: 2, col: 0 }, CellCoord { row: 3, col: 0 }]
    );

    let form_nums = wb
        .go_to_special_filtered("Sheet1", Some(&scope), XlCellType::Formulas, Some(1))
        .unwrap();
    assert_eq!(form_nums, vec![CellCoord { row: 0, col: 1 }]);

    let form_err = wb
        .go_to_special_filtered("Sheet1", Some(&scope), XlCellType::Formulas, Some(16))
        .unwrap();
    assert_eq!(form_err, vec![CellCoord { row: 3, col: 1 }]);

    let all_forms = wb
        .go_to_special_filtered("Sheet1", Some(&scope), XlCellType::Formulas, None)
        .unwrap();
    assert_eq!(all_forms.len(), 4);
}

#[test]
fn test_phase13c_combo_chart_excel16_xml_and_multiplot_roundtrip() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Month").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "Baseline").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "Margin").unwrap();
    for (r, (m, s, b, mg)) in [("Jan", "100", "60", "0.2"), ("Feb", "150", "80", "0.35")]
        .into_iter()
        .enumerate()
    {
        let r = (r + 1) as u32;
        wb.set_cell_input("Sheet1", r, 0, m).unwrap();
        wb.set_cell_input("Sheet1", r, 1, s).unwrap();
        wb.set_cell_input("Sheet1", r, 2, b).unwrap();
        wb.set_cell_input("Sheet1", r, 3, mg).unwrap();
    }
    wb.recalculate();

    // Multi-plotArea 3-plot Combo (ColumnClustered Primary + Area Primary + LineMarkers Secondary)
    let mut combo3 = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    combo3.title = Some("3-Plot Combo".to_string());
    combo3.y_axis.title = Some("USD".to_string());
    combo3.secondary_y_axis = Some(ChartAxisSpec {
        axis_type: ChartAxisType::Value,
        axis_group: ChartAxisGroup::Secondary,
        title: Some("Rate %".to_string()),
        num_format: Some("0%".to_string()),
        ..ChartAxisSpec::default_value(ChartAxisGroup::Secondary)
    });
    combo3.series = vec![
        ChartSeries {
            name: Some("Sales".to_string()),
            categories_formula: Some("Sheet1!$A$2:$A$3".to_string()),
            values_formula: "Sheet1!$B$2:$B$3".to_string(),
            chart_type: Some(ChartType::ColumnClustered),
            axis_group: ChartAxisGroup::Primary,
            ..Default::default()
        },
        ChartSeries {
            name: Some("Baseline".to_string()),
            categories_formula: Some("Sheet1!$A$2:$A$3".to_string()),
            values_formula: "Sheet1!$C$2:$C$3".to_string(),
            chart_type: Some(ChartType::Area),
            axis_group: ChartAxisGroup::Primary,
            ..Default::default()
        },
        ChartSeries {
            name: Some("Margin".to_string()),
            categories_formula: Some("Sheet1!$A$2:$A$3".to_string()),
            values_formula: "Sheet1!$D$2:$D$3".to_string(),
            chart_type: Some(ChartType::LineMarkers),
            axis_group: ChartAxisGroup::Secondary,
            ..Default::default()
        },
    ];
    let mut hist = CommandHistory::new();
    let anchor = AnchorKind::OneCell {
        from: AnchorPoint {
            col: 5,
            col_off_emu: 0,
            row: 0,
            row_off_emu: 0,
        },
        width_emu: 4_800_000,
        height_emu: 3_000_000,
    };
    hist.execute(
        Box::new(CreateChartCommand::new("Sheet1", combo3, anchor)),
        &mut wb,
    )
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let chart_xml = read_zip_entry(&bytes, "xl/charts/chart1.xml");
    assert!(chart_xml.contains("<c:barChart>"));
    assert!(chart_xml.contains("<c:areaChart>"));
    assert!(chart_xml.contains("<c:lineChart>"));
    assert!(chart_xml.contains("<c:crosses val=\"max\"/>"));
    assert!(chart_xml.contains("<c:axPos val=\"r\"/>"));
    // Hidden secondary catAx matches EXCEL.EXE 16.0 (`delete val="1"` & `axPos val="b"`)
    assert!(chart_xml.contains("<c:delete val=\"1\"/><c:axPos val=\"b\"/>"));

    let mut wb_rt = read_xlsx_bytes(&bytes).unwrap();
    wb_rt.recalculate();
    let charts_rt = wb_rt.charts();
    assert_eq!(charts_rt.len(), 1);
    let rt = &charts_rt[0];
    assert_eq!(rt.series.len(), 3);
    assert_eq!(rt.series[0].chart_type, Some(ChartType::ColumnClustered));
    assert_eq!(rt.series[1].chart_type, Some(ChartType::Area));
    assert_eq!(rt.series[2].chart_type, Some(ChartType::LineMarkers));
    assert_eq!(rt.series[2].axis_group, ChartAxisGroup::Secondary);
    let snap = evaluate_chart_snapshot(&wb_rt, rt.id).unwrap();
    assert!(snap.has_secondary_axis);
    assert_eq!(
        snap.secondary_y_axis.unwrap().spec.num_format.as_deref(),
        Some("0%")
    );

    // Exact OOXML chart1.xml from live EXCEL.EXE 16.0 parses with 2 plotAreas & secondary valAx
    let excel16_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Excel16 Combo</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>
        <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f></c:numRef></c:val></c:ser>
        <c:gapWidth val="150"/>
        <c:axId val="580085800"/><c:axId val="580085080"/>
      </c:barChart>
      <c:lineChart>
        <c:grouping val="standard"/><c:varyColors val="0"/>
        <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:f>Sheet1!$D$1</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$D$2:$D$3</c:f></c:numRef></c:val></c:ser>
        <c:marker val="1"/><c:smooth val="0"/>
        <c:axId val="577531496"/><c:axId val="577530416"/>
      </c:lineChart>
      <c:catAx><c:axId val="580085800"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="580085080"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/></c:catAx>
      <c:valAx><c:axId val="580085080"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="580085800"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>
      <c:valAx><c:axId val="577530416"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Margin %</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:numFmt formatCode="0%" sourceLinked="0"/><c:crossAx val="577531496"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>
      <c:catAx><c:axId val="577531496"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:crossAx val="577530416"/><c:auto val="1"/><c:lblAlgn val="ctr"/></c:catAx>
    </c:plotArea>
    <c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>
  </c:chart>
</c:chartSpace>"#;
    let patched_xlsx = replace_zip_entry(&bytes, "xl/charts/chart1.xml", excel16_xml.as_bytes());
    let wb_xl = read_xlsx_bytes(&patched_xlsx).unwrap();
    let parsed = &wb_xl.charts()[0];
    assert_eq!(parsed.title.as_deref(), Some("Excel16 Combo"));
    assert_eq!(parsed.series.len(), 2);
    assert_eq!(
        parsed.series[0].chart_type,
        Some(ChartType::ColumnClustered)
    );
    assert_eq!(parsed.series[0].axis_group, ChartAxisGroup::Primary);
    assert_eq!(parsed.series[1].chart_type, Some(ChartType::LineMarkers));
    assert_eq!(parsed.series[1].axis_group, ChartAxisGroup::Secondary);
    let sy = parsed.secondary_y_axis.as_ref().expect("secondary Y axis");
    assert_eq!(sy.title.as_deref(), Some("Margin %"));
    assert_eq!(sy.num_format.as_deref(), Some("0%"));
    assert_eq!(sy.crosses.as_deref(), Some("max"));
}

#[test]
fn test_phase13c_vba_run_with_module_qualification_and_args() {
    let mut wb = Workbook::new();
    wb.set_vba_source_module(
        "ModAlpha",
        VbaModuleKind::Standard,
        "Function Compute(ByVal a As Double, Optional ByVal b As Double = 5) As Double\nCompute = a * 2 + b\nEnd Function\n",
    )
    .unwrap();
    wb.set_vba_source_module(
        "ModBeta",
        VbaModuleKind::Standard,
        "Function Compute(ByVal a As Double, Optional ByVal b As Double = 100) As Double\nCompute = a + b\nEnd Function\n",
    )
    .unwrap();

    let mut hist = CommandHistory::new();
    let sink_a: Arc<Mutex<Option<VbaMacroOutput>>> = Arc::new(Mutex::new(None));
    let cmd_a = RunVbaMacroCommand::new(
        "Compute".to_string(),
        vec![Some(EvalValue::Scalar(CellValue::Number(10.0)))],
        Some("Sheet1".to_string()),
    )
    .with_module(Some("ModAlpha".to_string()))
    .with_output_sink(sink_a.clone());
    hist.execute(Box::new(cmd_a), &mut wb).unwrap();
    let out_a = sink_a.lock().unwrap().take().unwrap();
    assert_eq!(
        out_a.value,
        Some(EvalValue::Scalar(CellValue::Number(25.0)))
    );

    let sink_b: Arc<Mutex<Option<VbaMacroOutput>>> = Arc::new(Mutex::new(None));
    let cmd_b = RunVbaMacroCommand::new(
        "Compute".to_string(),
        vec![
            Some(EvalValue::Scalar(CellValue::Number(10.0))),
            Some(EvalValue::Scalar(CellValue::Number(3.0))),
        ],
        Some("Sheet1".to_string()),
    )
    .with_module(Some("ModBeta".to_string()))
    .with_output_sink(sink_b.clone());
    hist.execute(Box::new(cmd_b), &mut wb).unwrap();
    let out_b = sink_b.lock().unwrap().take().unwrap();
    assert_eq!(
        out_b.value,
        Some(EvalValue::Scalar(CellValue::Number(13.0)))
    );
}
