use std::io::{Cursor, Write};

use hms_excel_core::commands::{CommandHistory, MergeRangeCommand, SetStyleCommand};
use hms_excel_core::format::parser::parse_format;
use hms_excel_core::grid::{
    BorderEdge, BorderLineStyle, BorderWeight, BordersStyle, CalcMode, CellComment, CellCoord,
    CellHyperlink, CellRecord, CellStyle, CellValue, ExcelError, FillPattern, FillStyle,
    FindLookIn, FindOptions, FontStyle, GridError, HorizontalAlign, SheetVisibility, StoredValue,
    StylePatch, UnderlineStyle, VerticalAlign, Workbook, XlCellType,
};
use hms_excel_core::ooxml::{
    builtin_num_fmt, col_width_chars_to_px, col_width_px_to_chars, read_xlsx_bytes,
    row_height_pt_to_px, row_height_px_to_pt,
    theme::{apply_tint, IndexedPalette, ThemePalette},
    write_xlsx_bytes, write_xlsx_path,
};
use hms_excel_core::{MAX_COLS, MAX_ROWS};
use std::collections::HashSet;
use std::io::Read;
use zip::write::SimpleFileOptions;
use zip::ZipArchive;
use zip::ZipWriter;

fn build_zip(entries: &[(&str, &[u8])]) -> Vec<u8> {
    let mut buf = Cursor::new(Vec::new());
    {
        let mut zw = ZipWriter::new(&mut buf);
        let opts =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        for (name, data) in entries {
            zw.start_file(*name, opts).unwrap();
            zw.write_all(data).unwrap();
        }
        zw.finish().unwrap();
    }
    buf.into_inner()
}

#[test]
fn test_theme_tint_and_indexed_colors() {
    let theme = ThemePalette::default_office();
    // Excel swaps 0<->1 (lt1/dk1) and 2<->3 (lt2/dk2)
    assert_eq!(theme.resolve_theme(0, None), Some(0xFFFFFF)); // lt1
    assert_eq!(theme.resolve_theme(1, None), Some(0x000000)); // dk1
    assert_eq!(theme.resolve_theme(2, None), Some(0xEEECE1)); // lt2
    assert_eq!(theme.resolve_theme(3, None), Some(0x1F497D)); // dk2
    assert_eq!(theme.resolve_theme(4, None), Some(0x4F81BD)); // accent1
    assert_eq!(theme.resolve_theme(10, None), Some(0x0000FF)); // hlink
    assert_eq!(theme.resolve_theme(11, None), Some(0x800080)); // folHlink
    assert_eq!(theme.resolve_theme(12, None), None);

    // Zero tint leaves color unchanged
    assert_eq!(apply_tint(0x4F81BD, 0.0), 0x4F81BD);
    // Positive tint lightens toward white, negative tint darkens toward black
    let light = apply_tint(0x4F81BD, 0.4);
    assert!(light != 0x4F81BD);
    assert!((light >> 16) > 0x4F && ((light >> 8) & 0xFF) > 0x81 && (light & 0xFF) > 0xBD);

    let dark = apply_tint(0x4F81BD, -0.25);
    assert!((dark >> 16) < 0x4F && ((dark >> 8) & 0xFF) < 0x81 && (dark & 0xFF) < 0xBD);

    // Pure black +0.5 -> mid-gray (~0x808080), pure white -0.5 -> mid-gray (~0x808080)
    let black_tinted = apply_tint(0x000000, 0.5);
    assert_eq!(black_tinted, 0x808080);
    let white_tinted = apply_tint(0xFFFFFF, -0.5);
    assert_eq!(white_tinted, 0x808080);

    // Exact live EXCEL.EXE 240-scale HLS parity checks
    assert_eq!(apply_tint(0x4F81BD, 0.399_975_585_192_419_2), 0x95B3D7);
    assert_eq!(apply_tint(0xC0504D, -0.249_977_111_117_893), 0x963634);
    assert_eq!(apply_tint(0x4472C4, 0.399_975_585_192_419_2), 0x8EA9DB);
    assert_eq!(apply_tint(0xE7E6E6, -0.249_977_111_117_893), 0xAEAAAA);

    // Custom theme XML parsing
    let custom_theme_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
    <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Custom">
      <a:themeElements>
        <a:clrScheme name="Custom">
          <a:dk1><a:srgbClr val="112233"/></a:dk1>
          <a:lt1><a:srgbClr val="FAFAFA"/></a:lt1>
          <a:dk2><a:srgbClr val="223344"/></a:dk2>
          <a:lt2><a:srgbClr val="EAEAEA"/></a:lt2>
          <a:accent1><a:srgbClr val="AA0000"/></a:accent1>
          <a:accent2><a:srgbClr val="00AA00"/></a:accent2>
          <a:accent3><a:srgbClr val="0000AA"/></a:accent3>
          <a:accent4><a:srgbClr val="AAAA00"/></a:accent4>
          <a:accent5><a:srgbClr val="00AAAA"/></a:accent5>
          <a:accent6><a:srgbClr val="AA00AA"/></a:accent6>
          <a:hlink><a:srgbClr val="123456"/></a:hlink>
          <a:folHlink><a:srgbClr val="654321"/></a:folHlink>
        </a:clrScheme>
      </a:themeElements>
    </a:theme>"#;
    let parsed_theme = ThemePalette::from_xml(custom_theme_xml).unwrap();
    assert_eq!(parsed_theme.resolve_theme(0, None), Some(0xFAFAFA));
    assert_eq!(parsed_theme.resolve_theme(1, None), Some(0x112233));
    assert_eq!(parsed_theme.resolve_theme(4, None), Some(0xAA0000));

    // Indexed colors 0..=63, 64+ = automatic (None)
    let idx_pal = IndexedPalette::default_ecmascript();
    assert_eq!(idx_pal.resolve(0), Some(0x000000));
    assert_eq!(idx_pal.resolve(1), Some(0xFFFFFF));
    assert_eq!(idx_pal.resolve(2), Some(0xFF0000));
    assert_eq!(idx_pal.resolve(10), Some(0xFF0000));
    assert_eq!(idx_pal.resolve(63), Some(0x333333));
    assert_eq!(idx_pal.resolve(64), None);
    assert_eq!(idx_pal.resolve(65), None);
}

#[test]
fn test_builtin_num_fmts_and_axis_conversions() {
    for id in 0..=49u32 {
        let pat = builtin_num_fmt(id);
        assert!(
            parse_format(pat).is_ok(),
            "builtin numFmtId {id} ('{pat}') failed to parse"
        );
    }
    assert_eq!(builtin_num_fmt(0), "General");
    assert_eq!(builtin_num_fmt(9), "0%");
    assert_eq!(builtin_num_fmt(14), "mm-dd-yy");
    assert_eq!(builtin_num_fmt(49), "@");

    assert!((col_width_chars_to_px(0.5) - 6.0).abs() < 1e-9);
    assert!((col_width_chars_to_px(1.0) - 12.0).abs() < 1e-9);
    assert!((col_width_chars_to_px(20.0) - 145.0).abs() < 1e-9);
    assert!((col_width_px_to_chars(145.0) - 20.0).abs() < 1e-9);
    assert!((col_width_px_to_chars(6.0) - 0.5).abs() < 1e-9);
    assert!((row_height_pt_to_px(15.0) - 20.0).abs() < 1e-9);
    assert!((row_height_pt_to_px(30.0) - 40.0).abs() < 1e-9);
    assert!((row_height_px_to_pt(40.0) - 30.0).abs() < 1e-9);
}

#[test]
fn test_read_xlsx_bytes_full_features_and_cached_v_preservation() {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
</Types>"#;

    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;

    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/>
  <bookViews><workbookView activeTab="0"/></bookViews>
  <sheets>
    <sheet name="Main" sheetId="1" state="visible" r:id="rId1"/>
    <sheet name="HiddenData" sheetId="2" state="hidden" r:id="rId2"/>
  </sheets>
  <calcPr calcId="191029" calcMode="auto"/>
</workbook>"#;

    let workbook_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"#;

    let theme_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
      <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
      <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
      <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
      <a:accent4><a:srgbClr val="8064A2"/></a:accent4>
      <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
      <a:accent6><a:srgbClr val="F79646"/></a:accent6>
      <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
    </a:clrScheme>
  </a:themeElements>
</a:theme>"#;

    // Notice <colors><indexedColors> at the end overrides index 10 to 0x123456!
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="&quot;USD &quot;#,##0.00"/>
  </numFmts>
  <fonts count="2">
    <font><name val="Calibri"/><sz val="11"/><color theme="1"/></font>
    <font><name val="Arial"/><sz val="14"/><b/><i/><u val="double"/><strike/><color indexed="10"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.4"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border diagonalUp="1">
      <left style="medium"><color rgb="FF00AA00"/></left>
      <bottom style="double"><color auto="1"/></bottom>
      <diagonal style="thin"><color rgb="FFFF0000"/></diagonal>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="3">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="1" fillId="2" borderId="1" applyAlignment="1" xfId="0">
      <alignment horizontal="center" vertical="top" wrapText="1" indent="2" textRotation="135"/>
    </xf>
    <xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0"/>
  </cellXfs>
  <colors>
    <indexedColors>
      <rgbColor rgb="00000000"/><rgbColor rgb="00FFFFFF"/><rgbColor rgb="00FF0000"/><rgbColor rgb="0000FF00"/>
      <rgbColor rgb="000000FF"/><rgbColor rgb="00FFFF00"/><rgbColor rgb="00FF00FF"/><rgbColor rgb="0000FFFF"/>
      <rgbColor rgb="00000000"/><rgbColor rgb="00FFFFFF"/><rgbColor rgb="00123456"/>
    </indexedColors>
  </colors>
</styleSheet>"#;

    // Shared strings: plain, rich text + xml:space="preserve", _x000D_ escape, and <rPh> phonetic that MUST be ignored!
    let sst_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3">
  <si><t xml:space="preserve">  spaced &amp; text  </t></si>
  <si><r><t>Rich </t></r><r><rPr><b/></rPr><t>Line1_x000D_Line2</t></r><rPh sb="0" eb="4"><t>PHONETIC_IGNORE</t></rPh></si>
  <si><t>FindMeInCell</t></si>
</sst>"#;

    let sheet1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/docs" TargetMode="External"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>
</Relationships>"#;

    let comments_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Alice</author></authors>
  <commentList>
    <comment ref="A1" authorId="0"><text><r><t>Check </t></r><r><t>variance_x000A_urgent</t></r></text></comment>
  </commentList>
</comments>"#;

    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><tabColor theme="4" tint="0.4"/></sheetPr>
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>
    </sheetView>
  </sheetViews>
  <cols>
    <col min="2" max="2" width="20" customWidth="1"/>
    <col min="3" max="3" hidden="1" width="12" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1" ht="30" customHeight="1">
      <c r="A1" s="1"><v>1234.5</v></c>
      <c r="B1" t="s"><v>0</v></c>
      <c r="C1" t="s"><v>1</v></c>
      <c r="D1" t="b"><v>1</v></c>
      <c r="E1" t="e"><v>#DIV/0!</v></c>
      <c r="F1" t="inlineStr"><is><t>Inline_x000A_Text</t></is></c>
    </row>
    <row r="2">
      <c r="A2" s="2"><v>0.255</v></c>
      <c r="B2"><v>10</v></c>
      <c r="C2"><f>SUM(B2:B3)</f></c>
      <c r="D2"><f t="shared" si="0" ref="D2:D3">B2*10</f></c>
      <c r="E2"><f>XLOOKUP(B2,A2:A3,B2:B3)</f><v>999.5</v></c>
      <c r="F2" t="str"><f>CUSTOMFUNC()</f><v>CachedStr</v></c>
    </row>
    <row r="3" hidden="1">
      <c r="B3"><v>25</v></c>
      <c r="D3"><f t="shared" si="0"/></c>
    </row>
    <row r="1048576">
      <c r="XFD1048576" t="s"><v>2</v></c>
    </row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>
  <hyperlinks>
    <hyperlink ref="A1" r:id="rId1"/>
    <hyperlink ref="B2" location="HiddenData!A1"/>
  </hyperlinks>
</worksheet>"#;

    let sheet2_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>77</v></c></row>
  </sheetData>
</worksheet>"#;

    let zip_bytes = build_zip(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", workbook_rels),
        ("xl/theme/theme1.xml", theme_xml),
        ("xl/styles.xml", styles_xml),
        ("xl/sharedStrings.xml", sst_xml),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/worksheets/sheet2.xml", sheet2_xml),
        ("xl/comments/comment1.xml", comments_xml),
        ("xl/vbaProject.bin", b"FAKE_VBA_BINARY"),
        ("xl/charts/chart1.xml", b"<chart/>"),
    ]);

    let wb = read_xlsx_bytes(&zip_bytes).expect("xlsx bytes should parse");

    // Workbook metadata & sheet order & visibility
    assert_eq!(wb.sheet_names(), vec!["Main", "HiddenData"]);
    assert!(wb.date_1904());
    assert_eq!(wb.calc_mode(), CalcMode::Auto);
    assert_eq!(
        wb.sheet("Main").unwrap().visibility(),
        SheetVisibility::Visible
    );
    assert_eq!(
        wb.sheet("HiddenData").unwrap().visibility(),
        SheetVisibility::Hidden
    );

    // Archive cache preserves every part for lossless pass-through
    let parts = wb.archive_part_names();
    assert!(parts.contains(&"xl/vbaProject.bin".to_string()));
    assert!(parts.contains(&"xl/charts/chart1.xml".to_string()));
    assert!(parts.contains(&"xl/theme/theme1.xml".to_string()));

    // Styled A1: custom numFmt 164 ("USD "#,##0.00 on implicit default 8.43 col -> Excel 16 "########"),
    // font color from overridden indexed[10]=0x123456, theme+tint fill, borders, alignment
    assert_eq!(wb.get_cell_display("Main", 0, 0).unwrap(), "########");
    let st_a1 = wb.get_cell_style("Main", 0, 0).unwrap();
    assert_eq!(st_a1.font.name, "Arial");
    assert_eq!(st_a1.font.size, 14.0);
    assert!(st_a1.font.bold);
    assert!(st_a1.font.italic);
    assert!(st_a1.font.strikethrough);
    assert_eq!(st_a1.font.underline, UnderlineStyle::Double);
    assert_eq!(st_a1.font.color_rgb, Some(0x123456));
    assert_eq!(st_a1.fill.pattern, FillPattern::Solid);
    assert_eq!(st_a1.fill.fg_rgb, Some(apply_tint(0x4F81BD, 0.4)));
    assert_eq!(st_a1.borders.left.line_style, BorderLineStyle::Continuous);
    assert_eq!(st_a1.borders.left.weight, BorderWeight::Medium);
    assert_eq!(st_a1.borders.left.color_rgb, Some(0x00AA00));
    assert_eq!(st_a1.borders.bottom.line_style, BorderLineStyle::Double);
    assert_eq!(
        st_a1.borders.diagonal_up.line_style,
        BorderLineStyle::Continuous
    );
    assert_eq!(st_a1.borders.diagonal_up.color_rgb, Some(0xFF0000));
    assert_eq!(st_a1.alignment.horizontal, HorizontalAlign::Center);
    assert_eq!(st_a1.alignment.vertical, VerticalAlign::Top);
    assert!(st_a1.alignment.wrap_text);
    assert_eq!(st_a1.alignment.indent, 2);
    assert_eq!(st_a1.alignment.text_rotation, -45);

    // Built-in numFmtId=10 ("0.00%") on A2
    assert_eq!(wb.get_cell_display("Main", 1, 0).unwrap(), "25.50%");

    // Shared strings: whitespace preserved, rich text joined, _x000D_ decoded, <rPh> ignored
    assert_eq!(
        wb.get_cell_value("Main", 0, 1).unwrap(),
        CellValue::Text("  spaced & text  ".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Main", 0, 2).unwrap(),
        CellValue::Text("Rich Line1\rLine2".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Main", 0, 3).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Main", 0, 4).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.get_cell_value("Main", 0, 5).unwrap(),
        CellValue::Text("Inline\nText".to_string())
    );

    // Formula without <v> evaluated (=SUM(B2:B3) => 35)
    assert_eq!(
        wb.get_cell_formula("Main", 1, 2).unwrap().as_deref(),
        Some("=SUM(B2:B3)")
    );
    assert_eq!(
        wb.get_cell_value("Main", 1, 2).unwrap(),
        CellValue::Number(35.0)
    );

    // Shared formula expanded + evaluated (D2 = B2*10 = 100, D3 = B3*10 = 250)
    assert_eq!(
        wb.get_cell_formula("Main", 1, 3).unwrap().as_deref(),
        Some("=B2*10")
    );
    assert_eq!(
        wb.get_cell_value("Main", 1, 3).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb.get_cell_formula("Main", 2, 3).unwrap().as_deref(),
        Some("=B3*10")
    );
    assert_eq!(
        wb.get_cell_value("Main", 2, 3).unwrap(),
        CellValue::Number(250.0)
    );

    // Cached <v> on formula with unimplemented Phase-4 function MUST NOT be clobbered!
    assert_eq!(
        wb.get_cell_formula("Main", 1, 4).unwrap().as_deref(),
        Some("=XLOOKUP(B2,A2:A3,B2:B3)")
    );
    assert_eq!(
        wb.get_cell_value("Main", 1, 4).unwrap(),
        CellValue::Number(999.5)
    );
    assert_eq!(
        wb.get_cell_formula("Main", 1, 5).unwrap().as_deref(),
        Some("=CUSTOMFUNC()")
    );
    assert_eq!(
        wb.get_cell_value("Main", 1, 5).unwrap(),
        CellValue::Text("CachedStr".to_string())
    );

    // Sparse corner XFD1048576 without OOM (only a few tiles allocated)
    assert_eq!(
        wb.get_cell_value("Main", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap(),
        CellValue::Text("FindMeInCell".to_string())
    );
    assert!(wb.sheet("Main").unwrap().allocated_chunk_count() <= 4);

    // Sheet metadata: tabColor, freeze panes, merges, col widths, row heights, hidden rows/cols
    let main_ws = wb.sheet("Main").unwrap();
    assert_eq!(main_ws.tab_color_rgb(), Some(apply_tint(0x4F81BD, 0.4)));
    assert_eq!(main_ws.freeze_panes(), (2, 1));
    assert_eq!(
        main_ws.merged_ranges(),
        &[(CellCoord::new(0, 0).unwrap(), CellCoord::new(0, 1).unwrap())]
    );
    // ECMA-376 §18.3.1.13 (`P101-T09`): `<col width="20"/>` already includes Excel's 5px padding (`20 * 7 = 140px`).
    assert!((main_ws.get_col_width(1).unwrap() - 140.0).abs() < 1e-6);
    assert!((main_ws.get_row_height(0).unwrap() - 40.0).abs() < 1e-6);
    assert!(main_ws.is_col_hidden(2).unwrap());
    assert!(!main_ws.is_col_hidden(1).unwrap());
    assert!(main_ws.is_row_hidden(2).unwrap());
    assert!(!main_ws.is_row_hidden(0).unwrap());

    // Comments & Hyperlinks
    assert_eq!(
        wb.get_cell_comment("Main", 0, 0).unwrap().as_deref(),
        Some("Check variance\nurgent")
    );
    assert_eq!(
        wb.get_cell_hyperlink("Main", 0, 0).unwrap().as_deref(),
        Some("https://example.com/docs")
    );
    assert_eq!(
        wb.get_cell_hyperlink("Main", 1, 1).unwrap().as_deref(),
        Some("HiddenData!A1")
    );

    // FindLookIn::Comments + XlCellType::Visible integration
    let comment_matches = wb
        .find_cells(
            "Main",
            &FindOptions {
                query: "*variance*".to_string(),
                look_in: FindLookIn::Comments,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(comment_matches.len(), 1);
    assert_eq!(comment_matches[0].coord, (0, 0));

    let bounded = [(CellCoord::new(0, 0).unwrap(), CellCoord::new(2, 3).unwrap())];
    let visible = wb
        .go_to_special("Main", Some(&bounded), XlCellType::Visible)
        .unwrap();
    // Rows 0,1 visible (row 2 hidden); Cols 0,1,3 visible (col 2 hidden) => 6 cells
    assert_eq!(
        visible,
        vec![
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(0, 1).unwrap(),
            CellCoord::new(0, 3).unwrap(),
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(1, 1).unwrap(),
            CellCoord::new(1, 3).unwrap(),
        ]
    );
}

#[test]
fn test_windows_1252_xml_encoding_and_error_cases() {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let workbook_rels = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"#;
    // windows-1252 encoded sharedStrings.xml: "Café €" -> 0x43 0x61 0x66 0xE9 0x20 0x80
    let mut sst_1252 = b"<?xml version=\"1.0\" encoding=\"windows-1252\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t>Caf".to_vec();
    sst_1252.extend_from_slice(&[0xE9, 0x20, 0x80]);
    sst_1252.extend_from_slice(b"</t></si></sst>");

    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>
</worksheet>"#;

    let zip_bytes = build_zip(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", workbook_rels),
        ("xl/sharedStrings.xml", &sst_1252),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
    ]);

    let wb = read_xlsx_bytes(&zip_bytes).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Café €".to_string())
    );

    // Invalid bytes must return Ooxml error cleanly
    assert!(read_xlsx_bytes(b"not a zip file").is_err());
}

#[test]
fn test_manual_calc_mode_dag_sync_utf16_and_cell_style_xfs_inheritance() {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
  <calcPr calcMode="manual"/>
</workbook>"#;
    let workbook_rels = br#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"#;

    // cellStyleXfs[1] sets fontId=1 (bold), cellXfs[1] sets xfId=1 & applyFont="0" -> inherits bold!
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><name val="Calibri"/><sz val="11"/></font>
    <font><name val="Consolas"/><sz val="12"/><b/></font>
  </fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="2" fontId="1" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="1" applyFont="0"/>
  </cellXfs>
</styleSheet>"#;

    // UTF-16LE with BOM sharedStrings.xml
    let sst_text = "<?xml version=\"1.0\" encoding=\"UTF-16\"?><sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><si><t>UTF16-OK</t></si><si/></sst>";
    let mut sst_utf16le = vec![0xFFu8, 0xFEu8];
    for unit in sst_text.encode_utf16() {
        sst_utf16le.extend_from_slice(&unit.to_le_bytes());
    }

    // A1=10; B1 has formula =A1*2 WITHOUT <v> (deferred in manual mode!);
    // C1 has formula =A1+100 WITH cached <v>555</v> (preserved on load, DAG synced so editing A1 updates C1!)
    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1"><v>10</v></c>
      <c r="B1"><f>A1*2</f></c>
      <c r="C1"><f>A1+100</f><v>555</v></c>
      <c r="D1" t="s"><v>0</v></c>
      <c r="E1" t="s"><v>1</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let zip_bytes = build_zip(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", workbook_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/sharedStrings.xml", &sst_utf16le),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
    ]);

    let mut wb = read_xlsx_bytes(&zip_bytes).unwrap();
    assert_eq!(wb.calc_mode(), CalcMode::Manual);
    // Manual mode defers B1 (no <v>) and preserves cached <v>555</v> on C1
    assert_eq!(wb.get_cell_value("S1", 0, 1).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("S1", 0, 2).unwrap(),
        CellValue::Number(555.0)
    );

    // UTF-16LE & empty <si/> check
    assert_eq!(
        wb.get_cell_value("S1", 0, 3).unwrap(),
        CellValue::Text("UTF16-OK".to_string())
    );
    assert_eq!(
        wb.get_cell_value("S1", 0, 4).unwrap(),
        CellValue::Text(String::new())
    );

    // cellStyleXfs applyFont="0" inheritance check
    let st = wb.get_cell_style("S1", 0, 0).unwrap();
    assert_eq!(st.font.name, "Consolas");
    assert!(st.font.bold);
    assert_eq!(st.num_format, "0.00");

    // Switching to Auto & editing A1 recalculates BOTH B1 and DAG-synced C1!
    wb.set_calc_mode(CalcMode::Auto);
    assert_eq!(
        wb.get_cell_value("S1", 0, 1).unwrap(),
        CellValue::Number(20.0)
    );
    assert_eq!(
        wb.get_cell_value("S1", 0, 2).unwrap(),
        CellValue::Number(555.0)
    );
    wb.set_cell_input("S1", 0, 0, "50").unwrap();
    assert_eq!(
        wb.get_cell_value("S1", 0, 1).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb.get_cell_value("S1", 0, 2).unwrap(),
        CellValue::Number(150.0)
    );
}

fn read_zip_entry(zip_bytes: &[u8], name: &str) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    let mut file = archive.by_name(name).unwrap();
    let mut out = Vec::new();
    file.read_to_end(&mut out).unwrap();
    out
}

#[test]
fn test_roundtrip_write_and_read_rich_workbook() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Report").unwrap();
    wb.set_date_1904(true);
    wb.set_calc_mode(CalcMode::Auto);

    wb.set_cell_input("Report", 0, 0, "10").unwrap();
    wb.set_cell_input("Report", 1, 0, "25.5").unwrap();
    wb.set_cell_input("Report", 2, 0, "=SUM(A1:A2)").unwrap();
    wb.set_cell_input("Report", 0, 1, "  leading & trailing <tag>  ")
        .unwrap();
    wb.set_cell_input("Report", 1, 1, "Line1\nLine2\rLine3")
        .unwrap();
    wb.set_cell_input("Report", 0, 2, "TRUE").unwrap();
    wb.set_cell_input("Report", 1, 2, "#DIV/0!").unwrap();
    wb.set_cell_input("Report", 2, 1, "=IF(A1>5,\"yes\",\"no\")")
        .unwrap();
    wb.set_cell_input("Report", 2, 2, "=A1>5").unwrap();
    wb.set_cell_input("Report", 3, 2, "=1/0").unwrap();

    // Rich style with custom [Red] format, font, solid fill, all 4 borders + diagonals, alignment
    let mut custom_style = CellStyle {
        font: FontStyle {
            name: "Arial".to_string(),
            size: 14.0,
            bold: true,
            italic: true,
            underline: UnderlineStyle::Double,
            strikethrough: true,
            vert_align: hms_excel_core::grid::FontVertAlign::None,
            color_rgb: Some(0x112233),
            ..FontStyle::default()
        },
        fill: FillStyle {
            pattern: FillPattern::Solid,
            fg_rgb: Some(0xFFEEAA),
            bg_rgb: None,
            gradient_degree: 0,
        },
        borders: BordersStyle {
            left: BorderEdge {
                line_style: BorderLineStyle::Continuous,
                weight: BorderWeight::Thin,
                color_rgb: Some(0x00AA00),
            },
            right: BorderEdge {
                line_style: BorderLineStyle::Dash,
                weight: BorderWeight::Medium,
                color_rgb: Some(0x0000FF),
            },
            top: BorderEdge {
                line_style: BorderLineStyle::Dot,
                weight: BorderWeight::Thin,
                color_rgb: Some(0x333333),
            },
            bottom: BorderEdge {
                line_style: BorderLineStyle::Double,
                weight: BorderWeight::Thick,
                color_rgb: Some(0xFF0000),
            },
            diagonal_down: BorderEdge {
                line_style: BorderLineStyle::Continuous,
                weight: BorderWeight::Thin,
                color_rgb: Some(0x880088),
            },
            diagonal_up: BorderEdge::default(),
        },
        alignment: Default::default(),
        protection: Default::default(),
        num_format: "#,##0.00;[Red](#,##0.00)".to_string(),
        quote_prefix: false,
        named_style: None,
    };
    custom_style.alignment.horizontal = HorizontalAlign::Center;
    custom_style.alignment.vertical = VerticalAlign::Top;
    custom_style.alignment.wrap_text = true;
    custom_style.alignment.indent = 2;
    custom_style.alignment.text_rotation = -45;
    let rich_sid = wb.styles_mut().intern(custom_style);

    let builtin_pct_sid = wb.styles_mut().intern(CellStyle {
        num_format: "0.00%".to_string(),
        ..CellStyle::default()
    });

    {
        let ws = wb.sheet_mut("Report").unwrap();
        ws.set_cell_style(CellCoord::new(0, 0).unwrap(), rich_sid);
        ws.set_cell_style(CellCoord::new(1, 0).unwrap(), builtin_pct_sid);
        // Empty styled cell at E5
        ws.set_cell_style(CellCoord::new(4, 4).unwrap(), rich_sid);
        // Row style + explicit default style override via SetStyleCommand
        ws.set_row_style(5, Some(builtin_pct_sid)).unwrap();
        // Layout & metadata
        ws.set_col_width(1, Some(145.0)).unwrap();
        ws.set_col_hidden(3, true).unwrap();
        ws.set_row_height(0, Some(40.0)).unwrap();
        ws.set_row_hidden(6, true).unwrap();
        ws.set_tab_color_rgb(Some(0x336699)).unwrap();
        ws.set_freeze_panes(2, 1).unwrap();
        // Sparse corner XFD1048576
        ws.set_record(
            CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
            Some(CellRecord::new(StoredValue::InlineText(
                "CornerValue".to_string(),
            ))),
        );
    }
    let mut history = CommandHistory::new();
    history
        .execute(
            Box::new(MergeRangeCommand::merge(
                "Report",
                CellCoord::new(0, 3).unwrap(),
                CellCoord::new(0, 4).unwrap(),
            )),
            &mut wb,
        )
        .unwrap();
    let reset_patch = StylePatch::from_json(r#"{"num_format": null}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Report",
                CellCoord::new(5, 0).unwrap(),
                CellCoord::new(5, 0).unwrap(),
                reset_patch,
            )),
            &mut wb,
        )
        .unwrap();
    // Merges, comments, hyperlinks
    wb.sheet_mut("Report").unwrap().set_comment(
        CellCoord::new(0, 0).unwrap(),
        Some(CellComment {
            text: "Audit note\nsecond line".to_string(),
            author: Some("Reviewer".to_string()),
        }),
    );
    wb.sheet_mut("Report").unwrap().set_hyperlink(
        CellCoord::new(0, 0).unwrap(),
        Some(CellHyperlink {
            target: "https://example.com/spec".to_string(),
            location: None,
            display: Some("Spec".to_string()),
            tooltip: Some("Open spec".to_string()),
        }),
    );
    wb.sheet_mut("Report").unwrap().set_hyperlink(
        CellCoord::new(1, 1).unwrap(),
        Some(CellHyperlink {
            target: String::new(),
            location: Some("HiddenConfig!A1".to_string()),
            display: None,
            tooltip: None,
        }),
    );

    wb.add_sheet_direct("HiddenConfig").unwrap();
    wb.sheet_mut("HiddenConfig")
        .unwrap()
        .set_visibility(SheetVisibility::Hidden);
    wb.set_cell_input("HiddenConfig", 0, 0, "42").unwrap();
    wb.set_calc_mode(CalcMode::Manual);

    let bytes = write_xlsx_bytes(&wb).expect("write_xlsx_bytes should succeed");

    // Verify ECMA-376 styles.xml invariants directly in emitted XML
    let styles_xml = String::from_utf8(read_zip_entry(&bytes, "xl/styles.xml")).unwrap();
    let pos_none = styles_xml
        .find("<patternFill patternType=\"none\"")
        .expect("fills[0] none");
    let pos_gray = styles_xml
        .find("<patternFill patternType=\"gray125\"")
        .expect("fills[1] gray125");
    let pos_solid = styles_xml
        .find("<patternFill patternType=\"solid\"")
        .expect("user solid fill");
    assert!(pos_none < pos_gray && pos_gray < pos_solid);
    assert!(styles_xml.contains("<numFmt numFmtId=\"164\""));
    assert!(!styles_xml.contains("formatCode=\"0.00%\"")); // built-in id 10 must NOT be in <numFmts>
    assert!(styles_xml.contains("diagonalDown=\"1\""));
    assert!(styles_xml.contains("rgb=\"FFFFEEAA\""));

    let sst_xml = String::from_utf8(read_zip_entry(&bytes, "xl/sharedStrings.xml")).unwrap();
    assert!(sst_xml.contains("xml:space=\"preserve\""));
    assert!(sst_xml.contains("_x000D_"));

    let sheet1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet1_xml.contains("r=\"XFD1048576\""));
    assert!(!sheet1_xml.contains("<f>=SUM")); // formula tag MUST strip leading '='

    // Round-trip read back into HMS-ECELL
    let rt = read_xlsx_bytes(&bytes).expect("round-trip read_xlsx_bytes should succeed");
    assert_eq!(rt.sheet_names(), vec!["Report", "HiddenConfig"]);
    assert!(rt.date_1904());
    assert_eq!(rt.calc_mode(), CalcMode::Manual);
    assert_eq!(
        rt.get_cell_value("Report", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        rt.get_cell_value("Report", 2, 0).unwrap(),
        CellValue::Number(35.5)
    );
    assert_eq!(
        rt.get_cell_formula("Report", 2, 0).unwrap().as_deref(),
        Some("=SUM(A1:A2)")
    );
    assert_eq!(
        rt.get_cell_value("Report", 0, 1).unwrap(),
        CellValue::Text("  leading & trailing <tag>  ".to_string())
    );
    assert_eq!(
        rt.get_cell_value("Report", 1, 1).unwrap(),
        CellValue::Text("Line1\nLine2\rLine3".to_string())
    );
    assert_eq!(
        rt.get_cell_value("Report", 0, 2).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        rt.get_cell_value("Report", 1, 2).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        rt.get_cell_value("Report", 2, 1).unwrap(),
        CellValue::Text("yes".to_string())
    );
    assert_eq!(
        rt.get_cell_value("Report", 2, 2).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        rt.get_cell_value("Report", 3, 2).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        rt.get_cell_value("Report", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap(),
        CellValue::Text("CornerValue".to_string())
    );

    let rt_ws = rt.sheet("Report").unwrap();
    assert!(rt_ws.allocated_chunk_count() <= 6);
    assert_eq!(rt_ws.tab_color_rgb(), Some(0x336699));
    assert_eq!(rt_ws.freeze_panes(), (2, 1));
    assert!((rt_ws.get_col_width(1).unwrap() - 145.0).abs() < 1e-6);
    assert!(rt_ws.is_col_hidden(3).unwrap());
    assert!((rt_ws.get_row_height(0).unwrap() - 40.0).abs() < 1e-6);
    assert!(rt_ws.is_row_hidden(6).unwrap());
    assert_eq!(
        rt.get_cell_comment("Report", 0, 0).unwrap().as_deref(),
        Some("Audit note\nsecond line")
    );
    assert_eq!(
        rt.get_cell_hyperlink("Report", 0, 0).unwrap().as_deref(),
        Some("https://example.com/spec")
    );
    assert_eq!(
        rt.get_cell_hyperlink("Report", 1, 1).unwrap().as_deref(),
        Some("HiddenConfig!A1")
    );

    let rt_st = rt.get_cell_style("Report", 0, 0).unwrap();
    assert_eq!(rt_st.font.name, "Arial");
    assert_eq!(rt_st.font.size, 14.0);
    assert!(rt_st.font.bold && rt_st.font.italic && rt_st.font.strikethrough);
    assert_eq!(rt_st.font.underline, UnderlineStyle::Double);
    assert_eq!(rt_st.font.color_rgb, Some(0x112233));
    assert_eq!(rt_st.fill.fg_rgb, Some(0xFFEEAA));
    assert_eq!(rt_st.borders.bottom.line_style, BorderLineStyle::Double);
    assert_eq!(rt_st.borders.diagonal_down.color_rgb, Some(0x880088));
    assert_eq!(rt_st.alignment.text_rotation, -45);
    assert_eq!(rt_st.num_format, "#,##0.00;[Red](#,##0.00)");

    // Empty styled cell preserved + merged range + row style with default-style override preserved
    assert_eq!(
        rt.get_cell_style("Report", 4, 4).unwrap().fill.fg_rgb,
        Some(0xFFEEAA)
    );
    assert_eq!(
        rt_ws.merged_ranges(),
        &[(CellCoord::new(0, 3).unwrap(), CellCoord::new(0, 4).unwrap())]
    );
    assert_eq!(
        rt.get_cell_style("Report", 5, 1).unwrap().num_format,
        "0.00%"
    );
    assert_eq!(
        rt.get_cell_style("Report", 5, 0).unwrap().num_format,
        "General"
    );
    assert_eq!(
        rt.sheet("HiddenConfig").unwrap().visibility(),
        SheetVisibility::Hidden
    );
}

#[test]
fn test_xlsm_and_unknown_part_passthrough_preserves_parts_and_defined_names() {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"#;

    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"#;

    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/>
  <sheets><sheet name="MacroSheet" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>
    <definedName name="TaxRate">0.1</definedName>
    <definedName name="LocalArea" localSheetId="0">MacroSheet!$A$1:$B$2</definedName>
  </definedNames>
  <calcPr calcId="191029" calcMode="manual"/>
</workbook>"#;

    let workbook_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>
</Relationships>"#;

    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData>
</worksheet>"#;

    let vba_bytes = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1FAKE_VBA_PROJECT_PAYLOAD";
    let theme_bytes = br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Custom"><a:accent1><a:srgbClr val="ABCDEF"/></a:accent1></a:clrScheme></a:themeElements></a:theme>"#;
    let chart_bytes = b"<chartSpace><title>PreservedChart</title></chartSpace>";
    let drawing_bytes = b"<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"/>";
    let custom_xml_bytes = b"<customRoot><tag>keep-exact-bytes</tag></customRoot>";
    let media_bytes = b"\x89PNG\r\n\x1a\nFAKEPNG";
    let printer_bytes = b"PRINTER_SETTINGS_RAW_BYTES";
    let core_props_bytes = b"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"/>";

    let zip_bytes = build_zip(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", workbook_rels),
        (
            "xl/styles.xml",
            b"<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>",
        ),
        ("xl/theme/theme1.xml", theme_bytes),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
        ("xl/vbaProject.bin", vba_bytes),
        ("xl/charts/chart1.xml", chart_bytes),
        ("xl/drawings/drawing1.xml", drawing_bytes),
        ("customXml/item1.xml", custom_xml_bytes),
        ("xl/media/image1.png", media_bytes),
        ("xl/printerSettings/printerSettings1.bin", printer_bytes),
        ("docProps/core.xml", core_props_bytes),
        ("xl/calcChain.xml", b"<calcChain/>"),
    ]);

    let mut wb = read_xlsx_bytes(&zip_bytes).unwrap();
    wb.set_cell_input("MacroSheet", 0, 0, "999").unwrap();

    let tmp_dir = std::env::temp_dir();
    let out_path = tmp_dir.join("hms_ecell_phase3_passthrough_test.xlsm");
    write_xlsx_path(&wb, &out_path).unwrap();
    let out_bytes = std::fs::read(&out_path).unwrap();
    let _ = std::fs::remove_file(&out_path);

    let archive = ZipArchive::new(Cursor::new(&out_bytes)).unwrap();
    let mut seen_names = HashSet::new();
    for i in 0..archive.len() {
        let name = archive.name_for_index(i).unwrap().to_string();
        assert!(
            seen_names.insert(name.clone()),
            "duplicate ZIP entry: {name}"
        );
    }
    assert!(!seen_names.contains("xl/calcChain.xml"));

    assert_eq!(read_zip_entry(&out_bytes, "xl/vbaProject.bin"), vba_bytes);
    assert_eq!(
        read_zip_entry(&out_bytes, "xl/theme/theme1.xml"),
        theme_bytes
    );
    assert_eq!(
        read_zip_entry(&out_bytes, "xl/charts/chart1.xml"),
        chart_bytes
    );
    assert_eq!(
        read_zip_entry(&out_bytes, "xl/drawings/drawing1.xml"),
        drawing_bytes
    );
    assert_eq!(
        read_zip_entry(&out_bytes, "customXml/item1.xml"),
        custom_xml_bytes
    );
    assert_eq!(
        read_zip_entry(&out_bytes, "xl/media/image1.png"),
        media_bytes
    );
    assert_eq!(
        read_zip_entry(&out_bytes, "xl/printerSettings/printerSettings1.bin"),
        printer_bytes
    );
    assert_eq!(
        read_zip_entry(&out_bytes, "docProps/core.xml"),
        core_props_bytes
    );

    let out_ct = String::from_utf8(read_zip_entry(&out_bytes, "[Content_Types].xml")).unwrap();
    assert!(out_ct.contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml"));
    assert!(!out_ct.contains("calcChain"));

    let out_wb_rels =
        String::from_utf8(read_zip_entry(&out_bytes, "xl/_rels/workbook.xml.rels")).unwrap();
    assert!(out_wb_rels.contains("vbaProject.bin"));

    let out_wb_xml = String::from_utf8(read_zip_entry(&out_bytes, "xl/workbook.xml")).unwrap();
    assert!(out_wb_xml.contains("date1904=\"1\""));
    assert!(out_wb_xml.contains("calcMode=\"manual\""));
    assert!(out_wb_xml.contains("<definedNames>"));
    assert!(out_wb_xml.contains("TaxRate"));
    assert!(out_wb_xml.contains("LocalArea"));

    let reloaded = read_xlsx_bytes(&out_bytes).unwrap();
    assert_eq!(
        reloaded.get_cell_value("MacroSheet", 0, 0).unwrap(),
        CellValue::Number(999.0)
    );
}

#[test]
fn test_csv_encoding_autodetect_and_vietnamese_decoding() {
    use hms_excel_core::ooxml::csv::{
        detect_delimiter, detect_encoding, parse_csv_bytes, CsvEncoding, CsvOptions,
    };

    // 1. UTF-8 BOM + semicolon delimiter + Vietnamese diacritics
    let mut utf8_bom = b"\xEF\xBB\xBF".to_vec();
    utf8_bom.extend_from_slice("Tiếng Việt;Tô phở 55.000đ\n1;2.5\n".as_bytes());
    assert_eq!(detect_encoding(&utf8_bom), CsvEncoding::Utf8Bom);
    let rows_bom = parse_csv_bytes(
        &utf8_bom,
        CsvOptions {
            delimiter: '\0',
            encoding: CsvEncoding::Auto,
        },
    )
    .unwrap();
    assert_eq!(
        rows_bom,
        vec![
            vec!["Tiếng Việt".to_string(), "Tô phở 55.000đ".to_string()],
            vec!["1".to_string(), "2.5".to_string()],
        ]
    );

    // 2. UTF-16LE BOM + comma delimiter
    let mut utf16_le = vec![0xFF, 0xFE];
    for u in "Tên,Giá\nTô phở 55.000đ,55000\n".encode_utf16() {
        utf16_le.extend_from_slice(&u.to_le_bytes());
    }
    assert_eq!(detect_encoding(&utf16_le), CsvEncoding::Utf16Le);
    let rows_le = parse_csv_bytes(
        &utf16_le,
        CsvOptions {
            delimiter: ',',
            encoding: CsvEncoding::Auto,
        },
    )
    .unwrap();
    assert_eq!(rows_le[0], vec!["Tên", "Giá"]);
    assert_eq!(rows_le[1], vec!["Tô phở 55.000đ", "55000"]);

    // 3. UTF-16BE BOM + tab delimiter
    let mut utf16_be = vec![0xFE, 0xFF];
    for u in "Tên\tGhi chú\nTiếng Việt\tOK\n".encode_utf16() {
        utf16_be.extend_from_slice(&u.to_be_bytes());
    }
    assert_eq!(detect_encoding(&utf16_be), CsvEncoding::Utf16Be);
    let rows_be = parse_csv_bytes(
        &utf16_be,
        CsvOptions {
            delimiter: '\t',
            encoding: CsvEncoding::Auto,
        },
    )
    .unwrap();
    assert_eq!(rows_be[1], vec!["Tiếng Việt", "OK"]);

    // 4. Windows-1258 raw bytes (Vietnamese combining tone marks + horn + đ)
    // "Tiếng Việt,Tô phở 55.000đ\n"
    let cp1258_bytes: &[u8] = b"Ti\xea\xecng Vi\xea\xf2t,T\xf4 ph\xf5\xd2 55.000\xf0\n10,20\n";
    assert_eq!(detect_encoding(cp1258_bytes), CsvEncoding::Windows1258);
    let rows_1258 = parse_csv_bytes(
        cp1258_bytes,
        CsvOptions {
            delimiter: ',',
            encoding: CsvEncoding::Auto,
        },
    )
    .unwrap();
    assert_eq!(rows_1258[0], vec!["Tiếng Việt", "Tô phở 55.000đ"]);

    // 5. Windows-1252 raw bytes
    let cp1252_bytes: &[u8] = b"Caf\xe9;Na\xefve;100\x80;\xa350;\x8a\n";
    assert_eq!(detect_encoding(cp1252_bytes), CsvEncoding::Windows1252);
    assert_eq!(
        detect_delimiter("Caf\u{00e9};Na\u{00ef}ve;100\u{20ac}"),
        ';'
    );
    let rows_1252 = parse_csv_bytes(
        cp1252_bytes,
        CsvOptions {
            delimiter: ';',
            encoding: CsvEncoding::Auto,
        },
    )
    .unwrap();
    assert_eq!(rows_1252[0], vec!["Café", "Naïve", "100€", "£50", "Š"]);
}

#[test]
fn test_csv_delimiter_detection_rfc4180_multiline_and_roundtrip() {
    use hms_excel_core::ooxml::csv::{
        detect_delimiter, export_sheet_csv, import_csv_into_workbook, CsvEncoding, CsvOptions,
    };

    // Delimiter detection ignores quoted strings
    assert_eq!(
        detect_delimiter("\"a;b,c\"\t10\t20\n\"d;e,f\"\t30\t40\n"),
        '\t'
    );
    assert_eq!(
        detect_delimiter("\"1,234.50\";\"Item, A\";100\n\"2,000.00\";\"Item, B\";200\n"),
        ';'
    );
    assert_eq!(detect_delimiter("c1|c2|c3\n1|\"a|b\"|3\n"), '|');

    let csv_in = "Name,Notes,Amount,Flag,Formula\n\"Phở \"\"Đặc Biệt\"\"\",\"Line 1\nLine 2\",55000,TRUE,=C2*2\n";
    let (mut wb, enc, delim) = import_csv_into_workbook(csv_in.as_bytes(), None).unwrap();
    assert_eq!(enc, CsvEncoding::Utf8);
    assert_eq!(delim, ',');
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("Phở \"Đặc Biệt\"".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Text("Line 1\nLine 2".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Number(55000.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 4).unwrap(),
        CellValue::Number(110000.0)
    );

    let exported = export_sheet_csv(
        &wb,
        "Sheet1",
        CsvOptions {
            delimiter: ';',
            encoding: CsvEncoding::Utf8Bom,
        },
    )
    .unwrap();
    assert!(exported.starts_with(b"\xEF\xBB\xBF"));
    let (reloaded, enc2, delim2) = import_csv_into_workbook(&exported, None).unwrap();
    assert_eq!(enc2, CsvEncoding::Utf8Bom);
    assert_eq!(delim2, ';');
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("Phở \"Đặc Biệt\"".to_string())
    );
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Text("Line 1\nLine 2".to_string())
    );
    assert_eq!(
        reloaded.get_cell_value("Sheet1", 1, 4).unwrap(),
        CellValue::Number(110000.0)
    );

    // Windows-1258 export + re-import roundtrip for Vietnamese text
    wb.set_cell_input("Sheet1", 2, 0, "Tiếng Việt").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "Tô phở 55.000đ").unwrap();
    let cp1258_out = export_sheet_csv(
        &wb,
        "Sheet1",
        CsvOptions {
            delimiter: ',',
            encoding: CsvEncoding::Windows1258,
        },
    )
    .unwrap();
    let (reloaded_1258, enc3, _) = import_csv_into_workbook(&cp1258_out, None).unwrap();
    assert_eq!(enc3, CsvEncoding::Windows1258);
    assert_eq!(
        reloaded_1258.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Tiếng Việt".to_string())
    );
    assert_eq!(
        reloaded_1258.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Text("Tô phở 55.000đ".to_string())
    );
}

#[test]
fn test_text_to_columns_delimited_fixed_undo_style_and_bounds() {
    use hms_excel_core::ooxml::csv::{text_to_columns_delimited, text_to_columns_fixed};

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "Alice,90,Pass").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "Bob,85,Pass").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "Charlie,70,Fail")
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=SUM(B1:B3)").unwrap();

    // Pre-apply distinct styles to A1:A3 and B1:B3
    let patch_a = StylePatch::from_json(
        r##"{"font":{"bold":true},"fill":{"pattern":"solid","fg_rgb":"#FFE699"}}"##,
    )
    .unwrap();
    let patch_b =
        StylePatch::from_json(r##"{"fill":{"pattern":"solid","fg_rgb":"#C6E0B4"}}"##).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(2, 0).unwrap(),
                patch_a,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 1).unwrap(),
                CellCoord::new(2, 1).unwrap(),
                patch_b,
            )),
            &mut wb,
        )
        .unwrap();

    let changed = text_to_columns_delimited(
        &mut wb,
        &mut history,
        "Sheet1",
        0,
        0,
        2,
        ",",
        false,
        Some('"'),
        None,
    )
    .unwrap();
    assert!(changed);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Alice".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(90.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Text("Pass".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Charlie".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(70.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 2).unwrap(),
        CellValue::Text("Fail".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(245.0)
    );

    // Preserved styles on A1 and B1
    assert!(wb.get_cell_style("Sheet1", 0, 0).unwrap().font.bold);
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 0).unwrap().fill.fg_rgb,
        Some(0xFFE699)
    );
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 1).unwrap().fill.fg_rgb,
        Some(0xC6E0B4)
    );

    // Single atomic undo reverts ALL 3 rows and recalculates dependent formula
    assert!(history.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Alice,90,Pass".into())
    );
    assert_eq!(wb.get_cell_value("Sheet1", 0, 1).unwrap(), CellValue::Empty);
    assert_eq!(wb.get_cell_value("Sheet1", 0, 2).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Number(0.0)
    );
    assert!(wb.get_cell_style("Sheet1", 0, 0).unwrap().font.bold);
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 1).unwrap().fill.fg_rgb,
        Some(0xC6E0B4)
    );

    // Fixed width split + consecutive delimiters + MAX_COLS bounds check
    wb.set_cell_input("Sheet1", 5, 0, "ALICE00100PASS").unwrap();
    wb.set_cell_input("Sheet1", 6, 0, "BOB  00200FAIL").unwrap();
    let fixed_changed =
        text_to_columns_fixed(&mut wb, &mut history, "Sheet1", 5, 0, 6, &[5, 5, 4], None).unwrap();
    assert!(fixed_changed);
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Text("ALICE".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 2).unwrap(),
        CellValue::Text("PASS".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Text("BOB".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Number(200.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 2).unwrap(),
        CellValue::Text("FAIL".into())
    );
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Text("ALICE00100PASS".into())
    );

    // MAX_COLS overflow guard
    wb.set_cell_input("Sheet1", 0, MAX_COLS - 1, "x,y").unwrap();
    let err = text_to_columns_delimited(
        &mut wb,
        &mut history,
        "Sheet1",
        0,
        MAX_COLS - 1,
        0,
        ",",
        false,
        Some('"'),
        None,
    )
    .unwrap_err();
    assert!(matches!(err, GridError::ColOutOfBounds { .. }));
}

#[test]
fn test_fix_round1_csv_atomic_fail_utf8_tail_quote_delim_and_ttc_noop() {
    use hms_excel_core::ooxml::csv::{
        detect_csv_metadata, detect_delimiter, detect_encoding, import_csv_bytes_into,
        text_to_columns_delimited, CsvEncoding,
    };

    // 1. Atomic workbook & sheet preservation when oversized CSV (> MAX_COLS) fails import
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "KeepMe").unwrap();
    wb.add_sheet_direct("ExistingSheet").unwrap();
    wb.set_cell_input("ExistingSheet", 0, 0, "KeepSheetData")
        .unwrap();

    let too_many_cols = vec!["x"; (MAX_COLS as usize) + 1].join(",");
    let err = import_csv_bytes_into(
        &mut wb,
        too_many_cols.as_bytes(),
        CsvEncoding::Auto,
        Some(','),
        None,
        0,
        0,
        true,
    )
    .unwrap_err();
    assert!(matches!(err, GridError::ColOutOfBounds { .. }));
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "ExistingSheet"]);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("KeepMe".into())
    );

    let err_sheet = import_csv_bytes_into(
        &mut wb,
        too_many_cols.as_bytes(),
        CsvEncoding::Auto,
        Some(','),
        Some("ExistingSheet"),
        0,
        0,
        true,
    )
    .unwrap_err();
    assert!(matches!(err_sheet, GridError::ColOutOfBounds { .. }));
    assert_eq!(
        wb.get_cell_value("ExistingSheet", 0, 0).unwrap(),
        CellValue::Text("KeepSheetData".into())
    );

    // 2. Truncated UTF-8 trailing sequence in 256KB preview slice stays Utf8
    let utf8_sample = "Tên;Giá\nTiếng Việt;55000".as_bytes();
    let split_idx = "Tên;Giá\nTi".len() + 1; // cuts mid-char inside 'ế' (3-byte sequence)
    assert_eq!(
        detect_encoding(&utf8_sample[..split_idx]),
        CsvEncoding::Utf8
    );
    let (enc_prev, delim_prev, rows_prev) =
        detect_csv_metadata(&utf8_sample[..split_idx], CsvEncoding::Auto, None, 20).unwrap();
    assert_eq!(enc_prev, CsvEncoding::Utf8);
    assert_eq!(delim_prev, ';');
    assert_eq!(rows_prev[0], vec!["Tên", "Giá"]);

    // 3. Mid-field unquoted '"' does not disable delimiter detection
    assert_eq!(detect_delimiter("5\" Pipe;10;20\n6\" Pipe;30;40\n"), ';');

    // 4. Empty range Text-to-Columns is a no-op (false), whitespace-only cell clears to empty (true)
    let mut wb2 = Workbook::new();
    let mut history = CommandHistory::new();
    let empty_changed = text_to_columns_delimited(
        &mut wb2,
        &mut history,
        "Sheet1",
        0,
        0,
        3,
        ",",
        false,
        Some('"'),
        None,
    )
    .unwrap();
    assert!(!empty_changed);
    assert!(!history.can_undo());

    wb2.set_cell_input("Sheet1", 0, 0, "   ").unwrap();
    let ws_changed = text_to_columns_delimited(
        &mut wb2,
        &mut history,
        "Sheet1",
        0,
        0,
        0,
        " ",
        true,
        None,
        None,
    )
    .unwrap();
    assert!(ws_changed);
    assert_eq!(
        wb2.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Empty
    );
    assert!(history.undo(&mut wb2).unwrap());
    assert_eq!(
        wb2.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("   ".into())
    );
}

#[test]
fn test_comments_path_collision_after_sheet_delete_and_add() {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="S1" sheetId="1" r:id="rId1"/>
    <sheet name="S2" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"#;
    let s1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
</Relationships>"#;
    let s2_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments2.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing2.vml"/>
</Relationships>"#;
    let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
</worksheet>"#;
    let sheet2_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <legacyDrawing r:id="rId2"/>
</worksheet>"#;
    let c1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>A</author></authors>
  <commentList><comment ref="A1" authorId="0"><text><t>C1</t></text></comment></commentList>
</comments>"#;
    let c2_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>B</author></authors>
  <commentList><comment ref="A1" authorId="0"><text><t>C2</t></text></comment></commentList>
</comments>"#;

    let zip_bytes = build_zip(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", s1_rels),
        ("xl/worksheets/sheet2.xml", sheet2_xml),
        ("xl/worksheets/_rels/sheet2.xml.rels", s2_rels),
        ("xl/comments1.xml", c1_xml),
        ("xl/comments2.xml", c2_xml),
        ("xl/drawings/vmlDrawing2.vml", b"<xml/>"),
    ]);

    let mut wb = read_xlsx_bytes(&zip_bytes).unwrap();
    wb.remove_sheet_direct("S1").unwrap();
    wb.add_sheet_direct("S3").unwrap();
    wb.set_cell_input("S3", 0, 0, "99").unwrap();
    wb.set_cell_comment(
        "S3",
        0,
        0,
        Some(CellComment {
            text: "C3".to_string(),
            author: Some("User".to_string()),
        }),
    )
    .unwrap();

    let out = write_xlsx_bytes(&wb).unwrap();
    let archive = ZipArchive::new(Cursor::new(&out)).unwrap();
    let mut seen = HashSet::new();
    for i in 0..archive.len() {
        let name = archive.name_for_index(i).unwrap().to_string();
        assert!(seen.insert(name.clone()), "duplicate zip path: {name}");
    }
    let out_s2_xml = String::from_utf8(read_zip_entry(&out, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(out_s2_xml.contains("<legacyDrawing r:id=\""));
    let rt = read_xlsx_bytes(&out).unwrap();
    assert_eq!(
        rt.get_cell_comment("S2", 0, 0).unwrap().as_deref(),
        Some("C2")
    );
    assert_eq!(
        rt.get_cell_comment("S3", 0, 0).unwrap().as_deref(),
        Some("C3")
    );
}

#[test]
fn test_default_style_id_persistence_and_aptos_normal_xf0_inheritance() {
    // 1. Sheet-wide default_style_id + row reset + sparse XFD1048576 round-trip
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let fill_patch =
        StylePatch::from_json(r##"{"fill":{"pattern":"solid","fg_rgb":"#FFF2CC"}}"##).unwrap();
    let reset_patch = StylePatch::from_json(
        r#"{"font":null,"fill":null,"borders":null,"alignment":null,"num_format":null}"#,
    )
    .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
                fill_patch,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(2, 0).unwrap(),
                CellCoord::new(2, MAX_COLS - 1).unwrap(),
                reset_patch,
            )),
            &mut wb,
        )
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "SheetStyled").unwrap();
    wb.set_cell_input("Sheet1", MAX_ROWS - 1, MAX_COLS - 1, "FarCell")
        .unwrap();
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_col_width(1, Some(145.0)).unwrap();
        ws.set_col_hidden(3, true).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet_xml.contains("max=\"16384\""));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rt_ws = rt.sheet("Sheet1").unwrap();
    assert_ne!(rt_ws.default_style_id(), 0);
    assert!(rt_ws.col_styles().is_empty());
    assert!(rt_ws.allocated_chunk_count() <= 4);
    assert_eq!(
        rt.get_cell_style("Sheet1", 0, 0).unwrap().fill.fg_rgb,
        Some(0xFFF2CC)
    );
    assert_eq!(
        rt.get_cell_style("Sheet1", 10, 10).unwrap().fill.fg_rgb,
        Some(0xFFF2CC)
    );
    assert_eq!(
        rt.get_cell_style("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap()
            .fill
            .fg_rgb,
        Some(0xFFF2CC)
    );
    assert_eq!(
        rt.get_cell_style("Sheet1", 2, 10).unwrap().fill.fg_rgb,
        None
    );
    assert_eq!(
        rt.get_cell_style("Sheet1", 2, 10).unwrap().fill.pattern,
        FillPattern::None
    );

    // 2. Non-Calibri Normal font in cellXfs[0] (Aptos Narrow 11)
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="M365" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/></font>
    <font><b/><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/></font>
  </fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
</styleSheet>"#;
    let m365_sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
      <c r="B1" s="0"><v>20</v></c>
      <c r="C1" s="1"><v>30</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let m365_zip = build_zip(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/worksheets/sheet1.xml", m365_sheet_xml),
    ]);
    let m365_wb = read_xlsx_bytes(&m365_zip).unwrap();
    assert_eq!(
        m365_wb.get_cell_style("M365", 0, 0).unwrap().font.name,
        "Aptos Narrow"
    );
    assert_eq!(
        m365_wb.get_cell_style("M365", 0, 1).unwrap().font.name,
        "Aptos Narrow"
    );
    assert_eq!(
        m365_wb.get_cell_style("M365", 0, 2).unwrap().font.name,
        "Aptos Narrow"
    );
    assert!(m365_wb.get_cell_style("M365", 0, 2).unwrap().font.bold);
    assert_eq!(
        m365_wb.get_cell_style("M365", 5, 5).unwrap().font.name,
        "Aptos Narrow"
    );

    let m365_rt_bytes = write_xlsx_bytes(&m365_wb).unwrap();
    let m365_rt = read_xlsx_bytes(&m365_rt_bytes).unwrap();
    assert_eq!(
        m365_rt.get_cell_style("M365", 0, 0).unwrap().font.name,
        "Aptos Narrow"
    );
    assert_eq!(
        m365_rt.get_cell_style("M365", 5, 5).unwrap().font.name,
        "Aptos Narrow"
    );
}

#[test]
fn test_ooxml_roundtrip_row_height_and_hidden_bands_finite_and_full_sheet() {
    use hms_excel_core::commands::{ResizeAxisRangeCommand, SheetMutCommand};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(SheetMutCommand::rename("Sheet1", "FiniteBands")),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("FiniteBands", 0, 0, "A1").unwrap();
    wb.set_cell_input("FiniteBands", 399, 0, "A400").unwrap();
    hist.execute(
        Box::new(ResizeAxisRangeCommand::row_height_range(
            "FiniteBands",
            0,
            399,
            Some(32.5),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_rows_hidden_range("FiniteBands", 10, 309, true)
        .unwrap();
    hist.execute(
        Box::new(ResizeAxisRangeCommand::col_width_range(
            "FiniteBands",
            0,
            399,
            Some(90.0),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cols_hidden_range("FiniteBands", 5, 304, true)
        .unwrap();

    hist.execute(Box::new(SheetMutCommand::add("FullSheetBands")), &mut wb)
        .unwrap();
    wb.set_cell_input("FullSheetBands", 4, 0, "Row5").unwrap();
    hist.execute(
        Box::new(ResizeAxisRangeCommand::row_height_range(
            "FullSheetBands",
            0,
            MAX_ROWS - 1,
            Some(28.0),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_rows_hidden_range("FullSheetBands", 0, MAX_ROWS - 1, true)
        .unwrap();
    hist.execute(
        Box::new(ResizeAxisRangeCommand::col_width_range(
            "FullSheetBands",
            0,
            MAX_COLS - 1,
            Some(88.0),
        )),
        &mut wb,
    )
    .unwrap();
    // Single-row override inside full-sheet height & hidden bands
    wb.sheet_mut("FullSheetBands")
        .unwrap()
        .set_row_height(4, Some(40.0))
        .unwrap();
    wb.set_row_hidden("FullSheetBands", 4, false).unwrap();

    let raw = write_xlsx_bytes(&wb).unwrap();
    let mut arc = ZipArchive::new(Cursor::new(&raw)).unwrap();
    let mut sh2_xml = String::new();
    arc.by_name("xl/worksheets/sheet2.xml")
        .unwrap()
        .read_to_string(&mut sh2_xml)
        .unwrap();
    assert!(sh2_xml.contains("<sheetFormatPr"), "missing sheetFormatPr");
    assert!(
        sh2_xml.contains("zeroHeight=\"1\""),
        "missing zeroHeight=1: {sh2_xml}"
    );
    assert!(
        sh2_xml.matches("<row ").count() < 25,
        "too many rows emitted for full-sheet band"
    );

    let rt = read_xlsx_bytes(&raw).unwrap();
    let fws = rt.sheet("FiniteBands").unwrap();
    assert!((fws.get_row_height(0).unwrap() - 32.5).abs() < 0.25);
    assert!((fws.get_row_height(399).unwrap() - 32.5).abs() < 0.25);
    assert!((fws.get_row_height(400).unwrap() - 20.0).abs() < 1e-6);
    assert!(!fws.is_row_hidden(9).unwrap());
    assert!(fws.is_row_hidden(10).unwrap());
    assert!(fws.is_row_hidden(309).unwrap());
    assert!(!fws.is_row_hidden(310).unwrap());
    assert!((fws.get_col_width(399).unwrap() - 90.0).abs() < 1.5);
    assert!(fws.is_col_hidden(304).unwrap());
    assert!(!fws.is_col_hidden(305).unwrap());

    let sws = rt.sheet("FullSheetBands").unwrap();
    assert!((sws.get_row_height(500_000).unwrap() - 28.0).abs() < 0.25);
    assert!((sws.get_row_height(4).unwrap() - 40.0).abs() < 0.25);
    assert!(sws.is_row_hidden(500_000).unwrap());
    assert!(!sws.is_row_hidden(4).unwrap());
    assert!((sws.get_col_width(10_000).unwrap() - 88.0).abs() < 1.5);
    assert!(
        sws.col_widths().len() <= 2,
        "full-sheet col width must reload into sparse band"
    );
}

#[test]
fn test_custom_xml_part_upsert_roundtrip_and_removal() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "PQ").unwrap();
    let item_xml = br#"<?xml version="1.0" encoding="UTF-8"?><HmsPowerQueries version="1"><Query name="Sales"/></HmsPowerQueries>"#;
    let props_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ds:datastoreItem ds:itemID="{A1B2C3D4-E5F6-4789-9012-3456789ABCDEF0}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>"#;
    let rels_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>"#;

    wb.set_custom_part(
        "customXml/item1.xml",
        item_xml.to_vec(),
        Some("application/xml"),
        Some("http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"),
    )
    .unwrap();
    wb.set_custom_part(
        "customXml/itemProps1.xml",
        props_xml.to_vec(),
        Some("application/vnd.openxmlformats-officedocument.customXmlProperties+xml"),
        None,
    )
    .unwrap();
    wb.set_custom_part(
        "customXml/_rels/item1.xml.rels",
        rels_xml.to_vec(),
        None,
        None,
    )
    .unwrap();

    // Reject core OOXML structural part overwrite, path traversal, control chars, theme/media
    assert!(wb
        .set_custom_part("../evil.xml", b"x".to_vec(), None, None)
        .is_err());
    assert!(wb
        .set_custom_part("customXml/\x00bad.xml", b"x".to_vec(), None, None)
        .is_err());
    assert!(wb
        .set_custom_part("xl/workbook.xml", b"x".to_vec(), None, None)
        .is_err());
    assert!(wb
        .set_custom_part("xl/theme/theme1.xml", b"x".to_vec(), None, None)
        .is_err());
    assert!(wb
        .set_custom_part("xl/media/image1.png", b"x".to_vec(), None, None)
        .is_err());
    assert!(wb
        .set_custom_part("xl/vbaProject.bin", b"x".to_vec(), None, None)
        .is_err());

    // Undo / redo via SetCustomPartCommand and RemoveCustomPartCommand
    let mut hist = hms_excel_core::commands::CommandHistory::new();
    hist.execute(
        Box::new(hms_excel_core::commands::SetCustomPartCommand::new(
            "customXml/item2.xml",
            b"<Extra/>".to_vec(),
            Some("application/xml".to_string()),
            Some(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
                    .to_string(),
            ),
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_custom_part("customXml/item2.xml"),
        Some(b"<Extra/>".as_slice())
    );
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.get_custom_part("customXml/item2.xml"), None);
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(
        wb.get_custom_part("customXml/item2.xml"),
        Some(b"<Extra/>".as_slice())
    );

    let raw = write_xlsx_bytes(&wb).unwrap();
    let rt = read_xlsx_bytes(&raw).unwrap();
    assert_eq!(
        rt.get_custom_part("customXml/item1.xml"),
        Some(item_xml.as_slice())
    );
    assert_eq!(
        rt.get_custom_part("customXml/itemProps1.xml"),
        Some(props_xml.as_slice())
    );
    assert_eq!(
        rt.get_custom_part("customXml/_rels/item1.xml.rels"),
        Some(rels_xml.as_slice())
    );

    let mut arc = ZipArchive::new(Cursor::new(&raw)).unwrap();
    let mut wb_rels = String::new();
    arc.by_name("xl/_rels/workbook.xml.rels")
        .unwrap()
        .read_to_string(&mut wb_rels)
        .unwrap();
    assert!(
        wb_rels.contains("relationships/customXml"),
        "missing customXml workbook rel: {wb_rels}"
    );

    let mut rt2 = rt;
    assert!(rt2.remove_custom_part("customXml/item1.xml").unwrap());
    let raw2 = write_xlsx_bytes(&rt2).unwrap();
    let rt3 = read_xlsx_bytes(&raw2).unwrap();
    assert_eq!(rt3.get_custom_part("customXml/item1.xml"), None);
}

#[test]
fn test_vert_align_and_gradient_fill_ooxml_roundtrip() {
    use hms_excel_core::grid::FontVertAlign;

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "mc2").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "H2O").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "Plain").unwrap();

    let mut history = hms_excel_core::commands::CommandHistory::new();
    let sup_patch = StylePatch::from_json(
        r#"{"font":{"vert_align":"superscript","bold":true},"fill":{"pattern":"linear_gradient","fg_rgb":1080385,"bg_rgb":6536827,"gradient_degree":45}}"#,
    )
    .unwrap();
    let sub_patch = StylePatch::from_json(
        r#"{"font":{"subscript":true},"fill":{"pattern":"rectangular_gradient","fg_rgb":14543863,"bg_rgb":4485828}}"#,
    )
    .unwrap();
    let both_reset =
        StylePatch::from_json(r#"{"font":{"superscript":true,"subscript":false}}"#).unwrap();

    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(0, 0).unwrap(),
                sup_patch,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(1, 0).unwrap(),
                CellCoord::new(1, 0).unwrap(),
                sub_patch,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(2, 0).unwrap(),
                CellCoord::new(2, 0).unwrap(),
                both_reset,
            )),
            &mut wb,
        )
        .unwrap();
    // Apply subscript=true on C1 -> overrides prior superscript cleanly
    let override_sub = StylePatch::from_json(r#"{"font":{"subscript":true}}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(2, 0).unwrap(),
                CellCoord::new(2, 0).unwrap(),
                override_sub,
            )),
            &mut wb,
        )
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let styles_xml = String::from_utf8(read_zip_entry(&bytes, "xl/styles.xml")).unwrap();
    assert!(styles_xml.contains(r#"<vertAlign val="superscript"/>"#));
    assert!(styles_xml.contains(r#"<vertAlign val="subscript"/>"#));
    assert!(styles_xml.contains(r#"<gradientFill degree="45">"#));
    assert!(styles_xml
        .contains(r#"<gradientFill type="path" left="0.5" right="0.5" top="0.5" bottom="0.5">"#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let st0 = rt.get_cell_style("Sheet1", 0, 0).unwrap();
    assert_eq!(st0.font.vert_align, FontVertAlign::Superscript);
    assert!(st0.font.bold);
    assert_eq!(st0.fill.pattern, FillPattern::LinearGradient);
    assert_eq!(st0.fill.gradient_degree, 45);
    assert_eq!(st0.fill.fg_rgb, Some(0x107C41));
    assert_eq!(st0.fill.bg_rgb, Some(0x63BE7B));

    let st1 = rt.get_cell_style("Sheet1", 1, 0).unwrap();
    assert_eq!(st1.font.vert_align, FontVertAlign::Subscript);
    assert_eq!(st1.fill.pattern, FillPattern::RectangularGradient);
    assert_eq!(st1.fill.fg_rgb, Some(0xDDEBF7));
    assert_eq!(st1.fill.bg_rgb, Some(0x4472C4));

    let st2 = rt.get_cell_style("Sheet1", 2, 0).unwrap();
    assert_eq!(st2.font.vert_align, FontVertAlign::Subscript);
}

#[test]
fn test_r24_fresh_xlsx_emits_office16_docprops_and_theme1() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "DoanhThu").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "1500").unwrap();
    wb.add_sheet_direct("BáoCáo&Q4").unwrap();
    wb.set_cell_input("BáoCáo&Q4", 0, 0, "=Sheet1!A2*2")
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let core = String::from_utf8(read_zip_entry(&bytes, "docProps/core.xml")).unwrap();
    assert!(core.contains("<dc:creator>HMS-ECELL</dc:creator>"));
    let app = String::from_utf8(read_zip_entry(&bytes, "docProps/app.xml")).unwrap();
    assert!(app.contains("<Application>HMS-ECELL</Application>"));
    assert!(app.contains("<vt:i4>2</vt:i4>"));
    assert!(app.contains("<vt:lpstr>Sheet1</vt:lpstr>"));
    assert!(app.contains("<vt:lpstr>BáoCáo&amp;Q4</vt:lpstr>"));
    let theme = String::from_utf8(read_zip_entry(&bytes, "xl/theme/theme1.xml")).unwrap();
    assert!(theme.contains(r#"<a:clrScheme name="Office">"#));
    assert!(theme.contains(r#"<a:srgbClr val="4472C4"/>"#));
    let root_rels = String::from_utf8(read_zip_entry(&bytes, "_rels/.rels")).unwrap();
    assert!(root_rels.contains("docProps/core.xml"));
    assert!(root_rels.contains("docProps/app.xml"));
    let wb_rels = String::from_utf8(read_zip_entry(&bytes, "xl/_rels/workbook.xml.rels")).unwrap();
    assert!(wb_rels.contains("theme/theme1.xml"));
    let ct = String::from_utf8(read_zip_entry(&bytes, "[Content_Types].xml")).unwrap();
    assert!(ct.contains("/docProps/core.xml"));
    assert!(ct.contains("/docProps/app.xml"));
    assert!(ct.contains("/xl/theme/theme1.xml"));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(
        rt.get_cell_value("BáoCáo&Q4", 0, 0).unwrap(),
        CellValue::Number(3000.0)
    );
}

#[test]
fn test_r25_workbook_doc_properties_and_custom_xml_roundtrip() {
    use hms_excel_core::commands::{CommandHistory, ScrubDocumentCommand};
    use hms_excel_core::grid::CustomPropertyValue;

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Revenue").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "12500.5").unwrap();
    wb.set_document_property("title", Some("HMS Q4 Plan".to_string()))
        .unwrap();
    wb.set_document_property("subject", Some("Quarterly Forecast".to_string()))
        .unwrap();
    wb.set_document_property("creator", Some("HMS Engineering".to_string()))
        .unwrap();
    wb.set_document_property("keywords", Some("excel,ooxml,r25".to_string()))
        .unwrap();
    wb.set_document_property("description", Some("Round 25 REA parity".to_string()))
        .unwrap();
    wb.set_document_property("category", Some("Finance".to_string()))
        .unwrap();
    wb.set_document_property("company", Some("HMS Corp".to_string()))
        .unwrap();
    wb.set_document_property("manager", Some("Lead Architect".to_string()))
        .unwrap();
    wb.set_custom_property(
        "Project",
        CustomPropertyValue::Text("HMS-ECELL-R25".to_string()),
    )
    .unwrap();
    wb.set_custom_property("Revision", CustomPropertyValue::Int(25))
        .unwrap();
    wb.set_custom_property("BudgetUSD", CustomPropertyValue::Float(12500.5))
        .unwrap();
    wb.set_custom_property("Approved", CustomPropertyValue::Bool(true))
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let core = String::from_utf8(read_zip_entry(&bytes, "docProps/core.xml")).unwrap();
    assert!(core.contains("<dc:title>HMS Q4 Plan</dc:title>"));
    assert!(core.contains("<dc:creator>HMS Engineering</dc:creator>"));
    assert!(core.contains("<cp:category>Finance</cp:category>"));
    let app = String::from_utf8(read_zip_entry(&bytes, "docProps/app.xml")).unwrap();
    assert!(app.contains("<Manager>Lead Architect</Manager>"));
    assert!(app.contains("<Company>HMS Corp</Company>"));
    let custom = String::from_utf8(read_zip_entry(&bytes, "docProps/custom.xml")).unwrap();
    assert!(custom.contains(r#"name="Project"><vt:lpwstr>HMS-ECELL-R25</vt:lpwstr>"#));
    assert!(custom.contains(r#"name="Revision"><vt:i4>25</vt:i4>"#));
    assert!(custom.contains(r#"name="BudgetUSD"><vt:r8>12500.5</vt:r8>"#));
    assert!(custom.contains(r#"name="Approved"><vt:bool>true</vt:bool>"#));
    let root_rels = String::from_utf8(read_zip_entry(&bytes, "_rels/.rels")).unwrap();
    assert!(root_rels.contains("custom-properties"));
    let ct = String::from_utf8(read_zip_entry(&bytes, "[Content_Types].xml")).unwrap();
    assert!(ct.contains("/docProps/custom.xml"));

    let mut rt = read_xlsx_bytes(&bytes).unwrap();
    let p = rt.doc_properties();
    assert_eq!(p.title.as_deref(), Some("HMS Q4 Plan"));
    assert_eq!(p.subject.as_deref(), Some("Quarterly Forecast"));
    assert_eq!(p.creator.as_deref(), Some("HMS Engineering"));
    assert_eq!(p.company.as_deref(), Some("HMS Corp"));
    assert_eq!(p.manager.as_deref(), Some("Lead Architect"));
    assert_eq!(
        p.custom.get("Project"),
        Some(&CustomPropertyValue::Text("HMS-ECELL-R25".to_string()))
    );
    assert_eq!(
        p.custom.get("Revision"),
        Some(&CustomPropertyValue::Int(25))
    );
    assert_eq!(
        p.custom.get("BudgetUSD"),
        Some(&CustomPropertyValue::Float(12500.5))
    );
    assert_eq!(
        p.custom.get("Approved"),
        Some(&CustomPropertyValue::Bool(true))
    );
    assert_eq!(rt.inspect_document().doc_props_parts_count, 3);

    // Document Inspector scrub must strip all 3 docProps parts and keep them stripped after re-save
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(ScrubDocumentCommand::new(vec!["doc_props".into()])),
        &mut rt,
    )
    .unwrap();
    assert_eq!(rt.inspect_document().doc_props_parts_count, 0);
    assert!(rt.doc_properties().custom.is_empty());
    let scrubbed_bytes = write_xlsx_bytes(&rt).unwrap();
    let rt2 = read_xlsx_bytes(&scrubbed_bytes).unwrap();
    assert_eq!(rt2.inspect_document().doc_props_parts_count, 0);
    assert!(rt2.doc_properties().custom.is_empty());
}

#[test]
fn test_r26_sheet_view_zoom_formulas_zeros_and_rich_text_shared_strings_roundtrip() {
    use hms_excel_core::grid::{CellCoord, RichTextRun, WindowViewMode};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Metric").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "HMS Bold Italic Red")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "0").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "=B2+42").unwrap();

    let runs = vec![
        RichTextRun {
            text: "HMS ".to_string(),
            bold: true,
            ..Default::default()
        },
        RichTextRun {
            text: "Bold ".to_string(),
            bold: true,
            font_name: Some("Calibri".to_string()),
            font_size_tenth_pt: Some(110),
            ..Default::default()
        },
        RichTextRun {
            text: "Italic ".to_string(),
            italic: true,
            underline: true,
            ..Default::default()
        },
        RichTextRun {
            text: "Red".to_string(),
            strike: true,
            font_size_tenth_pt: Some(140),
            color_argb: Some("FFFF0000".to_string()),
            ..Default::default()
        },
    ];
    {
        wb.set_cell_rich_text("Sheet1", CellCoord::new(1, 0).unwrap(), runs.clone())
            .unwrap();
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_show_formulas(true);
        ws.set_show_zeros(false);
        ws.set_window_view(WindowViewMode::PageBreakPreview);
        ws.set_zoom_scale(Some(60));
        ws.set_zoom_scale_normal(Some(125));
        ws.set_zoom_scale_page_layout(Some(90));
        ws.set_zoom_scale_page_break(Some(60));
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet_xml.contains(r#"showFormulas="1""#));
    assert!(sheet_xml.contains(r#"showZeros="0""#));
    assert!(sheet_xml.contains(r#"view="pageBreakPreview""#));
    assert!(sheet_xml.contains(r#"zoomScale="60""#));
    assert!(sheet_xml.contains(r#"zoomScaleNormal="125""#));
    assert!(sheet_xml.contains(r#"zoomScalePageLayoutView="90""#));
    assert!(sheet_xml.contains(r#"zoomScaleSheetLayoutView="60""#));

    let sst_xml = String::from_utf8(read_zip_entry(&bytes, "xl/sharedStrings.xml")).unwrap();
    assert!(sst_xml.contains("<r><rPr><b/>"));
    assert!(sst_xml.contains(r#"<color rgb="FFFF0000"/>"#));
    assert!(sst_xml.contains(r#"<sz val="14"/>"#));
    assert!(sst_xml.contains(r#"<rFont val="Calibri"/>"#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rws = rt.sheet("Sheet1").unwrap();
    assert!(rws.show_formulas());
    assert!(!rws.show_zeros());
    assert_eq!(rws.window_view(), WindowViewMode::PageBreakPreview);
    assert_eq!(rws.zoom_scale(), Some(60));
    assert_eq!(rws.zoom_scale_normal(), Some(125));
    assert_eq!(rws.zoom_scale_page_layout(), Some(90));
    assert_eq!(rws.zoom_scale_page_break(), Some(60));
    assert_eq!(
        rt.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("HMS Bold Italic Red".to_string())
    );
    let rt_runs = rt
        .cell_rich_text("Sheet1", CellCoord::new(1, 0).unwrap())
        .expect("rich runs");
    assert_eq!(rt_runs.len(), 4);
    assert!(rt_runs[0].bold);
    assert!(rt_runs[2].italic && rt_runs[2].underline);
    assert!(rt_runs[3].strike);
    assert_eq!(rt_runs[3].font_size_tenth_pt, Some(140));
    assert_eq!(rt_runs[3].color_argb.as_deref(), Some("FFFF0000"));
}

#[test]
fn test_r27_ooxml_outline_symbols_active_selection_and_draft_print_errors_roundtrip() {
    use hms_excel_core::grid::PrintErrorsMode;

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Header").unwrap();
    wb.set_cell_input("Sheet1", 4, 2, "123.45").unwrap();
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_show_headings(false);
        ws.set_show_outline_symbols(false);
        ws.set_active_cell(Some("C5".to_string()));
        ws.set_selection_sqref(Some("C5:E8".to_string()));
        let mut ps = ws.page_setup().clone();
        ps.draft = true;
        ps.print_errors = PrintErrorsMode::Dash;
        ws.set_page_setup(ps).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet_xml.contains(r#"<outlinePr showOutlineSymbols="0"/>"#));
    assert!(sheet_xml.contains(r#"showRowColHeaders="0""#));
    assert!(sheet_xml.contains(r#"showOutlineSymbols="0""#));
    assert!(sheet_xml.contains(r#"<selection activeCell="C5" sqref="C5:E8"/>"#));
    assert!(sheet_xml.contains(r#"draft="1""#));
    assert!(sheet_xml.contains(r#"errors="dash""#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rws = rt.sheet("Sheet1").unwrap();
    assert!(!rws.show_headings());
    assert!(!rws.show_outline_symbols());
    assert_eq!(rws.active_cell(), Some("C5"));
    assert_eq!(rws.selection_sqref(), Some("C5:E8"));
    assert!(rws.page_setup().draft);
    assert_eq!(rws.page_setup().print_errors, PrintErrorsMode::Dash);
}

#[test]
fn test_r28_ooxml_excel16_workbook_pr_tab_ratio_gridline_color_codename_roundtrip() {
    use hms_excel_core::grid::{PrintOrder, WindowViewMode};

    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "LayoutView").unwrap();
    wb.set_cell_input(
        "LayoutView",
        0,
        0,
        "HMS R28 PageBreakPreview & OverThenDown",
    )
    .unwrap();
    wb.set_cell_input("LayoutView", 1, 1, "2026").unwrap();
    wb.set_filter_privacy(true);
    wb.set_hide_pivot_field_list(true);
    wb.set_tab_ratio(Some(750));
    {
        let ws = wb.sheet_mut("LayoutView").unwrap();
        ws.set_window_view(WindowViewMode::PageBreakPreview);
        ws.set_zoom_scale(Some(60));
        ws.set_zoom_scale_normal(Some(100));
        ws.set_gridline_color_id(Some(17));
        ws.set_show_white_space(false);
        ws.set_code_name(Some("Sheet1".to_string()));
        let mut ps = ws.page_setup().clone();
        ps.page_order = PrintOrder::OverThenDown;
        ws.set_page_setup(ps).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(wb_xml.contains(r#"filterPrivacy="1""#));
    assert!(wb_xml.contains(r#"hidePivotFieldList="1""#));
    assert!(wb_xml.contains(r#"tabRatio="750""#));
    assert!(sh_xml.contains(r#"codeName="Sheet1""#));
    assert!(sh_xml.contains(r#"defaultGridColor="0""#));
    assert!(sh_xml.contains(r#"colorId="17""#));
    assert!(sh_xml.contains(r#"showWhiteSpace="0""#));
    assert!(sh_xml.contains(r#"view="pageBreakPreview""#));
    assert!(sh_xml.contains(r#"pageOrder="overThenDown""#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(rt.filter_privacy());
    assert!(rt.hide_pivot_field_list());
    assert_eq!(rt.tab_ratio(), Some(750));
    let rws = rt.sheet("LayoutView").unwrap();
    assert_eq!(rws.window_view(), WindowViewMode::PageBreakPreview);
    assert_eq!(rws.gridline_color_id(), Some(17));
    assert!(!rws.show_white_space());
    assert_eq!(rws.code_name(), Some("Sheet1"));
    assert_eq!(rws.page_setup().page_order, PrintOrder::OverThenDown);
}

#[test]
fn test_r29_ooxml_excel16_workbook_view_scrollbars_show_objects_topleft_and_copies_roundtrip() {
    use hms_excel_core::grid::ShowObjectsMode;

    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Viewport").unwrap();
    wb.set_cell_input("Viewport", 11, 3, "HMS R29 TopLeftCell & Scrollbars")
        .unwrap();
    wb.set_show_horizontal_scroll(false);
    wb.set_show_vertical_scroll(false);
    wb.set_show_sheet_tabs(false);
    wb.set_show_objects(ShowObjectsMode::Placeholders);
    wb.set_backup_file(true);
    wb.set_auto_compress_pictures(false);
    {
        let ws = wb.sheet_mut("Viewport").unwrap();
        ws.set_top_left_cell(Some("D12".to_string()));
        let mut ps = ws.page_setup().clone();
        ps.copies = Some(3);
        ws.set_page_setup(ps).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(wb_xml.contains(r#"showObjects="placeholders""#));
    assert!(wb_xml.contains(r#"backupFile="1""#));
    assert!(wb_xml.contains(r#"autoCompressPictures="0""#));
    assert!(wb_xml.contains(r#"showHorizontalScroll="0""#));
    assert!(wb_xml.contains(r#"showVerticalScroll="0""#));
    assert!(wb_xml.contains(r#"showSheetTabs="0""#));
    assert!(sh_xml.contains(r#"topLeftCell="D12""#));
    assert!(sh_xml.contains(r#"copies="3""#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(!rt.show_horizontal_scroll());
    assert!(!rt.show_vertical_scroll());
    assert!(!rt.show_sheet_tabs());
    assert_eq!(rt.show_objects(), ShowObjectsMode::Placeholders);
    assert!(rt.backup_file());
    assert!(!rt.auto_compress_pictures());
    let rws = rt.sheet("Viewport").unwrap();
    assert_eq!(rws.top_left_cell(), Some("D12"));
    assert_eq!(rws.page_setup().copies, Some(3));
}

#[test]
fn test_r30_ooxml_excel16_calc_pr_sheet_pr_and_ignored_errors_roundtrip() {
    use hms_excel_core::grid::IgnoredErrorEntry;

    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "CalcRules").unwrap();
    wb.set_cell_input("CalcRules", 1, 1, "'0042").unwrap();
    wb.set_full_precision(false);
    wb.set_force_full_calc(true);
    wb.set_concurrent_calc(false);
    wb.set_save_external_link_values(false);
    wb.set_check_compatibility(true);
    wb.set_refresh_all_connections(true);
    {
        let ws = wb.sheet_mut("CalcRules").unwrap();
        ws.set_enable_format_conditions_calc(false);
        ws.set_transition_evaluation(true);
        ws.set_transition_entry(true);
        ws.set_ignored_errors(vec![IgnoredErrorEntry {
            sqref: "B2:B5".to_string(),
            number_stored_as_text: true,
            eval_error: true,
            ..Default::default()
        }]);
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(wb_xml.contains(r#"saveExternalLinkValues="0""#));
    assert!(wb_xml.contains(r#"checkCompatibility="1""#));
    assert!(wb_xml.contains(r#"refreshAllConnections="1""#));
    assert!(wb_xml.contains(r#"fullPrecision="0""#));
    assert!(wb_xml.contains(r#"forceFullCalc="1""#));
    assert!(wb_xml.contains(r#"concurrentCalc="0""#));
    assert!(sh_xml.contains(r#"enableFormatConditionsCalculation="0""#));
    assert!(sh_xml.contains(r#"transitionEvaluation="1""#));
    assert!(sh_xml.contains(r#"transitionEntry="1""#));
    assert!(sh_xml.contains(r#"<ignoredErrors><ignoredError sqref="B2:B5" evalError="1" numberStoredAsText="1"/></ignoredErrors>"#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(!rt.full_precision());
    assert!(rt.force_full_calc());
    assert!(!rt.concurrent_calc());
    assert!(!rt.save_external_link_values());
    assert!(rt.check_compatibility());
    assert!(rt.refresh_all_connections());
    let rws = rt.sheet("CalcRules").unwrap();
    assert!(!rws.enable_format_conditions_calc());
    assert!(rws.transition_evaluation());
    assert!(rws.transition_entry());
    assert_eq!(rws.ignored_errors().len(), 1);
    assert_eq!(rws.ignored_errors()[0].sqref, "B2:B5");
    assert!(rws.ignored_errors()[0].number_stored_as_text);
    assert!(rws.ignored_errors()[0].eval_error);
}

#[test]
fn test_r31_ooxml_excel16_links_recovery_ruler_and_outline_styles_roundtrip() {
    use hms_excel_core::grid::{UpdateLinksMode, WindowViewMode};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "R31 Excel16 Parity")
        .unwrap();
    wb.set_update_links(UpdateLinksMode::Always);
    wb.set_allow_refresh_query(false);
    wb.set_auto_filter_date_grouping(false);
    wb.set_calc_on_save(false);
    wb.set_auto_recover(false);

    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_outline_apply_styles(true);
        ws.set_auto_page_breaks(false);
        ws.set_window_view(WindowViewMode::PageLayout);
        ws.set_show_ruler(false);
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(wb_xml.contains("updateLinks=\"always\""), "wb_xml={wb_xml}");
    assert!(
        wb_xml.contains("allowRefreshQuery=\"0\""),
        "wb_xml={wb_xml}"
    );
    assert!(
        wb_xml.contains("autoFilterDateGrouping=\"0\""),
        "wb_xml={wb_xml}"
    );
    assert!(wb_xml.contains("calcOnSave=\"0\""), "wb_xml={wb_xml}");
    assert!(
        wb_xml.contains("<fileRecoveryPr autoRecover=\"0\"/>"),
        "wb_xml={wb_xml}"
    );

    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh_xml.contains("applyStyles=\"1\""), "sh_xml={sh_xml}");
    assert!(sh_xml.contains("autoPageBreaks=\"0\""), "sh_xml={sh_xml}");
    assert!(sh_xml.contains("showRuler=\"0\""), "sh_xml={sh_xml}");

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.update_links(), UpdateLinksMode::Always);
    assert!(!rt.allow_refresh_query());
    assert!(!rt.auto_filter_date_grouping());
    assert!(!rt.calc_on_save());
    assert!(!rt.auto_recover());
    let rws = rt.sheet("Sheet1").unwrap();
    assert!(rws.outline_apply_styles());
    assert!(!rws.auto_page_breaks());
    assert!(!rws.show_ruler());
    assert_eq!(rws.window_view(), WindowViewMode::PageLayout);
}

#[test]
fn test_r32_ooxml_excel16_reading_order_window_vis_ink_and_hyperlink_base_roundtrip() {
    use hms_excel_core::grid::WorkbookWindowVisibility;

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "RTL Cell").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "LTR Cell").unwrap();

    let mut history = hms_excel_core::commands::CommandHistory::new();
    let rtl_patch =
        StylePatch::from_json(r#"{"alignment":{"reading_order":2,"justify_last_line":true}}"#)
            .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(0, 0).unwrap(),
                rtl_patch,
            )),
            &mut wb,
        )
        .unwrap();
    let ltr_patch = StylePatch::from_json(r#"{"alignment":{"reading_order":1}}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(1, 0).unwrap(),
                CellCoord::new(1, 0).unwrap(),
                ltr_patch,
            )),
            &mut wb,
        )
        .unwrap();

    wb.set_show_border_unselected_tables(false);
    wb.set_show_ink_annotation(false);
    wb.set_window_visibility(WorkbookWindowVisibility::Hidden);
    wb.set_first_sheet(1);
    wb.set_document_property(
        "hyperlink_base",
        Some("https://hms.pro.vn/docs/".to_string()),
    )
    .unwrap();
    wb.sheet_mut("Sheet1").unwrap().set_window_protection(true);

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(
        wb_xml.contains("showBorderUnselectedTables=\"0\""),
        "wb_xml={wb_xml}"
    );
    assert!(
        wb_xml.contains("showInkAnnotation=\"0\""),
        "wb_xml={wb_xml}"
    );
    assert!(wb_xml.contains("visibility=\"hidden\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("firstSheet=\"1\""), "wb_xml={wb_xml}");

    let styles_xml = String::from_utf8(read_zip_entry(&bytes, "xl/styles.xml")).unwrap();
    assert!(
        styles_xml.contains("justifyLastLine=\"1\"") && styles_xml.contains("readingOrder=\"2\""),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains("readingOrder=\"1\""),
        "styles_xml={styles_xml}"
    );

    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh_xml.contains("windowProtection=\"1\""), "sh_xml={sh_xml}");

    let app_xml = String::from_utf8(read_zip_entry(&bytes, "docProps/app.xml")).unwrap();
    assert!(
        app_xml.contains("<SharedDoc>false</SharedDoc><HyperlinkBase>https://hms.pro.vn/docs/</HyperlinkBase><HyperlinksChanged>false</HyperlinksChanged>"),
        "app_xml={app_xml}"
    );

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(!rt.show_border_unselected_tables());
    assert!(!rt.show_ink_annotation());
    assert_eq!(rt.window_visibility(), WorkbookWindowVisibility::Hidden);
    assert_eq!(rt.first_sheet(), 1);
    assert_eq!(
        rt.doc_properties().hyperlink_base.as_deref(),
        Some("https://hms.pro.vn/docs/")
    );
    let rws = rt.sheet("Sheet1").unwrap();
    assert!(rws.window_protection());
    let s_rtl = rt.get_cell_style("Sheet1", 0, 0).unwrap();
    assert_eq!(s_rtl.alignment.reading_order, 2);
    assert!(s_rtl.alignment.justify_last_line);
    let s_ltr = rt.get_cell_style("Sheet1", 1, 0).unwrap();
    assert_eq!(s_ltr.alignment.reading_order, 1);
    assert!(!s_ltr.alignment.justify_last_line);
}

#[test]
fn test_r33_ooxml_excel16_minimized_geometry_pivot_filter_recovery_sheet_sync_and_content_status_roundtrip(
) {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "HMS R33 Excel16 Parity")
        .unwrap();
    wb.set_show_pivot_chart_filter(true);
    wb.set_publish_items(true);
    wb.set_window_minimized(true);
    wb.set_window_geometry(Some(390), Some(390), Some(21600), Some(11295));
    wb.set_concurrent_manual_count(Some(4));
    wb.set_repair_load(true);
    wb.set_crash_save(true);
    wb.set_data_extract_load(true);
    wb.set_document_property("content_status", Some("Final".to_string()))
        .unwrap();
    wb.set_document_property("language", Some("vi-VN".to_string()))
        .unwrap();
    wb.set_document_property("version", Some("3.3".to_string()))
        .unwrap();
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_published(false);
        ws.set_sync_horizontal(true);
        ws.set_sync_vertical(true);
        ws.set_sync_ref(Some("B2".to_string()));
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(
        wb_xml.contains("showPivotChartFilter=\"1\""),
        "wb_xml={wb_xml}"
    );
    assert!(wb_xml.contains("publishItems=\"1\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("minimized=\"1\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("xWindow=\"390\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("windowWidth=\"21600\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("windowHeight=\"11295\""), "wb_xml={wb_xml}");
    assert!(
        wb_xml.contains("concurrentManualCount=\"4\""),
        "wb_xml={wb_xml}"
    );
    assert!(wb_xml.contains("repairLoad=\"1\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("crashSave=\"1\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("dataExtractLoad=\"1\""), "wb_xml={wb_xml}");

    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh_xml.contains("published=\"0\""), "sh_xml={sh_xml}");
    assert!(sh_xml.contains("syncHorizontal=\"1\""), "sh_xml={sh_xml}");
    assert!(sh_xml.contains("syncVertical=\"1\""), "sh_xml={sh_xml}");
    assert!(sh_xml.contains("syncRef=\"B2\""), "sh_xml={sh_xml}");

    let core_xml = String::from_utf8(read_zip_entry(&bytes, "docProps/core.xml")).unwrap();
    assert!(
        core_xml.contains("<cp:contentStatus>Final</cp:contentStatus>"),
        "core_xml={core_xml}"
    );
    assert!(
        core_xml.contains("<dc:language>vi-VN</dc:language>"),
        "core_xml={core_xml}"
    );
    assert!(
        core_xml.contains("<cp:version>3.3</cp:version>"),
        "core_xml={core_xml}"
    );

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert!(rt.show_pivot_chart_filter());
    assert!(rt.publish_items());
    assert!(rt.window_minimized());
    assert_eq!(
        rt.window_geometry(),
        (Some(390), Some(390), Some(21600), Some(11295))
    );
    assert_eq!(rt.concurrent_manual_count(), Some(4));
    assert!(rt.repair_load());
    assert!(rt.crash_save());
    assert!(rt.data_extract_load());
    assert_eq!(rt.doc_properties().content_status.as_deref(), Some("Final"));
    assert_eq!(rt.doc_properties().language.as_deref(), Some("vi-VN"));
    assert_eq!(rt.doc_properties().version.as_deref(), Some("3.3"));
    let rws = rt.sheet("Sheet1").unwrap();
    assert!(!rws.published());
    assert!(rws.sync_horizontal());
    assert!(rws.sync_vertical());
    assert_eq!(rws.sync_ref(), Some("B2"));
}

#[test]
fn test_r34_ooxml_excel16_template_web_publishing_date_compat_function_groups_and_sheet_thick_roundtrip(
) {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "HMS R34 Excel16 Parity")
        .unwrap();
    wb.set_document_property("template", Some("HMS_Standard_R34.xltx".to_string()))
        .unwrap();
    wb.set_document_property("identifier", Some("HMS-DOC-R34-001".to_string()))
        .unwrap();
    wb.set_document_property("last_printed", Some("2026-12-05T08:30:00Z".to_string()))
        .unwrap();
    wb.set_date_compatibility(Some(false));
    wb.set_prompted_solutions(true);
    wb.set_builtin_function_group_count(Some(17));
    wb.set_web_pub_css(Some(true));
    wb.set_web_pub_thicket(Some(true));
    wb.set_web_pub_long_file_names(Some(true));
    wb.set_web_pub_vml(Some(true));
    wb.set_web_pub_allow_png(Some(true));
    wb.set_web_pub_target_screen_size(Some("1024x768".to_string()));
    wb.set_web_pub_dpi(Some(120));
    wb.set_web_pub_code_page(Some(65001));
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_sheet_format_thick_top(true);
        ws.set_sheet_format_thick_bottom(true);
        let mut ps = ws.page_setup().clone();
        ps.use_printer_defaults = Some(false);
        ws.set_page_setup(ps).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let app_xml = String::from_utf8(read_zip_entry(&bytes, "docProps/app.xml")).unwrap();
    assert!(
        app_xml.contains("<Template>HMS_Standard_R34.xltx</Template>"),
        "app_xml={app_xml}"
    );

    let core_xml = String::from_utf8(read_zip_entry(&bytes, "docProps/core.xml")).unwrap();
    assert!(
        core_xml.contains("<dc:identifier>HMS-DOC-R34-001</dc:identifier>"),
        "core_xml={core_xml}"
    );
    assert!(
        core_xml.contains("<cp:lastPrinted>2026-12-05T08:30:00Z</cp:lastPrinted>"),
        "core_xml={core_xml}"
    );

    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(
        wb_xml.contains("dateCompatibility=\"0\""),
        "wb_xml={wb_xml}"
    );
    assert!(
        wb_xml.contains("promptedSolutions=\"1\""),
        "wb_xml={wb_xml}"
    );
    assert!(
        wb_xml.contains("<functionGroups builtInGroupCount=\"17\"/>"),
        "wb_xml={wb_xml}"
    );
    assert!(wb_xml.contains("<webPublishing "), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("allowPng=\"1\""), "wb_xml={wb_xml}");
    assert!(
        wb_xml.contains("targetScreenSize=\"1024x768\""),
        "wb_xml={wb_xml}"
    );
    assert!(wb_xml.contains("dpi=\"120\""), "wb_xml={wb_xml}");
    assert!(wb_xml.contains("codePage=\"65001\""), "wb_xml={wb_xml}");

    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh_xml.contains("thickTop=\"1\""), "sh_xml={sh_xml}");
    assert!(sh_xml.contains("thickBottom=\"1\""), "sh_xml={sh_xml}");
    assert!(
        sh_xml.contains("usePrinterDefaults=\"0\""),
        "sh_xml={sh_xml}"
    );

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(
        rt.doc_properties().template.as_deref(),
        Some("HMS_Standard_R34.xltx")
    );
    assert_eq!(
        rt.doc_properties().identifier.as_deref(),
        Some("HMS-DOC-R34-001")
    );
    assert_eq!(
        rt.doc_properties().last_printed.as_deref(),
        Some("2026-12-05T08:30:00Z")
    );
    assert_eq!(rt.date_compatibility(), Some(false));
    assert!(rt.prompted_solutions());
    assert_eq!(rt.builtin_function_group_count(), Some(17));
    assert_eq!(rt.web_pub_css(), Some(true));
    assert_eq!(rt.web_pub_thicket(), Some(true));
    assert_eq!(rt.web_pub_long_file_names(), Some(true));
    assert_eq!(rt.web_pub_vml(), Some(true));
    assert_eq!(rt.web_pub_allow_png(), Some(true));
    assert_eq!(rt.web_pub_target_screen_size(), Some("1024x768"));
    assert_eq!(rt.web_pub_dpi(), Some(120));
    assert_eq!(rt.web_pub_code_page(), Some(65001));
    let rws = rt.sheet("Sheet1").unwrap();
    assert!(rws.sheet_format_thick_top());
    assert!(rws.sheet_format_thick_bottom());
    assert_eq!(rws.page_setup().use_printer_defaults, Some(false));
}

#[test]
fn test_r35_ooxml_excel16_revision_timestamps_app_flags_ole_size_smart_tag_and_custom_paper_roundtrip(
) {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "HMS R35 Excel16 Parity")
        .unwrap();
    wb.set_document_property("revision", Some("7".to_string()))
        .unwrap();
    wb.set_document_property("created", Some("2026-12-01T09:15:00Z".to_string()))
        .unwrap();
    wb.set_document_property("modified", Some("2026-12-05T14:45:00Z".to_string()))
        .unwrap();
    wb.set_doc_security(Some(4));
    wb.set_scale_crop(true);
    wb.set_shared_doc(true);
    wb.set_links_up_to_date(true);
    wb.set_hyperlinks_changed(true);
    wb.set_default_theme_version(Some(166925));
    wb.set_ole_size_ref(Some("A1:F20".to_string()));
    wb.set_smart_tag_embed(true);
    wb.set_smart_tag_show(Some("noIndicator".to_string()));
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_base_col_width(Some(10));
        let mut ps = ws.page_setup().clone();
        ps.paper_width_mm = Some(210.0);
        ps.paper_height_mm = Some(297.0);
        ws.set_page_setup(ps).unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();

    let core_xml = String::from_utf8(read_zip_entry(&bytes, "docProps/core.xml")).unwrap();
    assert!(
        core_xml.contains("<cp:revision>7</cp:revision>"),
        "core_xml={core_xml}"
    );
    assert!(
        core_xml.contains(
            r#"<dcterms:created xsi:type="dcterms:W3CDTF">2026-12-01T09:15:00Z</dcterms:created>"#
        ),
        "core_xml={core_xml}"
    );
    assert!(
        core_xml.contains(
            r#"<dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-05T14:45:00Z</dcterms:modified>"#
        ),
        "core_xml={core_xml}"
    );

    let app_xml = String::from_utf8(read_zip_entry(&bytes, "docProps/app.xml")).unwrap();
    assert!(
        app_xml.contains("<DocSecurity>4</DocSecurity>"),
        "app_xml={app_xml}"
    );
    assert!(
        app_xml.contains("<ScaleCrop>true</ScaleCrop>"),
        "app_xml={app_xml}"
    );
    assert!(
        app_xml.contains("<SharedDoc>true</SharedDoc>"),
        "app_xml={app_xml}"
    );
    assert!(
        app_xml.contains("<LinksUpToDate>true</LinksUpToDate>"),
        "app_xml={app_xml}"
    );
    assert!(
        app_xml.contains("<HyperlinksChanged>true</HyperlinksChanged>"),
        "app_xml={app_xml}"
    );

    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(
        wb_xml.contains(r#"defaultThemeVersion="166925""#),
        "wb_xml={wb_xml}"
    );
    assert!(
        wb_xml.contains(r#"<oleSize ref="A1:F20"/>"#),
        "wb_xml={wb_xml}"
    );
    assert!(
        wb_xml.contains(r#"<smartTagPr embed="1" show="noIndicator"/>"#),
        "wb_xml={wb_xml}"
    );
    let idx_calc = wb_xml.find("<calcPr").unwrap();
    let idx_ole = wb_xml.find("<oleSize").unwrap();
    let idx_st = wb_xml.find("<smartTagPr").unwrap();
    assert!(
        idx_calc < idx_ole && idx_ole < idx_st,
        "OOXML order violated in {wb_xml}"
    );

    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh_xml.contains(r#"baseColWidth="10""#), "sh_xml={sh_xml}");
    assert!(sh_xml.contains(r#"paperWidth="210mm""#), "sh_xml={sh_xml}");
    assert!(sh_xml.contains(r#"paperHeight="297mm""#), "sh_xml={sh_xml}");

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.doc_properties().revision.as_deref(), Some("7"));
    assert_eq!(
        rt.doc_properties().created_utc.as_deref(),
        Some("2026-12-01T09:15:00Z")
    );
    assert_eq!(
        rt.doc_properties().modified_utc.as_deref(),
        Some("2026-12-05T14:45:00Z")
    );
    assert_eq!(rt.doc_properties().doc_security, Some(4));
    assert!(rt.doc_properties().scale_crop);
    assert!(rt.doc_properties().shared_doc);
    assert!(rt.doc_properties().links_up_to_date);
    assert!(rt.doc_properties().hyperlinks_changed);
    assert_eq!(rt.default_theme_version(), Some(166925));
    assert_eq!(rt.ole_size_ref(), Some("A1:F20"));
    assert!(rt.smart_tag_embed());
    assert_eq!(rt.smart_tag_show(), Some("noIndicator"));
    let rws = rt.sheet("Sheet1").unwrap();
    assert_eq!(rws.base_col_width(), Some(10));
    assert!((rws.page_setup().paper_width_mm.unwrap() - 210.0).abs() < 1e-6);
    assert!((rws.page_setup().paper_height_mm.unwrap() - 297.0).abs() < 1e-6);
}

#[test]
fn test_r36_ooxml_excel16_font_effects_quote_prefix_table_styles_watches_calc_phonetic_ime_roundtrip(
) {
    use hms_excel_core::commands::{Command, SetValidationCommand};
    use hms_excel_core::grid::{CellCoord, FontScheme, StylePatch, ValidationRule, ValidationType};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "00123").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "OutlineShadow").unwrap();

    // 1. quotePrefix on A1
    let p_qp = StylePatch::from_json(r#"{"quote_prefix": true}"#).unwrap();
    let s_a1 = wb
        .styles_mut()
        .intern(p_qp.apply_to(&CellStyle::default()).unwrap());
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_cell_style(CellCoord::new(0, 0).unwrap(), s_a1);

    // 2. Font outline, shadow, family, charset, scheme on A2
    let p_font = StylePatch::from_json(
        r#"{"font": {"name": "Calibri", "size": 12.0, "outline": true, "shadow": true, "family": 2, "charset": 163, "scheme": "minor"}}"#,
    )
    .unwrap();
    let s_a2 = wb
        .styles_mut()
        .intern(p_font.apply_to(&CellStyle::default()).unwrap());
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_cell_style(CellCoord::new(1, 0).unwrap(), s_a2);

    // 3. Default table & pivot table styles
    wb.set_default_table_style(Some("TableStyleDark11".to_string()));
    wb.set_default_pivot_style(Some("PivotStyleMedium9".to_string()));

    // 4. Cell watches, sheetCalcPr fullCalcOnLoad, phoneticPr, and DataValidation imeMode
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_cell_watches(vec!["A1".to_string(), "A2".to_string()]);
        ws.set_sheet_calc_full_on_load(true);
        ws.set_phonetic_type(Some("Hiragana".to_string()));
        ws.set_phonetic_alignment(Some("distributed".to_string()));
    }
    let mut dv = ValidationRule::new(vec![(
        CellCoord { row: 1, col: 1 },
        CellCoord { row: 1, col: 1 },
    )]);
    dv.dv_type = ValidationType::Whole;
    dv.formula1 = Some("1".to_string());
    dv.formula2 = Some("100".to_string());
    dv.ime_mode = Some("off".to_string());
    SetValidationCommand::new("Sheet1", dv)
        .execute(&mut wb)
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();

    let styles_xml = String::from_utf8(read_zip_entry(&bytes, "xl/styles.xml")).unwrap();
    assert!(styles_xml.contains("<outline/>"), "styles_xml={styles_xml}");
    assert!(styles_xml.contains("<shadow/>"), "styles_xml={styles_xml}");
    assert!(
        styles_xml.contains(r#"<family val="2"/>"#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"<charset val="163"/>"#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"<scheme val="minor"/>"#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"quotePrefix="1""#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(
            r#"<tableStyles count="0" defaultTableStyle="TableStyleDark11" defaultPivotStyle="PivotStyleMedium9"/>"#
        ),
        "styles_xml={styles_xml}"
    );

    let sh_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(
        sh_xml.contains(r#"<sheetCalcPr fullCalcOnLoad="1"/>"#),
        "sh_xml={sh_xml}"
    );
    assert!(
        sh_xml.contains(r#"<phoneticPr fontId="0" type="Hiragana" alignment="distributed"/>"#),
        "sh_xml={sh_xml}"
    );
    assert!(sh_xml.contains(r#"imeMode="off""#), "sh_xml={sh_xml}");
    assert!(
        sh_xml.contains(r#"<cellWatches><cellWatch r="A1"/><cellWatch r="A2"/></cellWatches>"#),
        "sh_xml={sh_xml}"
    );
    // Verify strict ECMA-376 child ordering
    let idx_sd = sh_xml.find("</sheetData>").unwrap();
    let idx_scp = sh_xml.find("<sheetCalcPr").unwrap();
    let idx_ph = sh_xml.find("<phoneticPr").unwrap();
    let idx_dv = sh_xml.find("<dataValidations").unwrap();
    let idx_ps = sh_xml.find("<pageSetup").unwrap();
    let idx_cw = sh_xml.find("<cellWatches>").unwrap();
    assert!(
        idx_sd < idx_scp
            && idx_scp < idx_ph
            && idx_ph < idx_dv
            && idx_dv < idx_ps
            && idx_ps < idx_cw,
        "ECMA-376 sheet element order violated in {sh_xml}"
    );

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.default_table_style(), Some("TableStyleDark11"));
    assert_eq!(rt.default_pivot_style(), Some("PivotStyleMedium9"));

    let st_a1 = rt.get_cell_style("Sheet1", 0, 0).unwrap();
    assert!(st_a1.quote_prefix);
    let st_a2 = rt.get_cell_style("Sheet1", 1, 0).unwrap();
    assert!(st_a2.font.outline);
    assert!(st_a2.font.shadow);
    assert_eq!(st_a2.font.family, Some(2));
    assert_eq!(st_a2.font.charset, Some(163));
    assert_eq!(st_a2.font.scheme, Some(FontScheme::Minor));

    let rws = rt.sheet("Sheet1").unwrap();
    assert_eq!(rws.cell_watches(), &["A1".to_string(), "A2".to_string()]);
    assert!(rws.sheet_calc_full_on_load());
    assert_eq!(rws.phonetic_type(), Some("Hiragana"));
    assert_eq!(rws.phonetic_alignment(), Some("distributed"));
    assert_eq!(rws.validation_rules().len(), 1);
    assert_eq!(rws.validation_rules()[0].ime_mode.as_deref(), Some("off"));
}

#[test]
fn test_r37_ooxml_excel16_colors_smart_tag_types_filter_mode_consolidate_and_sheet_custom_props_roundtrip(
) {
    use hms_excel_core::grid::{DataConsolidateRef, DataConsolidateSpec, SmartTagTypeSpec};
    use std::collections::BTreeMap;

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Region").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Revenue").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "North").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "1200").unwrap();
    wb.add_sheet_direct("Summary").unwrap();
    wb.set_cell_input("Summary", 0, 0, "Consolidated").unwrap();

    // 1. Workbook indexedColors + mruColors + smartTagTypes
    let mut ov = BTreeMap::new();
    ov.insert(8u8, 0x1E3A8A);
    ov.insert(9u8, 0xF59E0B);
    wb.set_indexed_palette_overrides(ov.clone());
    wb.set_mru_colors(vec![0x185ABD, 0x10B981]);
    wb.set_smart_tag_types(vec![SmartTagTypeSpec {
        namespace_uri: "urn:schemas-hms-vn:smarttags".to_string(),
        name: "contractId".to_string(),
        url: Some("https://hms.pro.vn/smarttags".to_string()),
    }]);

    // 2. Sheet1: filterMode="1" + worksheet customProperties (UTF-16LE parts) + cellWatch for order check
    {
        let ws1 = wb.sheet_mut("Sheet1").unwrap();
        ws1.set_filter_mode(true);
        ws1.set_custom_properties(vec![
            ("HMS_AuditTag".to_string(), "R37-VERIFIED".to_string()),
            ("HMS_Locale".to_string(), "Tiếng Việt R37".to_string()),
        ]);
        ws1.set_cell_watches(vec!["B2".to_string()]);
    }

    // 3. Summary sheet: dataConsolidate with dataRefs
    {
        let ws2 = wb.sheet_mut("Summary").unwrap();
        ws2.set_data_consolidate(Some(DataConsolidateSpec {
            function: "average".to_string(),
            start_labels: false,
            left_labels: true,
            top_labels: true,
            link: false,
            refs: vec![DataConsolidateRef {
                ref_range: "A1:B2".to_string(),
                name: None,
                sheet: Some("Sheet1".to_string()),
                rid: None,
            }],
        }));
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();

    // Verify XML parts & ECMA-376 child ordering
    let styles_xml = String::from_utf8(read_zip_entry(&bytes, "xl/styles.xml")).unwrap();
    assert!(
        styles_xml.contains("<colors><indexedColors>"),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"<rgbColor rgb="001E3A8A"/>"#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"<rgbColor rgb="00F59E0B"/>"#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml
            .contains(r#"<mruColors><color rgb="FF185ABD"/><color rgb="FF10B981"/></mruColors>"#),
        "styles_xml={styles_xml}"
    );

    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(
        wb_xml.contains(r#"<smartTagTypes><smartTagType namespaceUri="urn:schemas-hms-vn:smarttags" name="contractId" url="https://hms.pro.vn/smarttags"/></smartTagTypes>"#),
        "wb_xml={wb_xml}"
    );

    let sh1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh1_xml.contains(r#"filterMode="1""#), "sh1_xml={sh1_xml}");
    assert!(
        sh1_xml.contains(r#"<customProperties>"#),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains(r#"name="HMS_AuditTag""#),
        "sh1_xml={sh1_xml}"
    );
    let idx_ps1 = sh1_xml.find("<pageSetup").unwrap();
    let idx_cp1 = sh1_xml.find("<customProperties>").unwrap();
    let idx_cw1 = sh1_xml.find("<cellWatches>").unwrap();
    assert!(
        idx_ps1 < idx_cp1 && idx_cp1 < idx_cw1,
        "ECMA-376 customProperties order violated in {sh1_xml}"
    );

    let sh1_rels = String::from_utf8(read_zip_entry(
        &bytes,
        "xl/worksheets/_rels/sheet1.xml.rels",
    ))
    .unwrap();
    assert!(
        sh1_rels.contains("relationships/customProperty"),
        "sh1_rels={sh1_rels}"
    );
    assert!(
        sh1_rels.contains("../customProperty1.bin"),
        "sh1_rels={sh1_rels}"
    );

    let ct_xml = String::from_utf8(read_zip_entry(&bytes, "[Content_Types].xml")).unwrap();
    assert!(
        ct_xml.contains(r#"PartName="/xl/customProperty1.bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty""#),
        "ct_xml={ct_xml}"
    );

    let raw_cp1 = read_zip_entry(&bytes, "xl/customProperty1.bin");
    assert_eq!(
        raw_cp1,
        b"R\x003\x007\x00-\x00V\x00E\x00R\x00I\x00F\x00I\x00E\x00D\x00"
    );

    let sh2_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet2.xml")).unwrap();
    assert!(
        sh2_xml.contains(r#"<dataConsolidate function="average" leftLabels="1" topLabels="1"><dataRefs count="1"><dataRef ref="A1:B2" sheet="Sheet1"/></dataRefs></dataConsolidate>"#),
        "sh2_xml={sh2_xml}"
    );
    let idx_sd2 = sh2_xml.find("</sheetData>").unwrap();
    let idx_dc2 = sh2_xml.find("<dataConsolidate").unwrap();
    let idx_pm2 = sh2_xml.find("<pageMargins").unwrap();
    assert!(
        idx_sd2 < idx_dc2 && idx_dc2 < idx_pm2,
        "ECMA-376 dataConsolidate order violated in {sh2_xml}"
    );

    // Full round-trip via reader
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.indexed_palette_overrides(), &ov);
    assert_eq!(rt.mru_colors(), &[0x185ABD, 0x10B981]);
    assert_eq!(rt.smart_tag_types().len(), 1);
    assert_eq!(rt.smart_tag_types()[0].name, "contractId");
    assert_eq!(
        rt.smart_tag_types()[0].url.as_deref(),
        Some("https://hms.pro.vn/smarttags")
    );

    let rws1 = rt.sheet("Sheet1").unwrap();
    assert!(rws1.filter_mode());
    assert_eq!(
        rws1.custom_properties(),
        &[
            ("HMS_AuditTag".to_string(), "R37-VERIFIED".to_string()),
            ("HMS_Locale".to_string(), "Tiếng Việt R37".to_string()),
        ]
    );

    let rws2 = rt.sheet("Summary").unwrap();
    let dc = rws2.data_consolidate().expect("dataConsolidate roundtrip");
    assert_eq!(dc.function, "average");
    assert!(dc.left_labels);
    assert!(dc.top_labels);
    assert!(!dc.start_labels);
    assert!(!dc.link);
    assert_eq!(dc.refs.len(), 1);
    assert_eq!(dc.refs[0].ref_range, "A1:B2");
    assert_eq!(dc.refs[0].sheet.as_deref(), Some("Sheet1"));
}

#[test]
fn test_r38_ooxml_excel16_named_cell_styles_web_publish_and_dynamic_array_metadata_roundtrip() {
    use hms_excel_core::grid::{
        CellCoord, CellStyle, FillPattern, FillStyle, FontStyle, NamedCellStyleSpec,
        WebPublishItemSpec, WebPublishObjectSpec,
    };

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Quarter").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "Q1").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "4500").unwrap();
    // Dynamic array formula in D1 that spills to D1:D3
    wb.set_cell_input("Sheet1", 0, 3, "=SEQUENCE(3,1,10,5)")
        .unwrap();

    // 1. Named cell style + apply to A1:B1
    let highlight_style = CellStyle {
        font: FontStyle {
            bold: true,
            color_rgb: Some(0x1E3A8A),
            ..FontStyle::default()
        },
        fill: FillStyle {
            pattern: FillPattern::Solid,
            fg_rgb: Some(0xFEF3C7),
            bg_rgb: None,
            gradient_degree: 0,
        },
        num_format: "#,##0.00".to_string(),
        ..CellStyle::default()
    };
    wb.upsert_named_cell_style(NamedCellStyleSpec {
        name: "HMSHighlight".to_string(),
        builtin_id: None,
        custom_builtin: false,
        hidden: false,
        style: highlight_style.clone(),
    });
    let mut applied = highlight_style;
    applied.named_style = Some("HMSHighlight".to_string());
    let sid = wb.styles_mut().intern(applied);
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        ws.set_cell_style(CellCoord::new(0, 0).unwrap(), sid);
        ws.set_cell_style(CellCoord::new(0, 1).unwrap(), sid);
        ws.set_web_publish_items(vec![WebPublishItemSpec {
            id: 17013,
            div_id: "HMS_DIV_R38".to_string(),
            source_type: "range".to_string(),
            source_ref: Some("$A$1:$B$2".to_string()),
            source_object: None,
            destination_file: "C:\\HMS_Exports\\report_r38.htm".to_string(),
            title: Some("HMS R38 Report".to_string()),
            auto_republish: true,
        }]);
    }
    wb.set_web_publish_objects(vec![WebPublishObjectSpec {
        id: 17014,
        div_id: "HMS_WB_DIV_R38".to_string(),
        source_object: None,
        destination_file: "C:\\HMS_Exports\\wb_r38.htm".to_string(),
        title: Some("Workbook Web Pub".to_string()),
        auto_republish: false,
    }]);

    let bytes = write_xlsx_bytes(&wb).unwrap();

    // Verify xl/styles.xml: <cellStyleXfs count="2">, <cellXfs> xfId="1", <cellStyles count="2">
    let styles_xml = String::from_utf8(read_zip_entry(&bytes, "xl/styles.xml")).unwrap();
    assert!(
        styles_xml.contains(r#"<cellStyleXfs count="2">"#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"xfId="1""#),
        "styles_xml={styles_xml}"
    );
    assert!(
        styles_xml.contains(r#"<cellStyle name="HMSHighlight" xfId="1"/>"#),
        "styles_xml={styles_xml}"
    );

    // Verify xl/metadata.xml + rels + content types + cm="1" on D1
    let meta_xml = String::from_utf8(read_zip_entry(&bytes, "xl/metadata.xml")).unwrap();
    assert!(meta_xml.contains(r#"name="XLDAPR""#), "meta_xml={meta_xml}");
    assert!(
        meta_xml.contains(r#"<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>"#),
        "meta_xml={meta_xml}"
    );
    let wb_rels = String::from_utf8(read_zip_entry(&bytes, "xl/_rels/workbook.xml.rels")).unwrap();
    assert!(
        wb_rels.contains("relationships/sheetMetadata"),
        "wb_rels={wb_rels}"
    );
    assert!(wb_rels.contains("metadata.xml"), "wb_rels={wb_rels}");
    let ct_xml = String::from_utf8(read_zip_entry(&bytes, "[Content_Types].xml")).unwrap();
    assert!(
        ct_xml.contains("spreadsheetml.sheetMetadata+xml"),
        "ct_xml={ct_xml}"
    );

    let sh1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(
        sh1_xml.contains(r#"<c r="D1" cm="1">"#),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains(r#"<webPublishItems count="1"><webPublishItem id="17013" divId="HMS_DIV_R38" sourceType="range" sourceRef="$A$1:$B$2" destinationFile="C:\HMS_Exports\report_r38.htm" title="HMS R38 Report" autoRepublish="1"/></webPublishItems>"#),
        "sh1_xml={sh1_xml}"
    );

    let wb_xml = String::from_utf8(read_zip_entry(&bytes, "xl/workbook.xml")).unwrap();
    assert!(
        wb_xml.contains(r#"<webPublishObjects count="1"><webPublishObject id="17014" divId="HMS_WB_DIV_R38" destinationFile="C:\HMS_Exports\wb_r38.htm" title="Workbook Web Pub"/></webPublishObjects>"#),
        "wb_xml={wb_xml}"
    );

    // Full reader round-trip
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.named_cell_styles().len(), 1);
    assert_eq!(rt.named_cell_styles()[0].name, "HMSHighlight");
    assert_eq!(
        rt.named_cell_styles()[0].style.font.color_rgb,
        Some(0x1E3A8A)
    );
    assert_eq!(rt.named_cell_styles()[0].style.fill.fg_rgb, Some(0xFEF3C7));
    assert_eq!(rt.named_cell_styles()[0].style.num_format, "#,##0.00");

    let rws = rt.sheet("Sheet1").unwrap();
    let a1_sid = rws.effective_style_id(CellCoord::new(0, 0).unwrap());
    assert_eq!(
        rt.styles().get(a1_sid).named_style.as_deref(),
        Some("HMSHighlight")
    );
    assert_eq!(rws.web_publish_items().len(), 1);
    assert_eq!(rws.web_publish_items()[0].div_id, "HMS_DIV_R38");
    assert_eq!(
        rws.web_publish_items()[0].source_ref.as_deref(),
        Some("$A$1:$B$2")
    );
    assert!(rws.web_publish_items()[0].auto_republish);

    assert_eq!(rt.web_publish_objects().len(), 1);
    assert_eq!(rt.web_publish_objects()[0].div_id, "HMS_WB_DIV_R38");
    assert!(!rt.web_publish_objects()[0].auto_republish);
}

#[test]
fn test_r39_excel16_calc_chain_and_ctrl_props_roundtrip() {
    use hms_excel_core::commands::{AddDrawingCommand, CommandHistory};
    use hms_excel_core::grid::{
        AnchorKind, AnchorPlacement, AnchorPoint, DrawingKind, DrawingObject, FormControlKind,
    };

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "15").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=A1*2").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "=B1+10").unwrap();
    wb.set_cell_input("Sheet1", 0, 3, "=SEQUENCE(3,1,10,5)")
        .unwrap();

    let cb = DrawingObject {
        source: None,
        id: 1,
        name: "Check Box 1".to_string(),
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        z_order: 0,
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 5,
                col_off_emu: 0,
                row: 1,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 7,
                col_off_emu: 0,
                row: 2,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::default(),
        },
        kind: DrawingKind::FormControl {
            control_kind: FormControlKind::CheckBox,
            label: "Approved".to_string(),
            macro_name: None,
            linked_cell: Some("$E$1".to_string()),
            checked: true,
            value: 1,
            min: 0,
            max: 1,
            step: 1,
            input_range: None,
        },
    };
    let sp = DrawingObject {
        source: None,
        id: 2,
        name: "Spinner 2".to_string(),
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        z_order: 1,
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 5,
                col_off_emu: 0,
                row: 3,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 6,
                col_off_emu: 0,
                row: 5,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::default(),
        },
        kind: DrawingKind::FormControl {
            control_kind: FormControlKind::SpinButton,
            label: String::new(),
            macro_name: None,
            linked_cell: Some("$E$2".to_string()),
            checked: false,
            value: 25,
            min: 0,
            max: 100,
            step: 5,
            input_range: None,
        },
    };
    let mut history = CommandHistory::new();
    history
        .execute(
            Box::new(AddDrawingCommand::new("Sheet1", cb.clone())),
            &mut wb,
        )
        .unwrap();
    history
        .execute(Box::new(AddDrawingCommand::new("Sheet1", sp)), &mut wb)
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();

    // 1. Verify xl/calcChain.xml + Content_Types + workbook.xml.rels
    let cc_xml = String::from_utf8(read_zip_entry(&bytes, "xl/calcChain.xml")).unwrap();
    assert!(
        cc_xml.contains(r#"<c r="B1" i="1" l="1"/>"#),
        "cc_xml={cc_xml}"
    );
    assert!(cc_xml.contains(r#"<c r="C1" i="1"/>"#), "cc_xml={cc_xml}");
    assert!(
        cc_xml.contains(r#"<c r="D1" i="1" a="1"/>"#),
        "cc_xml={cc_xml}"
    );
    let wb_rels = String::from_utf8(read_zip_entry(&bytes, "xl/_rels/workbook.xml.rels")).unwrap();
    assert!(
        wb_rels.contains("relationships/calcChain"),
        "wb_rels={wb_rels}"
    );
    assert!(wb_rels.contains("calcChain.xml"), "wb_rels={wb_rels}");
    let ct_xml = String::from_utf8(read_zip_entry(&bytes, "[Content_Types].xml")).unwrap();
    assert!(
        ct_xml.contains("spreadsheetml.calcChain+xml"),
        "ct_xml={ct_xml}"
    );
    assert!(
        ct_xml.contains("ms-excel.controlproperties+xml"),
        "ct_xml={ct_xml}"
    );

    // 2. Verify xl/ctrlProps/ctrlProp1.xml, ctrlProp2.xml + sheet1.xml.rels + sheet1.xml <controls>
    let cp1 = String::from_utf8(read_zip_entry(&bytes, "xl/ctrlProps/ctrlProp1.xml")).unwrap();
    assert!(cp1.contains(r#"objectType="CheckBox""#), "cp1={cp1}");
    assert!(cp1.contains(r#"checked="Checked""#), "cp1={cp1}");
    assert!(cp1.contains(r#"fmlaLink="$E$1""#), "cp1={cp1}");

    // Excel 16 refuses to open a workbook containing `checked="Unchecked"`, so omit the attribute.
    let mut unchecked = cb;
    if let DrawingKind::FormControl { checked, .. } = &mut unchecked.kind {
        *checked = false;
    }
    let mut wb_off = Workbook::new();
    CommandHistory::new()
        .execute(
            Box::new(AddDrawingCommand::new("Sheet1", unchecked)),
            &mut wb_off,
        )
        .unwrap();
    let bytes_off = write_xlsx_bytes(&wb_off).unwrap();
    let cp_off =
        String::from_utf8(read_zip_entry(&bytes_off, "xl/ctrlProps/ctrlProp1.xml")).unwrap();
    assert!(!cp_off.contains("checked="), "cp_off={cp_off}");

    let cp2 = String::from_utf8(read_zip_entry(&bytes, "xl/ctrlProps/ctrlProp2.xml")).unwrap();
    assert!(cp2.contains(r#"objectType="Spin""#), "cp2={cp2}");
    assert!(cp2.contains(r#"val="25""#), "cp2={cp2}");
    assert!(cp2.contains(r#"inc="5""#), "cp2={cp2}");
    assert!(cp2.contains(r#"max="100""#), "cp2={cp2}");
    assert!(cp2.contains(r#"fmlaLink="$E$2""#), "cp2={cp2}");

    let sh_rels = String::from_utf8(read_zip_entry(
        &bytes,
        "xl/worksheets/_rels/sheet1.xml.rels",
    ))
    .unwrap();
    assert!(
        sh_rels.contains("relationships/ctrlProp"),
        "sh_rels={sh_rels}"
    );
    assert!(
        sh_rels.contains("../ctrlProps/ctrlProp1.xml"),
        "sh_rels={sh_rels}"
    );
    assert!(
        sh_rels.contains("../ctrlProps/ctrlProp2.xml"),
        "sh_rels={sh_rels}"
    );

    let sh1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh1_xml.contains("<controls>"), "sh1_xml={sh1_xml}");
    assert!(sh1_xml.contains(r#"shapeId="1025""#), "sh1_xml={sh1_xml}");
    assert!(sh1_xml.contains(r#"shapeId="1026""#), "sh1_xml={sh1_xml}");

    // 3. Round-trip verification
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.calc_chain_entries().len(), 3);
    assert_eq!(rt.calc_chain_entries()[0].cell_ref, "B1");
    assert!(rt.calc_chain_entries()[0].new_dep_level);
    assert_eq!(rt.calc_chain_entries()[2].cell_ref, "D1");
    assert!(rt.calc_chain_entries()[2].is_array);
    let rws = rt.sheet("Sheet1").unwrap();
    let forms: Vec<_> = rws
        .drawings()
        .iter()
        .filter(|d| matches!(d.kind, DrawingKind::FormControl { .. }))
        .collect();
    assert_eq!(forms.len(), 2);
}

#[test]
fn test_r40_excel16_sheet_background_picture_x14_dv_and_rph_roundtrip() {
    use hms_excel_core::commands::{Command, SetValidationCommand};
    use hms_excel_core::grid::{ValidationAlertStyle, ValidationRule, ValidationType};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Lists").unwrap();
    wb.set_cell_input("Lists", 0, 0, "Approved").unwrap();
    wb.set_cell_input("Lists", 1, 0, "Pending").unwrap();
    wb.set_cell_input("Lists", 2, 0, "Rejected").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "東京").unwrap();
    wb.set_cell_phonetic(
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        Some("トウキョウ".to_string()),
    )
    .unwrap();

    // 1x1 valid PNG payload for worksheet background picture
    let png_bytes: Vec<u8> = vec![
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90,
        0x77, 0x53, 0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63, 0xF8,
        0xCF, 0xC0, 0x00, 0x00, 0x03, 0x01, 0x01, 0x00, 0x18, 0xDD, 0x8D, 0xB0, 0x00, 0x00, 0x00,
        0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];
    let bg_mid = wb
        .intern_media(png_bytes.clone(), Some("image/png"), Some("png"))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_background_image_media_id(Some(bg_mid));

    // Cross-sheet list Data Validation -> emitted in <extLst><ext><x14:dataValidations>
    let mut dv = ValidationRule::new(vec![(
        CellCoord::new(1, 1).unwrap(),
        CellCoord::new(4, 1).unwrap(),
    )]);
    dv.dv_type = ValidationType::List;
    dv.alert_style = ValidationAlertStyle::Stop;
    dv.allow_blank = true;
    dv.show_dropdown = true;
    dv.show_input = true;
    dv.show_error = true;
    dv.formula1 = Some("=Lists!$A$1:$A$3".to_string());
    SetValidationCommand::new("Sheet1", dv)
        .execute(&mut wb)
        .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sh1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(
        sh1_xml.contains(r#"<picture r:id="rId1"/>"#),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains("{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains("<x14:dataValidations "),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains("<xm:f>Lists!$A$1:$A$3</xm:f>"),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains("<xm:sqref>B2:B5</xm:sqref>"),
        "sh1_xml={sh1_xml}"
    );
    assert!(sh1_xml.find("<picture ").unwrap() < sh1_xml.find("<extLst>").unwrap());

    let sh1_rels = String::from_utf8(read_zip_entry(
        &bytes,
        "xl/worksheets/_rels/sheet1.xml.rels",
    ))
    .unwrap();
    assert!(
        sh1_rels.contains("relationships/image"),
        "sh1_rels={sh1_rels}"
    );
    assert!(
        sh1_rels.contains("../media/image1.png"),
        "sh1_rels={sh1_rels}"
    );
    assert_eq!(read_zip_entry(&bytes, "xl/media/image1.png"), png_bytes);

    let sst_xml = String::from_utf8(read_zip_entry(&bytes, "xl/sharedStrings.xml")).unwrap();
    assert!(
        sst_xml.contains(r#"<rPh sb="0" eb="2"><t>トウキョウ</t></rPh>"#),
        "sst_xml={sst_xml}"
    );

    // Round-trip verification
    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rws = rt.sheet("Sheet1").unwrap();
    assert_eq!(
        rt.cell_phonetic("Sheet1", CellCoord::new(0, 0).unwrap()),
        Some("トウキョウ")
    );
    let rt_bg_mid = rws
        .background_image_media_id()
        .expect("bg image media id restored");
    assert_eq!(rt.get_media(rt_bg_mid).unwrap().bytes, png_bytes);
    assert_eq!(rws.validation_rules().len(), 1);
    assert_eq!(
        rws.validation_rules()[0].formula1.as_deref(),
        Some("=Lists!$A$1:$A$3")
    );
    assert_eq!(
        rws.validation_rules()[0].sqref,
        vec![(CellCoord::new(1, 1).unwrap(), CellCoord::new(4, 1).unwrap())]
    );
}

#[test]
fn test_r41_excel16_x14_iconset_legacy_drawing_hf_and_of_pie_chart_roundtrip() {
    use hms_excel_core::commands::{AddCfRuleCommand, Command, CreateChartCommand};
    use hms_excel_core::grid::{
        AnchorKind, CfIconSetType, CfRuleKind, ChartSeries, ChartSpec, ChartType,
        ConditionalFormatRule, HeaderFooterPictureSpec,
    };

    let mut wb = Workbook::new();
    for (r, (k, v)) in [
        ("Segment", "Revenue"),
        ("Core", "45"),
        ("Cloud", "30"),
        ("Services", "12"),
        ("OEM", "8"),
        ("Other", "5"),
    ]
    .iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 0, k).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, v).unwrap();
    }

    // 1. Excel 2010-2016 x14-only IconSet: 3Triangles
    let cf_rule = ConditionalFormatRule {
        id: 0,
        priority: 1,
        sqref: vec![(CellCoord::new(1, 1).unwrap(), CellCoord::new(5, 1).unwrap())],
        stop_if_true: false,
        kind: CfRuleKind::IconSet {
            icon_set: CfIconSetType::Triangles3,
            thresholds: CfIconSetType::Triangles3.default_thresholds(),
            reverse: false,
            show_value: true,
        },
    };
    AddCfRuleCommand::new("Sheet1", cf_rule)
        .execute(&mut wb)
        .unwrap();

    // 2. Print Header/Footer Embedded Logo Picture (<legacyDrawingHF> + vmlDrawing1.vml)
    let png_bytes: Vec<u8> = vec![
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0xF8,
        0xCF, 0xC0, 0xF0, 0x1F, 0x00, 0x05, 0x00, 0x01, 0xFF, 0x89, 0x99, 0x3D, 0x1D, 0x00, 0x00,
        0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];
    let hf_mid = wb
        .intern_media(png_bytes.clone(), None, Some("png"))
        .unwrap();
    {
        let ws = wb.sheet_mut("Sheet1").unwrap();
        let mut ps = ws.page_setup().clone();
        ps.header_footer.odd_header = "&C&G".to_string();
        ws.set_page_setup(ps).unwrap();
        ws.set_header_footer_picture(
            "CH",
            Some(HeaderFooterPictureSpec {
                media_id: hf_mid,
                title: "hms_logo".to_string(),
                width_pt: 24.0,
                height_pt: 12.0,
            }),
        );
    }

    // 3. Pie of Pie Chart (<c:ofPieChart>)
    let mut ch = ChartSpec::new("Sheet1", ChartType::PieOfPie);
    ch.title = Some("Revenue Split (Pie of Pie)".to_string());
    ch.gap_width_pct = Some(150);
    ch.of_pie_split_type = Some("pos".to_string());
    ch.of_pie_split_pos = Some(2.0);
    ch.of_pie_second_size_pct = Some(75);
    ch.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$6".to_string()),
        values_formula: "Sheet1!$B$2:$B$6".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch,
        AnchorKind::Absolute {
            x_emu: 220 * 9525,
            y_emu: 20 * 9525,
            width_emu: 360 * 9525,
            height_emu: 240 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sh1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(
        !sh1_xml.contains("<conditionalFormatting "),
        "x14-only 3Triangles must not be in legacy CF: {sh1_xml}"
    );
    assert!(
        sh1_xml.contains("<x14:conditionalFormattings>"),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains(r#"<x14:iconSet iconSet="3Triangles">"#),
        "sh1_xml={sh1_xml}"
    );
    assert!(
        sh1_xml.contains("<xm:sqref>B2:B6</xm:sqref>"),
        "sh1_xml={sh1_xml}"
    );
    assert!(sh1_xml.contains("<legacyDrawingHF "), "sh1_xml={sh1_xml}");
    assert!(sh1_xml.find("<drawing ").unwrap() < sh1_xml.find("<legacyDrawingHF ").unwrap());
    assert!(sh1_xml.find("<legacyDrawingHF ").unwrap() < sh1_xml.find("<extLst>").unwrap());

    let vml_xml = String::from_utf8(read_zip_entry(&bytes, "xl/drawings/vmlDrawing1.vml")).unwrap();
    assert!(vml_xml.contains(r#"id="CH""#), "vml_xml={vml_xml}");
    assert!(vml_xml.contains(r#"o:relid="rId1""#), "vml_xml={vml_xml}");
    assert!(
        vml_xml.contains(r#"o:title="hms_logo""#),
        "vml_xml={vml_xml}"
    );
    let vml_rels = String::from_utf8(read_zip_entry(
        &bytes,
        "xl/drawings/_rels/vmlDrawing1.vml.rels",
    ))
    .unwrap();
    assert!(
        vml_rels.contains("../media/image1.png"),
        "vml_rels={vml_rels}"
    );

    let chart_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart1.xml")).unwrap();
    assert!(
        chart_xml.contains("<c:ofPieChart>"),
        "chart_xml={chart_xml}"
    );
    assert!(
        chart_xml.contains(r#"<c:ofPieType val="pie"/>"#),
        "chart_xml={chart_xml}"
    );
    assert!(
        chart_xml.contains(r#"<c:splitType val="pos"/>"#),
        "chart_xml={chart_xml}"
    );
    assert!(
        chart_xml.contains(r#"<c:splitPos val="2"/>"#),
        "chart_xml={chart_xml}"
    );
    assert!(
        chart_xml.contains(r#"<c:secondPieSize val="75"/>"#),
        "chart_xml={chart_xml}"
    );
    assert!(chart_xml.contains("<c:serLines/>"), "chart_xml={chart_xml}");

    // Round-trip verification
    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rws = rt.sheet("Sheet1").unwrap();
    assert_eq!(rws.cf_rules().len(), 1);
    match &rws.cf_rules()[0].kind {
        CfRuleKind::IconSet { icon_set, .. } => assert_eq!(*icon_set, CfIconSetType::Triangles3),
        other => panic!("expected Triangles3 IconSet, got {other:?}"),
    }
    let rt_hf = rws
        .header_footer_picture("CH")
        .expect("CH header picture restored");
    assert_eq!(rt_hf.title, "hms_logo");
    assert_eq!(rt.get_media(rt_hf.media_id).unwrap().bytes, png_bytes);
    let rt_ch = rt.charts().first().expect("ofPieChart restored");
    assert_eq!(rt_ch.chart_type, ChartType::PieOfPie);
    assert_eq!(rt_ch.of_pie_split_type.as_deref(), Some("pos"));
    assert_eq!(rt_ch.of_pie_split_pos, Some(2.0));
    assert_eq!(rt_ch.of_pie_second_size_pct, Some(75));
}

#[test]
fn test_r42_excel16_dtable_disp_units_drop_lines_and_line3d_area3d_roundtrip() {
    use hms_excel_core::commands::{Command, CreateChartCommand};
    use hms_excel_core::grid::{AnchorKind, ChartSeries, ChartSpec, ChartType};

    let mut wb = Workbook::new();
    for (r, (k, rev, cost)) in [
        ("Quarter", "Revenue", "Cost"),
        ("Q1", "125000", "82000"),
        ("Q2", "168000", "94000"),
        ("Q3", "192000", "108000"),
        ("Q4", "245000", "126000"),
    ]
    .iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 0, k).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, rev).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, cost).unwrap();
    }

    // Chart 1: 2D Line with DataTable + DisplayUnits(thousands + label) + DropLines
    let mut ch1 = ChartSpec::new("Sheet1", ChartType::Line);
    ch1.title = Some("Revenue Trend (DataTable + DropLines + Thousands)".to_string());
    ch1.show_data_table = true;
    ch1.data_table_show_keys = true;
    ch1.data_table_show_horz_border = true;
    ch1.data_table_show_vert_border = true;
    ch1.data_table_show_outline = true;
    ch1.drop_lines = true;
    ch1.y_axis.display_units = Some("thousands".to_string());
    ch1.y_axis.show_display_units_label = true;
    ch1.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        ..ChartSeries::default()
    });
    ch1.series.push(ChartSeries {
        name: Some("Cost".to_string()),
        name_formula: Some("Sheet1!$C$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$C$2:$C$5".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch1,
        AnchorKind::Absolute {
            x_emu: 220 * 9525,
            y_emu: 20 * 9525,
            width_emu: 420 * 9525,
            height_emu: 260 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 2: 3D Line (<c:line3DChart>) with <c:view3D>, floor/walls & <c:serAx>
    let mut ch2 = ChartSpec::new("Sheet1", ChartType::Line3D);
    ch2.title = Some("3D Line Trend".to_string());
    ch2.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        ..ChartSeries::default()
    });
    ch2.series.push(ChartSeries {
        name: Some("Cost".to_string()),
        name_formula: Some("Sheet1!$C$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$C$2:$C$5".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch2,
        AnchorKind::Absolute {
            x_emu: 220 * 9525,
            y_emu: 300 * 9525,
            width_emu: 420 * 9525,
            height_emu: 260 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 3: 3D Area (<c:area3DChart>) with DropLines
    let mut ch3 = ChartSpec::new("Sheet1", ChartType::Area3D);
    ch3.title = Some("3D Area Cashflow".to_string());
    ch3.drop_lines = true;
    ch3.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch3,
        AnchorKind::Absolute {
            x_emu: 660 * 9525,
            y_emu: 20 * 9525,
            width_emu: 420 * 9525,
            height_emu: 260 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let c1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart1.xml")).unwrap();
    assert!(c1_xml.contains("<c:dropLines/>"), "c1_xml={c1_xml}");
    assert!(
        c1_xml.find("<c:dropLines/>").unwrap() < c1_xml.find("<c:marker ").unwrap(),
        "dropLines must precede marker in CT_LineChart: {c1_xml}"
    );
    assert!(
        c1_xml.contains(
            r#"<c:dispUnits><c:builtInUnit val="thousands"/><c:dispUnitsLbl/></c:dispUnits>"#
        ),
        "c1_xml={c1_xml}"
    );
    assert!(
        c1_xml.contains(r#"<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="1"/></c:dTable>"#),
        "c1_xml={c1_xml}"
    );

    let c2_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart2.xml")).unwrap();
    assert!(c2_xml.contains("<c:line3DChart>"), "c2_xml={c2_xml}");
    assert!(c2_xml.contains("<c:view3D>"), "c2_xml={c2_xml}");
    assert!(c2_xml.contains("<c:floor>"), "c2_xml={c2_xml}");
    assert!(c2_xml.contains("<c:sideWall>"), "c2_xml={c2_xml}");
    assert!(c2_xml.contains("<c:backWall>"), "c2_xml={c2_xml}");
    assert!(c2_xml.contains("<c:serAx>"), "c2_xml={c2_xml}");
    assert!(
        !c2_xml.contains("<c:marker>"),
        "line3DChart series must not emit <c:marker>: {c2_xml}"
    );

    let c3_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart3.xml")).unwrap();
    assert!(c3_xml.contains("<c:area3DChart>"), "c3_xml={c3_xml}");
    assert!(c3_xml.contains("<c:dropLines/>"), "c3_xml={c3_xml}");
    assert!(c3_xml.contains("<c:serAx>"), "c3_xml={c3_xml}");

    // Round-trip verification
    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.charts().len(), 3);
    let r1 = &rt.charts()[0];
    assert_eq!(r1.chart_type, ChartType::Line);
    assert!(r1.show_data_table);
    assert!(r1.data_table_show_keys);
    assert!(r1.data_table_show_horz_border);
    assert!(r1.data_table_show_vert_border);
    assert!(r1.data_table_show_outline);
    assert!(r1.drop_lines);
    assert_eq!(r1.y_axis.display_units.as_deref(), Some("thousands"));
    assert!(r1.y_axis.show_display_units_label);

    let r2 = &rt.charts()[1];
    assert_eq!(r2.chart_type, ChartType::Line3D);
    assert_eq!(r2.chart_type.to_typelib_i32(), -4101);

    let r3 = &rt.charts()[2];
    assert_eq!(r3.chart_type, ChartType::Area3D);
    assert_eq!(r3.chart_type.to_typelib_i32(), -4098);
    assert!(r3.drop_lines);
}

#[test]
fn test_r43_excel16_leader_lines_manual_layout_gap_depth_and_trendline_lbl_roundtrip() {
    use hms_excel_core::commands::{Command, CreateChartCommand};
    use hms_excel_core::grid::{
        AnchorKind, ChartDataLabels, ChartManualLayout, ChartSeries, ChartSpec, ChartTrendline,
        ChartTrendlineType, ChartType,
    };

    let mut wb = Workbook::new();
    for (r, (seg, rev, cost)) in [
        ("Segment", "Rev", "Cost"),
        ("North", "420", "260"),
        ("South", "310", "195"),
        ("East", "275", "180"),
        ("West", "190", "130"),
    ]
    .iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 0, seg).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, rev).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, cost).unwrap();
    }

    // Chart 1: Pie with showLeaderLines + colored leaderLines + manualLayout on plotArea & legend + showDLblsOverMax
    let mut ch1 = ChartSpec::new("Sheet1", ChartType::Pie);
    ch1.title = Some("R43 Pie LeaderLines".to_string());
    ch1.show_dlbls_over_max = Some(false);
    ch1.plot_area_layout = Some(ChartManualLayout {
        layout_target: Some("inner".to_string()),
        x_mode: Some("edge".to_string()),
        y_mode: Some("edge".to_string()),
        x: Some(0.08),
        y: Some(0.20),
        w: Some(0.45),
        h: Some(0.68),
    });
    ch1.legend_layout = Some(ChartManualLayout {
        layout_target: None,
        x_mode: Some("edge".to_string()),
        y_mode: Some("edge".to_string()),
        x: Some(0.68),
        y: Some(0.24),
        w: Some(0.27),
        h: Some(0.50),
    });
    ch1.series.push(ChartSeries {
        name: Some("Rev".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        data_labels: Some(ChartDataLabels {
            show_value: false,
            show_category: true,
            show_series_name: false,
            show_percent: true,
            show_legend_key: false,
            position: Some("outEnd".to_string()),
            show_leader_lines: true,
            leader_lines_color_rgb: Some(0x2255AA),
            separator: None,
            point_labels: Vec::new(),
        }),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch1,
        AnchorKind::Absolute {
            x_emu: 260 * 9525,
            y_emu: 10 * 9525,
            width_emu: 420 * 9525,
            height_emu: 260 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 2: 3D Column with gapDepth = 220
    let mut ch2 = ChartSpec::new("Sheet1", ChartType::Column3D);
    ch2.title = Some("R43 3D Column GapDepth".to_string());
    ch2.gap_depth_pct = Some(220);
    ch2.show_dlbls_over_max = Some(true);
    ch2.series.push(ChartSeries {
        name: Some("Rev".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        ..ChartSeries::default()
    });
    ch2.series.push(ChartSeries {
        name: Some("Cost".to_string()),
        name_formula: Some("Sheet1!$C$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$C$2:$C$5".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch2,
        AnchorKind::Absolute {
            x_emu: 260 * 9525,
            y_emu: 290 * 9525,
            width_emu: 420 * 9525,
            height_emu: 260 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 3: Line with trendlineLbl numFmt
    let mut ch3 = ChartSpec::new("Sheet1", ChartType::Line);
    ch3.title = Some("R43 Trendline Label".to_string());
    ch3.series.push(ChartSeries {
        name: Some("Rev".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        trendlines: vec![ChartTrendline {
            trend_type: ChartTrendlineType::Linear,
            display_equation: true,
            display_r_squared: true,
            label_num_format: Some("0.00".to_string()),
            ..ChartTrendline::default()
        }],
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch3,
        AnchorKind::Absolute {
            x_emu: 700 * 9525,
            y_emu: 10 * 9525,
            width_emu: 420 * 9525,
            height_emu: 260 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let c1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart1.xml")).unwrap();
    assert!(
        c1_xml.contains(r#"<c:showLeaderLines val="1"/>"#),
        "c1_xml={c1_xml}"
    );
    assert!(c1_xml.contains(r#"<c:leaderLines>"#), "c1_xml={c1_xml}");
    assert!(
        c1_xml.contains(r#"<a:srgbClr val="2255AA"/>"#),
        "c1_xml={c1_xml}"
    );
    assert!(
        c1_xml.contains(r#"<c:layoutTarget val="inner"/>"#),
        "c1_xml={c1_xml}"
    );
    assert!(c1_xml.contains(r#"<c:x val="0.68"/>"#), "c1_xml={c1_xml}");
    assert!(
        c1_xml.contains(r#"<c:showDLblsOverMax val="0"/>"#),
        "c1_xml={c1_xml}"
    );

    let c2_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart2.xml")).unwrap();
    assert!(
        c2_xml.contains(r#"<c:gapDepth val="220"/>"#),
        "c2_xml={c2_xml}"
    );
    assert!(c2_xml.contains("<c:serAx>"), "c2_xml={c2_xml}");
    assert!(
        c2_xml.contains(r#"<c:showDLblsOverMax val="1"/>"#),
        "c2_xml={c2_xml}"
    );

    let c3_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart3.xml")).unwrap();
    assert!(
        c3_xml.contains(
            r#"<c:trendlineLbl><c:numFmt formatCode="0.00" sourceLinked="0"/></c:trendlineLbl>"#
        ),
        "c3_xml={c3_xml}"
    );

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.charts().len(), 3);
    let r1 = &rt.charts()[0];
    let dl1 = r1.series[0].data_labels.as_ref().unwrap();
    assert!(dl1.show_leader_lines);
    assert_eq!(dl1.leader_lines_color_rgb, Some(0x2255AA));
    assert_eq!(r1.show_dlbls_over_max, Some(false));
    let pl1 = r1.plot_area_layout.as_ref().unwrap();
    assert_eq!(pl1.layout_target.as_deref(), Some("inner"));
    assert!((pl1.x.unwrap() - 0.08).abs() < 1e-6);
    assert!((pl1.w.unwrap() - 0.45).abs() < 1e-6);
    let ll1 = r1.legend_layout.as_ref().unwrap();
    assert!((ll1.x.unwrap() - 0.68).abs() < 1e-6);
    assert!((ll1.h.unwrap() - 0.50).abs() < 1e-6);

    let r2 = &rt.charts()[1];
    assert_eq!(r2.chart_type, ChartType::Column3D);
    assert_eq!(r2.gap_depth_pct, Some(220));
    assert_eq!(r2.show_dlbls_over_max, Some(true));

    let r3 = &rt.charts()[2];
    assert_eq!(
        r3.series[0].trendlines[0].label_num_format.as_deref(),
        Some("0.00")
    );
}

#[test]
fn round44_chart_bubble_shape_separator_updownbars_roundtrip() {
    use hms_excel_core::commands::{Command, CreateChartCommand};
    use hms_excel_core::grid::{
        AnchorKind, ChartDataLabels, ChartSeries, ChartSpec, ChartType, Workbook,
    };
    use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};

    let mut wb = Workbook::new();
    let rows = [
        ("Item", "X", "Y", "Size", "Open", "Close"),
        ("A", "10", "25", "15", "100", "125"),
        ("B", "22", "48", "32", "125", "110"),
        ("C", "35", "38", "-12", "110", "145"),
        ("D", "50", "70", "44", "145", "138"),
    ];
    for (r, row) in rows.iter().enumerate() {
        for (c, val) in [row.0, row.1, row.2, row.3, row.4, row.5]
            .iter()
            .enumerate()
        {
            wb.set_cell_input("Sheet1", r as u32, c as u16, val)
                .unwrap();
        }
    }

    // Chart 1: Bubble with bubbleScale=75, sizeRepresents=w, showNegBubbles=true
    let mut ch1 = ChartSpec::new("Sheet1", ChartType::Bubble);
    ch1.title = Some("R44 Bubble Scale".to_string());
    ch1.bubble_scale_pct = Some(75);
    ch1.bubble_size_represents = Some("w".to_string());
    ch1.show_neg_bubbles = Some(true);
    ch1.series.push(ChartSeries {
        name: Some("Bubble".to_string()),
        categories_formula: Some("Sheet1!$B$2:$B$5".to_string()),
        values_formula: "Sheet1!$C$2:$C$5".to_string(),
        bubble_sizes_formula: Some("Sheet1!$D$2:$D$5".to_string()),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch1,
        AnchorKind::Absolute {
            x_emu: 20 * 9525,
            y_emu: 110 * 9525,
            width_emu: 360 * 9525,
            height_emu: 230 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 2: 3D Cylinder Column with gapDepth=185 and custom dLbls separator=" | "
    let mut ch2 = ChartSpec::new("Sheet1", ChartType::Column3D);
    ch2.title = Some("R44 Cylinder & Separator".to_string());
    ch2.bar_shape = Some("cylinder".to_string());
    ch2.gap_depth_pct = Some(185);
    ch2.series.push(ChartSeries {
        name: Some("X".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        data_labels: Some(ChartDataLabels {
            show_value: true,
            show_category: true,
            separator: Some(" | ".to_string()),
            ..ChartDataLabels::default()
        }),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch2,
        AnchorKind::Absolute {
            x_emu: 400 * 9525,
            y_emu: 110 * 9525,
            width_emu: 360 * 9525,
            height_emu: 230 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 3: Line with colored UpBars (#10B981) & DownBars (#EF4444)
    let mut ch3 = ChartSpec::new("Sheet1", ChartType::Line);
    ch3.title = Some("R44 UpDownBars".to_string());
    ch3.up_down_bars = true;
    ch3.up_down_bars_gap_width = Some(165);
    ch3.up_bars_fill_rgb = Some(0x10B981);
    ch3.down_bars_fill_rgb = Some(0xEF4444);
    ch3.series.push(ChartSeries {
        name: Some("Open".to_string()),
        name_formula: Some("Sheet1!$E$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$E$2:$E$5".to_string(),
        ..ChartSeries::default()
    });
    ch3.series.push(ChartSeries {
        name: Some("Close".to_string()),
        name_formula: Some("Sheet1!$F$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$F$2:$F$5".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch3,
        AnchorKind::Absolute {
            x_emu: 20 * 9525,
            y_emu: 360 * 9525,
            width_emu: 360 * 9525,
            height_emu: 230 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let c1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart1.xml")).unwrap();
    assert!(
        c1_xml.contains(r#"<c:bubbleScale val="75"/>"#),
        "c1={c1_xml}"
    );
    assert!(
        c1_xml.contains(r#"<c:showNegBubbles val="1"/>"#),
        "c1={c1_xml}"
    );
    assert!(
        c1_xml.contains(r#"<c:sizeRepresents val="w"/>"#),
        "c1={c1_xml}"
    );

    let c2_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart2.xml")).unwrap();
    assert!(
        c2_xml.contains(r#"<c:shape val="cylinder"/>"#),
        "c2={c2_xml}"
    );
    assert!(c2_xml.contains(r#"<c:gapDepth val="185"/>"#), "c2={c2_xml}");
    assert!(
        c2_xml.contains("<c:separator> | </c:separator>"),
        "c2={c2_xml}"
    );

    let c3_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart3.xml")).unwrap();
    assert!(
        c3_xml.contains(r#"<c:upDownBars><c:gapWidth val="165"/>"#),
        "c3={c3_xml}"
    );
    assert!(c3_xml.contains(r#"<c:upBars><c:spPr><a:solidFill><a:srgbClr val="10B981"/></a:solidFill></c:spPr></c:upBars>"#), "c3={c3_xml}");
    assert!(c3_xml.contains(r#"<c:downBars><c:spPr><a:solidFill><a:srgbClr val="EF4444"/></a:solidFill></c:spPr></c:downBars>"#), "c3={c3_xml}");

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.charts().len(), 3);
    let r1 = &rt.charts()[0];
    assert_eq!(r1.bubble_scale_pct, Some(75));
    assert_eq!(r1.bubble_size_represents.as_deref(), Some("w"));
    assert_eq!(r1.show_neg_bubbles, Some(true));

    let r2 = &rt.charts()[1];
    assert_eq!(r2.bar_shape.as_deref(), Some("cylinder"));
    assert_eq!(r2.gap_depth_pct, Some(185));
    assert_eq!(
        r2.series[0]
            .data_labels
            .as_ref()
            .unwrap()
            .separator
            .as_deref(),
        Some(" | ")
    );

    let r3 = &rt.charts()[2];
    assert!(r3.up_down_bars);
    assert_eq!(r3.up_down_bars_gap_width, Some(165));
    assert_eq!(r3.up_bars_fill_rgb, Some(0x10B981));
    assert_eq!(r3.down_bars_fill_rgb, Some(0xEF4444));
}

#[test]
fn round45_ofpie_cust_split_axis_intervals_cust_unit_and_point_dlbl_roundtrip() {
    use hms_excel_core::commands::{Command, CreateChartCommand};
    use hms_excel_core::grid::chart::ChartPointDataLabel;
    use hms_excel_core::grid::{
        AnchorKind, ChartDataLabels, ChartSeries, ChartSpec, ChartType, Workbook,
    };

    let mut wb = Workbook::new();
    let rows = [
        ("Segment", "Revenue"),
        ("Cloud", "4200"),
        ("AI", "3600"),
        ("Desktop", "2800"),
        ("Mobile", "950"),
        ("Support", "650"),
        ("Training", "400"),
    ];
    for (r, (a, b)) in rows.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, a).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, b).unwrap();
    }

    // Chart 1: Pie-of-Pie with custom split points
    let mut ch1 = ChartSpec::new("Sheet1", ChartType::PieOfPie);
    ch1.title = Some("R45 Custom Split".to_string());
    ch1.of_pie_split_type = Some("cust".to_string());
    ch1.of_pie_second_size_pct = Some(65);
    ch1.of_pie_custom_split_pts = vec![3, 4, 5];
    ch1.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$7".to_string()),
        values_formula: "Sheet1!$B$2:$B$7".to_string(),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch1,
        AnchorKind::Absolute {
            x_emu: 20 * 9525,
            y_emu: 140 * 9525,
            width_emu: 380 * 9525,
            height_emu: 240 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    // Chart 2: Column with catAx intervals/offset/noMultiLvlLbl + valAx custUnit + per-point dLbl
    let mut ch2 = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    ch2.title = Some("R45 Axis & Point dLbl".to_string());
    ch2.x_axis.tick_label_skip = Some(2);
    ch2.x_axis.tick_mark_skip = Some(2);
    ch2.x_axis.label_offset_pct = Some(250);
    ch2.x_axis.no_multi_level_lbl = Some(true);
    ch2.y_axis.custom_display_unit = Some(500.0);
    ch2.y_axis.show_display_units_label = true;
    ch2.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$7".to_string()),
        values_formula: "Sheet1!$B$2:$B$7".to_string(),
        data_labels: Some(ChartDataLabels {
            show_value: true,
            point_labels: vec![ChartPointDataLabel {
                idx: 0,
                text: Some("Peak Cloud".to_string()),
                show_value: Some(true),
                ..ChartPointDataLabel::default()
            }],
            ..ChartDataLabels::default()
        }),
        ..ChartSeries::default()
    });
    CreateChartCommand::new(
        "Sheet1",
        ch2,
        AnchorKind::Absolute {
            x_emu: 420 * 9525,
            y_emu: 140 * 9525,
            width_emu: 400 * 9525,
            height_emu: 240 * 9525,
        },
    )
    .execute(&mut wb)
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let c1_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart1.xml")).unwrap();
    assert!(
        c1_xml.contains(r#"<c:splitType val="cust"/>"#),
        "c1={c1_xml}"
    );
    assert!(
        c1_xml.contains(r#"<c:custSplit><c:secondPiePt val="3"/><c:secondPiePt val="4"/><c:secondPiePt val="5"/></c:custSplit>"#),
        "c1={c1_xml}"
    );
    assert!(
        c1_xml.contains(r#"<c:secondPieSize val="65"/>"#),
        "c1={c1_xml}"
    );

    let c2_xml = String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart2.xml")).unwrap();
    assert!(
        c2_xml.contains(r#"<c:dLbl><c:idx val="0"/>"#),
        "c2={c2_xml}"
    );
    assert!(c2_xml.contains("<a:t>Peak Cloud</a:t>"), "c2={c2_xml}");
    assert!(
        c2_xml.contains(r#"<c:lblOffset val="250"/>"#),
        "c2={c2_xml}"
    );
    assert!(
        c2_xml.contains(r#"<c:tickLblSkip val="2"/>"#),
        "c2={c2_xml}"
    );
    assert!(
        c2_xml.contains(r#"<c:tickMarkSkip val="2"/>"#),
        "c2={c2_xml}"
    );
    assert!(
        c2_xml.contains(r#"<c:noMultiLvlLbl val="1"/>"#),
        "c2={c2_xml}"
    );
    assert!(
        c2_xml.contains(r#"<c:dispUnits><c:custUnit val="500"/><c:dispUnitsLbl/></c:dispUnits>"#),
        "c2={c2_xml}"
    );

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.charts().len(), 2);
    let r1 = &rt.charts()[0];
    assert_eq!(r1.of_pie_split_type.as_deref(), Some("cust"));
    assert_eq!(r1.of_pie_custom_split_pts, vec![3, 4, 5]);
    assert_eq!(r1.of_pie_second_size_pct, Some(65));

    let r2 = &rt.charts()[1];
    assert_eq!(r2.x_axis.tick_label_skip, Some(2));
    assert_eq!(r2.x_axis.tick_mark_skip, Some(2));
    assert_eq!(r2.x_axis.label_offset_pct, Some(250));
    assert_eq!(r2.x_axis.no_multi_level_lbl, Some(true));
    assert_eq!(r2.y_axis.custom_display_unit, Some(500.0));
    assert!(r2.y_axis.show_display_units_label);
    let dl2 = r2.series[0].data_labels.as_ref().unwrap();
    assert_eq!(dl2.point_labels.len(), 1);
    assert_eq!(dl2.point_labels[0].idx, 0);
    assert_eq!(dl2.point_labels[0].text.as_deref(), Some("Peak Cloud"));
}
