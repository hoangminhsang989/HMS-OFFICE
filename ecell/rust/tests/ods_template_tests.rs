use std::io::{Cursor, Read};
use std::path::PathBuf;

use hms_excel_core::biff::{
    load_workbook_from_bytes_with_password, load_workbook_from_path_with_password, sniff_container,
    ContainerFormat,
};
use hms_excel_core::commands::{CommandHistory, MergeRangeCommand, SetStyleCommand};
use hms_excel_core::grid::{
    BorderEdgePatch, BorderLineStyle, BorderWeight, BordersPatch, CellCoord, CellValue,
    SheetVisibility, StoredValue, StylePatch, Workbook,
};
use hms_excel_core::ooxml::{
    read_ods_bytes, read_ods_path, write_ods_bytes, write_ods_path, write_xlsx_path_with_password,
};
use zip::CompressionMethod;
use zip::ZipArchive;

fn temp_file(name: &str) -> PathBuf {
    let mut p = std::env::temp_dir();
    let pid = std::process::id();
    p.push(format!("hms_phase11c_{pid}_{name}"));
    p
}

#[test]
fn test_xltx_xltm_template_content_types_and_roundtrip() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Template Header")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=10+32").unwrap();

    for (ext, expected_ct) in [
        (
            "xltx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
        ),
        (
            "xltm",
            "application/vnd.ms-excel.template.macroEnabled.main+xml",
        ),
    ] {
        let p = temp_file(&format!("tpl_check.{ext}"));
        let _ = std::fs::remove_file(&p);
        write_xlsx_path_with_password(&wb, &p, None).unwrap();

        let bytes = std::fs::read(&p).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut ct_xml = String::new();
        archive
            .by_name("[Content_Types].xml")
            .unwrap()
            .read_to_string(&mut ct_xml)
            .unwrap();
        assert!(
            ct_xml.contains(expected_ct),
            "expected ContentType {expected_ct} in [Content_Types].xml for .{ext}, got:\n{ct_xml}"
        );

        let loaded = load_workbook_from_path_with_password(&p, None).unwrap();
        assert_eq!(
            loaded.get_cell_value("Sheet1", 0, 0).unwrap(),
            CellValue::Text("Template Header".into())
        );
        assert_eq!(
            loaded.get_cell_value("Sheet1", 1, 0).unwrap(),
            CellValue::Number(42.0)
        );
        let _ = std::fs::remove_file(&p);
    }
}

#[test]
fn test_ods_container_mimetype_and_full_roundtrip() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Item").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Amount").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "Widget\nPro").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "125.5").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "2026-11-29").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "=SUM(B2:B2)+Sheet2!A1")
        .unwrap();

    wb.add_sheet_direct("Sheet2").unwrap();
    wb.set_cell_input("Sheet2", 0, 0, "10").unwrap();
    wb.set_sheet_visibility("Sheet2", SheetVisibility::Hidden)
        .unwrap();

    // Styling, number format, borders, col width (px), row height (px), merges
    let mut patch = StylePatch::from_json(
        r#"{"font":{"bold":true,"color_rgb":1122867},"fill":{"pattern":"solid","fg_rgb":14279154},"num_format":"$#,##0.00"}"#,
    )
    .unwrap();
    patch.borders = Some(Some(BordersPatch {
        bottom: Some(Some(BorderEdgePatch {
            line_style: Some(BorderLineStyle::Continuous),
            weight: Some(BorderWeight::Thin),
            color_rgb: Some(Some(0x445566)),
        })),
        ..Default::default()
    }));

    let mut history = CommandHistory::new();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(1, 1).unwrap(),
                CellCoord::new(1, 1).unwrap(),
                patch,
            )),
            &mut wb,
        )
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(0, Some(145.0))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_height(1, Some(40.0))
        .unwrap();
    history
        .execute(
            Box::new(MergeRangeCommand::merge(
                "Sheet1",
                CellCoord::new(4, 0).unwrap(),
                CellCoord::new(4, 2).unwrap(),
            )),
            &mut wb,
        )
        .unwrap();

    let bytes = write_ods_bytes(&wb).unwrap();
    assert_eq!(sniff_container(&bytes), Ok(ContainerFormat::Ods));

    // Check ODF spec invariants: mimetype first & Stored (uncompressed) + manifest present
    {
        let mut zip = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut first = zip.by_index(0).unwrap();
        assert_eq!(first.name(), "mimetype");
        assert_eq!(first.compression(), CompressionMethod::Stored);
        let mut mime = String::new();
        first.read_to_string(&mut mime).unwrap();
        assert_eq!(mime, "application/vnd.oasis.opendocument.spreadsheet");
        drop(first);

        assert!(zip.by_name("META-INF/manifest.xml").is_ok());
        assert!(zip.by_name("content.xml").is_ok());
        assert!(zip.by_name("styles.xml").is_ok());
    }

    let rt = read_ods_bytes(&bytes).unwrap();
    assert_eq!(
        rt.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Item".into())
    );
    assert_eq!(
        rt.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("Widget\nPro".into())
    );
    assert_eq!(
        rt.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(125.5)
    );
    assert_eq!(
        rt.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        rt.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(135.5)
    );
    let rec_fmla = rt
        .sheet("Sheet1")
        .unwrap()
        .get_record(CellCoord { row: 3, col: 1 })
        .unwrap();
    assert!(rec_fmla.formula.is_some());

    // Hidden sheet preserved
    assert_eq!(
        rt.sheet("Sheet2").unwrap().visibility(),
        SheetVisibility::Hidden
    );
    assert_eq!(
        rt.get_cell_value("Sheet2", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );

    // Merges & dimensions (Worksheet stores px)
    assert_eq!(
        rt.sheet("Sheet1").unwrap().merged_ranges(),
        &[(CellCoord { row: 4, col: 0 }, CellCoord { row: 4, col: 2 })]
    );
    let w0 = rt.sheet("Sheet1").unwrap().get_col_width(0).unwrap();
    assert!(
        (w0 - 145.0).abs() < 2.0,
        "expected col width ~145px, got {w0}"
    );
    let h1 = rt.sheet("Sheet1").unwrap().get_row_height(1).unwrap();
    assert!(
        (h1 - 40.0).abs() < 2.0,
        "expected row height ~40px, got {h1}"
    );

    // Styles & Borders
    let rec_styled = rt
        .sheet("Sheet1")
        .unwrap()
        .get_record(CellCoord { row: 1, col: 1 })
        .unwrap();
    assert!(matches!(rec_styled.value, StoredValue::Number(_)));
    let st = rt.styles().get(rec_styled.style_id);
    assert!(st.font.bold);
    assert_eq!(st.font.color_rgb, Some(0x112233));
    assert_eq!(st.fill.fg_rgb, Some(0xD9E1F2));
    assert_eq!(st.borders.bottom.line_style, BorderLineStyle::Continuous);

    // Also test path-based write/read & universal sniffer load
    let ods_path = temp_file("roundtrip.ods");
    let _ = std::fs::remove_file(&ods_path);
    write_ods_path(&wb, &ods_path).unwrap();
    let rt_path = read_ods_path(&ods_path).unwrap();
    assert_eq!(
        rt_path.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(135.5)
    );
    let rt_sniff = load_workbook_from_bytes_with_password(&bytes, None).unwrap();
    assert_eq!(
        rt_sniff.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(135.5)
    );
    let _ = std::fs::remove_file(&ods_path);
}

#[test]
fn test_ods_xml_entities_and_xlsm_saved_as_xltx_strips_vba() {
    use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
    use std::io::Write;
    use zip::write::SimpleFileOptions;
    use zip::ZipWriter;

    // 1. ODS XML entity roundtrip (&, <, >, ", quotes, sheet names, OpenFormula strings)
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "Q&A <1>").unwrap();
    wb.set_cell_input("Q&A <1>", 0, 0, "A & B < C > \"D\"")
        .unwrap();
    wb.set_cell_input("Q&A <1>", 1, 0, "=\"Hi & <bye>\"")
        .unwrap();
    wb.set_cell_input("Q&A <1>", 2, 0, "Line 1 & \"a\"\nLine 2 <b >")
        .unwrap();

    let ods_bytes = write_ods_bytes(&wb).unwrap();
    let rt = read_ods_bytes(&ods_bytes).unwrap();
    assert_eq!(
        rt.get_cell_value("Q&A <1>", 0, 0).unwrap(),
        CellValue::Text("A & B < C > \"D\"".into())
    );
    assert_eq!(
        rt.get_cell_value("Q&A <1>", 1, 0).unwrap(),
        CellValue::Text("Hi & <bye>".into())
    );
    let fmla = rt
        .sheet("Q&A <1>")
        .unwrap()
        .get_record(CellCoord { row: 1, col: 0 })
        .and_then(|r| r.formula.as_deref())
        .unwrap_or("");
    assert_eq!(fmla, "=\"Hi & <bye>\"");
    assert_eq!(
        rt.get_cell_value("Q&A <1>", 2, 0).unwrap(),
        CellValue::Text("Line 1 & \"a\"\nLine 2 <b >".into())
    );

    // 2. Saving an .xlsm package (with vbaProject.bin) to .xltx strips VBA binary & rel
    let mut base_wb = Workbook::new();
    base_wb
        .set_cell_input("Sheet1", 0, 0, "MacroTemplate")
        .unwrap();
    let base_bytes = write_xlsx_bytes(&base_wb).unwrap();

    let mut xlsm_buf = Cursor::new(Vec::new());
    {
        let mut src = ZipArchive::new(Cursor::new(&base_bytes)).unwrap();
        let mut dst = ZipWriter::new(&mut xlsm_buf);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for i in 0..src.len() {
            let mut f = src.by_index(i).unwrap();
            let name = f.name().to_string();
            let mut content = Vec::new();
            f.read_to_end(&mut content).unwrap();
            if name == "[Content_Types].xml" {
                let s = String::from_utf8(content)
                    .unwrap()
                    .replace(
                        "spreadsheetml.sheet.main+xml",
                        "ms-excel.sheet.macroEnabled.main+xml",
                    )
                    .replace(
                        "</Types>",
                        "<Default Extension=\"bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>",
                    );
                dst.start_file(&name, opts).unwrap();
                dst.write_all(s.as_bytes()).unwrap();
            } else if name == "xl/_rels/workbook.xml.rels" {
                let s = String::from_utf8(content).unwrap().replace(
                    "</Relationships>",
                    "<Relationship Id=\"rId99\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>",
                );
                dst.start_file(&name, opts).unwrap();
                dst.write_all(s.as_bytes()).unwrap();
            } else {
                dst.start_file(&name, opts).unwrap();
                dst.write_all(&content).unwrap();
            }
        }
        dst.start_file("xl/vbaProject.bin", opts).unwrap();
        dst.write_all(b"SYNTHETIC_VBA_BIN").unwrap();
        dst.finish().unwrap();
    }

    let loaded_xlsm = read_xlsx_bytes(xlsm_buf.get_ref()).unwrap();
    let out_xltx = temp_file("stripped.xltx");
    let _ = std::fs::remove_file(&out_xltx);
    write_xlsx_path_with_password(&loaded_xlsm, &out_xltx, None).unwrap();

    let out_bytes = std::fs::read(&out_xltx).unwrap();
    let mut out_zip = ZipArchive::new(Cursor::new(&out_bytes)).unwrap();
    assert!(
        out_zip.by_name("xl/vbaProject.bin").is_err(),
        "macro-free .xltx must not contain xl/vbaProject.bin"
    );
    let mut ct_xml = String::new();
    out_zip
        .by_name("[Content_Types].xml")
        .unwrap()
        .read_to_string(&mut ct_xml)
        .unwrap();
    assert!(ct_xml.contains("spreadsheetml.template.main+xml"));
    assert!(!ct_xml.contains("vbaProject"));

    let mut rels_xml = String::new();
    out_zip
        .by_name("xl/_rels/workbook.xml.rels")
        .unwrap()
        .read_to_string(&mut rels_xml)
        .unwrap();
    assert!(!rels_xml.contains("vbaProject"));

    let _ = std::fs::remove_file(&out_xltx);
}
