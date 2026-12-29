//! Objects keep what their file says about them, and columns follow the digits of the Normal font.

use std::io::{Cursor, Read, Write};

use hms_excel_core::commands::{AddDrawingCommand, CommandHistory, UpdateDrawingCommand};
use hms_excel_core::grid::{
    AnchorKind, DrawingKind, DrawingObject, DrawingUpdate, ShapePreset, ShapeStyle, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

const PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
    0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63, 0xF8, 0xCF, 0xC0, 0x00,
    0x00, 0x03, 0x01, 0x01, 0x00, 0x18, 0xDD, 0x8D, 0xB0, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E,
    0x44, 0xAE, 0x42, 0x60, 0x82,
];

const GROUP: &str = r#"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="7" name="Group 7"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></xdr:grpSpPr><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="8" name="In 8"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="50"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="12700"><a:prstDash val="lgDashDot"/><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:sp></xdr:grpSp>"#;

fn rewrite(bytes: &[u8], change: impl Fn(&str, String) -> String) -> Vec<u8> {
    let mut old = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut new = ZipWriter::new(Cursor::new(Vec::new()));
    for i in 0..old.len() {
        let mut part = old.by_index(i).unwrap();
        let name = part.name().to_string();
        let mut data = Vec::new();
        part.read_to_end(&mut data).unwrap();
        if let Ok(text) = String::from_utf8(data.clone()) {
            data = change(&name, text).into_bytes();
        }
        new.start_file(&name, SimpleFileOptions::default()).unwrap();
        new.write_all(&data).unwrap();
    }
    new.finish().unwrap().into_inner()
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut out = String::new();
    ZipArchive::new(Cursor::new(bytes))
        .unwrap()
        .by_name(name)
        .unwrap()
        .read_to_string(&mut out)
        .unwrap();
    out
}

fn picture() -> DrawingObject {
    DrawingObject {
        source: None,
        id: 0,
        name: "Photo".to_string(),
        anchor: AnchorKind::Absolute {
            x_emu: 0,
            y_emu: 0,
            width_emu: 952_500,
            height_emu: 952_500,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: String::new(),
        },
    }
}

/// A file with a cropped, shadowed picture and a group beside it.
fn file() -> Vec<u8> {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::default();
    let add = AddDrawingCommand::with_media(
        "Sheet1",
        picture(),
        PNG.to_vec(),
        None,
        Some("png".to_string()),
    );
    history.execute(Box::new(add), &mut wb).unwrap();
    rewrite(&write_xlsx_bytes(&wb).unwrap(), |name, text| {
        if name != "xl/drawings/drawing1.xml" {
            return text;
        }
        let text = text.replacen(
            "<a:stretch>",
            r#"<a:srcRect l="10000" b="20000"/><a:stretch>"#,
            1,
        );
        let end = text.find("</xdr:spPr>").unwrap();
        let text = format!(
            r#"{}<a:effectLst><a:softEdge rad="63500"/></a:effectLst>{}"#,
            &text[..end],
            &text[end..]
        );
        let end = text.find("</xdr:wsDr>").unwrap();
        format!(
            r#"{}<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="952500" cy="952500"/>{GROUP}<xdr:clientData fPrintsWithSheet="0"/></xdr:absoluteAnchor>{}"#,
            &text[..end],
            &text[end..]
        )
    })
}

#[test]
fn groups_crops_and_effects_survive_saving() {
    let wb = read_xlsx_bytes(&file()).unwrap();
    let drawings = wb.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drawings.len(), 2);
    assert!(drawings.iter().all(|d| d.source.is_some()));

    let xml = part(&write_xlsx_bytes(&wb).unwrap(), "xl/drawings/drawing1.xml");
    for kept in [
        r#"<a:srcRect l="10000" b="20000"/>"#,
        r#"<a:softEdge rad="63500"/>"#,
        "<xdr:grpSp>",
        r#"<a:prstDash val="lgDashDot"/>"#,
        r#"<a:tailEnd type="triangle"/>"#,
        r#"fPrintsWithSheet="0""#,
    ] {
        assert!(xml.contains(kept), "{kept} is missing in {xml}");
    }
}

#[test]
fn a_changed_look_keeps_the_rest_and_can_be_undone() {
    let mut wb = read_xlsx_bytes(&file()).unwrap();
    let mut history = CommandHistory::default();
    let picture = wb.sheet("Sheet1").unwrap().drawings()[0].clone();
    let before = picture.source.clone().unwrap();
    let update = DrawingUpdate {
        source_xml: Some(before.xml.replace(r#"rad="63500""#, r#"rad="12700""#)),
        ..Default::default()
    };
    let command = UpdateDrawingCommand::patch("Sheet1", picture.id, update);
    history.execute(Box::new(command), &mut wb).unwrap();
    let xml = part(&write_xlsx_bytes(&wb).unwrap(), "xl/drawings/drawing1.xml");
    assert!(xml.contains(r#"<a:softEdge rad="12700"/>"#));
    assert!(xml.contains(r#"<a:srcRect l="10000" b="20000"/>"#));
    history.undo(&mut wb).unwrap();
    let now = &wb.sheet("Sheet1").unwrap().drawings()[0];
    assert_eq!(now.source.as_ref().unwrap().xml, before.xml);
}

#[test]
fn a_new_shape_may_be_given_effects() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::default();
    let mut shape = picture();
    shape.kind = DrawingKind::Shape {
        preset: ShapePreset::Rect,
        text: "A".to_string(),
        style: ShapeStyle::default(),
    };
    let add = AddDrawingCommand::new("Sheet1", shape);
    history.execute(Box::new(add), &mut wb).unwrap();
    let id = wb.sheet("Sheet1").unwrap().drawings()[0].id;
    let xml = r#"<xdr:sp xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></a:xfrm><a:prstGeom prst="cloud"><a:avLst/></a:prstGeom><a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst></xdr:spPr></xdr:sp>"#;
    let update = DrawingUpdate {
        source_xml: Some(xml.to_string()),
        ..Default::default()
    };
    let command = UpdateDrawingCommand::patch("Sheet1", id, update);
    history.execute(Box::new(command), &mut wb).unwrap();
    let saved = write_xlsx_bytes(&wb).unwrap();
    let text = part(&saved, "xl/drawings/drawing1.xml");
    assert!(text.contains(r#"prst="cloud""#) && text.contains("<a:glow rad=\"63500\">"));
    let again = read_xlsx_bytes(&saved).unwrap();
    assert!(again.sheet("Sheet1").unwrap().drawings()[0]
        .source
        .is_some());
}

#[test]
fn columns_are_counted_in_digits_of_the_normal_font() {
    let mut wb = Workbook::new();
    wb.sheet_mut("Sheet1").unwrap().set_col_width(1, 85.0).unwrap();
    let plain = write_xlsx_bytes(&wb).unwrap();
    // Dotum 11 has digits of 9 pixels: ten of them and 7 pixels of padding.
    let korean = rewrite(&plain, |name, text| match name {
        "xl/styles.xml" => text.replace("\"Calibri\"", "\"돋움\""),
        "xl/worksheets/sheet1.xml" => {
            let at = text.find("<cols>").unwrap();
            let end = text.find("</cols>").unwrap();
            format!(
                r#"{}<cols><col min="2" max="2" width="10.7109375" customWidth="1"/>{}"#,
                &text[..at],
                &text[end..]
            )
        }
        _ => text,
    });
    let wb = read_xlsx_bytes(&korean).unwrap();
    let ws = wb.sheet("Sheet1").unwrap();
    assert_eq!(ws.digit_px(), 9.0);
    assert_eq!(ws.col_width(1), 96.0);
    let again = read_xlsx_bytes(&write_xlsx_bytes(&wb).unwrap()).unwrap();
    assert_eq!(again.sheet("Sheet1").unwrap().col_width(1), 96.0);
}
