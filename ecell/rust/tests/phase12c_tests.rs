use std::collections::HashMap;
use std::io::{Cursor, Read};

use hms_excel_core::commands::{
    AddDrawingCommand, ApplyCustomViewCommand, CommandHistory, DeleteCustomViewCommand,
    SaveCustomViewCommand, ShiftColsRightCommand, ShiftRowsBelowCommand,
};
use hms_excel_core::grid::{
    rect_to_anchor, AnchorPlacement, DrawingKind, DrawingObject, PageOrientation, Workbook,
    DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT,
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

fn minimal_1x1_png() -> Vec<u8> {
    vec![
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ]
}

#[test]
fn test_split_panes_ooxml_twips_roundtrip() {
    let mut wb = Workbook::new();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(0, Some(80.0))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(1, Some(90.0))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_height(0, Some(24.0))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_height(1, Some(30.0))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_split_panes(2, 3)
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_split_active_pane(Some("bottomRight".to_string()));

    let bytes = write_xlsx_bytes(&wb).expect("write split xlsx");
    let sheet_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml.contains("<pane "),
        "expected <pane> element: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("xSplit=\""),
        "expected xSplit attr: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("ySplit=\""),
        "expected ySplit attr: {sheet_xml}"
    );
    assert!(
        sheet_xml.contains("activePane=\"bottomRight\""),
        "expected activePane: {sheet_xml}"
    );
    assert!(
        !sheet_xml.contains("state=\"frozen\""),
        "split panes must not emit state=frozen: {sheet_xml}"
    );

    let reloaded = read_xlsx_bytes(&bytes).expect("read split xlsx");
    let ws = reloaded.sheet("Sheet1").unwrap();
    assert_eq!(ws.freeze_panes(), (0, 0));
    let (sr, sc) = ws.split_panes();
    assert!(
        sr >= 1 && sc >= 1,
        "expected split panes restored, got ({sr}, {sc})"
    );
    assert_eq!(ws.split_active_pane(), Some("bottomRight"));

    let mut wb_frz = Workbook::new();
    wb_frz
        .sheet_mut("Sheet1")
        .unwrap()
        .set_split_panes(2, 2)
        .unwrap();
    wb_frz
        .sheet_mut("Sheet1")
        .unwrap()
        .set_freeze_panes(2, 1)
        .unwrap();
    assert_eq!(wb_frz.sheet("Sheet1").unwrap().split_panes(), (0, 0));
    let frz_bytes = write_xlsx_bytes(&wb_frz).expect("write freeze xlsx");
    let frz_xml = read_zip_entry(&frz_bytes, "xl/worksheets/sheet1.xml");
    assert!(
        frz_xml.contains("state=\"frozen\""),
        "freeze expected: {frz_xml}"
    );
}

#[test]
fn test_rtl_sheet_view_roundtrip() {
    let mut wb = Workbook::new();
    wb.add_sheet_direct("Arabic").unwrap();
    assert!(!wb.sheet("Sheet1").unwrap().right_to_left());
    wb.sheet_mut("Arabic").unwrap().set_right_to_left(true);

    let bytes = write_xlsx_bytes(&wb).expect("write rtl xlsx");
    let sheet2_xml = read_zip_entry(&bytes, "xl/worksheets/sheet2.xml");
    assert!(
        sheet2_xml.contains("rightToLeft=\"1\""),
        "expected rightToLeft=\"1\" in sheet2.xml: {sheet2_xml}"
    );
    let sheet1_xml = read_zip_entry(&bytes, "xl/worksheets/sheet1.xml");
    assert!(!sheet1_xml.contains("rightToLeft=\"1\""));

    let reloaded = read_xlsx_bytes(&bytes).expect("reload rtl xlsx");
    assert!(!reloaded.sheet("Sheet1").unwrap().right_to_left());
    assert!(reloaded.sheet("Arabic").unwrap().right_to_left());
}

#[test]
fn test_custom_views_save_apply_delete_undo_and_ooxml() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    wb.add_sheet_direct("Report").unwrap();
    wb.sheet_mut("Report")
        .unwrap()
        .set_row_hidden(2, true)
        .unwrap();
    wb.sheet_mut("Report").unwrap().set_right_to_left(true);
    let mut ps = wb.sheet("Report").unwrap().page_setup().clone();
    ps.orientation = PageOrientation::Landscape;
    ps.margins.left = 1.25;
    wb.sheet_mut("Report").unwrap().set_page_setup(ps).unwrap();

    let mut ui_meta = HashMap::new();
    ui_meta.insert(
        "Report".to_string(),
        (125u16, Some((4u32, 1u16)), Some((4u32, 1u16))),
    );

    let spec = wb
        .capture_custom_view("ExecView", "Report", true, true, &ui_meta)
        .expect("capture custom view");
    hist.execute(Box::new(SaveCustomViewCommand::new(spec)), &mut wb)
        .expect("save custom view");
    assert_eq!(wb.custom_views().len(), 1);
    assert_eq!(wb.custom_views()[0].name, "ExecView");

    let bytes = write_xlsx_bytes(&wb).expect("write custom view xlsx");
    let wb_xml = read_zip_entry(&bytes, "xl/workbook.xml");
    let sh2_xml = read_zip_entry(&bytes, "xl/worksheets/sheet2.xml");
    assert!(
        wb_xml.contains("<customWorkbookViews>"),
        "missing <customWorkbookViews>"
    );
    assert!(wb_xml.contains("ExecView"));
    assert!(
        sh2_xml.contains("<customSheetViews>"),
        "missing <customSheetViews>"
    );

    let mut reloaded = read_xlsx_bytes(&bytes).expect("reload custom view xlsx");
    assert_eq!(reloaded.custom_views().len(), 1);
    assert_eq!(reloaded.custom_views()[0].name, "ExecView");
    let rsv = reloaded.custom_views()[0].sheet_view_ci("Report").unwrap();
    assert_eq!(rsv.scale, 125);
    assert_eq!(rsv.top_left_cell, Some((4, 1)));

    reloaded
        .sheet_mut("Report")
        .unwrap()
        .set_row_hidden(2, false)
        .unwrap();
    reloaded
        .sheet_mut("Report")
        .unwrap()
        .set_right_to_left(false);
    let mut ps2 = reloaded.sheet("Report").unwrap().page_setup().clone();
    ps2.orientation = PageOrientation::Portrait;
    ps2.margins.left = 0.5;
    reloaded
        .sheet_mut("Report")
        .unwrap()
        .set_page_setup(ps2)
        .unwrap();

    let mut hist2 = CommandHistory::new();
    hist2
        .execute(
            Box::new(ApplyCustomViewCommand::new("ExecView")),
            &mut reloaded,
        )
        .expect("apply custom view");
    assert!(reloaded.sheet("Report").unwrap().is_row_hidden(2).unwrap());
    assert_eq!(
        reloaded.sheet("Report").unwrap().page_setup().orientation,
        PageOrientation::Landscape
    );
    assert!((reloaded.sheet("Report").unwrap().page_setup().margins.left - 1.25).abs() < 1e-6);

    hist2.undo(&mut reloaded).expect("undo apply custom view");
    assert!(!reloaded.sheet("Report").unwrap().is_row_hidden(2).unwrap());
    assert_eq!(
        reloaded.sheet("Report").unwrap().page_setup().orientation,
        PageOrientation::Portrait
    );

    hist2
        .execute(
            Box::new(DeleteCustomViewCommand::new("ExecView")),
            &mut reloaded,
        )
        .expect("delete custom view");
    assert!(reloaded.custom_views().is_empty());
    hist2.undo(&mut reloaded).expect("undo delete custom view");
    assert_eq!(reloaded.custom_views().len(), 1);
}

#[test]
fn test_camera_picture_ooxml_shift_axis_and_rename_sheet() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let anchor = rect_to_anchor(
        wb.sheet("Sheet1").unwrap(),
        180.0,
        20.0,
        200.0,
        100.0,
        AnchorPlacement::MoveAndSize,
        DEFAULT_COL_WIDTH,
        DEFAULT_ROW_HEIGHT,
    );
    let obj = DrawingObject {
        source: None,
        id: 1,
        name: "Picture 1".to_string(),
        anchor,
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: true,
        kind: DrawingKind::CameraPicture {
            media_id: 0,
            description: "Live View".to_string(),
            formula: "Sheet1!$B$2:$D$5".to_string(),
        },
    };
    hist.execute(
        Box::new(AddDrawingCommand::with_media(
            "Sheet1",
            obj,
            minimal_1x1_png(),
            Some("image/png".to_string()),
            Some("png".to_string()),
        )),
        &mut wb,
    )
    .expect("add camera picture");

    let bytes = write_xlsx_bytes(&wb).expect("write camera xlsx");
    let drw_xml = read_zip_entry(&bytes, "xl/drawings/drawing1.xml");
    assert!(
        drw_xml.contains("a14:cameraTool"),
        "expected a14:cameraTool: {drw_xml}"
    );
    assert!(
        drw_xml.contains("cellRange=\"Sheet1!$B$2:$D$5\""),
        "expected cellRange attr: {drw_xml}"
    );

    let mut reloaded = read_xlsx_bytes(&bytes).expect("reload camera xlsx");
    let drws = reloaded.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drws.len(), 1);
    match &drws[0].kind {
        DrawingKind::CameraPicture { formula, .. } => {
            assert_eq!(formula, "Sheet1!$B$2:$D$5");
        }
        other => panic!("expected CameraPicture, got {other:?}"),
    }

    let mut hist2 = CommandHistory::new();
    hist2
        .execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 0, 2)),
            &mut reloaded,
        )
        .expect("insert rows");
    hist2
        .execute(
            Box::new(ShiftColsRightCommand::new("Sheet1", 0, 1)),
            &mut reloaded,
        )
        .expect("insert cols");
    match &reloaded.sheet("Sheet1").unwrap().drawings()[0].kind {
        DrawingKind::CameraPicture { formula, .. } => {
            assert_eq!(formula, "Sheet1!$C$4:$E$7");
        }
        other => panic!("expected shifted CameraPicture, got {other:?}"),
    }

    reloaded
        .rename_sheet_direct("Sheet1", "Sales 2026")
        .expect("rename sheet");
    match &reloaded.sheet("Sales 2026").unwrap().drawings()[0].kind {
        DrawingKind::CameraPicture { formula, .. } => {
            assert_eq!(formula, "'Sales 2026'!$C$4:$E$7");
        }
        other => panic!("expected renamed CameraPicture, got {other:?}"),
    }
}

#[test]
fn test_phase12c_delete_sheet_cleans_and_undoes_custom_views_and_ignores_outside_fallback() {
    use hms_excel_core::commands::{CommandHistory, SheetMutCommand};
    use hms_excel_core::grid::{CustomSheetViewSpec, CustomWorkbookViewSpec};
    use std::collections::BTreeMap;

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Extra").expect("add extra");
    let mut cv_sheets = BTreeMap::new();
    cv_sheets.insert("Sheet1".to_string(), CustomSheetViewSpec::default());
    cv_sheets.insert("Extra".to_string(), CustomSheetViewSpec::default());
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(SaveCustomViewCommand::new(CustomWorkbookViewSpec {
            name: "ViewTwo".to_string(),
            guid: "{11111111-2222-3333-4444-555555555555}".to_string(),
            active_sheet: "Extra".to_string(),
            sheets: cv_sheets,
            ..CustomWorkbookViewSpec::default()
        })),
        &mut wb,
    )
    .expect("save custom view");
    hist.execute(Box::new(SheetMutCommand::delete("Extra")), &mut wb)
        .expect("delete extra");
    let cv_after = wb.custom_view("ViewTwo").unwrap();
    assert!(!cv_after.sheets.contains_key("Extra"));
    assert_eq!(cv_after.active_sheet, "Sheet1");

    hist.undo(&mut wb).expect("undo delete");
    let cv_restored = wb.custom_view("ViewTwo").unwrap();
    assert!(cv_restored.sheets.contains_key("Extra"));
    assert_eq!(cv_restored.active_sheet, "Extra");

    // Verify outside-anchor <mc:Fallback><xdr:twoCellAnchor> in drawing XML is skipped
    let mut wb_drw = Workbook::new();
    let mut hist_d = CommandHistory::new();
    let p_anchor = rect_to_anchor(
        wb_drw.sheet("Sheet1").unwrap(),
        10.0,
        10.0,
        80.0,
        30.0,
        AnchorPlacement::MoveAndSize,
        DEFAULT_COL_WIDTH,
        DEFAULT_ROW_HEIGHT,
    );
    let p_obj = DrawingObject {
        source: None,
        id: 1,
        name: "Primary".to_string(),
        anchor: p_anchor,
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: true,
        kind: DrawingKind::CameraPicture {
            media_id: 0,
            description: "Primary".to_string(),
            formula: "Sheet1!$A$1:$B$2".to_string(),
        },
    };
    hist_d
        .execute(
            Box::new(AddDrawingCommand::with_media(
                "Sheet1",
                p_obj,
                minimal_1x1_png(),
                Some("image/png".to_string()),
                Some("png".to_string()),
            )),
            &mut wb_drw,
        )
        .expect("add primary");
    let orig_bytes = write_xlsx_bytes(&wb_drw).expect("write xlsx");
    let orig_drw = read_zip_entry(&orig_bytes, "xl/drawings/drawing1.xml");
    let injected = orig_drw.replace(
        "</xdr:wsDr>",
        "<mc:Fallback><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"99\" name=\"FallbackGhost\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Fallback></xdr:wsDr>",
    );
    let mut out_buf = Cursor::new(Vec::new());
    {
        let mut src_zip = ZipArchive::new(Cursor::new(&orig_bytes)).expect("open src zip");
        let mut dst_zip = zip::ZipWriter::new(&mut out_buf);
        for i in 0..src_zip.len() {
            let mut f = src_zip.by_index(i).expect("zip item");
            let name = f.name().to_string();
            let opts = zip::write::SimpleFileOptions::default();
            dst_zip.start_file(&name, opts).expect("start file");
            let mut data = Vec::new();
            std::io::Read::read_to_end(&mut f, &mut data).expect("read item");
            if name == "xl/drawings/drawing1.xml" {
                std::io::Write::write_all(&mut dst_zip, injected.as_bytes())
                    .expect("write injected");
            } else {
                std::io::Write::write_all(&mut dst_zip, &data).expect("write copy");
            }
        }
        dst_zip.finish().expect("finish zip");
    }
    let reloaded = read_xlsx_bytes(out_buf.get_ref()).expect("reload xlsx");
    let drws = reloaded.sheet("Sheet1").unwrap().drawings();
    assert_eq!(
        drws.len(),
        1,
        "FallbackGhost anchor must be ignored: {drws:?}"
    );
    assert_eq!(drws[0].name, "Primary");
}
