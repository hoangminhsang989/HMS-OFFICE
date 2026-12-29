use std::io::{Cursor, Read, Write};

use hms_excel_core::commands::{
    AddDrawingCommand, CommandHistory, CreateTableCommand, DeleteCommentCommand,
    DeleteDrawingCommand, ReorderDrawingCommand, ResizeAxisCommand, SetCommentCommand,
    SheetMutCommand, UpdateDrawingCommand,
};
use hms_excel_core::grid::{
    px_to_anchor_point, resolve_drawing_rect, AnchorKind, AnchorPlacement, AnchorPoint,
    CellComment, CellCoord, CellHyperlink, DrawingKind, DrawingObject, DrawingReorderOp,
    DrawingUpdate, HorizontalAlign, ShapePreset, ShapeStyle, ShapeTextAnchor, Workbook,
    DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT, EMU_PER_PX,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use hms_excel_core::{MAX_COLS, MAX_ROWS};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn sample_png_bytes() -> Vec<u8> {
    // Minimal valid 1x1 PNG header + chunks
    vec![
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90,
        0x77, 0x53, 0xDE, 0x00, 0x00, 0x00, 0x0C, 0x49, 0x44, 0x41, 0x54, 0x08, 0xD7, 0x63, 0xF8,
        0xCF, 0xC0, 0x00, 0x00, 0x03, 0x01, 0x01, 0x00, 0x18, 0xDD, 0x8D, 0xB0, 0x00, 0x00, 0x00,
        0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ]
}

fn sample_jpeg_bytes() -> Vec<u8> {
    vec![
        0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, b'J', b'F', b'I', b'F', 0x00, 0x01, 0xFF, 0xD9,
    ]
}

fn read_zip_entry(bytes: &[u8], name: &str) -> Vec<u8> {
    let mut ar = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut f = ar.by_name(name).unwrap();
    let mut out = Vec::new();
    f.read_to_end(&mut out).unwrap();
    out
}

fn zip_entry_names(bytes: &[u8]) -> Vec<String> {
    let ar = ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..ar.len())
        .map(|i| ar.name_for_index(i).unwrap().to_string())
        .collect()
}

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
fn test_anchor_placement_typelib_and_geometry_sparse_and_hidden() {
    assert_eq!(AnchorPlacement::MoveAndSize.to_typelib_i32(), 1);
    assert_eq!(AnchorPlacement::Move.to_typelib_i32(), 2);
    assert_eq!(AnchorPlacement::FreeFloating.to_typelib_i32(), 3);
    assert_eq!(
        AnchorPlacement::from_typelib_i32(2),
        Some(AnchorPlacement::Move)
    );
    assert_eq!(
        AnchorPlacement::parse_str("xlFreeFloating"),
        Some(AnchorPlacement::FreeFloating)
    );

    let mut wb = Workbook::new();
    let ws = wb.sheet_mut("Sheet1").unwrap();

    // TwoCell from B2 (+10px, +5px) to D5 (+20px, +10px)
    let two_cell = DrawingObject {
        source: None,
        id: 1,
        name: "Shape1".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: (10.0 * EMU_PER_PX) as i64,
                row: 1,
                row_off_emu: (5.0 * EMU_PER_PX) as i64,
            },
            to: AnchorPoint {
                col: 3,
                col_off_emu: (20.0 * EMU_PER_PX) as i64,
                row: 4,
                row_off_emu: (10.0 * EMU_PER_PX) as i64,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: String::new(),
            style: ShapeStyle::default(),
        },
    };
    let one_cell = DrawingObject {
        source: None,
        id: 2,
        name: "OneCellBox".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: 0,
                row: 2,
                row_off_emu: 0,
            },
            width_emu: (100.0 * EMU_PER_PX) as i64,
            height_emu: (50.0 * EMU_PER_PX) as i64,
        },
        z_order: 1,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::TextBox,
            text: "Sticky".to_string(),
            style: ShapeStyle::default(),
        },
    };
    let abs_obj = DrawingObject {
        source: None,
        id: 3,
        name: "AbsObj".to_string(),
        anchor: AnchorKind::Absolute {
            x_emu: (150.0 * EMU_PER_PX) as i64,
            y_emu: (70.0 * EMU_PER_PX) as i64,
            width_emu: (80.0 * EMU_PER_PX) as i64,
            height_emu: (40.0 * EMU_PER_PX) as i64,
        },
        z_order: 2,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Ellipse,
            text: String::new(),
            style: ShapeStyle::default(),
        },
    };

    let r1 = resolve_drawing_rect(ws, &two_cell, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert!((r1.0 - 74.0).abs() < 1e-6); // 64 + 10
    assert!((r1.1 - 25.0).abs() < 1e-6); // 20 + 5
    assert!((r1.2 - 138.0).abs() < 1e-6); // (3*64+20) - 74 = 212 - 74 = 138
    assert!((r1.3 - 65.0).abs() < 1e-6); // (4*20+10) - 25 = 90 - 25 = 65

    // Sparse resize col 0 -> 100px, col 2 -> 120px, hide row 3
    ws.set_col_width(0, Some(100.0)).unwrap();
    ws.set_col_width(2, Some(120.0)).unwrap();
    ws.set_row_hidden(3, true).unwrap();

    let r1_after = resolve_drawing_rect(ws, &two_cell, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert!((r1_after.0 - 110.0).abs() < 1e-6); // 100 + 10
    assert!((r1_after.2 - 194.0).abs() < 1e-6); // (100 + 64 + 120 + 20) - 110 = 194
    assert!((r1_after.3 - 45.0).abs() < 1e-6); // row 3 hidden => 65 - 20 = 45

    // OneCell moves with col 0 (100px) and keeps fixed 100x50 size even though col 2 is 120px & row 3 hidden
    let r2_after = resolve_drawing_rect(ws, &one_cell, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert!((r2_after.0 - 100.0).abs() < 1e-6);
    assert!((r2_after.1 - 40.0).abs() < 1e-6);
    assert!((r2_after.2 - 100.0).abs() < 1e-6);
    assert!((r2_after.3 - 50.0).abs() < 1e-6);

    // Absolute ignores col/row sizing and hiding completely
    let r3_after = resolve_drawing_rect(ws, &abs_obj, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert!((r3_after.0 - 150.0).abs() < 1e-6);
    assert!((r3_after.1 - 70.0).abs() < 1e-6);
    assert!((r3_after.2 - 80.0).abs() < 1e-6);
    assert!((r3_after.3 - 40.0).abs() < 1e-6);

    // Hide column 1 completely and anchor solely inside col 1 -> width collapses to 0
    ws.set_col_hidden(1, true).unwrap();
    let inside_col1 = DrawingObject {
        source: None,
        id: 4,
        name: "InsideHidden".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: 95250,
                row: 0,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 1,
                col_off_emu: 381000,
                row: 1,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 3,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: String::new(),
            style: ShapeStyle::default(),
        },
    };
    let r4 = resolve_drawing_rect(ws, &inside_col1, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert_eq!(r4.2, 0.0);

    // Out-of-bounds anchor guard: never panics
    let oob = DrawingObject {
        source: None,
        id: 5,
        name: "OOB".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: MAX_COLS + 50,
                col_off_emu: 0,
                row: MAX_ROWS + 50,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: MAX_COLS + 60,
                col_off_emu: 95250,
                row: MAX_ROWS + 60,
                row_off_emu: 95250,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 4,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: String::new(),
            style: ShapeStyle::default(),
        },
    };
    let roob = resolve_drawing_rect(ws, &oob, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert!(roob.0.is_finite() && roob.1.is_finite() && roob.2 >= 0.0 && roob.3 >= 0.0);
}

#[test]
fn test_drawing_commands_z_order_media_dedup_and_undo_redo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Media deduplication
    let png = sample_png_bytes();
    let m1 = wb.intern_media(png.clone(), None, None).unwrap();
    let m2 = wb.intern_media(png.clone(), None, None).unwrap();
    let m3 = wb.intern_media(sample_jpeg_bytes(), None, None).unwrap();
    assert_eq!(m1, m2);
    assert_ne!(m1, m3);
    assert_eq!(wb.media_assets().len(), 2);

    let shape1 = DrawingObject {
        source: None,
        id: 0,
        name: "Rect1".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint {
                col: 0,
                col_off_emu: 0,
                row: 0,
                row_off_emu: 0,
            },
            width_emu: 952_500,
            height_emu: 476_250,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::RoundRect,
            text: "First".to_string(),
            style: ShapeStyle::default(),
        },
    };
    let pic2 = DrawingObject {
        source: None,
        id: 0,
        name: "Logo".to_string(),
        anchor: AnchorKind::Absolute {
            x_emu: 190_500,
            y_emu: 190_500,
            width_emu: 457_200,
            height_emu: 457_200,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: m1,
            description: "Brand".to_string(),
        },
    };
    let shape3 = DrawingObject {
        source: None,
        id: 0,
        name: "Callout".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint::default(),
            to: AnchorPoint {
                col: 2,
                col_off_emu: 0,
                row: 2,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::CalloutRect,
            text: "Hi".to_string(),
            style: ShapeStyle::default(),
        },
    };

    let mut c1 = AddDrawingCommand::new("Sheet1", shape1);
    history.execute(Box::new(c1.clone()), &mut wb).unwrap();
    let mut c2 = AddDrawingCommand::new("Sheet1", pic2);
    history.execute(Box::new(c2.clone()), &mut wb).unwrap();
    let mut c3 = AddDrawingCommand::new("Sheet1", shape3);
    history.execute(Box::new(c3.clone()), &mut wb).unwrap();

    let ids: Vec<u32> = wb
        .sheet("Sheet1")
        .unwrap()
        .drawings()
        .iter()
        .map(|d| d.id)
        .collect();
    assert_eq!(ids.len(), 3);
    let (id1, id2, id3) = (ids[0], ids[1], ids[2]);

    // Reorder: bring id1 to front -> [id2, id3, id1]
    history
        .execute(
            Box::new(ReorderDrawingCommand::new(
                "Sheet1",
                id1,
                DrawingReorderOp::BringToFront,
            )),
            &mut wb,
        )
        .unwrap();
    let order1: Vec<(u32, u32)> = wb
        .sheet("Sheet1")
        .unwrap()
        .drawings()
        .iter()
        .map(|d| (d.id, d.z_order))
        .collect();
    assert_eq!(order1, vec![(id2, 0), (id3, 1), (id1, 2)]);

    // Send backward id1 -> [id2, id1, id3]
    history
        .execute(
            Box::new(ReorderDrawingCommand::new(
                "Sheet1",
                id1,
                DrawingReorderOp::SendBackward,
            )),
            &mut wb,
        )
        .unwrap();
    let order2: Vec<u32> = wb
        .sheet("Sheet1")
        .unwrap()
        .drawings()
        .iter()
        .map(|d| d.id)
        .collect();
    assert_eq!(order2, vec![id2, id1, id3]);

    // Update drawing text/rotation/style + Undo/Redo
    let upd = DrawingUpdate {
        rotation_deg: Some(30.0),
        text: Some("Updated".to_string()),
        fill_rgb: Some(Some(0x112233)),
        ..Default::default()
    };
    history
        .execute(
            Box::new(UpdateDrawingCommand::patch("Sheet1", id1, upd)),
            &mut wb,
        )
        .unwrap();
    let d1_upd = wb.sheet("Sheet1").unwrap().drawing_by_id(id1).unwrap();
    assert_eq!(d1_upd.rotation_deg, 30.0);
    if let DrawingKind::Shape { text, style, .. } = &d1_upd.kind {
        assert_eq!(text, "Updated");
        assert_eq!(style.fill_rgb, Some(0x112233));
    } else {
        panic!("expected shape");
    }

    assert!(history.undo(&mut wb).unwrap());
    let d1_prev = wb.sheet("Sheet1").unwrap().drawing_by_id(id1).unwrap();
    assert_eq!(d1_prev.rotation_deg, 0.0);
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .drawing_by_id(id1)
            .unwrap()
            .rotation_deg,
        30.0
    );

    // Delete id2 + Undo/Redo
    history
        .execute(Box::new(DeleteDrawingCommand::new("Sheet1", id2)), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().drawings().len(), 2);
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().drawings().len(), 3);
    let _ = (&mut c1, &mut c2, &mut c3);
}

#[test]
fn test_comment_commands_undo_redo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let coord = CellCoord::new(1, 2).unwrap();

    history
        .execute(
            Box::new(SetCommentCommand::new(
                "Sheet1",
                coord,
                CellComment {
                    text: "Initial note".to_string(),
                    author: Some("Idris".to_string()),
                },
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_comment(coord).unwrap().text,
        "Initial note"
    );

    history
        .execute(
            Box::new(SetCommentCommand::new(
                "Sheet1",
                coord,
                CellComment {
                    text: "Edited note".to_string(),
                    author: Some("Idris".to_string()),
                },
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_comment(coord).unwrap().text,
        "Edited note"
    );

    history
        .execute(
            Box::new(DeleteCommentCommand::new("Sheet1", coord)),
            &mut wb,
        )
        .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().get_comment(coord).is_none());

    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_comment(coord).unwrap().text,
        "Edited note"
    );
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_comment(coord).unwrap().text,
        "Initial note"
    );
    assert!(history.undo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().get_comment(coord).is_none());

    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_comment(coord).unwrap().text,
        "Initial note"
    );
}

#[test]
fn test_drawing_and_media_ooxml_roundtrip_and_deletion_cleanup() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    let png = sample_png_bytes();
    let jpg = sample_jpeg_bytes();

    // Shape with TwoCell anchor, fill+alpha, stroke, font styling, rotation
    let shape = DrawingObject {
        source: None,
        id: 0,
        name: "HeroShape".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: 95_250,
                row: 1,
                row_off_emu: 47_625,
            },
            to: AnchorPoint {
                col: 4,
                col_off_emu: 190_500,
                row: 5,
                row_off_emu: 95_250,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 0,
        rotation_deg: 22.5,
        hidden: false,
        locked: true,
        kind: DrawingKind::Shape {
            preset: ShapePreset::RoundRect,
            text: "Line1\nLine2".to_string(),
            style: ShapeStyle {
                fill_rgb: Some(0x336699),
                fill_alpha: 0.75,
                stroke_rgb: Some(0xFF8800),
                stroke_width_pt: 2.0,
                font_rgb: Some(0xFFFFFF),
                font_size_pt: 14.0,
                bold: true,
                h_align: HorizontalAlign::Center,
                v_align: ShapeTextAnchor::Center,
            },
        },
    };
    let txbox = DrawingObject {
        source: None,
        id: 0,
        name: "BoxNote".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint {
                col: 5,
                col_off_emu: 0,
                row: 1,
                row_off_emu: 0,
            },
            width_emu: 1_143_000,
            height_emu: 571_500,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: true,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::TextBox,
            text: "Hidden Note".to_string(),
            style: ShapeStyle::default(),
        },
    };

    history
        .execute(Box::new(AddDrawingCommand::new("Sheet1", shape)), &mut wb)
        .unwrap();
    history
        .execute(Box::new(AddDrawingCommand::new("Sheet1", txbox)), &mut wb)
        .unwrap();

    // Two pictures sharing identical PNG + one picture with JPEG
    let pic1 = DrawingObject {
        source: None,
        id: 0,
        name: "PicA".to_string(),
        anchor: AnchorKind::Absolute {
            x_emu: 285_750,
            y_emu: 381_000,
            width_emu: 609_600,
            height_emu: 609_600,
        },
        z_order: 0,
        rotation_deg: 10.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: "First PNG".to_string(),
        },
    };
    let pic2 = DrawingObject {
        source: None,
        id: 0,
        name: "PicB".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint {
                col: 0,
                col_off_emu: 0,
                row: 6,
                row_off_emu: 0,
            },
            width_emu: 609_600,
            height_emu: 609_600,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: "Dup PNG".to_string(),
        },
    };
    let pic3 = DrawingObject {
        source: None,
        id: 0,
        name: "PicC".to_string(),
        anchor: AnchorKind::Absolute {
            x_emu: 952_500,
            y_emu: 952_500,
            width_emu: 457_200,
            height_emu: 457_200,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: "JPEG Pic".to_string(),
        },
    };

    history
        .execute(
            Box::new(AddDrawingCommand::with_media(
                "Sheet1",
                pic1,
                png.clone(),
                None,
                None,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::with_media(
                "Sheet1",
                pic2,
                png.clone(),
                None,
                None,
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::with_media(
                "Sheet1",
                pic3,
                jpg.clone(),
                None,
                None,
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
                    text: "Cell A1 Note".to_string(),
                    author: Some("Tester".to_string()),
                },
            )),
            &mut wb,
        )
        .unwrap();

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let names = zip_entry_names(&xlsx);
    assert!(names.iter().any(|n| n == "xl/drawings/drawing1.xml"));
    assert!(names
        .iter()
        .any(|n| n == "xl/drawings/_rels/drawing1.xml.rels"));
    let media_names: Vec<&String> = names
        .iter()
        .filter(|n| n.starts_with("xl/media/"))
        .collect();
    assert_eq!(media_names.len(), 2); // deduplicated PNG + JPEG

    let ct_xml = String::from_utf8(read_zip_entry(&xlsx, "[Content_Types].xml")).unwrap();
    assert!(ct_xml.contains("application/vnd.openxmlformats-officedocument.drawing+xml"));
    assert!(ct_xml.contains("image/png"));
    assert!(ct_xml.contains("image/jpeg"));

    let sheet_xml = String::from_utf8(read_zip_entry(&xlsx, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sheet_xml.contains("<drawing r:id=\""));

    let drw_xml = String::from_utf8(read_zip_entry(&xlsx, "xl/drawings/drawing1.xml")).unwrap();
    assert!(drw_xml.contains("<xdr:twoCellAnchor"));
    assert!(drw_xml.contains("<xdr:oneCellAnchor"));
    assert!(drw_xml.contains("<xdr:absoluteAnchor"));
    assert!(drw_xml.contains("prst=\"roundRect\""));
    assert!(drw_xml.contains("txBox=\"1\""));
    assert!(drw_xml.contains("rot=\"1350000\"")); // 22.5 * 60000

    // Reload and verify parity
    let mut rt = read_xlsx_bytes(&xlsx).unwrap();
    assert_eq!(rt.media_assets().len(), 2);
    let rt_drawings = rt.sheet("Sheet1").unwrap().drawings().to_vec();
    assert_eq!(rt_drawings.len(), 5);
    assert_eq!(rt_drawings[0].name, "HeroShape");
    assert!(rt_drawings[0].locked);
    assert!((rt_drawings[0].rotation_deg - 22.5).abs() < 1e-6);
    if let DrawingKind::Shape {
        preset,
        text,
        style,
    } = &rt_drawings[0].kind
    {
        assert_eq!(*preset, ShapePreset::RoundRect);
        assert_eq!(text, "Line1\nLine2");
        assert_eq!(style.fill_rgb, Some(0x336699));
        assert!((style.fill_alpha - 0.75).abs() < 1e-4);
        assert_eq!(style.stroke_rgb, Some(0xFF8800));
        assert!((style.stroke_width_pt - 2.0).abs() < 1e-3);
        assert_eq!(style.font_rgb, Some(0xFFFFFF));
        assert!((style.font_size_pt - 14.0).abs() < 1e-3);
        assert!(style.bold);
        assert_eq!(style.h_align, HorizontalAlign::Center);
    } else {
        panic!("expected RoundRect shape");
    }

    assert!(rt_drawings[1].hidden);
    if let DrawingKind::Shape { preset, text, .. } = &rt_drawings[1].kind {
        assert_eq!(*preset, ShapePreset::TextBox);
        assert_eq!(text, "Hidden Note");
    } else {
        panic!("expected TextBox shape");
    }

    // Verify PicA and PicB share deduplicated PNG media_id
    match (
        &rt_drawings[2].kind,
        &rt_drawings[3].kind,
        &rt_drawings[4].kind,
    ) {
        (
            DrawingKind::Picture { media_id: ma, .. },
            DrawingKind::Picture { media_id: mb, .. },
            DrawingKind::Picture { media_id: mc, .. },
        ) => {
            assert_eq!(ma, mb);
            assert_ne!(ma, mc);
            assert_eq!(rt.get_media(*ma).unwrap().bytes, png);
            assert_eq!(rt.get_media(*mc).unwrap().bytes, jpg);
        }
        _ => panic!("expected pictures"),
    }
    assert_eq!(
        rt.get_cell_comment("Sheet1", 0, 0).unwrap().as_deref(),
        Some("Cell A1 Note")
    );

    // Delete ALL drawings on reloaded workbook -> verify managed drawing & media parts are purged!
    let mut rt_hist = CommandHistory::new();
    for d in rt_drawings {
        rt_hist
            .execute(Box::new(DeleteDrawingCommand::new("Sheet1", d.id)), &mut rt)
            .unwrap();
    }
    let cleaned = write_xlsx_bytes(&rt).unwrap();
    let cleaned_names = zip_entry_names(&cleaned);
    assert!(!cleaned_names
        .iter()
        .any(|n| { n.starts_with("xl/drawings/drawing") || n.starts_with("xl/drawings/_rels/") }));
    assert!(cleaned_names
        .iter()
        .any(|n| n.starts_with("xl/drawings/vmlDrawing")));
    assert!(!cleaned_names.iter().any(|n| n.starts_with("xl/media/")));
    let cleaned_sheet =
        String::from_utf8(read_zip_entry(&cleaned, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(!cleaned_sheet.contains("<drawing "));
    let cleaned_ct = String::from_utf8(read_zip_entry(&cleaned, "[Content_Types].xml")).unwrap();
    assert!(!cleaned_ct.contains("drawing1.xml"));
}

#[test]
fn test_vml_legacy_drawing_and_chart_graphic_frame_preserved() {
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sh_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
</Relationships>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData>
  <drawing r:id="rId1"/>
  <legacyDrawing r:id="rId2"/>
</worksheet>"#;
    let drw_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>"#;
    let drw_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></xdr:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>
      </a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#;
    let chart_xml =
        b"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>";
    let vml_bytes = b"<xml>vml</xml>";

    let z = build_zip(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sh_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sh_rels),
        ("xl/drawings/drawing1.xml", drw_xml),
        ("xl/drawings/_rels/drawing1.xml.rels", drw_rels),
        ("xl/charts/chart1.xml", chart_xml),
        ("xl/drawings/vmlDrawing1.vml", vml_bytes),
    ]);

    let wb = read_xlsx_bytes(&z).unwrap();
    let drws = wb.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drws.len(), 1);
    assert!(matches!(drws[0].kind, DrawingKind::ChartRef { .. }));

    let out = write_xlsx_bytes(&wb).unwrap();
    assert_eq!(
        read_zip_entry(&out, "xl/drawings/vmlDrawing1.vml"),
        vml_bytes
    );
    assert_eq!(read_zip_entry(&out, "xl/charts/chart1.xml"), chart_xml);
    let out_sh = String::from_utf8(read_zip_entry(&out, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(out_sh.contains("<drawing r:id=\""));
    assert!(out_sh.contains("<legacyDrawing r:id=\""));
}

#[test]
fn test_svg_gif_bmp_media_worksheet_tag_order_and_sheet_delete_cleanup() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    history
        .execute(Box::new(SheetMutCommand::add("DrawSheet")), &mut wb)
        .unwrap();

    // Populate cell + hyperlink + table + drawings on DrawSheet so we verify exact XML element order:
    // hyperlinks -> drawing -> tableParts
    wb.set_cell_input("DrawSheet", 0, 0, "ColA").unwrap();
    wb.set_cell_input("DrawSheet", 1, 0, "100").unwrap();
    wb.set_cell_hyperlink(
        "DrawSheet",
        0,
        1,
        Some(CellHyperlink {
            target: "https://example.com".to_string(),
            location: None,
            display: Some("Link".to_string()),
            tooltip: None,
        }),
    )
    .unwrap();
    history
        .execute(
            Box::new(CreateTableCommand::new(
                "DrawSheet",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(1, 0).unwrap(),
                Some("SalesTbl".to_string()),
                true,
                None,
            )),
            &mut wb,
        )
        .unwrap();

    let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10"/></svg>"#.to_vec();
    let gif = b"GIF89a\x01\x00\x01\x00\x80\x00\x00\x00\x00\x00\xff\xff\xff!\xf9\x04\x01\x00\x00\x00\x00,\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02D\x01\x00;".to_vec();
    let bmp = b"BM\x1e\x00\x00\x00\x00\x00\x00\x00\x1a\x00\x00\x00\x0c\x00\x00\x00\x01\x00\x01\x00\x01\x00\x18\x00\xff\x00\x00\x00".to_vec();

    for (idx, payload) in [svg, gif, bmp].into_iter().enumerate() {
        let pic = DrawingObject {
            source: None,
            id: 0,
            name: format!("MediaPic{idx}"),
            anchor: AnchorKind::OneCell {
                from: AnchorPoint {
                    col: idx as u16,
                    col_off_emu: 0,
                    row: 3,
                    row_off_emu: 0,
                },
                width_emu: 381_000,
                height_emu: 381_000,
            },
            z_order: 0,
            rotation_deg: 0.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::Picture {
                media_id: 0,
                description: format!("Pic {idx}"),
            },
        };
        history
            .execute(
                Box::new(AddDrawingCommand::with_media(
                    "DrawSheet",
                    pic,
                    payload,
                    None,
                    None,
                )),
                &mut wb,
            )
            .unwrap();
    }

    let raw = write_xlsx_bytes(&wb).unwrap();
    let ct = String::from_utf8(read_zip_entry(&raw, "[Content_Types].xml")).unwrap();
    assert!(ct.contains("image/svg+xml"));
    assert!(ct.contains("image/gif"));
    assert!(ct.contains("image/bmp"));

    let sh2 = String::from_utf8(read_zip_entry(&raw, "xl/worksheets/sheet2.xml")).unwrap();
    let idx_hl = sh2.find("<hyperlinks>").unwrap();
    let idx_drw = sh2.find("<drawing ").unwrap();
    let idx_tbl = sh2.find("<tableParts ").unwrap();
    assert!(idx_hl < idx_drw && idx_drw < idx_tbl);

    // Reload, delete DrawSheet, and confirm drawings + media are cleanly removed from saved package
    let mut rt = read_xlsx_bytes(&raw).unwrap();
    assert_eq!(rt.sheet("DrawSheet").unwrap().drawings().len(), 3);
    let mut h2 = CommandHistory::new();
    h2.execute(Box::new(SheetMutCommand::delete("DrawSheet")), &mut rt)
        .unwrap();
    let cleaned = write_xlsx_bytes(&rt).unwrap();
    let cleaned_names = zip_entry_names(&cleaned);
    assert!(!cleaned_names.iter().any(|n| n.starts_with("xl/drawings/")));
    assert!(!cleaned_names.iter().any(|n| n.starts_with("xl/media/")));
}

#[test]
fn test_resize_axis_preserves_pinned_two_cell_and_supports_undo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let move_two = DrawingObject {
        source: None,
        id: 0,
        name: "MoveTwoCell".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: 0,
                row: 1,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 3,
                col_off_emu: 0,
                row: 3,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::Move,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: "PinnedSize".to_string(),
            style: ShapeStyle::default(),
        },
    };
    history
        .execute(
            Box::new(AddDrawingCommand::new("Sheet1", move_two)),
            &mut wb,
        )
        .unwrap();
    let id = wb.sheet("Sheet1").unwrap().drawings()[0].id;
    let before = wb
        .sheet("Sheet1")
        .unwrap()
        .resolve_drawing_rect_by_id(id, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT)
        .unwrap();
    assert!((before.2 - 128.0).abs() < 1e-6);

    history
        .execute(
            Box::new(ResizeAxisCommand::col_width("Sheet1", 1, Some(120.0))),
            &mut wb,
        )
        .unwrap();
    let resized = wb
        .sheet("Sheet1")
        .unwrap()
        .resolve_drawing_rect_by_id(id, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT)
        .unwrap();
    assert!((resized.2 - 128.0).abs() < 0.01);

    assert!(history.undo(&mut wb).unwrap());
    let undone = wb
        .sheet("Sheet1")
        .unwrap()
        .resolve_drawing_rect_by_id(id, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT)
        .unwrap();
    assert!((undone.2 - 128.0).abs() < 1e-6);
}

#[test]
fn test_client_data_after_shape_populates_locked_flag() {
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sh_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData/>
  <drawing r:id="rId1"/>
</worksheet>"#;
    let drw_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp macro="" textlink="">
      <xdr:nvSpPr><xdr:cNvPr id="1" name="LockedEmptyClient"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:sp>
    <xdr:clientData fLocksWithSheet="1"/>
  </xdr:twoCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="100000" cy="100000"/>
    <xdr:sp macro="" textlink="">
      <xdr:nvSpPr><xdr:cNvPr id="2" name="UnlockedClient"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:sp>
    <xdr:clientData fLocksWithSheet="0"/>
  </xdr:oneCellAnchor>
  <xdr:absoluteAnchor>
    <xdr:pos x="0" y="0"/>
    <xdr:ext cx="100000" cy="100000"/>
    <xdr:sp macro="" textlink="">
      <xdr:nvSpPr><xdr:cNvPr id="3" name="LockedStartClient"/><xdr:cNvSpPr/></xdr:nvSpPr>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="100000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:sp>
    <xdr:clientData fLocksWithSheet="1"></xdr:clientData>
  </xdr:absoluteAnchor>
</xdr:wsDr>"#;

    let z = build_zip(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sh_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sh_rels),
        ("xl/drawings/drawing1.xml", drw_xml),
    ]);

    let wb = read_xlsx_bytes(&z).unwrap();
    let drawings = wb.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drawings.len(), 3);
    assert_eq!(drawings[0].name, "LockedEmptyClient");
    assert!(drawings[0].locked);
    assert_eq!(drawings[1].name, "UnlockedClient");
    assert!(!drawings[1].locked);
    assert_eq!(drawings[2].name, "LockedStartClient");
    assert!(drawings[2].locked);
}

#[test]
fn test_failed_add_drawing_with_media_does_not_leak_media() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    wb.intern_media(sample_jpeg_bytes(), None, None).unwrap();
    assert_eq!(wb.media_assets().len(), 1);

    // Case 1: with_media given a Shape instead of Picture
    let shape = DrawingObject {
        source: None,
        id: 0,
        name: "BadKind".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint::default(),
            width_emu: 95_250,
            height_emu: 95_250,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: String::new(),
            style: ShapeStyle::default(),
        },
    };
    let err_shape = history.execute(
        Box::new(AddDrawingCommand::with_media(
            "Sheet1",
            shape,
            sample_png_bytes(),
            None,
            None,
        )),
        &mut wb,
    );
    assert!(err_shape.is_err());
    assert_eq!(wb.media_assets().len(), 1);

    // Case 2: Picture with invalid negative dimensions
    let bad_pic = DrawingObject {
        source: None,
        id: 0,
        name: "BadDim".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint::default(),
            width_emu: -10,
            height_emu: 95_250,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: "bad".to_string(),
        },
    };
    let err_dim = history.execute(
        Box::new(AddDrawingCommand::with_media(
            "Sheet1",
            bad_pic,
            sample_png_bytes(),
            None,
            None,
        )),
        &mut wb,
    );
    assert!(err_dim.is_err());
    assert_eq!(wb.media_assets().len(), 1);

    // Case 3: Picture with out-of-bounds anchor & non-finite rotation
    let oob_pic = DrawingObject {
        source: None,
        id: 0,
        name: "OobPic".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: MAX_COLS,
                col_off_emu: 0,
                row: 0,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: MAX_COLS,
                col_off_emu: 0,
                row: 1,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 0,
        rotation_deg: f64::NAN,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: "oob".to_string(),
        },
    };
    let err_oob = history.execute(
        Box::new(AddDrawingCommand::with_media(
            "Sheet1",
            oob_pic,
            sample_png_bytes(),
            None,
            None,
        )),
        &mut wb,
    );
    assert!(err_oob.is_err());
    assert_eq!(wb.media_assets().len(), 1);
    assert!(wb.sheet("Sheet1").unwrap().drawings().is_empty());
}

#[test]
fn test_px_to_anchor_point_saturates_safely_at_extreme_coordinates() {
    let mut wb = Workbook::new();
    let ws = wb.sheet_mut("Sheet1").unwrap();
    // Force cursor_col > 0 and cursor_row > 0 after sparse override loop
    ws.set_col_width(0, Some(100.0)).unwrap();
    ws.set_row_height(0, Some(30.0)).unwrap();

    let huge = px_to_anchor_point(ws, 1e30, 1e30, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
    assert_eq!(huge.col, MAX_COLS - 1);
    assert_eq!(huge.col_off_emu, 0);
    assert_eq!(huge.row, MAX_ROWS - 1);
    assert_eq!(huge.row_off_emu, 0);

    let non_finite = px_to_anchor_point(
        ws,
        f64::INFINITY,
        f64::NAN,
        DEFAULT_COL_WIDTH,
        DEFAULT_ROW_HEIGHT,
    );
    assert_eq!(non_finite.col, 0);
    assert_eq!(non_finite.row, 0);
}

#[test]
fn test_drawing_name_and_descr_ooxml_xstring_roundtrip() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    let shape = DrawingObject {
        source: None,
        id: 0,
        name: "Box_x1234_literal_x005F_end".to_string(),
        anchor: AnchorKind::OneCell {
            from: AnchorPoint::default(),
            width_emu: 381_000,
            height_emu: 190_500,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: "Plain".to_string(),
            style: ShapeStyle::default(),
        },
    };
    let pic = DrawingObject {
        source: None,
        id: 0,
        name: "Pic_x000D_tag".to_string(),
        anchor: AnchorKind::Absolute {
            x_emu: 95_250,
            y_emu: 95_250,
            width_emu: 381_000,
            height_emu: 381_000,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Picture {
            media_id: 0,
            description: "Alt_x1234_text\rline_x005F_z".to_string(),
        },
    };

    history
        .execute(Box::new(AddDrawingCommand::new("Sheet1", shape)), &mut wb)
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::with_media(
                "Sheet1",
                pic,
                sample_png_bytes(),
                None,
                None,
            )),
            &mut wb,
        )
        .unwrap();

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let rt = read_xlsx_bytes(&xlsx).unwrap();
    let rt_drawings = rt.sheet("Sheet1").unwrap().drawings();
    assert_eq!(rt_drawings.len(), 2);
    assert_eq!(rt_drawings[0].name, "Box_x1234_literal_x005F_end");
    assert_eq!(rt_drawings[1].name, "Pic_x000D_tag");
    match &rt_drawings[1].kind {
        DrawingKind::Picture { description, .. } => {
            assert_eq!(description, "Alt_x1234_text\rline_x005F_z");
        }
        _ => panic!("expected picture"),
    }
}

// ============================================================================
// Phase 6 Task 2: Interactive Chart Engine Tests
// ============================================================================

#[test]
fn test_chart_crud_drawing_linkage_undo_redo_and_sheet_delete() {
    use hms_excel_core::commands::{CreateChartCommand, DeleteChartCommand, UpdateChartCommand};
    use hms_excel_core::grid::{
        ChartAxisGroup, ChartAxisSpec, ChartDisplayBlanksAs, ChartLegendPos, ChartRowCol,
        ChartSeries, ChartSpec, ChartType, ChartUpdate,
    };

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "Month").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "Jan").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "100").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "Feb").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "150").unwrap();

    let mut chart = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    chart.title = Some("Monthly Sales".to_string());
    chart.legend_pos = ChartLegendPos::Bottom;
    chart.series.push(ChartSeries {
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$3".to_string()),
        values_formula: "Sheet1!$B$2:$B$3".to_string(),
        ..Default::default()
    });
    let anchor = AnchorKind::TwoCell {
        from: AnchorPoint {
            col: 3,
            col_off_emu: 0,
            row: 1,
            row_off_emu: 0,
        },
        to: AnchorPoint {
            col: 9,
            col_off_emu: 0,
            row: 12,
            row_off_emu: 0,
        },
        edit_as: AnchorPlacement::MoveAndSize,
    };

    let mut create_cmd = CreateChartCommand::new("Sheet1", chart, anchor);
    history
        .execute(Box::new(create_cmd.clone()), &mut wb)
        .unwrap();
    assert_eq!(wb.charts().len(), 1);
    let cid = wb.charts()[0].id;
    let drawings = wb.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drawings.len(), 1);
    assert_eq!(drawings[0].kind, DrawingKind::ChartRef { chart_id: cid });

    // Update chart patch (title, type, display blanks, legend)
    let patch = ChartUpdate {
        chart_type: Some(ChartType::LineMarkers),
        title: Some(Some("Updated Trend".to_string())),
        legend_pos: Some(ChartLegendPos::Top),
        display_blanks_as: Some(ChartDisplayBlanksAs::Zero),
        ..Default::default()
    };
    history
        .execute(Box::new(UpdateChartCommand::patch(cid, patch)), &mut wb)
        .unwrap();
    assert_eq!(
        wb.get_chart(cid).unwrap().chart_type,
        ChartType::LineMarkers
    );
    assert_eq!(
        wb.get_chart(cid).unwrap().title.as_deref(),
        Some("Updated Trend")
    );
    assert_eq!(wb.get_chart(cid).unwrap().legend_pos, ChartLegendPos::Top);

    // Undo update -> reverts to ColumnClustered
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(
        wb.get_chart(cid).unwrap().chart_type,
        ChartType::ColumnClustered
    );
    assert_eq!(
        wb.get_chart(cid).unwrap().title.as_deref(),
        Some("Monthly Sales")
    );

    // Redo update
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(
        wb.get_chart(cid).unwrap().chart_type,
        ChartType::LineMarkers
    );

    // Delete chart -> removes both Workbook.charts and Worksheet.drawings; undo restores both
    history
        .execute(Box::new(DeleteChartCommand::new(cid)), &mut wb)
        .unwrap();
    assert!(wb.charts().is_empty());
    assert!(wb.sheet("Sheet1").unwrap().drawings().is_empty());
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.charts().len(), 1);
    assert_eq!(wb.sheet("Sheet1").unwrap().drawings().len(), 1);
    assert_eq!(
        wb.sheet("Sheet1").unwrap().drawings()[0].kind,
        DrawingKind::ChartRef { chart_id: cid }
    );

    // DeleteDrawingCommand on ChartRef drawing cleans up Workbook.charts cleanly and restores on undo
    let did = wb.sheet("Sheet1").unwrap().drawings()[0].id;
    history
        .execute(Box::new(DeleteDrawingCommand::new("Sheet1", did)), &mut wb)
        .unwrap();
    assert!(wb.charts().is_empty());
    assert!(wb.sheet("Sheet1").unwrap().drawings().is_empty());
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.charts().len(), 1);
    assert_eq!(wb.sheet("Sheet1").unwrap().drawings().len(), 1);

    // Add second sheet, move/add chart there, rename sheet, then delete sheet -> cleanup & undo restore!
    history
        .execute(Box::new(SheetMutCommand::add("ChartTab")), &mut wb)
        .unwrap();
    let mut chart2 = ChartSpec::new("ChartTab", ChartType::Pie);
    chart2.row_col = ChartRowCol::Columns;
    chart2.series.push(ChartSeries {
        name: Some("Share".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$3".to_string()),
        values_formula: "Sheet1!$B$2:$B$3".to_string(),
        axis_group: ChartAxisGroup::Primary,
        ..Default::default()
    });
    chart2.x_axis = ChartAxisSpec::default();
    let anchor2 = AnchorKind::OneCell {
        from: AnchorPoint::default(),
        width_emu: 3_000_000,
        height_emu: 2_000_000,
    };
    history
        .execute(
            Box::new(CreateChartCommand::new("ChartTab", chart2, anchor2)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.charts().len(), 2);
    let cid2 = wb.charts()[1].id;

    history
        .execute(
            Box::new(SheetMutCommand::rename("ChartTab", "ChartsRenamed")),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_chart(cid2).unwrap().sheet, "ChartsRenamed");

    history
        .execute(Box::new(SheetMutCommand::delete("ChartsRenamed")), &mut wb)
        .unwrap();
    assert_eq!(wb.charts().len(), 1);
    assert!(wb.get_chart(cid2).is_none());

    // Undo delete sheet -> chart2 restored cleanly
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.charts().len(), 2);
    assert_eq!(wb.get_chart(cid2).unwrap().sheet, "ChartsRenamed");
    let _ = &mut create_cmd;
}

#[test]
fn test_create_chart_from_selection_orientation_and_headers() {
    use hms_excel_core::grid::{create_chart_from_selection, ChartRowCol, ChartType};

    let mut wb = Workbook::new();
    // Case A: Vertical table A1:C5 (Month | Sales | Cost)
    let rows = [
        ("Month", "Sales", "Cost"),
        ("Jan", "100", "60"),
        ("Feb", "120", "70"),
        ("Mar", "140", "75"),
        ("Apr", "160", "80"),
    ];
    for (r, (a, b, c)) in rows.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, a).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, b).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, c).unwrap();
    }

    let c_vert = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 2).unwrap(),
        ChartType::ColumnClustered,
        None,
        None,
        None,
    )
    .unwrap();
    assert_eq!(c_vert.row_col, ChartRowCol::Columns);
    assert_eq!(c_vert.series.len(), 2);
    assert_eq!(
        c_vert.series[0].categories_formula.as_deref(),
        Some("Sheet1!$A$2:$A$5")
    );
    assert_eq!(
        c_vert.series[0].name_formula.as_deref(),
        Some("Sheet1!$B$1")
    );
    assert_eq!(c_vert.series[0].values_formula, "Sheet1!$B$2:$B$5");
    assert_eq!(
        c_vert.series[1].name_formula.as_deref(),
        Some("Sheet1!$C$1")
    );
    assert_eq!(c_vert.series[1].values_formula, "Sheet1!$C$2:$C$5");

    // Case B: Wide table E1:I3 (Region | Q1 | Q2 | Q3 | Q4) -> auto-detects Rows
    let wide = [
        ["Region", "Q1", "Q2", "Q3", "Q4"],
        ["North", "10", "20", "30", "40"],
        ["South", "15", "25", "35", "45"],
    ];
    for (r, row_vals) in wide.iter().enumerate() {
        for (c, val) in row_vals.iter().enumerate() {
            wb.set_cell_input("Sheet1", r as u32, (4 + c) as u16, val)
                .unwrap();
        }
    }
    let c_wide = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 4).unwrap(),
        CellCoord::new(2, 8).unwrap(),
        ChartType::Line,
        None,
        None,
        None,
    )
    .unwrap();
    assert_eq!(c_wide.row_col, ChartRowCol::Rows);
    assert_eq!(c_wide.series.len(), 2);
    assert_eq!(
        c_wide.series[0].categories_formula.as_deref(),
        Some("Sheet1!$F$1:$I$1")
    );
    assert_eq!(
        c_wide.series[0].name_formula.as_deref(),
        Some("Sheet1!$E$2")
    );
    assert_eq!(c_wide.series[0].values_formula, "Sheet1!$F$2:$I$2");
    assert_eq!(
        c_wide.series[1].name_formula.as_deref(),
        Some("Sheet1!$E$3")
    );
    assert_eq!(c_wide.series[1].values_formula, "Sheet1!$F$3:$I$3");

    // Explicit orientation override forces Columns on wide table
    let c_wide_cols = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 4).unwrap(),
        CellCoord::new(2, 8).unwrap(),
        ChartType::BarClustered,
        Some(ChartRowCol::Columns),
        None,
        None,
    )
    .unwrap();
    assert_eq!(c_wide_cols.row_col, ChartRowCol::Columns);
    assert_eq!(c_wide_cols.series.len(), 4);

    // Case C: Headerless numeric block A8:B10
    for r in 0..3u32 {
        wb.set_cell_input("Sheet1", 7 + r, 0, &(r + 1).to_string())
            .unwrap();
        wb.set_cell_input("Sheet1", 7 + r, 1, &((r + 1) * 10).to_string())
            .unwrap();
    }
    let c_scatter = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(7, 0).unwrap(),
        CellCoord::new(9, 1).unwrap(),
        ChartType::XYScatter,
        None,
        None,
        None,
    )
    .unwrap();
    assert_eq!(c_scatter.series.len(), 1);
    assert_eq!(
        c_scatter.series[0].categories_formula.as_deref(),
        Some("Sheet1!$A$8:$A$10")
    );
    assert_eq!(c_scatter.series[0].values_formula, "Sheet1!$B$8:$B$10");
}

#[test]
fn test_chart_live_snapshot_ranges_tables_names_spill_and_visible_only() {
    use hms_excel_core::commands::{
        ApplyColumnFilterCommand, CreateChartCommand, SetDefinedNameCommand,
    };
    use hms_excel_core::grid::{
        evaluate_chart_snapshot, ChartDisplayBlanksAs, ChartSeries, ChartSpec, ChartType,
        DefinedName, FilterColumnRule,
    };

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Table A1:C5: Item | Qty | Revenue
    let tbl_rows = [
        ("Item", "Qty", "Revenue"),
        ("Alpha", "2", "200"),
        ("Beta", "5", "500"),
        ("Gamma", "3", "300"),
        ("Delta", "8", "800"),
    ];
    for (r, (a, b, c)) in tbl_rows.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, a).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, b).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, c).unwrap();
    }
    history
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(4, 2).unwrap(),
                Some("SalesTbl".to_string()),
                true,
                None,
            )),
            &mut wb,
        )
        .unwrap();

    // Defined Name pointing to Qty column B2:B5
    history
        .execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "QtyNamed".to_string(),
                scope: None,
                formula_or_ref: "=Sheet1!$B$2:$B$5".to_string(),
                comment: String::new(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap();

    // Dynamic array spill at E2#
    wb.set_cell_input("Sheet1", 1, 4, "=SEQUENCE(4,1,10,10)")
        .unwrap();

    let mut chart = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    chart.plot_visible_only = true;
    chart.series.push(ChartSeries {
        name: Some("Structured".to_string()),
        categories_formula: Some("SalesTbl[Item]".to_string()),
        values_formula: "SalesTbl[Revenue]".to_string(),
        ..Default::default()
    });
    chart.series.push(ChartSeries {
        name: Some("Named".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "QtyNamed".to_string(),
        ..Default::default()
    });
    chart.series.push(ChartSeries {
        name: Some("Spill".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$E$2#".to_string(),
        ..Default::default()
    });

    let anchor = AnchorKind::OneCell {
        from: AnchorPoint::default(),
        width_emu: 4_000_000,
        height_emu: 3_000_000,
    };
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", chart, anchor)),
            &mut wb,
        )
        .unwrap();
    let cid = wb.charts()[0].id;

    let snap1 = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert_eq!(
        snap1.series[0].categories,
        vec!["Alpha", "Beta", "Gamma", "Delta"]
    );
    assert_eq!(
        snap1.series[0].values,
        vec![Some(200.0), Some(500.0), Some(300.0), Some(800.0)]
    );
    assert_eq!(
        snap1.series[1].values,
        vec![Some(2.0), Some(5.0), Some(3.0), Some(8.0)]
    );
    assert_eq!(
        snap1.series[2].values,
        vec![Some(10.0), Some(20.0), Some(30.0), Some(40.0)]
    );

    // Edit cell & expand spill -> live snapshot updates immediately
    wb.set_cell_input("Sheet1", 2, 2, "555").unwrap();
    wb.set_cell_input("Sheet1", 1, 4, "=SEQUENCE(5,1,10,10)")
        .unwrap();
    let snap2 = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert_eq!(snap2.series[0].values[1], Some(555.0));
    assert_eq!(snap2.series[2].values.len(), 5);
    assert_eq!(snap2.series[2].values[4], Some(50.0));

    // Manually hide row 2 (Beta) & filter SalesTbl to exclude Gamma -> plot_visible_only skips both!
    wb.set_row_hidden("Sheet1", 2, true).unwrap();
    history
        .execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                Some("SalesTbl".to_string()),
                0,
                Some(FilterColumnRule::Values {
                    values: vec!["Alpha".into(), "Beta".into(), "Delta".into()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb,
        )
        .unwrap();

    let snap_vis = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert_eq!(snap_vis.series[0].categories, vec!["Alpha", "Delta"]);
    assert_eq!(snap_vis.series[0].values, vec![Some(200.0), Some(800.0)]);
    assert_eq!(snap_vis.series[1].values, vec![Some(2.0), Some(8.0)]);

    // Also test hidden column filtering with plot_visible_only on horizontal series G1:J2
    wb.set_cell_input("Sheet1", 0, 6, "C1").unwrap();
    wb.set_cell_input("Sheet1", 0, 7, "C2").unwrap();
    wb.set_cell_input("Sheet1", 0, 8, "C3").unwrap();
    wb.set_cell_input("Sheet1", 1, 6, "11").unwrap();
    wb.set_cell_input("Sheet1", 1, 7, "22").unwrap();
    wb.set_cell_input("Sheet1", 1, 8, "33").unwrap();
    wb.set_col_hidden("Sheet1", 7, true).unwrap();
    let mut h_chart = ChartSpec::new("Sheet1", ChartType::Line);
    h_chart.plot_visible_only = true;
    h_chart.series.push(ChartSeries {
        name: Some("Horiz".to_string()),
        categories_formula: Some("Sheet1!$G$1:$I$1".to_string()),
        values_formula: "Sheet1!$G$2:$I$2".to_string(),
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                h_chart,
                AnchorKind::OneCell {
                    from: AnchorPoint::default(),
                    width_emu: 2_000_000,
                    height_emu: 1_500_000,
                },
            )),
            &mut wb,
        )
        .unwrap();
    let h_cid = wb.charts().last().unwrap().id;
    let h_snap = evaluate_chart_snapshot(&wb, h_cid).unwrap();
    assert_eq!(h_snap.series[0].categories, vec!["C1", "C3"]);
    assert_eq!(h_snap.series[0].values, vec![Some(11.0), Some(33.0)]);

    // Toggle plot_visible_only = false -> hidden & filtered rows re-included
    let mut updated = wb.get_chart(cid).unwrap().clone();
    updated.plot_visible_only = false;
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_hidden(2, false)
        .unwrap(); // keep filter hidden on Gamma (row 3)
    updated.display_blanks_as = ChartDisplayBlanksAs::Interpolated;
    wb.set_cell_input("Sheet1", 2, 2, "").unwrap(); // blank Beta revenue
    let upd_cmd = hms_excel_core::commands::UpdateChartCommand::replace(updated);
    history.execute(Box::new(upd_cmd), &mut wb).unwrap();
    let snap_all = evaluate_chart_snapshot(&wb, cid).unwrap();
    assert_eq!(snap_all.series[0].categories.len(), 4);
    // Interpolated between Alpha=200 and Gamma=300 => Beta=250!
    assert!((snap_all.series[0].values[1].unwrap() - 250.0).abs() < 1e-9);
}

#[test]
fn test_all_chart_types_combo_secondary_axis_and_waterfall() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{
        evaluate_chart_snapshot, ChartAxisGroup, ChartSeries, ChartSpec, ChartType,
        WaterfallStepKind,
    };

    // TypeLib enum parity against data/excel_spec/typelib.json
    assert_eq!(ChartType::ColumnClustered.to_typelib_i32(), 51);
    assert_eq!(ChartType::ColumnStacked.to_typelib_i32(), 52);
    assert_eq!(ChartType::ColumnStacked100.to_typelib_i32(), 53);
    assert_eq!(ChartType::BarClustered.to_typelib_i32(), 57);
    assert_eq!(ChartType::BarStacked.to_typelib_i32(), 58);
    assert_eq!(ChartType::BarStacked100.to_typelib_i32(), 59);
    assert_eq!(ChartType::Line.to_typelib_i32(), 4);
    assert_eq!(ChartType::LineStacked.to_typelib_i32(), 63);
    assert_eq!(ChartType::LineStacked100.to_typelib_i32(), 64);
    assert_eq!(ChartType::LineMarkers.to_typelib_i32(), 65);
    assert_eq!(ChartType::Area.to_typelib_i32(), 1);
    assert_eq!(ChartType::AreaStacked.to_typelib_i32(), 76);
    assert_eq!(ChartType::AreaStacked100.to_typelib_i32(), 77);
    assert_eq!(ChartType::Pie.to_typelib_i32(), 5);
    assert_eq!(ChartType::PieExploded.to_typelib_i32(), 69);
    assert_eq!(ChartType::Doughnut.to_typelib_i32(), -4120);
    assert_eq!(ChartType::DoughnutExploded.to_typelib_i32(), 80);
    assert_eq!(ChartType::XYScatter.to_typelib_i32(), -4169);
    assert_eq!(ChartType::XYScatterSmooth.to_typelib_i32(), 72);
    assert_eq!(ChartType::XYScatterLines.to_typelib_i32(), 74);
    assert_eq!(ChartType::Radar.to_typelib_i32(), -4151);
    assert_eq!(ChartType::RadarMarkers.to_typelib_i32(), 81);
    assert_eq!(ChartType::RadarFilled.to_typelib_i32(), 82);
    assert_eq!(ChartType::Waterfall.to_typelib_i32(), 119);

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    // Waterfall data: Start(100), +40, -15, Subtotal(125), +25, End(150)
    let wf_cats = [
        "Opening", "Sales", "Refunds", "Subtotal", "Interest", "Final",
    ];
    let wf_vals = ["100", "40", "-15", "125", "25", "150"];
    for (i, (c, v)) in wf_cats.iter().zip(wf_vals.iter()).enumerate() {
        wb.set_cell_input("Sheet1", i as u32, 0, c).unwrap();
        wb.set_cell_input("Sheet1", i as u32, 1, v).unwrap();
    }

    let mut wf = ChartSpec::new("Sheet1", ChartType::Waterfall);
    wf.series.push(ChartSeries {
        name: Some("Cashflow".to_string()),
        categories_formula: Some("Sheet1!$A$1:$A$6".to_string()),
        values_formula: "Sheet1!$B$1:$B$6".to_string(),
        waterfall_totals: vec![5], // "Subtotal" at idx 3 auto-detected; idx 5 explicitly flagged!
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                wf,
                AnchorKind::OneCell {
                    from: AnchorPoint::default(),
                    width_emu: 3_000_000,
                    height_emu: 2_000_000,
                },
            )),
            &mut wb,
        )
        .unwrap();
    let wf_snap = evaluate_chart_snapshot(&wb, wb.charts()[0].id).unwrap();
    let steps = &wf_snap.series[0].waterfall_steps;
    assert_eq!(steps.len(), 6);
    assert_eq!(
        (steps[0].start, steps[0].end, steps[0].is_total),
        (0.0, 100.0, false)
    );
    assert_eq!(
        (steps[1].start, steps[1].end, steps[1].kind),
        (100.0, 140.0, WaterfallStepKind::Increase)
    );
    assert_eq!(
        (steps[2].start, steps[2].end, steps[2].kind),
        (140.0, 125.0, WaterfallStepKind::Decrease)
    );
    // Auto-detected "Subtotal" at idx 3 does NOT double-add 125
    assert_eq!(
        (
            steps[3].start,
            steps[3].end,
            steps[3].is_total,
            steps[3].kind
        ),
        (0.0, 125.0, true, WaterfallStepKind::Total)
    );
    assert_eq!(
        (steps[4].start, steps[4].end, steps[4].kind),
        (125.0, 150.0, WaterfallStepKind::Increase)
    );
    assert_eq!(
        (
            steps[5].start,
            steps[5].end,
            steps[5].is_total,
            steps[5].kind
        ),
        (0.0, 150.0, true, WaterfallStepKind::Total)
    );

    // Combo chart (ColumnClustered Primary + LineMarkers Secondary) + Stacked100 test
    wb.set_cell_input("Sheet1", 10, 0, "Q1").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "Q2").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "100").unwrap();
    wb.set_cell_input("Sheet1", 11, 1, "300").unwrap();
    wb.set_cell_input("Sheet1", 10, 2, "0.25").unwrap();
    wb.set_cell_input("Sheet1", 11, 2, "0.75").unwrap();

    let mut combo = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    combo.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        categories_formula: Some("Sheet1!$A$11:$A$12".to_string()),
        values_formula: "Sheet1!$B$11:$B$12".to_string(),
        chart_type: Some(ChartType::ColumnClustered),
        axis_group: ChartAxisGroup::Primary,
        ..Default::default()
    });
    combo.series.push(ChartSeries {
        name: Some("Margin".to_string()),
        categories_formula: Some("Sheet1!$A$11:$A$12".to_string()),
        values_formula: "Sheet1!$C$11:$C$12".to_string(),
        chart_type: Some(ChartType::LineMarkers),
        axis_group: ChartAxisGroup::Secondary,
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                combo,
                AnchorKind::OneCell {
                    from: AnchorPoint::default(),
                    width_emu: 3_000_000,
                    height_emu: 2_000_000,
                },
            )),
            &mut wb,
        )
        .unwrap();
    let combo_cid = wb.charts()[1].id;
    let combo_snap = evaluate_chart_snapshot(&wb, combo_cid).unwrap();
    assert!(combo_snap.has_secondary_axis);
    assert!(combo_snap.secondary_y_axis.is_some());
    assert_eq!(combo_snap.series[0].chart_type, ChartType::ColumnClustered);
    assert_eq!(combo_snap.series[0].axis_group, ChartAxisGroup::Primary);
    assert_eq!(combo_snap.series[1].chart_type, ChartType::LineMarkers);
    assert_eq!(combo_snap.series[1].axis_group, ChartAxisGroup::Secondary);
    let sec_ax = combo_snap.secondary_y_axis.unwrap();
    assert!(sec_ax.auto_max <= 1.0 + 1e-6);

    // Stacked100 percentage normalization check
    let mut s100 = ChartSpec::new("Sheet1", ChartType::ColumnStacked100);
    s100.series.push(ChartSeries {
        name: Some("A".to_string()),
        categories_formula: Some("Sheet1!$A$11:$A$12".to_string()),
        values_formula: "Sheet1!$B$11:$B$12".to_string(),
        ..Default::default()
    });
    s100.series.push(ChartSeries {
        name: Some("B".to_string()),
        categories_formula: Some("Sheet1!$A$11:$A$12".to_string()),
        values_formula: "Sheet1!$B$11:$B$12".to_string(),
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                s100,
                AnchorKind::OneCell {
                    from: AnchorPoint::default(),
                    width_emu: 3_000_000,
                    height_emu: 2_000_000,
                },
            )),
            &mut wb,
        )
        .unwrap();
    let s100_snap = evaluate_chart_snapshot(&wb, wb.charts()[2].id).unwrap();
    assert!((s100_snap.series[0].pct_values[0].unwrap() - 50.0).abs() < 1e-9);
    assert!((s100_snap.series[1].pct_values[1].unwrap() - 50.0).abs() < 1e-9);
}

#[test]
fn test_chart_trendlines_all_types_exact_coefficients_and_r2() {
    use hms_excel_core::grid::{compute_trendline, ChartTrendline, ChartTrendlineType};

    // 1. Linear: y = 2.5x + 3.0 with forward/backward forecast
    let lin_pts = vec![(1.0, 5.5), (2.0, 8.0), (3.0, 10.5), (4.0, 13.0)];
    let lin_spec = ChartTrendline {
        trend_type: ChartTrendlineType::Linear,
        forward: 2.0,
        backward: 0.5,
        display_equation: true,
        display_r_squared: true,
        ..Default::default()
    };
    let lin_eval = compute_trendline(&lin_spec, &lin_pts).unwrap();
    assert!((lin_eval.coefficients[0] - 3.0).abs() < 1e-9);
    assert!((lin_eval.coefficients[1] - 2.5).abs() < 1e-9);
    assert!((lin_eval.r_squared.unwrap() - 1.0).abs() < 1e-12);
    assert!((lin_eval.points.first().unwrap().0 - 0.5).abs() < 1e-9);
    assert!((lin_eval.points.first().unwrap().1 - 4.25).abs() < 1e-9);
    assert!((lin_eval.points.last().unwrap().0 - 6.0).abs() < 1e-9);
    assert!((lin_eval.points.last().unwrap().1 - 18.0).abs() < 1e-9);

    // 2. Polynomial orders 2..=6 (including large shifted x to test numerical conditioning)
    let poly2_pts: Vec<(f64, f64)> = (0..=5)
        .map(|i| {
            let x = 45000.0 + i as f64;
            let dx = i as f64;
            (x, 1.0 + 2.0 * dx + 3.0 * dx * dx)
        })
        .collect();
    let poly2_eval = compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Polynomial,
            order: 2,
            ..Default::default()
        },
        &poly2_pts,
    )
    .unwrap();
    assert!((poly2_eval.r_squared.unwrap() - 1.0).abs() < 1e-10);
    assert_eq!(poly2_eval.coefficients.len(), 3);
    for (px, py) in &poly2_eval.points {
        let dx = px - 45000.0;
        let expected = 1.0 + 2.0 * dx + 3.0 * dx * dx;
        assert!((*py - expected).abs() < 1e-6);
    }

    // Polynomial order 6: y = 0.5 x^6 - 2 x^3 + x + 7
    let poly6_pts: Vec<(f64, f64)> = (1..=8)
        .map(|i| {
            let x = i as f64;
            (x, 0.5 * x.powi(6) - 2.0 * x.powi(3) + x + 7.0)
        })
        .collect();
    let poly6_eval = compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Polynomial,
            order: 6,
            ..Default::default()
        },
        &poly6_pts,
    )
    .unwrap();
    assert_eq!(poly6_eval.coefficients.len(), 7);
    // Exact CHART.DLL 0x104253f9 unforced R² (`1 - (syy - sum(solved*rhs)) / ss_tot`):
    // yields ~1.00000000185 (`R² = 1`), matching live Excel 16 COM.
    assert!((poly6_eval.r_squared.unwrap() - 1.0).abs() < 1e-8);
    assert_eq!(poly6_eval.r_squared_text, "R\u{00b2} = 1");
    // Exact CHART.DLL 0x104253f9 + 0x104281dc normal-equation Crout LU parity
    // verified live against Excel 16 COM (`y = 0.5x6 + 5E-07x4 - 2x3 - 3E-05x2 + 1.0001x + 6.9999`).
    assert_eq!(
        poly6_eval.equation,
        "y = 0.5x6 + 5E-07x4 - 2x3 - 3E-05x2 + 1.0001x + 6.9999"
    );
    assert!((poly6_eval.coefficients[0] - 7.0).abs() < 2e-4);
    assert!((poly6_eval.coefficients[1] - 1.0).abs() < 2e-4);
    assert!((poly6_eval.coefficients[3] + 2.0).abs() < 1e-5);
    assert!((poly6_eval.coefficients[6] - 0.5).abs() < 1e-6);

    // 3. Exponential: y = 4.0 * exp(0.5 * x)
    let exp_pts: Vec<(f64, f64)> = (1..=5)
        .map(|i| {
            let x = i as f64;
            (x, 4.0 * (0.5 * x).exp())
        })
        .collect();
    let exp_eval = compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Exponential,
            ..Default::default()
        },
        &exp_pts,
    )
    .unwrap();
    assert!((exp_eval.coefficients[0] - 4.0).abs() < 1e-9);
    assert!((exp_eval.coefficients[1] - 0.5).abs() < 1e-9);
    assert!((exp_eval.r_squared.unwrap() - 1.0).abs() < 1e-12);

    // 4. Logarithmic: y = 3.0 * ln(x) + 2.0
    let log_pts: Vec<(f64, f64)> = [1.0f64, 2.0, 4.0, 8.0]
        .iter()
        .map(|&x| (x, 3.0 * x.ln() + 2.0))
        .collect();
    let log_eval = compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Logarithmic,
            ..Default::default()
        },
        &log_pts,
    )
    .unwrap();
    assert!((log_eval.coefficients[0] - 2.0).abs() < 1e-9);
    assert!((log_eval.coefficients[1] - 3.0).abs() < 1e-9);
    assert!((log_eval.r_squared.unwrap() - 1.0).abs() < 1e-12);

    // 5. Power: y = 2.5 * x^1.8
    let pow_pts: Vec<(f64, f64)> = (1..=5)
        .map(|i| {
            let x = i as f64;
            (x, 2.5 * x.powf(1.8))
        })
        .collect();
    let pow_eval = compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Power,
            ..Default::default()
        },
        &pow_pts,
    )
    .unwrap();
    assert!((pow_eval.coefficients[0] - 2.5).abs() < 1e-9);
    assert!((pow_eval.coefficients[1] - 1.8).abs() < 1e-9);
    assert!((pow_eval.r_squared.unwrap() - 1.0).abs() < 1e-12);

    // 6. MovingAvg: period = 3 on [10, 20, 30, 50, 70]
    let ma_pts = vec![
        (1.0, 10.0),
        (2.0, 20.0),
        (3.0, 30.0),
        (4.0, 50.0),
        (5.0, 70.0),
    ];
    let ma_eval = compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::MovingAvg,
            period: 3,
            ..Default::default()
        },
        &ma_pts,
    )
    .unwrap();
    assert_eq!(ma_eval.points.len(), 3);
    assert!((ma_eval.points[0].1 - 20.0).abs() < 1e-9);
    assert!((ma_eval.points[1].1 - (100.0 / 3.0)).abs() < 1e-9);
    assert!((ma_eval.points[2].1 - 50.0).abs() < 1e-9);
}

#[test]
fn test_chart_ooxml_roundtrip_combo_trendlines_and_stale_cleanup() {
    use hms_excel_core::commands::{CreateChartCommand, DeleteChartCommand};
    use hms_excel_core::grid::{
        ChartAxisGroup, ChartAxisSpec, ChartDisplayBlanksAs, ChartLegendPos, ChartSeries,
        ChartSpec, ChartTrendline, ChartTrendlineType, ChartType,
    };

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    for (i, (m, rev, margin)) in [
        ("Jan", "100", "0.20"),
        ("Feb", "150", "0.25"),
        ("Mar", "210", "0.30"),
        ("Apr", "260", "0.35"),
    ]
    .iter()
    .enumerate()
    {
        let r = (i + 1) as u32;
        wb.set_cell_input("Sheet1", r, 0, m).unwrap();
        wb.set_cell_input("Sheet1", r, 1, rev).unwrap();
        wb.set_cell_input("Sheet1", r, 2, margin).unwrap();
    }
    wb.set_cell_input("Sheet1", 0, 0, "Month").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Revenue").unwrap();
    wb.set_cell_input("Sheet1", 0, 2, "Margin").unwrap();

    // Chart 1: Combo ColumnClustered + LineMarkers with Secondary Y axis + Linear & Poly trendlines
    let mut combo = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    combo.title = Some("Rev & Margin".to_string());
    combo.legend_pos = ChartLegendPos::Bottom;
    combo.plot_visible_only = true;
    combo.display_blanks_as = ChartDisplayBlanksAs::Zero;
    combo.y_axis.title = Some("USD".to_string());
    combo.secondary_y_axis = Some(ChartAxisSpec {
        axis_type: hms_excel_core::grid::ChartAxisType::Value,
        axis_group: ChartAxisGroup::Secondary,
        title: Some("Margin %".to_string()),
        num_format: Some("0%".to_string()),
        ..Default::default()
    });
    combo.series.push(ChartSeries {
        name_formula: Some("Sheet1!$B$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        chart_type: Some(ChartType::ColumnClustered),
        axis_group: ChartAxisGroup::Primary,
        color_rgb: Some(0x4472C4),
        trendlines: vec![ChartTrendline {
            trend_type: ChartTrendlineType::Polynomial,
            order: 2,
            display_equation: true,
            display_r_squared: true,
            ..Default::default()
        }],
        ..Default::default()
    });
    combo.series.push(ChartSeries {
        name_formula: Some("Sheet1!$C$1".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$C$2:$C$5".to_string(),
        chart_type: Some(ChartType::LineMarkers),
        axis_group: ChartAxisGroup::Secondary,
        color_rgb: Some(0xED7D31),
        trendlines: vec![ChartTrendline {
            trend_type: ChartTrendlineType::Linear,
            forward: 1.0,
            display_r_squared: true,
            ..Default::default()
        }],
        ..Default::default()
    });

    // Chart 2: PieExploded
    let mut pie = ChartSpec::new("Sheet1", ChartType::PieExploded);
    pie.title = Some("Share".to_string());
    pie.series.push(ChartSeries {
        name: Some("Revenue".to_string()),
        categories_formula: Some("Sheet1!$A$2:$A$5".to_string()),
        values_formula: "Sheet1!$B$2:$B$5".to_string(),
        explosion_pct: Some(20),
        ..Default::default()
    });

    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                combo,
                AnchorKind::TwoCell {
                    from: AnchorPoint {
                        col: 4,
                        col_off_emu: 0,
                        row: 1,
                        row_off_emu: 0,
                    },
                    to: AnchorPoint {
                        col: 10,
                        col_off_emu: 0,
                        row: 14,
                        row_off_emu: 0,
                    },
                    edit_as: AnchorPlacement::MoveAndSize,
                },
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                pie,
                AnchorKind::OneCell {
                    from: AnchorPoint {
                        col: 4,
                        col_off_emu: 0,
                        row: 16,
                        row_off_emu: 0,
                    },
                    width_emu: 3_200_000,
                    height_emu: 2_400_000,
                },
            )),
            &mut wb,
        )
        .unwrap();

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let names = zip_entry_names(&xlsx);
    assert!(names.iter().any(|n| n == "xl/charts/chart1.xml"));
    assert!(names.iter().any(|n| n == "xl/charts/chart2.xml"));
    assert!(names
        .iter()
        .any(|n| n == "xl/drawings/_rels/drawing1.xml.rels"));

    let drw_rels =
        String::from_utf8(read_zip_entry(&xlsx, "xl/drawings/_rels/drawing1.xml.rels")).unwrap();
    assert!(drw_rels.contains("relationships/chart"));
    assert!(drw_rels.contains("../charts/chart1.xml"));
    assert!(drw_rels.contains("../charts/chart2.xml"));

    let drw_xml = String::from_utf8(read_zip_entry(&xlsx, "xl/drawings/drawing1.xml")).unwrap();
    assert!(drw_xml.contains("<xdr:graphicFrame"));
    assert!(drw_xml.contains("<c:chart"));

    let ct_xml = String::from_utf8(read_zip_entry(&xlsx, "[Content_Types].xml")).unwrap();
    assert!(ct_xml.contains("/xl/charts/chart1.xml"));
    assert!(ct_xml.contains("application/vnd.openxmlformats-officedocument.drawingml.chart+xml"));

    let c1_xml = String::from_utf8(read_zip_entry(&xlsx, "xl/charts/chart1.xml")).unwrap();
    assert!(c1_xml.contains("<c:barChart>"));
    assert!(c1_xml.contains("<c:lineChart>"));
    assert!(c1_xml.contains("<c:trendline>"));
    assert!(c1_xml.contains("<c:numCache>"));
    assert!(c1_xml.contains("<c:strCache>"));

    // Reload and check full parity
    let mut rt = read_xlsx_bytes(&xlsx).unwrap();
    assert_eq!(rt.charts().len(), 2);
    let rt_combo = &rt.charts()[0];
    assert_eq!(rt_combo.title.as_deref(), Some("Rev & Margin"));
    assert_eq!(rt_combo.legend_pos, ChartLegendPos::Bottom);
    assert_eq!(rt_combo.display_blanks_as, ChartDisplayBlanksAs::Zero);
    assert_eq!(rt_combo.series.len(), 2);
    assert_eq!(
        rt_combo.series[0].chart_type,
        Some(ChartType::ColumnClustered)
    );
    assert_eq!(rt_combo.series[0].axis_group, ChartAxisGroup::Primary);
    assert_eq!(rt_combo.series[0].trendlines.len(), 1);
    assert_eq!(
        rt_combo.series[0].trendlines[0].trend_type,
        ChartTrendlineType::Polynomial
    );
    assert_eq!(rt_combo.series[0].trendlines[0].order, 2);
    assert_eq!(rt_combo.series[1].chart_type, Some(ChartType::LineMarkers));
    assert_eq!(rt_combo.series[1].axis_group, ChartAxisGroup::Secondary);
    assert!(rt_combo.secondary_y_axis.is_some());
    assert_eq!(
        rt_combo.secondary_y_axis.as_ref().unwrap().title.as_deref(),
        Some("Margin %")
    );
    assert_eq!(rt.charts()[1].chart_type, ChartType::PieExploded);

    // Delete Chart 2 -> re-save -> stale xl/charts/chart2.xml is gone!
    let mut h2 = CommandHistory::new();
    let cid2 = rt.charts()[1].id;
    h2.execute(Box::new(DeleteChartCommand::new(cid2)), &mut rt)
        .unwrap();
    let cleaned1 = write_xlsx_bytes(&rt).unwrap();
    let cleaned1_names = zip_entry_names(&cleaned1);
    assert!(cleaned1_names.iter().any(|n| n == "xl/charts/chart1.xml"));
    assert!(!cleaned1_names.iter().any(|n| n == "xl/charts/chart2.xml"));
    let cleaned1_ct = String::from_utf8(read_zip_entry(&cleaned1, "[Content_Types].xml")).unwrap();
    assert!(!cleaned1_ct.contains("chart2.xml"));

    // Delete Chart 1 too -> all charts & drawings gone!
    let cid1 = rt.charts()[0].id;
    h2.execute(Box::new(DeleteChartCommand::new(cid1)), &mut rt)
        .unwrap();
    let cleaned2 = write_xlsx_bytes(&rt).unwrap();
    let cleaned2_names = zip_entry_names(&cleaned2);
    assert!(!cleaned2_names.iter().any(|n| n.starts_with("xl/charts/")));
    assert!(!cleaned2_names.iter().any(|n| n.starts_with("xl/drawings/")));
    let cleaned2_ct = String::from_utf8(read_zip_entry(&cleaned2, "[Content_Types].xml")).unwrap();
    assert!(!cleaned2_ct.contains("chart1.xml"));
}

#[test]
fn test_xy_scatter_axes_subtypes_colors_and_numlit_roundtrip() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{
        evaluate_chart_snapshot, ChartAxisGroup, ChartAxisSpec, ChartAxisType, ChartSeries,
        ChartSpec, ChartType,
    };

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let anchor = AnchorKind::OneCell {
        from: AnchorPoint::default(),
        width_emu: 3_000_000,
        height_emu: 2_000_000,
    };

    // 1. Single-axis XYScatter with literal numeric X (<c:numLit>), explicit axis titles/bounds, and color_rgb
    let mut s1 = ChartSpec::new("Sheet1", ChartType::XYScatter);
    s1.x_axis.title = Some("Time (s)".to_string());
    s1.x_axis.min = Some(0.0);
    s1.x_axis.max = Some(10.0);
    s1.y_axis.title = Some("Voltage (V)".to_string());
    s1.y_axis.min = Some(-5.0);
    s1.y_axis.max = Some(5.0);
    s1.series.push(ChartSeries {
        name: Some("Signal".to_string()),
        color_rgb: Some(0xE11D48),
        cached_categories: vec!["1.5".to_string(), "3.25".to_string(), "6.0".to_string()],
        cached_values: vec![Some(2.0), Some(4.5), Some(-1.0)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", s1, anchor.clone())),
            &mut wb,
        )
        .unwrap();
    let s1_id = wb.charts()[0].id;
    let s1_snap_pre = evaluate_chart_snapshot(&wb, s1_id).unwrap();
    assert_eq!(
        s1_snap_pre.series[0].x_values,
        vec![Some(1.5), Some(3.25), Some(6.0)]
    );
    assert!(!s1_snap_pre.has_secondary_axis);

    // 2. Secondary-axis XYScatter with all 4 axes populated
    let mut s2 = ChartSpec::new("Sheet1", ChartType::XYScatterLines);
    s2.x_axis.title = Some("Primary X".to_string());
    s2.y_axis.title = Some("Primary Y".to_string());
    s2.secondary_x_axis = Some(ChartAxisSpec {
        axis_type: ChartAxisType::Value,
        axis_group: ChartAxisGroup::Secondary,
        title: Some("Secondary X".to_string()),
        min: Some(100.0),
        max: Some(200.0),
        ..Default::default()
    });
    s2.secondary_y_axis = Some(ChartAxisSpec {
        axis_type: ChartAxisType::Value,
        axis_group: ChartAxisGroup::Secondary,
        title: Some("Secondary Y".to_string()),
        min: Some(0.0),
        max: Some(1.0),
        ..Default::default()
    });
    s2.series.push(ChartSeries {
        name: Some("Pri".to_string()),
        axis_group: ChartAxisGroup::Primary,
        chart_type: Some(ChartType::XYScatterLines),
        color_rgb: Some(0x112233),
        cached_categories: vec!["1".into(), "2".into()],
        cached_values: vec![Some(10.0), Some(20.0)],
        ..Default::default()
    });
    s2.series.push(ChartSeries {
        name: Some("Sec".to_string()),
        axis_group: ChartAxisGroup::Secondary,
        chart_type: Some(ChartType::XYScatterSmooth),
        color_rgb: Some(0x445566),
        cached_categories: vec!["120".into(), "180".into()],
        cached_values: vec![Some(0.2), Some(0.8)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", s2, anchor.clone())),
            &mut wb,
        )
        .unwrap();

    // 3. All 5 XYScatter subtypes (including empty-series round-trip) + horizontal bar combo
    let scatter_subtypes = [
        ChartType::XYScatter,
        ChartType::XYScatterLines,
        ChartType::XYScatterLinesNoMarkers,
        ChartType::XYScatterSmooth,
        ChartType::XYScatterSmoothNoMarkers,
    ];
    for &st in &scatter_subtypes {
        let empty_ch = ChartSpec::new("Sheet1", st);
        history
            .execute(
                Box::new(CreateChartCommand::new("Sheet1", empty_ch, anchor.clone())),
                &mut wb,
            )
            .unwrap();

        let mut pop_ch = ChartSpec::new("Sheet1", st);
        pop_ch.series.push(ChartSeries {
            name: Some(st.as_str().to_string()),
            color_rgb: Some(0x2563EB),
            cached_categories: vec!["1".into(), "2".into()],
            cached_values: vec![Some(5.0), Some(8.0)],
            ..Default::default()
        });
        history
            .execute(
                Box::new(CreateChartCommand::new("Sheet1", pop_ch, anchor.clone())),
                &mut wb,
            )
            .unwrap();
    }

    let mut hbar_combo = ChartSpec::new("Sheet1", ChartType::BarClustered);
    hbar_combo.x_axis.title = Some("Category Y-vert".to_string());
    hbar_combo.y_axis.title = Some("Value X-horiz".to_string());
    hbar_combo.secondary_x_axis = Some(ChartAxisSpec {
        axis_type: ChartAxisType::Category,
        axis_group: ChartAxisGroup::Secondary,
        title: Some("Sec Cat".to_string()),
        ..Default::default()
    });
    hbar_combo.secondary_y_axis = Some(ChartAxisSpec {
        axis_type: ChartAxisType::Value,
        axis_group: ChartAxisGroup::Secondary,
        title: Some("Sec Val".to_string()),
        ..Default::default()
    });
    hbar_combo.series.push(ChartSeries {
        name: Some("Bars".to_string()),
        chart_type: Some(ChartType::BarClustered),
        axis_group: ChartAxisGroup::Primary,
        cached_categories: vec!["A".into(), "B".into()],
        cached_values: vec![Some(10.0), Some(20.0)],
        ..Default::default()
    });
    hbar_combo.series.push(ChartSeries {
        name: Some("SecLine".to_string()),
        chart_type: Some(ChartType::LineMarkers),
        axis_group: ChartAxisGroup::Secondary,
        cached_categories: vec!["A".into(), "B".into()],
        cached_values: vec![Some(1.0), Some(2.0)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", hbar_combo, anchor)),
            &mut wb,
        )
        .unwrap();

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let c1_xml = String::from_utf8(read_zip_entry(&xlsx, "xl/charts/chart1.xml")).unwrap();
    assert!(c1_xml.contains("<c:scatterStyle val=\"marker\"/>"));
    assert!(c1_xml.contains("<c:numLit>"));
    assert!(c1_xml.contains("val=\"E11D48\""));

    let rt = read_xlsx_bytes(&xlsx).unwrap();
    let rt_s1 = &rt.charts()[0];
    assert_eq!(rt_s1.chart_type, ChartType::XYScatter);
    assert!(!rt_s1.has_secondary_axis());
    assert!(rt_s1.secondary_x_axis.is_none());
    assert!(rt_s1.secondary_y_axis.is_none());
    assert_eq!(rt_s1.x_axis.axis_type, ChartAxisType::Value);
    assert_eq!(rt_s1.x_axis.title.as_deref(), Some("Time (s)"));
    assert_eq!(rt_s1.x_axis.min, Some(0.0));
    assert_eq!(rt_s1.x_axis.max, Some(10.0));
    assert_eq!(rt_s1.y_axis.axis_type, ChartAxisType::Value);
    assert_eq!(rt_s1.y_axis.title.as_deref(), Some("Voltage (V)"));
    assert_eq!(rt_s1.y_axis.min, Some(-5.0));
    assert_eq!(rt_s1.y_axis.max, Some(5.0));
    assert_eq!(rt_s1.series[0].color_rgb, Some(0xE11D48));
    let s1_snap_post = evaluate_chart_snapshot(&rt, rt_s1.id).unwrap();
    assert_eq!(
        s1_snap_post.series[0].x_values,
        vec![Some(1.5), Some(3.25), Some(6.0)]
    );

    let rt_s2 = &rt.charts()[1];
    assert!(rt_s2.has_secondary_axis());
    assert_eq!(rt_s2.x_axis.axis_type, ChartAxisType::Value);
    assert_eq!(rt_s2.x_axis.title.as_deref(), Some("Primary X"));
    assert_eq!(rt_s2.y_axis.title.as_deref(), Some("Primary Y"));
    let sx2 = rt_s2.secondary_x_axis.as_ref().unwrap();
    let sy2 = rt_s2.secondary_y_axis.as_ref().unwrap();
    assert_eq!(sx2.axis_type, ChartAxisType::Value);
    assert_eq!(sx2.title.as_deref(), Some("Secondary X"));
    assert_eq!(sx2.min, Some(100.0));
    assert_eq!(sx2.max, Some(200.0));
    assert_eq!(sy2.axis_type, ChartAxisType::Value);
    assert_eq!(sy2.title.as_deref(), Some("Secondary Y"));
    assert_eq!(rt_s2.series[0].color_rgb, Some(0x112233));
    assert_eq!(rt_s2.series[1].color_rgb, Some(0x445566));

    for (idx, &expected) in scatter_subtypes.iter().enumerate() {
        let base = 2 + idx * 2;
        assert_eq!(rt.charts()[base].chart_type, expected);
        assert!(rt.charts()[base].series.is_empty());
        assert_eq!(rt.charts()[base + 1].chart_type, expected);
        assert_eq!(rt.charts()[base + 1].series[0].color_rgb, Some(0x2563EB));
    }

    let rt_hbar = rt.charts().last().unwrap();
    assert_eq!(rt_hbar.chart_type, ChartType::BarClustered);
    assert!(rt_hbar.has_secondary_axis());
    assert_eq!(rt_hbar.x_axis.axis_type, ChartAxisType::Category);
    assert_eq!(rt_hbar.x_axis.title.as_deref(), Some("Category Y-vert"));
    assert_eq!(rt_hbar.y_axis.axis_type, ChartAxisType::Value);
    assert_eq!(rt_hbar.y_axis.title.as_deref(), Some("Value X-horiz"));
    assert_eq!(
        rt_hbar.secondary_x_axis.as_ref().unwrap().title.as_deref(),
        Some("Sec Cat")
    );
    assert_eq!(
        rt_hbar.secondary_y_axis.as_ref().unwrap().title.as_deref(),
        Some("Sec Val")
    );
}

#[test]
fn test_ooxml_dpt_idx_combo_waterfall_and_rich_text_escapes() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{ChartAxisGroup, ChartSeries, ChartSpec, ChartType};

    // 1. Combo chart with Waterfall at series index 1 & 2 (p_idx > 0) + rich text escaping/spaces
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let mut combo_wf = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    combo_wf.title = Some("  Sales _x1234_  \n  Q1  Q2  ".to_string());
    combo_wf.series.push(ChartSeries {
        name: Some("Base".to_string()),
        chart_type: Some(ChartType::ColumnClustered),
        axis_group: ChartAxisGroup::Primary,
        cached_categories: vec!["A".into(), "B".into(), "Total".into()],
        cached_values: vec![Some(10.0), Some(20.0), Some(30.0)],
        ..Default::default()
    });
    combo_wf.series.push(ChartSeries {
        name: Some("Bridge1".to_string()),
        chart_type: Some(ChartType::Waterfall),
        axis_group: ChartAxisGroup::Primary,
        waterfall_totals: vec![2],
        cached_categories: vec!["A".into(), "B".into(), "Total".into()],
        cached_values: vec![Some(10.0), Some(20.0), Some(30.0)],
        ..Default::default()
    });
    combo_wf.series.push(ChartSeries {
        name: Some("BridgeAuto".to_string()),
        chart_type: Some(ChartType::Waterfall),
        axis_group: ChartAxisGroup::Secondary,
        waterfall_totals: vec![],
        cached_categories: vec!["A".into(), "B".into(), "Total".into()],
        cached_values: vec![Some(5.0), Some(7.0), Some(12.0)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                combo_wf,
                AnchorKind::OneCell {
                    from: AnchorPoint::default(),
                    width_emu: 3_000_000,
                    height_emu: 2_000_000,
                },
            )),
            &mut wb,
        )
        .unwrap();

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let chart_xml_str = String::from_utf8(read_zip_entry(&xlsx, "xl/charts/chart1.xml")).unwrap();
    assert!(chart_xml_str.contains("xml:space=\"preserve\""));
    assert!(chart_xml_str.contains("waterfallSeriesIndices=\"1,2\""));

    let rt = read_xlsx_bytes(&xlsx).unwrap();
    let rt_ch = &rt.charts()[0];
    assert_eq!(
        rt_ch.title.as_deref(),
        Some("  Sales _x1234_  \n  Q1  Q2  ")
    );
    assert_eq!(rt_ch.series.len(), 3);
    assert_eq!(rt_ch.series[0].chart_type, Some(ChartType::ColumnClustered));
    assert_eq!(rt_ch.series[1].chart_type, Some(ChartType::Waterfall));
    assert_eq!(rt_ch.series[1].waterfall_totals, vec![2]);
    assert_eq!(rt_ch.series[2].chart_type, Some(ChartType::Waterfall));
    assert_eq!(rt_ch.series[2].axis_group, ChartAxisGroup::Secondary);

    // 2. Hand-built chart XML with <c:dPt><c:idx val="99"> + single-plot axPos="r"/"t" + <a:t>_x000A_</a:t>
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sh_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData/><drawing r:id="rId1"/>
</worksheet>"#;
    let drw_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>"#;
    let drw_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="1000000" cy="1000000"/>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></xdr:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>
      </a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>"#;
    let hand_chart = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>LineA_x000A_LineB_x005F_x1234_</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/><c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="1"/><c:order val="1"/><c:tx><c:v>Second</c:v></c:tx>
          <c:dPt><c:idx val="99"/><c:spPr><a:solidFill><a:srgbClr val="ABCDEF"/></a:solidFill></c:spPr></c:dPt>
          <c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>Total</c:v></c:pt></c:strLit></c:cat>
          <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>10</c:v></c:pt></c:numLit></c:val>
        </c:ser>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/><c:tx><c:v>First</c:v></c:tx>
          <c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>Total</c:v></c:pt></c:strLit></c:cat>
          <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt></c:numLit></c:val>
        </c:ser>
        <c:axId val="10"/><c:axId val="20"/>
      </c:barChart>
      <c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="t"/><c:crossAx val="20"/></c:catAx>
      <c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/><c:crossAx val="10"/></c:valAx>
    </c:plotArea>
  </c:chart>
  <c:extLst><c:ext uri="{784B6E1C-5E48-4C3B-9C4D-1A2B3C4D5E6F}" xmlns:hms="urn:hms-ecell:chart">
    <hms:chartMeta chartType="waterfall" rowCol="columns" waterfallSeriesIndices="1">
      <hms:waterfallSeries idx="1" totals="1"/>
    </hms:chartMeta>
  </c:ext></c:extLst>
</c:chartSpace>"#;

    let z = build_zip(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sh_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sh_rels),
        ("xl/drawings/drawing1.xml", drw_xml),
        ("xl/drawings/_rels/drawing1.xml.rels", drw_rels),
        ("xl/charts/chart1.xml", hand_chart),
    ]);

    let rt_hand = read_xlsx_bytes(&z).unwrap();
    let ch = &rt_hand.charts()[0];
    assert_eq!(ch.title.as_deref(), Some("LineA\nLineB_x1234_"));
    assert!(!ch.has_secondary_axis());
    assert_eq!(ch.series.len(), 2);
    assert_eq!(ch.series[0].name.as_deref(), Some("First"));
    assert_eq!(ch.series[1].name.as_deref(), Some("Second"));
    assert_eq!(ch.series[1].waterfall_totals, vec![1]);
    assert_eq!(ch.series[1].color_rgb, None);
}

#[test]
fn test_trendlines_edge_cases_and_snapshot_axis_bounds() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{
        compute_trendline, evaluate_chart_snapshot, ChartAxisGroup, ChartSeries, ChartSpec,
        ChartTrendline, ChartTrendlineType, ChartType,
    };

    // 1. Exponential with non-positive intercept -> validate fails AND compute_trendline returns None
    for bad_ic in [0.0, -2.0] {
        let tl = ChartTrendline {
            trend_type: ChartTrendlineType::Exponential,
            intercept: Some(bad_ic),
            ..Default::default()
        };
        assert!(tl.validate().is_err());
        let pts = vec![(1.0, 2.0), (2.0, 4.0), (3.0, 8.0)];
        assert!(compute_trendline(&tl, &pts).is_none());
    }

    // 2. Non-positive x / y domains
    let neg_y = vec![(1.0, -2.0), (2.0, 0.0), (3.0, -5.0)];
    assert!(compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Exponential,
            ..Default::default()
        },
        &neg_y,
    )
    .is_none());

    let neg_x = vec![(-3.0, 1.0), (0.0, 2.0), (-1.0, 3.0)];
    assert!(compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Logarithmic,
            ..Default::default()
        },
        &neg_x,
    )
    .is_none());
    assert!(compute_trendline(
        &ChartTrendline {
            trend_type: ChartTrendlineType::Power,
            ..Default::default()
        },
        &neg_x,
    )
    .is_none());

    // 3. Constant y (SS_tot = 0) across regression types -> finite coefficients and R^2 == 1.0
    let const_pts = vec![(1.0, 7.0), (2.0, 7.0), (3.0, 7.0), (4.0, 7.0)];
    for kind in [
        ChartTrendlineType::Linear,
        ChartTrendlineType::Polynomial,
        ChartTrendlineType::Exponential,
        ChartTrendlineType::Logarithmic,
        ChartTrendlineType::Power,
    ] {
        let res = compute_trendline(
            &ChartTrendline {
                trend_type: kind,
                order: 2,
                ..Default::default()
            },
            &const_pts,
        )
        .unwrap();
        // Binary-verified against CHART.DLL 0x10425c10/0x10428985 & Excel 16 COM
        // (`fx_trend_lin_const_na_r2`): constant-y variance S_yy == 0 yields R^2 = None (`R² = #N/A`).
        assert_eq!(res.r_squared, None);
        assert_eq!(res.r_squared_text, "R\u{00b2} = #N/A");
        assert!(res.coefficients.iter().all(|c| c.is_finite()));
    }

    // 4. Snapshot axis bounds edge cases
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let anchor = AnchorKind::OneCell {
        from: AnchorPoint::default(),
        width_emu: 3_000_000,
        height_emu: 2_000_000,
    };

    // 4a. Zero-span scatter X (5.0, 5.0) + single-sided explicit min > data_max on Y
    let mut z_scatter = ChartSpec::new("Sheet1", ChartType::XYScatter);
    z_scatter.y_axis.min = Some(100.0);
    z_scatter.series.push(ChartSeries {
        name: Some("ZeroSpan".to_string()),
        cached_categories: vec!["5.0".into(), "5.0".into()],
        cached_values: vec![Some(10.0), Some(20.0)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", z_scatter, anchor.clone())),
            &mut wb,
        )
        .unwrap();
    let z_snap = evaluate_chart_snapshot(&wb, wb.charts()[0].id).unwrap();
    // CHART.DLL 0x1012e930 equal-positive [5.0, 5.0] -> [0.0, 6.0] (major=1.0)
    assert_eq!(z_snap.x_axis.auto_min, 0.0);
    assert_eq!(z_snap.x_axis.auto_max, 6.0);
    assert!(z_snap.y_axis.auto_min <= z_snap.y_axis.auto_max);
    assert_eq!(z_snap.y_axis.auto_min, 100.0);
    assert!(z_snap.y_axis.auto_max > 100.0);

    // 4b. Non-scatter explicit x_axis min/max + single-sided max < data_min on Y
    let mut col_ch = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    col_ch.x_axis.min = Some(1.0);
    col_ch.x_axis.max = Some(3.0);
    col_ch.y_axis.max = Some(-50.0);
    col_ch.series.push(ChartSeries {
        name: Some("Cols".to_string()),
        cached_categories: vec!["A".into(), "B".into(), "C".into(), "D".into()],
        cached_values: vec![Some(10.0), Some(20.0), Some(30.0), Some(40.0)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", col_ch, anchor.clone())),
            &mut wb,
        )
        .unwrap();
    let col_snap = evaluate_chart_snapshot(&wb, wb.charts()[1].id).unwrap();
    assert_eq!(col_snap.x_axis.auto_min, 1.0);
    assert_eq!(col_snap.x_axis.auto_max, 3.0);
    assert!(col_snap.y_axis.auto_min < col_snap.y_axis.auto_max);
    assert_eq!(col_snap.y_axis.auto_max, -50.0);

    // 4c. Combo chart with non-scatter top-level chart_type containing an XYScatter series -> numeric x_min/x_max
    let mut combo_sc = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    combo_sc.series.push(ChartSeries {
        name: Some("Cols".to_string()),
        chart_type: Some(ChartType::ColumnClustered),
        axis_group: ChartAxisGroup::Primary,
        cached_categories: vec!["Jan".into(), "Feb".into()],
        cached_values: vec![Some(10.0), Some(20.0)],
        ..Default::default()
    });
    combo_sc.series.push(ChartSeries {
        name: Some("Pts".to_string()),
        chart_type: Some(ChartType::XYScatter),
        axis_group: ChartAxisGroup::Primary,
        cached_categories: vec!["12.0".into(), "36.0".into()],
        cached_values: vec![Some(15.0), Some(25.0)],
        ..Default::default()
    });
    history
        .execute(
            Box::new(CreateChartCommand::new("Sheet1", combo_sc, anchor)),
            &mut wb,
        )
        .unwrap();
    let combo_snap = evaluate_chart_snapshot(&wb, wb.charts()[2].id).unwrap();
    // CHART.DLL 0x1012e930: [12.0, 36.0] (12/36 < 5/6 -> anchor 0.0, 5% pad -> 37.8 -> snap 40.0)
    assert_eq!(combo_snap.x_axis.auto_min, 0.0);
    assert_eq!(combo_snap.x_axis.auto_max, 40.0);
}

#[test]
fn test_unmanaged_chart_and_colors_style_parts_preserved_when_adding_managed_chart() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{ChartSeries, ChartSpec, ChartType};

    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/charts/colors1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/>
  <Override PartName="/xl/charts/style1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartStyle+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sh_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData/><drawing r:id="rId1"/>
</worksheet>"#;
    let drw_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>"#;
    let drw_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Unmanaged Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></xdr:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
        <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>
      </a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#;
    let chart1_xml =
        b"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>";
    let chart1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/>
</Relationships>"#;
    let colors1_xml = b"<cs:colorStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" id=\"10\"/>";
    let style1_xml = b"<cs:chartStyle xmlns:cs=\"http://schemas.microsoft.com/office/drawing/2012/chartStyle\" id=\"201\"/>";

    let z = build_zip(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sh_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sh_rels),
        ("xl/drawings/drawing1.xml", drw_xml),
        ("xl/drawings/_rels/drawing1.xml.rels", drw_rels),
        ("xl/charts/chart1.xml", chart1_xml),
        ("xl/charts/_rels/chart1.xml.rels", chart1_rels),
        ("xl/charts/colors1.xml", colors1_xml),
        ("xl/charts/style1.xml", style1_xml),
    ]);

    let mut wb = read_xlsx_bytes(&z).unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().drawings().len(), 1);
    assert!(wb.charts().is_empty());

    let mut managed = ChartSpec::new("Sheet1", ChartType::ColumnClustered);
    managed.title = Some("Managed Chart 2".to_string());
    managed.series.push(ChartSeries {
        name: Some("S1".to_string()),
        cached_categories: vec!["A".into(), "B".into()],
        cached_values: vec![Some(10.0), Some(20.0)],
        ..Default::default()
    });
    let mut history = CommandHistory::new();
    history
        .execute(
            Box::new(CreateChartCommand::new(
                "Sheet1",
                managed,
                AnchorKind::OneCell {
                    from: AnchorPoint {
                        col: 4,
                        col_off_emu: 0,
                        row: 0,
                        row_off_emu: 0,
                    },
                    width_emu: 2_000_000,
                    height_emu: 1_500_000,
                },
            )),
            &mut wb,
        )
        .unwrap();

    let out = write_xlsx_bytes(&wb).unwrap();
    let names = zip_entry_names(&out);
    assert!(names.iter().any(|n| n == "xl/charts/chart1.xml"));
    assert!(names.iter().any(|n| n == "xl/charts/chart2.xml"));
    assert_eq!(read_zip_entry(&out, "xl/charts/chart1.xml"), chart1_xml);
    assert_eq!(
        read_zip_entry(&out, "xl/charts/_rels/chart1.xml.rels"),
        chart1_rels
    );
    assert_eq!(read_zip_entry(&out, "xl/charts/colors1.xml"), colors1_xml);
    assert_eq!(read_zip_entry(&out, "xl/charts/style1.xml"), style1_xml);

    let out_ct = String::from_utf8(read_zip_entry(&out, "[Content_Types].xml")).unwrap();
    assert!(out_ct.contains("/xl/charts/chart1.xml"));
    assert!(out_ct.contains("/xl/charts/chart2.xml"));
    assert!(out_ct.contains("/xl/charts/colors1.xml"));
    assert!(out_ct.contains("/xl/charts/style1.xml"));

    let rt = read_xlsx_bytes(&out).unwrap();
    assert_eq!(rt.sheet("Sheet1").unwrap().drawings().len(), 2);
    assert_eq!(rt.charts().len(), 1);
    assert_eq!(rt.charts()[0].title.as_deref(), Some("Managed Chart 2"));
}

#[test]
fn test_loaded_comment_vml_purged_when_all_comments_deleted() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(SetCommentCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellComment {
                author: Some("Tester".to_string()),
                text: "Initial note".to_string(),
            },
        )),
        &mut wb,
    )
    .unwrap();

    let saved = write_xlsx_bytes(&wb).unwrap();
    let saved_names = zip_entry_names(&saved);
    assert!(saved_names.iter().any(|n| n.ends_with(".vml")));

    let mut loaded = read_xlsx_bytes(&saved).unwrap();
    let mut hist2 = CommandHistory::new();
    hist2
        .execute(
            Box::new(DeleteCommentCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
            )),
            &mut loaded,
        )
        .unwrap();

    let out = write_xlsx_bytes(&loaded).unwrap();
    let out_names = zip_entry_names(&out);
    assert!(!out_names.iter().any(|n| n.ends_with(".vml")));
    assert!(!out_names.iter().any(|n| n.contains("comments")));
    let out_sh = String::from_utf8(read_zip_entry(&out, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(!out_sh.contains("<legacyDrawing"));
    if out_names
        .iter()
        .any(|n| n == "xl/worksheets/_rels/sheet1.xml.rels")
    {
        let out_rels =
            String::from_utf8(read_zip_entry(&out, "xl/worksheets/_rels/sheet1.xml.rels")).unwrap();
        assert!(!out_rels.contains("vmlDrawing"));
    }
    let out_ct = String::from_utf8(read_zip_entry(&out, "[Content_Types].xml")).unwrap();
    assert!(!out_ct.contains("Extension=\"vml\""));

    let rt = read_xlsx_bytes(&out).unwrap();
    assert!(rt.sheet("Sheet1").unwrap().comments().is_empty());
}

#[test]
fn test_loaded_comment_vml_regenerated_when_comment_edited_or_added() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(SetCommentCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellComment {
                author: Some("A".to_string()),
                text: "First".to_string(),
            },
        )),
        &mut wb,
    )
    .unwrap();

    let saved = write_xlsx_bytes(&wb).unwrap();
    let mut loaded = read_xlsx_bytes(&saved).unwrap();
    let mut hist2 = CommandHistory::new();
    hist2
        .execute(
            Box::new(SetCommentCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellComment {
                    author: Some("A".to_string()),
                    text: "Updated".to_string(),
                },
            )),
            &mut loaded,
        )
        .unwrap();
    hist2
        .execute(
            Box::new(SetCommentCommand::new(
                "Sheet1",
                CellCoord::new(2, 2).unwrap(),
                CellComment {
                    author: Some("B".to_string()),
                    text: "Added C3".to_string(),
                },
            )),
            &mut loaded,
        )
        .unwrap();

    let out = write_xlsx_bytes(&loaded).unwrap();
    let vml_name = zip_entry_names(&out)
        .into_iter()
        .find(|n| n.ends_with(".vml"))
        .expect("vmlDrawing present");
    let vml = String::from_utf8(read_zip_entry(&out, &vml_name)).unwrap();
    assert!(vml.contains("<x:Row>0</x:Row>"));
    assert!(vml.contains("<x:Column>0</x:Column>"));
    assert!(vml.contains("<x:Row>2</x:Row>"));
    assert!(vml.contains("<x:Column>2</x:Column>"));

    let rt = read_xlsx_bytes(&out).unwrap();
    assert_eq!(
        rt.get_cell_comment("Sheet1", 0, 0).unwrap().as_deref(),
        Some("Updated")
    );
    assert_eq!(
        rt.get_cell_comment("Sheet1", 2, 2).unwrap().as_deref(),
        Some("Added C3")
    );
}

#[test]
fn test_mixed_formcontrol_and_note_vml_lifecycle() {
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sh_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>
</Relationships>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <legacyDrawing r:id="rId1"/>
</worksheet>"#;
    let comments_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <authors><author>Auth</author></authors>
  <commentList><comment ref="A1" authorId="0"><text><t>Old Note</t></text></comment></commentList>
</comments>"#;
    let mixed_vml = br##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
 <v:shapetype id="_x0000_t201" coordsize="21600,21600" o:spt="201"/>
 <v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"/>
 <v:shape id="_x0000_s1025" type="#_x0000_t201">
  <v:textbox><div>Button 1</div></v:textbox>
  <x:ClientData ObjectType="Button"><x:Anchor>2, 0, 0, 0, 3, 0, 1, 0</x:Anchor></x:ClientData>
 </v:shape>
 <v:shape id="_x0000_s1026" type="#_x0000_t202">
  <v:textbox><div><font>Old</font><br/>Note</div></v:textbox>
  <x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData>
 </v:shape>
</xml>"##;

    let z = build_zip(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sh_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sh_rels),
        ("xl/comments1.xml", comments_xml),
        ("xl/drawings/vmlDrawing1.vml", mixed_vml),
    ]);

    // Case 1: Deleting all comments strips Note shape while keeping Button FormControl VML
    let mut wb_del = read_xlsx_bytes(&z).unwrap();
    wb_del.set_cell_comment("Sheet1", 0, 0, None).unwrap();
    let out_del = write_xlsx_bytes(&wb_del).unwrap();
    let vml_del =
        String::from_utf8(read_zip_entry(&out_del, "xl/drawings/vmlDrawing1.vml")).unwrap();
    assert!(vml_del.contains("ObjectType=\"Button\""));
    assert!(!vml_del.contains("ObjectType=\"Note\""));
    let sh_del = String::from_utf8(read_zip_entry(&out_del, "xl/worksheets/sheet1.xml")).unwrap();
    assert!(sh_del.contains("<legacyDrawing r:id=\""));

    // Case 2: Adding a comment on mixed workbook preserves Button AND adds Note shape at B2
    let mut wb_add = read_xlsx_bytes(&z).unwrap();
    wb_add
        .set_cell_comment(
            "Sheet1",
            1,
            1,
            Some(CellComment {
                author: Some("Auth".to_string()),
                text: "B2 Note".to_string(),
            }),
        )
        .unwrap();
    let out_add = write_xlsx_bytes(&wb_add).unwrap();
    let vml_add =
        String::from_utf8(read_zip_entry(&out_add, "xl/drawings/vmlDrawing1.vml")).unwrap();
    assert!(vml_add.contains("ObjectType=\"Button\""));
    assert!(vml_add.contains("ObjectType=\"Note\""));
    assert!(vml_add.contains("<x:Row>1</x:Row>"));
    assert!(vml_add.contains("<x:Column>1</x:Column>"));
}

#[test]
fn test_resize_axis_range_preserves_pinned_two_cell_and_inverse_anchors_with_bands() {
    use hms_excel_core::commands::ResizeAxisRangeCommand;
    use hms_excel_core::grid::{anchor_point_to_px, px_to_anchor_point};

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let move_two = DrawingObject {
        source: None,
        id: 0,
        name: "BandPinned".to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: 0,
                row: 1,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 3,
                col_off_emu: 0,
                row: 3,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::Move,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::Shape {
            preset: ShapePreset::Rect,
            text: "MoveBand".to_string(),
            style: ShapeStyle::default(),
        },
    };
    history
        .execute(
            Box::new(AddDrawingCommand::new("Sheet1", move_two)),
            &mut wb,
        )
        .unwrap();
    let id = wb.sheet("Sheet1").unwrap().drawings()[0].id;
    let before = wb
        .sheet("Sheet1")
        .unwrap()
        .resolve_drawing_rect_by_id(id, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT)
        .unwrap();

    // Wide col band (0..300) and wide row band (0..399) + pinned TwoCell size preservation
    history
        .execute(
            Box::new(ResizeAxisRangeCommand::col_width_range(
                "Sheet1",
                0,
                299,
                Some(100.0),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(ResizeAxisRangeCommand::row_height_range(
                "Sheet1",
                0,
                399,
                Some(50.0),
            )),
            &mut wb,
        )
        .unwrap();
    let resized = wb
        .sheet("Sheet1")
        .unwrap()
        .resolve_drawing_rect_by_id(id, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT)
        .unwrap();
    assert!(
        (resized.2 - before.2).abs() < 0.05,
        "width {} vs {}",
        resized.2,
        before.2
    );
    assert!(
        (resized.3 - before.3).abs() < 0.05,
        "height {} vs {}",
        resized.3,
        before.3
    );

    // Inverse px_to_anchor_point <-> anchor_point_to_px inside and past bands + hidden bands
    wb.set_rows_hidden_range("Sheet1", 10, 309, true).unwrap();
    wb.set_cols_hidden_range("Sheet1", 5, 274, true).unwrap();
    let ws = wb.sheet("Sheet1").unwrap();
    for (col, row) in [(2u16, 5u32), (280u16, 350u32), (320u16, 420u32)] {
        let pt = AnchorPoint {
            col,
            col_off_emu: 9525 * 7,
            row,
            row_off_emu: 9525 * 5,
        };
        let (x, y) = anchor_point_to_px(ws, &pt, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
        let back = px_to_anchor_point(ws, x, y, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
        assert_eq!(back.col, col);
        assert_eq!(back.row, row);
        assert!((back.col_off_emu - pt.col_off_emu).abs() <= 9525);
        assert!((back.row_off_emu - pt.row_off_emu).abs() <= 9525);
    }

    assert!(history.undo(&mut wb).unwrap());
    assert!(history.undo(&mut wb).unwrap());
    let undone = wb
        .sheet("Sheet1")
        .unwrap()
        .resolve_drawing_rect_by_id(id, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT)
        .unwrap();
    assert!((undone.2 - before.2).abs() < 1e-6);
    assert!((undone.3 - before.3).abs() < 1e-6);
}

#[test]
fn test_extended_and_3d_charts_eval_and_ooxml_roundtrip() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{
        create_chart_from_selection, evaluate_chart_snapshot, ChartSeries, ChartSpec, ChartType,
    };

    // 1. Enum typelib parity + flexible string parser
    let pairs = [
        (ChartType::Treemap, 117, "treemap"),
        (ChartType::Histogram, 118, "histogram"),
        (ChartType::Waterfall, 119, "waterfall"),
        (ChartType::Sunburst, 120, "sunburst"),
        (ChartType::BoxWhisker, 121, "xlBoxwhisker"),
        (ChartType::Pareto, 122, "pareto"),
        (ChartType::Funnel, 123, "funnel"),
        (ChartType::Column3D, -4100, "column_3d"),
        (ChartType::Column3DClustered, 54, "xl3DColumnClustered"),
        (ChartType::Column3DStacked, 55, "3d_column_stacked"),
        (ChartType::Column3DStacked100, 56, "column_3d_stacked_100"),
        (ChartType::Bar3DClustered, 60, "xl3DBarClustered"),
        (ChartType::Bar3DStacked, 61, "bar_3d_stacked"),
        (ChartType::Bar3DStacked100, 62, "bar_3d_stacked_100"),
        (ChartType::Pie3D, -4102, "3d_pie"),
        (ChartType::Pie3DExploded, 70, "xl3DPieExploded"),
    ];
    for (ct, code, alias) in pairs {
        assert_eq!(ct.to_typelib_i32(), code);
        assert_eq!(ChartType::from_typelib_i32(code), Some(ct));
        assert_eq!(ChartType::parse_flexible(alias).unwrap(), ct);
    }

    // 2. Histogram Sturges binning, Pareto descending cumulative %, BoxWhisker stats & outliers
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let samples = ["10", "12", "14", "15", "18", "19", "21", "45"]; // 45 is an upper outlier!
    for (r, v) in samples.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 0, "GrpA").unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, v).unwrap();
    }

    let anchor = AnchorKind::Absolute {
        x_emu: 0,
        y_emu: 0,
        width_emu: 3_000_000,
        height_emu: 2_000_000,
    };

    let mut ch_hist = ChartSpec::new("Sheet1", ChartType::Histogram);
    ch_hist.series.push(ChartSeries {
        name: Some("Scores".into()),
        values_formula: "Sheet1!$B$1:$B$8".into(),
        ..Default::default()
    });
    hist.execute(
        Box::new(CreateChartCommand::new("Sheet1", ch_hist, anchor.clone())),
        &mut wb,
    )
    .unwrap();
    let hist_id = wb.charts().last().unwrap().id;
    let snap_hist = evaluate_chart_snapshot(&wb, hist_id).unwrap();
    assert_eq!(snap_hist.chart_type, ChartType::Histogram);
    let total_count: usize = snap_hist.series[0]
        .histogram_bins
        .iter()
        .map(|b| b.count)
        .sum();
    assert_eq!(total_count, 8);
    assert!(snap_hist.series[0].histogram_bins.len() >= 3);

    let mut ch_box = ChartSpec::new("Sheet1", ChartType::BoxWhisker);
    ch_box.series.push(ChartSeries {
        name: Some("Dist".into()),
        categories_formula: Some("Sheet1!$A$1:$A$8".into()),
        values_formula: "Sheet1!$B$1:$B$8".into(),
        ..Default::default()
    });
    hist.execute(
        Box::new(CreateChartCommand::new("Sheet1", ch_box, anchor.clone())),
        &mut wb,
    )
    .unwrap();
    let box_id = wb.charts().last().unwrap().id;
    let snap_box = evaluate_chart_snapshot(&wb, box_id).unwrap();
    assert_eq!(snap_box.series[0].box_groups.len(), 1);
    let bg = &snap_box.series[0].box_groups[0];
    assert_eq!(bg.label, "GrpA");
    assert_eq!(bg.min, 10.0);
    assert_eq!(bg.max, 45.0);
    assert!(bg.outliers.contains(&45.0), "outliers: {:?}", bg.outliers);
    assert!(bg.whisker_high <= 21.0);

    // 3. Pareto & Treemap / Sunburst / Funnel & 3D Charts OOXML roundtrip
    let cat_rows = [
        ("Cat", "Val"),
        ("Beta", "30"),
        ("Alpha", "50"),
        ("Gamma", "20"),
    ];
    for (r, (c, v)) in cat_rows.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 3, c).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 4, v).unwrap();
    }
    let ch_par = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 3).unwrap(),
        CellCoord::new(3, 4).unwrap(),
        ChartType::Pareto,
        None,
        Some("Pareto Defects".into()),
        None,
    )
    .unwrap();
    hist.execute(
        Box::new(CreateChartCommand::new("Sheet1", ch_par, anchor.clone())),
        &mut wb,
    )
    .unwrap();
    let par_id = wb.charts().last().unwrap().id;
    let snap_par = evaluate_chart_snapshot(&wb, par_id).unwrap();
    assert_eq!(snap_par.series[0].pareto_points[0].category, "Alpha");
    assert!((snap_par.series[0].pareto_points[0].cumulative_pct - 50.0).abs() < 1e-6);
    assert_eq!(snap_par.series[0].pareto_points[1].category, "Beta");
    assert!((snap_par.series[0].pareto_points[1].cumulative_pct - 80.0).abs() < 1e-6);
    assert!((snap_par.series[0].pareto_points[2].cumulative_pct - 100.0).abs() < 1e-6);

    for ct in [
        ChartType::Treemap,
        ChartType::Sunburst,
        ChartType::Funnel,
        ChartType::Column3DClustered,
        ChartType::Bar3DStacked100,
        ChartType::Pie3DExploded,
    ] {
        let mut spec = create_chart_from_selection(
            &wb,
            "Sheet1",
            CellCoord::new(0, 3).unwrap(),
            CellCoord::new(3, 4).unwrap(),
            ct,
            None,
            Some(format!("Chart {ct:?}")),
            None,
        )
        .unwrap();
        spec.id = 0;
        hist.execute(
            Box::new(CreateChartCommand::new("Sheet1", spec, anchor.clone())),
            &mut wb,
        )
        .unwrap();
    }

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let loaded = read_xlsx_bytes(&bytes).unwrap();
    let loaded_types: Vec<ChartType> = loaded.charts().iter().map(|c| c.chart_type).collect();
    assert_eq!(
        loaded_types,
        vec![
            ChartType::Histogram,
            ChartType::BoxWhisker,
            ChartType::Pareto,
            ChartType::Treemap,
            ChartType::Sunburst,
            ChartType::Funnel,
            ChartType::Column3DClustered,
            ChartType::Bar3DStacked100,
            ChartType::Pie3DExploded,
        ]
    );
    // Verify 3D XML emits c:view3D and c:bar3DChart / c:pie3DChart
    let chart_xml_col3d =
        String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart7.xml")).unwrap();
    assert!(chart_xml_col3d.contains("<c:view3D>"));
    assert!(chart_xml_col3d.contains("<c:bar3DChart>"));
    let chart_xml_pie3d =
        String::from_utf8(read_zip_entry(&bytes, "xl/charts/chart9.xml")).unwrap();
    assert!(chart_xml_pie3d.contains("<c:view3D>"));
    assert!(chart_xml_pie3d.contains("<c:pie3DChart>"));
    assert!(chart_xml_pie3d.contains("<c:explosion val=\"25\"/>"));

    // 4. External Office 2016+ cx:chartSpace ChartEx parsing via read_xlsx_bytes
    let ct_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sh_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let sh_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData>
  <drawing r:id="rId1"/>
</worksheet>"#;
    let drw_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chartEx1.xml"/>
</Relationships>"#;
    let drw_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Sunburst 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></xdr:xfrm>
      <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">
        <cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>
      </a:graphicData></a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#;
    let cx_sample = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
  <cx:chartData>
    <cx:data id="0">
      <cx:strDim type="cat"><cx:lvl ptCount="2"><cx:pt idx="0">Q1</cx:pt><cx:pt idx="1">Q2</cx:pt></cx:lvl></cx:strDim>
      <cx:numDim type="val"><cx:lvl ptCount="2"><cx:pt idx="0">120</cx:pt><cx:pt idx="1">80</cx:pt></cx:lvl></cx:numDim>
    </cx:data>
  </cx:chartData>
  <cx:chart>
    <cx:title><cx:tx><cx:txData><cx:v>Hierarchy Rev</cx:v></cx:txData></cx:tx></cx:title>
    <cx:plotArea><cx:plotAreaRegion><cx:series layoutId="sunburst" dataId="0"/></cx:plotAreaRegion></cx:plotArea>
    <cx:legend pos="b"/>
  </cx:chart>
</cx:chartSpace>"#;
    let ex_zip = build_zip(&[
        ("[Content_Types].xml", ct_xml),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sh_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sh_rels),
        ("xl/drawings/drawing1.xml", drw_xml),
        ("xl/drawings/_rels/drawing1.xml.rels", drw_rels),
        ("xl/charts/chartEx1.xml", cx_sample),
    ]);
    let wb_ex = read_xlsx_bytes(&ex_zip).unwrap();
    assert_eq!(wb_ex.charts().len(), 1);
    let parsed_ex = &wb_ex.charts()[0];
    assert_eq!(parsed_ex.chart_type, ChartType::Sunburst);
    assert_eq!(parsed_ex.title.as_deref(), Some("Hierarchy Rev"));
    assert_eq!(parsed_ex.series[0].cached_categories, vec!["Q1", "Q2"]);
    assert_eq!(
        parsed_ex.series[0].cached_values,
        vec![Some(120.0), Some(80.0)]
    );
}

#[test]
fn test_form_controls_lifecycle_linked_cell_radio_group_and_vml_roundtrip() {
    use hms_excel_core::commands::ActivateFormControlCommand;
    use hms_excel_core::grid::{CellValue, DrawingUpdate, FormControlKind};

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // 1. Add CheckBox linked to A1, two OptionButtons linked to B1, and SpinButton linked to C1
    let mk_ctrl =
        |name: &str, ck: FormControlKind, label: &str, link: Option<&str>, r0: u32| DrawingObject {
            source: None,
            id: 0,
            name: name.to_string(),
            anchor: AnchorKind::TwoCell {
                from: AnchorPoint {
                    col: 1,
                    col_off_emu: 0,
                    row: r0,
                    row_off_emu: 0,
                },
                to: AnchorPoint {
                    col: 3,
                    col_off_emu: 0,
                    row: r0 + 1,
                    row_off_emu: 0,
                },
                edit_as: AnchorPlacement::MoveAndSize,
            },
            z_order: 0,
            rotation_deg: 0.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::FormControl {
                control_kind: ck,
                label: label.to_string(),
                macro_name: if ck == FormControlKind::Button {
                    Some("RunReport".to_string())
                } else {
                    None
                },
                linked_cell: link.map(|s| s.to_string()),
                checked: false,
                value: if ck == FormControlKind::SpinButton {
                    5
                } else {
                    0
                },
                min: 0,
                max: 20,
                step: 2,
                input_range: None,
            },
        };

    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl(
                    "ChkActive",
                    FormControlKind::CheckBox,
                    "Include Tax",
                    Some("$A$1"),
                    1,
                ),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl(
                    "OptMonthly",
                    FormControlKind::OptionButton,
                    "Monthly",
                    Some("B1"),
                    2,
                ),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl(
                    "OptYearly",
                    FormControlKind::OptionButton,
                    "Yearly",
                    Some("$B$1"),
                    3,
                ),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl("SpinQty", FormControlKind::SpinButton, "", Some("C1"), 4),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl("BtnGo", FormControlKind::Button, "Run Report", None, 5),
            )),
            &mut wb,
        )
        .unwrap();

    let ids: Vec<u32> = wb
        .sheet("Sheet1")
        .unwrap()
        .drawings()
        .iter()
        .map(|d| d.id)
        .collect();
    let (chk_id, _opt1_id, opt2_id, spin_id, btn_id) = (ids[0], ids[1], ids[2], ids[3], ids[4]);

    // CheckBox toggles checked=true and writes TRUE to A1
    history
        .execute(
            Box::new(ActivateFormControlCommand::new("Sheet1", chk_id, 1)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Bool(true)
    );

    // OptionButton #2 checks #2, unchecks #1, writes ordinal 2 into B1
    history
        .execute(
            Box::new(ActivateFormControlCommand::new("Sheet1", opt2_id, 1)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(2.0)
    );

    // SpinButton steps +1 * step(2) from 5 -> 7 and writes 7 into C1
    history
        .execute(
            Box::new(ActivateFormControlCommand::new("Sheet1", spin_id, 1)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(7.0)
    );

    // Update FormControl macro on Button cleanly
    history
        .execute(
            Box::new(UpdateDrawingCommand::patch(
                "Sheet1",
                btn_id,
                DrawingUpdate {
                    text: Some("Calculate!".to_string()),
                    macro_name: Some(Some("CalcAll".to_string())),
                    ..Default::default()
                },
            )),
            &mut wb,
        )
        .unwrap();

    // OOXML roundtrip emits VML (not DrawingML!) and restores every Form Control field cleanly
    let xlsx = write_xlsx_bytes(&wb).unwrap();
    {
        let mut z = zip::ZipArchive::new(std::io::Cursor::new(&xlsx)).unwrap();
        assert!(z.by_name("xl/drawings/drawing1.xml").is_err());
        let mut vml = String::new();
        std::io::Read::read_to_string(
            &mut z.by_name("xl/drawings/vmlDrawing1.vml").unwrap(),
            &mut vml,
        )
        .unwrap();
        assert!(vml.contains("ObjectType=\"Checkbox\""));
        assert!(vml.contains("ObjectType=\"Radio\""));
        assert!(vml.contains("ObjectType=\"Spin\""));
        assert!(vml.contains("ObjectType=\"Button\""));
        assert!(vml.contains("<x:FmlaMacro>CalcAll</x:FmlaMacro>"));
    }

    let wb2 = read_xlsx_bytes(&xlsx).unwrap();
    let drws2 = wb2.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drws2.len(), 5);
    assert!(matches!(
        &drws2[0].kind,
        DrawingKind::FormControl {
            control_kind: FormControlKind::CheckBox,
            checked: true,
            ..
        }
    ));
    assert!(matches!(
        &drws2[2].kind,
        DrawingKind::FormControl {
            control_kind: FormControlKind::OptionButton,
            checked: true,
            ..
        }
    ));
    assert!(matches!(
        &drws2[3].kind,
        DrawingKind::FormControl {
            control_kind: FormControlKind::SpinButton,
            value: 7,
            step: 2,
            ..
        }
    ));
    assert!(matches!(
        &drws2[4].kind,
        DrawingKind::FormControl {
            control_kind: FormControlKind::Button,
            label,
            macro_name: Some(m),
            ..
        } if label == "Calculate!" && m == "CalcAll"
    ));

    // Undo restores SpinButton + linked cell C1 back cleanly
    history.undo(&mut wb).unwrap(); // undo UpdateDrawing
    history.undo(&mut wb).unwrap(); // undo SpinButton
    assert_eq!(wb.get_cell_value("Sheet1", 0, 2).unwrap(), CellValue::Empty);
    assert!(wb2.get_cell_value("Sheet1", 0, 2).unwrap() == CellValue::Number(7.0));
}

#[test]
fn test_phase11c_extended_charts_bubble_stock_surface_and_error_bars_roundtrip() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{
        create_chart_from_selection, evaluate_chart_snapshot, ChartErrorBarDirection,
        ChartErrorBarType, ChartErrorBars, ChartType,
    };

    let mut wb = Workbook::new();
    // Bubble data A1:C4 (X, Revenue, DealCount)
    for (r, row_vals) in [
        ["X", "Revenue", "Size"],
        ["10", "100", "25"],
        ["20", "150", "64"],
        ["30", "250", "100"],
    ]
    .iter()
    .enumerate()
    {
        for (c, val) in row_vals.iter().enumerate() {
            wb.set_cell_input("Sheet1", r as u32, c as u16, val)
                .unwrap();
        }
    }
    // Stock OHLC data E1:I4
    for (r, row_vals) in [
        ["Day", "Open", "High", "Low", "Close"],
        ["D1", "100", "115", "95", "110"],
        ["D2", "110", "122", "104", "106"],
        ["D3", "106", "118", "101", "116"],
    ]
    .iter()
    .enumerate()
    {
        for (c, val) in row_vals.iter().enumerate() {
            wb.set_cell_input("Sheet1", r as u32, (c + 4) as u16, val)
                .unwrap();
        }
    }

    let anchor = AnchorKind::OneCell {
        from: AnchorPoint {
            col: 1,
            col_off_emu: 0,
            row: 6,
            row_off_emu: 0,
        },
        width_emu: (400.0 * EMU_PER_PX) as i64,
        height_emu: (240.0 * EMU_PER_PX) as i64,
    };
    let mut hist = CommandHistory::new();

    // 1. Bubble3D with Fixed ErrorBars
    let mut bubble_spec = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(3, 2).unwrap(),
        ChartType::Bubble3D,
        None,
        Some("Pipeline Bubbles".into()),
        None,
    )
    .unwrap();
    assert_eq!(bubble_spec.series.len(), 1);
    assert!(bubble_spec.series[0].bubble_sizes_formula.is_some());
    bubble_spec.series[0].error_bars = Some(ChartErrorBars {
        error_type: ChartErrorBarType::Percentage,
        direction: ChartErrorBarDirection::Both,
        value: 10.0,
        no_end_cap: false,
    });
    hist.execute(
        Box::new(CreateChartCommand::new(
            "Sheet1",
            bubble_spec,
            anchor.clone(),
        )),
        &mut wb,
    )
    .unwrap();
    let bubble_id = wb.charts().last().unwrap().id;
    let bsnap = evaluate_chart_snapshot(&wb, bubble_id).unwrap();
    assert_eq!(bsnap.chart_type, ChartType::Bubble3D);
    assert_eq!(
        bsnap.series[0].x_values,
        vec![Some(10.0), Some(20.0), Some(30.0)]
    );
    assert_eq!(
        bsnap.series[0].bubble_sizes,
        vec![Some(25.0), Some(64.0), Some(100.0)]
    );
    assert_eq!(
        bsnap.series[0].error_deltas,
        vec![Some(10.0), Some(15.0), Some(25.0)]
    );

    // 2. StockOHLC (4 value series, Y min zooms near 95 rather than forcing 0)
    let stock_spec = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 4).unwrap(),
        CellCoord::new(3, 8).unwrap(),
        ChartType::StockOHLC,
        None,
        Some("OHLC Price".into()),
        None,
    )
    .unwrap();
    hist.execute(
        Box::new(CreateChartCommand::new(
            "Sheet1",
            stock_spec,
            anchor.clone(),
        )),
        &mut wb,
    )
    .unwrap();
    let stock_id = wb.charts().last().unwrap().id;
    let ssnap = evaluate_chart_snapshot(&wb, stock_id).unwrap();
    assert_eq!(ssnap.chart_type, ChartType::StockOHLC);
    assert_eq!(ssnap.series.len(), 4);
    // CHART.DLL 0x1012e930: OHLC values span [95, 122]; 95/122 = 0.7787 < 5/6 -> anchors to 0.0,
    // 5% pad -> 128.1 -> major=20.0 -> [0.0, 140.0].
    assert_eq!(ssnap.y_axis.auto_min, 0.0);
    assert_eq!(ssnap.y_axis.auto_max, 140.0);
    assert_eq!(ssnap.y_axis.auto_major_unit, Some(20.0));

    // 3. SurfaceHeatmap & SurfaceWireframe + StandardError error bars check
    for (ct, eb_type) in [
        (ChartType::SurfaceHeatmap, ChartErrorBarType::StandardError),
        (ChartType::SurfaceWireframe, ChartErrorBarType::StdDev),
    ] {
        let mut surf = create_chart_from_selection(
            &wb,
            "Sheet1",
            CellCoord::new(0, 4).unwrap(),
            CellCoord::new(3, 8).unwrap(),
            ct,
            None,
            Some(format!("Surf {ct:?}")),
            None,
        )
        .unwrap();
        surf.series[0].error_bars = Some(ChartErrorBars {
            error_type: eb_type,
            direction: ChartErrorBarDirection::Plus,
            value: 1.0,
            no_end_cap: true,
        });
        hist.execute(
            Box::new(CreateChartCommand::new("Sheet1", surf, anchor.clone())),
            &mut wb,
        )
        .unwrap();
        let cid = wb.charts().last().unwrap().id;
        let sn = evaluate_chart_snapshot(&wb, cid).unwrap();
        assert_eq!(sn.chart_type, ct);
        assert!(sn.series[0].error_deltas[0].unwrap() > 0.0);
    }

    // 4. OOXML write -> read roundtrip checks (<c:bubbleChart>, <c:errBars>, <c:stockChart>, <c:surfaceChart>)
    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let rt = read_xlsx_bytes(&xlsx).unwrap();
    assert_eq!(rt.charts().len(), 4);
    assert_eq!(rt.charts()[0].chart_type, ChartType::Bubble3D);
    assert_eq!(
        rt.charts()[0].series[0]
            .error_bars
            .as_ref()
            .map(|e| (e.error_type, e.value)),
        Some((ChartErrorBarType::Percentage, 10.0))
    );
    let rt_bsnap = evaluate_chart_snapshot(&rt, rt.charts()[0].id).unwrap();
    assert_eq!(
        rt_bsnap.series[0].bubble_sizes,
        vec![Some(25.0), Some(64.0), Some(100.0)]
    );
    assert_eq!(rt.charts()[1].chart_type, ChartType::StockOHLC);
    assert_eq!(rt.charts()[2].chart_type, ChartType::SurfaceHeatmap);
    assert_eq!(rt.charts()[3].chart_type, ChartType::SurfaceWireframe);
}

#[test]
fn phase11e_form_control_listbox_and_combobox_ooxml_roundtrip_and_undo() {
    use hms_excel_core::commands::ActivateFormControlCommand;
    use hms_excel_core::grid::{CellValue, FormControlKind};

    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 3, "Alpha").unwrap();
    wb.set_cell_input("Sheet1", 1, 3, "Beta").unwrap();
    wb.set_cell_input("Sheet1", 2, 3, "Gamma").unwrap();

    let mk_ctrl = |name: &str, ck: FormControlKind, link: &str, r0: u32| DrawingObject {
        source: None,
        id: 0,
        name: name.to_string(),
        anchor: AnchorKind::TwoCell {
            from: AnchorPoint {
                col: 1,
                col_off_emu: 0,
                row: r0,
                row_off_emu: 0,
            },
            to: AnchorPoint {
                col: 3,
                col_off_emu: 0,
                row: r0 + 2,
                row_off_emu: 0,
            },
            edit_as: AnchorPlacement::MoveAndSize,
        },
        z_order: 0,
        rotation_deg: 0.0,
        hidden: false,
        locked: false,
        kind: DrawingKind::FormControl {
            control_kind: ck,
            label: String::new(),
            macro_name: None,
            linked_cell: Some(link.to_string()),
            checked: false,
            value: 1,
            min: 0,
            max: 0,
            step: 1,
            input_range: Some("D1:D3".to_string()),
        },
    };

    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl("ListOptions", FormControlKind::ListBox, "$A$1", 1),
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                mk_ctrl("ComboOptions", FormControlKind::ComboBox, "$B$1", 4),
            )),
            &mut wb,
        )
        .unwrap();

    let ids: Vec<u32> = wb
        .sheet("Sheet1")
        .unwrap()
        .drawings()
        .iter()
        .map(|d| d.id)
        .collect();
    let (list_id, combo_id) = (ids[0], ids[1]);

    history
        .execute(
            Box::new(
                ActivateFormControlCommand::new("Sheet1", list_id, 0).with_selected_index(Some(2)),
            ),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(
                ActivateFormControlCommand::new("Sheet1", combo_id, 0).with_selected_index(Some(3)),
            ),
            &mut wb,
        )
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(3.0)
    );

    history.undo(&mut wb).unwrap();
    assert_eq!(wb.get_cell_value("Sheet1", 0, 1).unwrap(), CellValue::Empty);
    history.redo(&mut wb).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(3.0)
    );

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    {
        let mut z = zip::ZipArchive::new(std::io::Cursor::new(&xlsx)).unwrap();
        let mut vml = String::new();
        std::io::Read::read_to_string(
            &mut z.by_name("xl/drawings/vmlDrawing1.vml").unwrap(),
            &mut vml,
        )
        .unwrap();
        assert!(vml.contains("ObjectType=\"List\""));
        assert!(vml.contains("ObjectType=\"Drop\""));
        assert!(vml.contains("<x:FmlaRange>D1:D3</x:FmlaRange>"));
        assert!(vml.contains("<x:Sel>2</x:Sel>"));
        assert!(vml.contains("<x:Sel>3</x:Sel>"));
        assert!(vml.contains("<x:SelType>Single</x:SelType>"));
        assert!(vml.contains("<x:DropStyle>Combo</x:DropStyle>"));
        assert!(!vml.contains("<v:textbox"));
    }

    let wb2 = read_xlsx_bytes(&xlsx).unwrap();
    let drws2 = wb2.sheet("Sheet1").unwrap().drawings();
    assert_eq!(drws2.len(), 2);
    assert!(matches!(
        &drws2[0].kind,
        DrawingKind::FormControl {
            control_kind: FormControlKind::ListBox,
            value: 2,
            input_range: Some(rng),
            ..
        } if rng == "D1:D3"
    ));
    assert!(matches!(
        &drws2[1].kind,
        DrawingKind::FormControl {
            control_kind: FormControlKind::ComboBox,
            value: 3,
            input_range: Some(rng),
            ..
        } if rng == "D1:D3"
    ));
}

#[test]
fn test_extended_shape_presets_ooxml_roundtrip() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    let presets = [
        ShapePreset::ArrowLeft,
        ShapePreset::ArrowUp,
        ShapePreset::Pentagon,
        ShapePreset::Hexagon,
        ShapePreset::Star5,
        ShapePreset::Plus,
    ];
    for (idx, preset) in presets.iter().enumerate() {
        let drw = DrawingObject {
            source: None,
            id: 0,
            name: format!("Shape_{idx}"),
            anchor: AnchorKind::OneCell {
                from: AnchorPoint {
                    col: idx as u16,
                    col_off_emu: 0,
                    row: 1,
                    row_off_emu: 0,
                },
                width_emu: 571_500,
                height_emu: 381_000,
            },
            z_order: idx as u32,
            rotation_deg: 0.0,
            hidden: false,
            locked: false,
            kind: DrawingKind::Shape {
                preset: *preset,
                text: format!("P{idx}"),
                style: ShapeStyle::default(),
            },
        };
        history
            .execute(Box::new(AddDrawingCommand::new("Sheet1", drw)), &mut wb)
            .unwrap();
    }

    let xlsx = write_xlsx_bytes(&wb).unwrap();
    let mut arc = zip::ZipArchive::new(std::io::Cursor::new(&xlsx)).unwrap();
    let mut drw_xml = String::new();
    std::io::Read::read_to_string(
        &mut arc.by_name("xl/drawings/drawing1.xml").unwrap(),
        &mut drw_xml,
    )
    .unwrap();
    for expected_ooxml in [
        "leftArrow",
        "upArrow",
        "homePlate",
        "hexagon",
        "star5",
        "mathPlus",
    ] {
        assert!(
            drw_xml.contains(&format!(r#"prst="{expected_ooxml}""#)),
            "missing prst={expected_ooxml} in {drw_xml}"
        );
    }

    let rt = read_xlsx_bytes(&xlsx).unwrap();
    let rt_presets: Vec<ShapePreset> = rt
        .sheet("Sheet1")
        .unwrap()
        .drawings()
        .iter()
        .map(|d| match &d.kind {
            DrawingKind::Shape { preset, .. } => *preset,
            _ => panic!("expected shape"),
        })
        .collect();
    assert_eq!(rt_presets, presets);
}

#[test]
fn test_office16_chart_parity_error_bars_typelib_and_ofpie_wiring() {
    use hms_excel_core::commands::CreateChartCommand;
    use hms_excel_core::grid::{
        create_chart_from_selection, evaluate_chart_snapshot, ChartErrorBarDirection,
        ChartErrorBarType, ChartErrorBars, ChartType,
    };

    // FIX-CHT-007: Office 16 Excel typelib XlErrorBarType codes
    assert_eq!(ChartErrorBarType::StdDev.to_typelib_i32(), -4155);
    assert_eq!(
        ChartErrorBarType::from_typelib_i32(-4155),
        Some(ChartErrorBarType::StdDev)
    );
    assert_eq!(ChartErrorBarType::StandardError.to_typelib_i32(), 4);
    assert_eq!(
        ChartErrorBarType::from_typelib_i32(4),
        Some(ChartErrorBarType::StandardError)
    );

    // FIX-CHT-008: Signed Percentage error bars on negative data (Minus -> toward 0, Plus -> more negative)
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "Cat").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Neg").unwrap();
    for (i, v) in [-10.0_f64, -20.0, -30.0, -100.0].iter().enumerate() {
        wb.set_cell_input("Sheet1", (i + 1) as u32, 0, &format!("P{}", i + 1))
            .unwrap();
        wb.set_cell_input("Sheet1", (i + 1) as u32, 1, &v.to_string())
            .unwrap();
    }
    let anchor = AnchorKind::OneCell {
        from: AnchorPoint {
            col: 3,
            col_off_emu: 0,
            row: 1,
            row_off_emu: 0,
        },
        width_emu: 4_000_000,
        height_emu: 2_500_000,
    };

    let mut minus_spec = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 1).unwrap(),
        ChartType::Line,
        None,
        Some("NegPctMinus".into()),
        None,
    )
    .unwrap();
    minus_spec.series[0].error_bars = Some(ChartErrorBars {
        error_type: ChartErrorBarType::Percentage,
        direction: ChartErrorBarDirection::Minus,
        value: 25.0,
        no_end_cap: false,
    });
    hist.execute(
        Box::new(CreateChartCommand::new(
            "Sheet1",
            minus_spec,
            anchor.clone(),
        )),
        &mut wb,
    )
    .unwrap();
    let minus_id = wb.charts().last().unwrap().id;
    let msnap = evaluate_chart_snapshot(&wb, minus_id).unwrap();
    assert_eq!(msnap.series[0].error_minus_ends[3], Some(-75.0));
    assert_eq!(msnap.series[0].error_plus_ends[3], Some(-100.0));
    assert_eq!(msnap.y_axis.auto_min, -120.0);
    assert_eq!(msnap.y_axis.auto_max, 0.0);
    assert_eq!(msnap.y_axis.auto_major_unit, Some(20.0));

    let mut plus_spec = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(4, 1).unwrap(),
        ChartType::Line,
        None,
        Some("NegPctPlus".into()),
        None,
    )
    .unwrap();
    plus_spec.series[0].error_bars = Some(ChartErrorBars {
        error_type: ChartErrorBarType::Percentage,
        direction: ChartErrorBarDirection::Plus,
        value: 25.0,
        no_end_cap: false,
    });
    hist.execute(
        Box::new(CreateChartCommand::new("Sheet1", plus_spec, anchor.clone())),
        &mut wb,
    )
    .unwrap();
    let plus_id = wb.charts().last().unwrap().id;
    let psnap = evaluate_chart_snapshot(&wb, plus_id).unwrap();
    assert_eq!(psnap.series[0].error_plus_ends[3], Some(-125.0));
    assert_eq!(psnap.series[0].error_minus_ends[3], Some(-100.0));
    assert_eq!(psnap.y_axis.auto_min, -140.0);
    assert_eq!(psnap.y_axis.auto_max, 0.0);

    // FIX-CHT-009: OfPie Auto split ((n - 1) / 3 + 1) & two-plot layout wired into evaluate_chart_snapshot
    wb.set_cell_input("Sheet1", 0, 2, "PieVal").unwrap();
    for (i, v) in [40.0_f64, 30.0, 20.0, 10.0].iter().enumerate() {
        wb.set_cell_input("Sheet1", (i + 1) as u32, 2, &v.to_string())
            .unwrap();
    }
    let ofpie_spec = create_chart_from_selection(
        &wb,
        "Sheet1",
        CellCoord::new(0, 2).unwrap(),
        CellCoord::new(4, 2).unwrap(),
        ChartType::PieOfPie,
        None,
        Some("OfPieAuto4".into()),
        None,
    )
    .unwrap();
    hist.execute(
        Box::new(CreateChartCommand::new("Sheet1", ofpie_spec, anchor)),
        &mut wb,
    )
    .unwrap();
    let ofpie_id = wb.charts().last().unwrap().id;
    let osnap = evaluate_chart_snapshot(&wb, ofpie_id).unwrap();
    // n=4 -> (4 - 1)/3 + 1 = 2 trailing slices moved to secondary plot: indices [2, 3]
    assert_eq!(osnap.of_pie_secondary_indices, vec![2, 3]);
    assert!(osnap.of_pie_default_layout.is_some());
}
