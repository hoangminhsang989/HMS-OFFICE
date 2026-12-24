use hms_excel_core::commands::{
    BatchCommand, CommandHistory, FreezePanesCommand, MergeRangeCommand, SetRangeCommand,
    SetStyleCommand,
};
use hms_excel_core::grid::{
    BorderEdge, BorderLineStyle, BorderWeight, BordersStyle, CellCoord, CellStyle, FillPattern,
    HorizontalAlign, StylePatch, UnderlineStyle, VerticalAlign, Workbook, XlBordersIndex,
};
use hms_excel_core::{MAX_COLS, MAX_ROWS};

#[test]
fn test_style_interning_sparse_apply_and_undo_redo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Default style id 0 is Calibri 11 / General / Bottom vertical
    let default_style = wb.styles().get(0);
    assert_eq!(default_style.font.name, "Calibri");
    assert_eq!(default_style.font.size, 11.0);
    assert_eq!(default_style.num_format, "General");
    assert_eq!(default_style.alignment.vertical, VerticalAlign::Bottom);

    let style_json = r##"{
        "font": {"bold": true, "underline": "xlUnderlineStyleSingle", "color_rgb": "#1F4E79"},
        "fill": {"pattern": "solid", "fg_rgb": 16776960},
        "borders": {"bottom": {"line_style": "continuous", "weight": "thin", "color_rgb": 0}},
        "alignment": {"horizontal": "center", "wrap_text": true},
        "num_format": "#,##0.00"
    }"##;

    let patch = StylePatch::from_json(style_json).expect("style patch should parse");

    // Apply to A1:C5 (15 empty cells inside tile (0, 0))
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(4, 2).unwrap(),
                patch.clone(),
            )),
            &mut wb,
        )
        .unwrap();

    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 1);
    let sid_a1 = wb.get_cell_style_id("Sheet1", 0, 0).unwrap();
    let sid_c5 = wb.get_cell_style_id("Sheet1", 4, 2).unwrap();
    assert_ne!(sid_a1, 0);
    assert_eq!(sid_a1, sid_c5);

    // Identical style applied to E5 reuses the exact same interned style_id
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(4, 4).unwrap(),
                CellCoord::new(4, 4).unwrap(),
                patch,
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_style_id("Sheet1", 4, 4).unwrap(), sid_a1);

    // Undo E5 style
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_style_id("Sheet1", 4, 4).unwrap(), 0);

    // Check deserialized CellStyle fields via get_cell_style_json
    let json_out = wb.get_cell_style_json("Sheet1", 0, 0).unwrap();
    let parsed: CellStyle = serde_json::from_str(&json_out).unwrap();
    assert!(parsed.font.bold);
    assert_eq!(parsed.font.underline, UnderlineStyle::Single);
    assert_eq!(parsed.font.color_rgb, Some(0x1F4E79));
    assert_eq!(parsed.fill.pattern, FillPattern::Solid);
    assert_eq!(parsed.fill.fg_rgb, Some(0xFFFF00));
    assert_eq!(
        parsed.borders.bottom.line_style,
        BorderLineStyle::Continuous
    );
    assert_eq!(parsed.borders.bottom.weight, BorderWeight::Thin);
    assert_eq!(parsed.alignment.horizontal, HorizontalAlign::Center);
    assert!(parsed.alignment.wrap_text);
    assert_eq!(parsed.num_format, "#,##0.00");

    // Write 1234.567 into A1 -> style_id preserved, display renders "1,234.57"
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                "1234.567",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "1,234.57");
    assert_eq!(wb.get_cell_raw("Sheet1", 0, 0).unwrap(), "1234.567");
    assert_eq!(wb.get_cell_style_id("Sheet1", 0, 0).unwrap(), sid_a1);

    // iter_non_empty_cells only yields A1 (has_content), while iter_styled_cells yields all 15 cells
    let non_empty = wb.iter_non_empty_cells("Sheet1", 0, 0, 4, 2).unwrap();
    assert_eq!(non_empty.len(), 1);
    assert_eq!(non_empty[0], (0, 0, "1,234.57".to_string(), Some(1234.567)));

    let styled = wb.iter_styled_cells("Sheet1", 0, 0, 4, 2).unwrap();
    assert_eq!(styled.len(), 15);
    assert_eq!(
        styled[0],
        (
            0,
            0,
            "1,234.57".to_string(),
            Some(1234.567),
            sid_a1,
            Some(0x1F4E79),
            "number"
        )
    );
    assert_eq!(
        styled[1],
        (0, 1, String::new(), None, sid_a1, Some(0x1F4E79), "empty")
    );

    // Clearing A1 text ("") clears value while keeping style_id intact
    history
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                "",
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "");
    assert_eq!(wb.get_cell_style_id("Sheet1", 0, 0).unwrap(), sid_a1);

    // Undo clear -> value back
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "1,234.57");

    // Undo A1 value write -> empty cell with style_id still preserved
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "");
    assert_eq!(wb.get_cell_style_id("Sheet1", 0, 0).unwrap(), sid_a1);

    // Undo A1:C5 style -> all 15 empty cells pruned and chunk count drops to 0
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_style_id("Sheet1", 0, 0).unwrap(), 0);
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);

    // Redo A1:C5 style -> restored in 1 step
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_style_id("Sheet1", 0, 0).unwrap(), sid_a1);
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 1);
}

#[test]
fn test_negative_number_format_color_overrides_font_color_and_sparse_col_style() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Full-column style on column B (col 1) allocates 0 tiles
    let patch = StylePatch::from_json(
        r##"{"font": {"color_rgb": 255}, "num_format": "#,##0.00_);[Red](#,##0.00)"}"##,
    )
    .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 1).unwrap(),
                CellCoord::new(MAX_ROWS - 1, 1).unwrap(),
                patch,
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);

    wb.set_cell_input("Sheet1", 0, 1, "50").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "-1234.5").unwrap();

    // Excel 16 hash-fills "(1,234.50)" at the default 64px width and shows it from 67px up
    let cells = wb.iter_styled_cells("Sheet1", 0, 1, 1, 1).unwrap();
    assert_eq!(cells[1].2, "########");
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(1, Some(67.0))
        .unwrap();

    let cells = wb.iter_styled_cells("Sheet1", 0, 1, 1, 1).unwrap();
    assert_eq!(cells[0].2, "50.00 ");
    assert_eq!(cells[0].5, Some(255)); // positive uses font color
    assert_eq!(cells[1].2, "(1,234.50)");
    assert_eq!(cells[1].5, Some(0xFF0000)); // [Red] overrides font color
}

#[test]
fn test_merge_cells_overlap_rejection_and_undo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    wb.set_cell_input("Sheet1", 0, 0, "Title").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Right").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "BottomRight").unwrap();

    let a1 = CellCoord::new(0, 0).unwrap();
    let b2 = CellCoord::new(1, 1).unwrap();
    let c3 = CellCoord::new(2, 2).unwrap();

    // Merge A1:B2
    history
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", a1, b2)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges(), &[(a1, b2)]);
    assert_eq!(
        wb.sheet("Sheet1").unwrap().merge_containing(1, 1),
        Some((a1, b2))
    );
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "Title");
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 1, 1).unwrap(), "");

    // Overlapping B2:C3 must fail without mutating existing merges
    let overlap_err = history.execute(
        Box::new(MergeRangeCommand::merge("Sheet1", b2, c3)),
        &mut wb,
    );
    assert!(overlap_err.is_err());
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges(), &[(a1, b2)]);

    // Unmerge A1:B2
    history
        .execute(
            Box::new(MergeRangeCommand::unmerge("Sheet1", a1, b2)),
            &mut wb,
        )
        .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().merged_ranges().is_empty());

    // Undo unmerge -> merge span restored
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges(), &[(a1, b2)]);

    // Undo merge -> merge removed AND prior cell values B1, B2 restored
    assert!(history.undo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().merged_ranges().is_empty());
    assert_eq!(wb.get_cell_display("Sheet1", 0, 0).unwrap(), "Title");
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "Right");
    assert_eq!(wb.get_cell_display("Sheet1", 1, 1).unwrap(), "BottomRight");

    // Redo merge -> A1:B2 merged and B1, B2 cleared again
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges(), &[(a1, b2)]);
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 1, 1).unwrap(), "");
}

#[test]
fn test_freeze_panes_bounds_and_undo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (0, 0));

    history
        .execute(Box::new(FreezePanesCommand::new("Sheet1", 2, 1)), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (2, 1));

    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (0, 0));

    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (2, 1));

    // Reject out-of-bounds freeze panes
    assert!(history
        .execute(
            Box::new(FreezePanesCommand::new("Sheet1", MAX_ROWS, 0)),
            &mut wb,
        )
        .is_err());
    assert!(history
        .execute(
            Box::new(FreezePanesCommand::new("Sheet1", 0, MAX_COLS)),
            &mut wb,
        )
        .is_err());
    assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (2, 1));
}

#[test]
fn test_partial_patching_typelib_codes_row_col_override_and_validation() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Full column A styled with TypeLib integers: fill=1 (Solid), fg_rgb=0xFFEEAA, h=Center (-4108)
    let col_patch = StylePatch::from_json(
        r#"{"fill": {"pattern": 1, "fg_rgb": 16772778}, "alignment": {"horizontal": -4108, "vertical": -4108}}"#,
    )
    .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::col_style("Sheet1", 0, col_patch)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);
    assert_eq!(
        wb.get_cell_style("Sheet1", 10, 0)
            .unwrap()
            .alignment
            .horizontal,
        HorizontalAlign::Center
    );
    assert_eq!(
        wb.get_cell_style("Sheet1", 10, 0)
            .unwrap()
            .alignment
            .vertical,
        VerticalAlign::Center
    );

    // Partial patch on A11 (10, 0): add bold, keep col fill & alignment
    let bold_patch = StylePatch::from_json(r#"{"font": {"bold": true}}"#).unwrap();
    let a11 = CellCoord::new(10, 0).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", a11, a11, bold_patch)),
            &mut wb,
        )
        .unwrap();
    let a11_style = wb.get_cell_style("Sheet1", 10, 0).unwrap();
    assert!(a11_style.font.bold);
    assert_eq!(a11_style.fill.pattern, FillPattern::Solid);
    assert_eq!(a11_style.fill.fg_rgb, Some(0xFFEEAA));

    // Reset A11 back to default inside styled column A
    let clear_patch = StylePatch::from_json(
        r#"{"font": null, "fill": null, "borders": null, "alignment": null, "num_format": null}"#,
    )
    .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", a11, a11, clear_patch)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_style_id("Sheet1", 10, 0).unwrap(), 0);
    assert_ne!(wb.get_cell_style_id("Sheet1", 11, 0).unwrap(), 0);

    // Undo reset -> A11 returns to bold + yellow fill
    assert!(history.undo(&mut wb).unwrap());
    assert!(wb.get_cell_style("Sheet1", 10, 0).unwrap().font.bold);
    assert_eq!(
        wb.get_cell_style("Sheet1", 10, 0).unwrap().fill.fg_rgb,
        Some(0xFFEEAA)
    );

    // Validation failures
    assert!(StylePatch::from_json(r#"{"font": {"size": 0}}"#).is_err());
    assert!(StylePatch::from_json(r#"{"font": {"size": 500}}"#).is_err());
    assert!(StylePatch::from_json(r#"{"font": {"name": "   "}}"#).is_err());
    assert!(StylePatch::from_json(r#"{"font": {"color_rgb": 16777216}}"#).is_err());
    assert!(StylePatch::from_json(r#"{"alignment": {"text_rotation": 120}}"#).is_err());
    assert!(StylePatch::from_json(r#"{"num_format": "\"unterminated"}"#).is_err());
}

#[test]
fn test_merge_clears_formula_cell_updates_dependents_and_undoes() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    let a1 = CellCoord::new(0, 0).unwrap();
    let b1 = CellCoord::new(0, 1).unwrap();
    let c1 = CellCoord::new(0, 2).unwrap();

    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![
                    (a1, "10".to_string()),
                    (b1, "=A1*2".to_string()),
                    (c1, "=B1+5".to_string()),
                ],
            )),
            &mut wb,
        )
        .unwrap();
    wb.eval_if_auto();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 2).unwrap(), "25");

    // Merge A1:B1 clears B1 formula -> C1 becomes 5
    history
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", a1, b1)),
            &mut wb,
        )
        .unwrap();
    wb.eval_if_auto();
    assert_eq!(wb.get_cell_display("Sheet1", 0, 1).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 0, 2).unwrap(), "5");

    // Undo merge -> B1 formula restored -> C1 returns to 25
    assert!(history.undo(&mut wb).unwrap());
    wb.eval_if_auto();
    assert_eq!(wb.get_cell_raw("Sheet1", 0, 1).unwrap(), "=A1*2");
    assert_eq!(wb.get_cell_display("Sheet1", 0, 2).unwrap(), "25");
}

#[test]
fn test_full_row_full_sheet_sparse_zero_tiles_and_direct_edit_preserves_style() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // Full-row style (row 5) allocates 0 tiles and resolves across the entire row
    let row_patch = StylePatch::from_json(r#"{"font": {"italic": true}}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(5, 0).unwrap(),
                CellCoord::new(5, MAX_COLS - 1).unwrap(),
                row_patch,
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);
    assert!(
        wb.get_cell_style("Sheet1", 5, MAX_COLS - 1)
            .unwrap()
            .font
            .italic
    );

    // Full-sheet style (Ctrl+A: 0..MAX_ROWS-1, 0..MAX_COLS-1) allocates 0 tiles and updates row 5 too
    let sheet_patch =
        StylePatch::from_json(r##"{"fill": {"pattern": "solid", "fg_rgb": "#DDEEFF"}}"##).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
                sheet_patch,
            )),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);
    assert_eq!(
        wb.get_cell_style("Sheet1", MAX_ROWS - 1, MAX_COLS - 1)
            .unwrap()
            .fill
            .fg_rgb,
        Some(0xDDEEFF)
    );
    let r5_style = wb.get_cell_style("Sheet1", 5, 10).unwrap();
    assert!(r5_style.font.italic);
    assert_eq!(r5_style.fill.fg_rgb, Some(0xDDEEFF));

    // Undo full-sheet and full-row -> back to default 0
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().default_style_id(), 0);
    assert!(wb.get_cell_style("Sheet1", 5, 10).unwrap().font.italic);
    assert_eq!(
        wb.get_cell_style("Sheet1", 5, 10).unwrap().fill.fg_rgb,
        None
    );
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_style_id("Sheet1", 5, 10).unwrap(), 0);

    // Direct input edit & clear ("") on a cell with explicit style_id preserves its formatting
    let c2 = CellCoord::new(1, 2).unwrap();
    let fmt_patch =
        StylePatch::from_json(r##"{"font": {"bold": true}, "num_format": "#,##0.00"}"##).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", c2, c2, fmt_patch)),
            &mut wb,
        )
        .unwrap();
    let expected_sid = wb.get_cell_style_id("Sheet1", 1, 2).unwrap();
    assert_ne!(expected_sid, 0);

    wb.set_cell_input_direct("Sheet1", 1, 2, "1234.5").unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 1, 2).unwrap(), "1,234.50");
    assert_eq!(wb.get_cell_style_id("Sheet1", 1, 2).unwrap(), expected_sid);

    wb.set_cell_input_direct("Sheet1", 1, 2, "").unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 1, 2).unwrap(), "");
    assert_eq!(wb.get_cell_style_id("Sheet1", 1, 2).unwrap(), expected_sid);

    // 1x1 merge on unmerged cell is a safe no-op; overlapping existing merge returns error
    let a1 = CellCoord::new(0, 0).unwrap();
    let b2 = CellCoord::new(1, 1).unwrap();
    history
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", a1, b2)),
            &mut wb,
        )
        .unwrap();
    assert!(history
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", b2, b2)),
            &mut wb
        )
        .is_err());
    let d4 = CellCoord::new(3, 3).unwrap();
    history
        .execute(
            Box::new(MergeRangeCommand::merge("Sheet1", d4, d4)),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges(), &[(a1, b2)]);
}

#[test]
fn test_fix_round2_row_reset_over_col_and_sheet_overrides_xl_borders_promotion_and_errors() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    // 1. Row reset over column-styled cell (Col B yellow, reset Row 3 -> B4 becomes 0, B5 stays yellow)
    let yellow =
        StylePatch::from_json(r##"{"fill": {"pattern": "solid", "fg_rgb": "#FFFF00"}}"##).unwrap();
    let reset = StylePatch::from_json(
        r#"{"font": null, "fill": null, "borders": null, "alignment": null, "num_format": null}"#,
    )
    .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::col_style("Sheet1", 1, yellow)),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::row_style("Sheet1", 3, reset.clone())),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.get_cell_style_id("Sheet1", 3, 1).unwrap(), 0);
    assert_ne!(wb.get_cell_style_id("Sheet1", 4, 1).unwrap(), 0);
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(
        wb.get_cell_style("Sheet1", 3, 1).unwrap().fill.fg_rgb,
        Some(0xFFFF00)
    );

    // 2. Empty pruned cell override invalidated by subsequent col/row/sheet style
    let b11 = CellCoord::new(10, 1).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", b11, b11, reset.clone())),
            &mut wb,
        )
        .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);
    assert_eq!(wb.get_cell_style_id("Sheet1", 10, 1).unwrap(), 0);

    // Subsequent col bold on Col B updates pruned override B11 to bold (not stuck at 0, not yellow)
    let bold = StylePatch::from_json(r#"{"font": {"bold": true}}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::col_style("Sheet1", 1, bold.clone())),
            &mut wb,
        )
        .unwrap();
    let b11_style = wb.get_cell_style("Sheet1", 10, 1).unwrap();
    assert!(b11_style.font.bold);
    assert_eq!(b11_style.fill.pattern, FillPattern::None);

    // Undo bold, reset Col B -> stale override cleaned cleanly
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_style_id("Sheet1", 10, 1).unwrap(), 0);

    // 3. Row explicit reset to 0 over non-zero sheet default_style_id
    let mut wb2 = Workbook::new();
    let mut hist2 = CommandHistory::new();
    let gray =
        StylePatch::from_json(r##"{"fill": {"pattern": "solid", "fg_rgb": "#EEEEEE"}}"##).unwrap();
    hist2
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
                gray,
            )),
            &mut wb2,
        )
        .unwrap();
    assert_ne!(wb2.sheet("Sheet1").unwrap().default_style_id(), 0);
    hist2
        .execute(
            Box::new(SetStyleCommand::row_style("Sheet1", 2, reset)),
            &mut wb2,
        )
        .unwrap();
    assert_eq!(wb2.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);
    assert_eq!(wb2.get_cell_style_id("Sheet1", 2, 0).unwrap(), 0);
    assert_eq!(wb2.get_cell_style_id("Sheet1", 2, 500).unwrap(), 0);
    assert_ne!(wb2.get_cell_style_id("Sheet1", 3, 0).unwrap(), 0);
    assert_eq!(
        wb2.sheet("Sheet1").unwrap().sorted_row_styles(),
        vec![(2, 0)]
    );
    assert!(hist2.undo(&mut wb2).unwrap());
    assert_ne!(wb2.get_cell_style_id("Sheet1", 2, 0).unwrap(), 0);

    // 4. XlBordersIndex TypeLib enum values + BordersStyle edge helpers
    let expected = [
        (XlBordersIndex::DiagonalDown, 5),
        (XlBordersIndex::DiagonalUp, 6),
        (XlBordersIndex::EdgeLeft, 7),
        (XlBordersIndex::EdgeTop, 8),
        (XlBordersIndex::EdgeBottom, 9),
        (XlBordersIndex::EdgeRight, 10),
        (XlBordersIndex::InsideVertical, 11),
        (XlBordersIndex::InsideHorizontal, 12),
    ];
    for (variant, code) in expected {
        assert_eq!(variant.to_xl(), code);
        assert_eq!(XlBordersIndex::from_xl(code), Some(variant));
    }
    let mut borders = BordersStyle::default();
    assert!(borders.set(
        XlBordersIndex::EdgeBottom,
        BorderEdge {
            line_style: BorderLineStyle::Continuous,
            weight: BorderWeight::Medium,
            color_rgb: Some(0x112233),
        }
    ));
    assert_eq!(
        borders.get(XlBordersIndex::EdgeBottom).unwrap().weight,
        BorderWeight::Medium
    );
    assert!(borders.get(XlBordersIndex::InsideVertical).is_none());

    // 5. Out-of-bounds SetStyleCommand preserves StyleTable cleanly
    let style_len_before = wb2.styles().len();
    let bad_cmd = SetStyleCommand::range(
        "Sheet1",
        CellCoord {
            row: MAX_ROWS,
            col: 0,
        },
        CellCoord {
            row: MAX_ROWS,
            col: 0,
        },
        bold.clone(),
    );
    assert!(hist2.execute(Box::new(bad_cmd), &mut wb2).is_err());
    assert_eq!(wb2.styles().len(), style_len_before);

    let bad_sheet_cmd = SetStyleCommand::range(
        "NoSuchSheet",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(0, 0).unwrap(),
        bold,
    );
    assert!(hist2.execute(Box::new(bad_sheet_cmd), &mut wb2).is_err());
    assert_eq!(wb2.styles().len(), style_len_before);

    // 6. BorderEdgePatch weight/color promotes None -> Continuous, while color_rgb: null does not
    let weight_only =
        StylePatch::from_json(r#"{"borders": {"top": {"weight": "thick"}}}"#).unwrap();
    let styled_top = weight_only.apply_to(&CellStyle::default()).unwrap();
    assert_eq!(
        styled_top.borders.top.line_style,
        BorderLineStyle::Continuous
    );
    assert_eq!(styled_top.borders.top.weight, BorderWeight::Thick);

    let color_only =
        StylePatch::from_json(r##"{"borders": {"right": {"color_rgb": "#FF0000"}}}"##).unwrap();
    let styled_right = color_only.apply_to(&CellStyle::default()).unwrap();
    assert_eq!(
        styled_right.borders.right.line_style,
        BorderLineStyle::Continuous
    );
    assert_eq!(styled_right.borders.right.color_rgb, Some(0xFF0000));

    let clear_color =
        StylePatch::from_json(r#"{"borders": {"left": {"color_rgb": null}}}"#).unwrap();
    let untouched_left = clear_color.apply_to(&CellStyle::default()).unwrap();
    assert_eq!(
        untouched_left.borders.left.line_style,
        BorderLineStyle::None
    );
}

#[test]
fn test_batch_command_and_undo_group_atomic_commit_and_rollback() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    let a1 = CellCoord::new(0, 0).unwrap();
    let b1 = CellCoord::new(0, 1).unwrap();
    let bold_patch = StylePatch::from_json(r#"{"font": {"bold": true}}"#).unwrap();
    let center_patch = StylePatch::from_json(r#"{"alignment": {"horizontal": "center"}}"#).unwrap();

    // 1. Direct BatchCommand executes merge + center as 1 undoable step
    let batch = BatchCommand::new(
        "Merge & Center",
        vec![
            Box::new(MergeRangeCommand::merge("Sheet1", a1, b1)),
            Box::new(SetStyleCommand::range("Sheet1", a1, b1, center_patch)),
        ],
    );
    history.execute(Box::new(batch), &mut wb).unwrap();
    assert_eq!(history.undo_len(), 1);
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges().len(), 1);
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 0)
            .unwrap()
            .alignment
            .horizontal,
        HorizontalAlign::Center
    );

    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(history.undo_len(), 0);
    assert!(wb.sheet("Sheet1").unwrap().merged_ranges().is_empty());
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 0)
            .unwrap()
            .alignment
            .horizontal,
        HorizontalAlign::General
    );
    assert!(history.redo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().merged_ranges().len(), 1);

    // 2. CommandHistory undo_group rolls back partial work on cancel_group
    let prev_len = history.undo_len();
    history.begin_group("Failed Group");
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", b1, b1, bold_patch.clone())),
            &mut wb,
        )
        .unwrap();
    assert!(wb.get_cell_style("Sheet1", 0, 1).unwrap().font.bold);
    let rolled = history.cancel_group(&mut wb).unwrap();
    assert_eq!(rolled, 1);
    assert!(!wb.get_cell_style("Sheet1", 0, 1).unwrap().font.bold);
    assert_eq!(history.undo_len(), prev_len);

    // 3. CommandHistory undo_group commits multiple style patches into 1 undo step
    history.begin_group("Format Cells");
    let top_patch =
        StylePatch::from_json(r#"{"borders": {"top": {"line_style": "continuous"}}}"#).unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", a1, b1, bold_patch)),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::range("Sheet1", a1, b1, top_patch)),
            &mut wb,
        )
        .unwrap();
    assert!(history.end_group(None).unwrap());
    assert_eq!(history.undo_len(), prev_len + 1);
    assert!(wb.get_cell_style("Sheet1", 0, 0).unwrap().font.bold);
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 0)
            .unwrap()
            .borders
            .top
            .line_style,
        BorderLineStyle::Continuous
    );

    // Single undo reverts BOTH bold and top border atomically
    assert!(history.undo(&mut wb).unwrap());
    assert!(!wb.get_cell_style("Sheet1", 0, 0).unwrap().font.bold);
    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 0)
            .unwrap()
            .borders
            .top
            .line_style,
        BorderLineStyle::None
    );
}

#[test]
fn test_iter_default_style_overrides_sorted_bounded_and_undo() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();

    let yellow =
        StylePatch::from_json(r##"{"fill": {"pattern": "solid", "fg_rgb": "#FFFF00"}}"##).unwrap();
    let reset = StylePatch::from_json(
        r#"{"font": null, "fill": null, "borders": null, "alignment": null, "num_format": null}"#,
    )
    .unwrap();

    history
        .execute(
            Box::new(SetStyleCommand::col_style("Sheet1", 0, yellow.clone())),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetStyleCommand::col_style("Sheet1", 1, yellow)),
            &mut wb,
        )
        .unwrap();

    // Reset A2 (1,0), A5 (4,0), and B3 (2,1) back to default style 0 while remaining empty
    for coord in [
        CellCoord::new(4, 0).unwrap(),
        CellCoord::new(1, 0).unwrap(),
        CellCoord::new(2, 1).unwrap(),
    ] {
        history
            .execute(
                Box::new(SetStyleCommand::range(
                    "Sheet1",
                    coord,
                    coord,
                    reset.clone(),
                )),
                &mut wb,
            )
            .unwrap();
    }

    assert_eq!(wb.sheet("Sheet1").unwrap().allocated_chunk_count(), 0);
    assert_eq!(
        wb.iter_default_style_overrides("Sheet1", 0, 0, 10, 5)
            .unwrap(),
        vec![(1, 0), (2, 1), (4, 0)]
    );
    assert_eq!(
        wb.iter_default_style_overrides("Sheet1", 0, 0, 2, 0)
            .unwrap(),
        vec![(1, 0)]
    );
    assert_eq!(
        wb.iter_default_style_overrides("Sheet1", 5, 0, 1, 0)
            .unwrap(),
        Vec::<(u32, u16)>::new()
    );
    assert!(wb
        .iter_default_style_overrides("Sheet1", MAX_ROWS, 0, MAX_ROWS, 0)
        .is_err());
    assert!(wb
        .iter_default_style_overrides("MissingSheet", 0, 0, 0, 0)
        .is_err());

    // Undo B3 reset removes (2, 1) from overrides cleanly
    assert!(history.undo(&mut wb).unwrap());
    assert_eq!(
        wb.iter_default_style_overrides("Sheet1", 0, 0, 10, 5)
            .unwrap(),
        vec![(1, 0), (4, 0)]
    );
}
