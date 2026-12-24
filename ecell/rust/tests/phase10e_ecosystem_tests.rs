use hms_excel_core::commands::{
    AddInkStrokeCommand, AddThreadedCommentCommand, ClearInkStrokesCommand, CommandHistory,
    DeleteThreadedCommentCommand, RemoveInkStrokeCommand, ResolveThreadedCommentCommand,
    ReviewChangeAction, ReviewChangeCommand, ScrubDocumentCommand, SetCommentCommand,
    SetCustomPartCommand, SetRangeCommand,
};
use hms_excel_core::grid::{
    CellComment, CellCoord, ChangeReviewStatus, InkPenKind, SheetVisibility, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};

#[test]
fn threaded_comments_persons_ooxml_roundtrip_and_undo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    let mut root_cmd = AddThreadedCommentCommand::new(
        "Sheet1",
        CellCoord::new(1, 2).unwrap(),
        "Please verify Q4 margin",
        "Alice",
        None,
        Some("2026-11-28T01:00:00Z".to_string()),
    );
    hist.execute(Box::new(root_cmd.clone()), &mut wb).unwrap();
    // Read assigned id from worksheet
    let root_id = wb.sheet("Sheet1").unwrap().threaded_comments()[0]
        .id
        .clone();

    let reply_cmd = AddThreadedCommentCommand::new(
        "Sheet1",
        CellCoord::new(1, 2).unwrap(),
        "Verified against ledger",
        "Bob & Co",
        Some(root_id.clone()),
        Some("2026-11-28T01:05:00Z".to_string()),
    );
    hist.execute(Box::new(reply_cmd), &mut wb).unwrap();
    let reply_id = wb.sheet("Sheet1").unwrap().threaded_comments()[1]
        .id
        .clone();

    let nested_reply_cmd = AddThreadedCommentCommand::new(
        "Sheet1",
        CellCoord::new(1, 2).unwrap(),
        "Nested third level _x0041_",
        "Charlie",
        Some(reply_id),
        Some("2026-11-28T01:06:00Z".to_string()),
    );
    hist.execute(Box::new(nested_reply_cmd), &mut wb).unwrap();
    assert_eq!(wb.persons().len(), 3);
    assert_eq!(wb.sheet("Sheet1").unwrap().threaded_comments().len(), 3);

    hist.execute(
        Box::new(ResolveThreadedCommentCommand::new("Sheet1", &root_id, true)),
        &mut wb,
    )
    .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().threaded_comments()[0].done);

    // Undo resolve -> undone
    hist.undo(&mut wb).unwrap();
    assert!(!wb.sheet("Sheet1").unwrap().threaded_comments()[0].done);
    hist.redo(&mut wb).unwrap();
    assert!(wb.sheet("Sheet1").unwrap().threaded_comments()[0].done);

    // Roundtrip XLSX
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let mut wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(wb2.persons().len(), 3);
    assert_eq!(wb2.persons()[1].display_name, "Bob & Co");
    let tc2 = wb2.sheet("Sheet1").unwrap().threaded_comments();
    assert_eq!(tc2.len(), 3);
    assert_eq!(tc2[0].text, "Please verify Q4 margin");
    assert!(tc2[0].done);
    assert_eq!(tc2[1].parent_id.as_deref(), Some(root_id.as_str()));

    // Cascade delete root removes all 3 levels (root + reply + nested grandchild), undo restores all 3
    let mut hist2 = CommandHistory::new();
    hist2
        .execute(
            Box::new(DeleteThreadedCommentCommand::new("Sheet1", &root_id)),
            &mut wb2,
        )
        .unwrap();
    assert!(wb2.sheet("Sheet1").unwrap().threaded_comments().is_empty());
    hist2.undo(&mut wb2).unwrap();
    assert_eq!(wb2.sheet("Sheet1").unwrap().threaded_comments().len(), 3);
    let _ = &mut root_cmd;
}

#[test]
fn track_changes_xml_escapes_and_scrub_protection_guards() {
    use hms_excel_core::commands::{ProtectSheetCommand, ProtectWorkbookCommand};
    use hms_excel_core::grid::{SheetProtection, WorkbookProtection};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let c0 = CellCoord::new(0, 0).unwrap();
    wb.set_change_tracking_enabled(true, Some("Alice"));
    hist.execute(
        Box::new(SetRangeCommand::single("Sheet1", c0, "val_x0041_")),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetCommentCommand::new(
            "Sheet1",
            c0,
            CellComment {
                text: "Locked note".into(),
                author: Some("Alice".into()),
            },
        )),
        &mut wb,
    )
    .unwrap();

    let saved = write_xlsx_bytes(&wb).unwrap();
    let mut wb2 = read_xlsx_bytes(&saved).unwrap();
    assert_eq!(wb2.change_log()[0].new_input, "val_x0041_");

    let mut prot_hist = CommandHistory::new();
    prot_hist
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection {
                    sheet: true,
                    objects: true,
                    ..SheetProtection::default()
                },
            )),
            &mut wb2,
        )
        .unwrap();
    prot_hist
        .execute(
            Box::new(ProtectWorkbookCommand::new(WorkbookProtection {
                lock_revision: true,
                ..WorkbookProtection::default()
            })),
            &mut wb2,
        )
        .unwrap();

    let mut scrub_hist = CommandHistory::new();
    assert!(scrub_hist
        .execute(
            Box::new(ScrubDocumentCommand::new(vec!["comments".into()])),
            &mut wb2
        )
        .is_err());
    assert!(scrub_hist
        .execute(
            Box::new(ScrubDocumentCommand::new(vec!["track_changes".into()])),
            &mut wb2
        )
        .is_err());
    let cid = wb2.change_log()[0].id;
    assert!(scrub_hist
        .execute(
            Box::new(ReviewChangeCommand::new(ReviewChangeAction::AcceptOne(cid))),
            &mut wb2,
        )
        .is_err());
}

#[test]
fn track_changes_record_accept_reject_and_ooxml_roundtrip() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let c0 = CellCoord::new(0, 0).unwrap();
    let c1 = CellCoord::new(0, 1).unwrap();

    hist.execute(
        Box::new(SetRangeCommand::single("Sheet1", c0, "100")),
        &mut wb,
    )
    .unwrap();
    wb.set_change_tracking_enabled(true, Some("Reviewer"));

    hist.execute(
        Box::new(SetRangeCommand::single("Sheet1", c0, "250")),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single("Sheet1", c1, "=A1*2")),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.change_log().len(), 2);
    assert_eq!(wb.change_log()[0].old_input.as_deref(), Some("100"));
    assert_eq!(wb.change_log()[0].new_input, "250");
    assert_eq!(wb.change_log()[0].status, ChangeReviewStatus::Pending);

    // Reject first change reverts A1 back to 100 without adding spurious log entry
    let id0 = wb.change_log()[0].id;
    let id1 = wb.change_log()[1].id;
    hist.execute(
        Box::new(ReviewChangeCommand::new(ReviewChangeAction::RejectOne(id0))),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.change_log().len(), 2);
    assert_eq!(wb.change_log()[0].status, ChangeReviewStatus::Rejected);
    assert_eq!(
        wb.format_record_input(wb.sheet("Sheet1").unwrap().get_record(c0)),
        Some("100".to_string())
    );

    hist.execute(
        Box::new(ReviewChangeCommand::new(ReviewChangeAction::AcceptOne(id1))),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.change_log()[1].status, ChangeReviewStatus::Accepted);

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb2 = read_xlsx_bytes(&bytes).unwrap();
    assert!(wb2.is_change_tracking_enabled());
    assert_eq!(wb2.change_tracking_author(), "Reviewer");
    assert_eq!(wb2.change_log().len(), 2);
    assert_eq!(wb2.change_log()[0].status, ChangeReviewStatus::Rejected);
    assert_eq!(wb2.change_log()[1].status, ChangeReviewStatus::Accepted);
}

#[test]
fn ink_strokes_ooxml_roundtrip_and_document_inspector_scrub() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let c0 = CellCoord::new(0, 0).unwrap();

    hist.execute(
        Box::new(SetCommentCommand::new(
            "Sheet1",
            c0,
            CellComment {
                text: "Legacy note".into(),
                author: Some("Alice".into()),
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(AddThreadedCommentCommand::new(
            "Sheet1",
            c0,
            "Thread note",
            "Alice",
            None,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(AddInkStrokeCommand::new(
            "Sheet1",
            InkPenKind::Highlighter,
            0xFFF100,
            12.0,
            0.45,
            vec![(10.0, 20.0), (50.0, 25.0), (90.0, 30.0)],
        )),
        &mut wb,
    )
    .unwrap();
    let sid = wb.sheet("Sheet1").unwrap().ink_strokes()[0].id;
    hist.execute(
        Box::new(AddInkStrokeCommand::new(
            "Sheet1",
            InkPenKind::Pen,
            0xC42B1C,
            2.5,
            1.0,
            vec![(12.0, 40.0), (42.0, 60.0)],
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().ink_strokes().len(), 2);

    hist.execute(
        Box::new(RemoveInkStrokeCommand::new("Sheet1", sid)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().ink_strokes().len(), 1);
    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().ink_strokes().len(), 2);

    wb.add_sheet_direct("HiddenAudit").unwrap();
    wb.sheet_mut("HiddenAudit")
        .unwrap()
        .set_visibility(SheetVisibility::Hidden);
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_rows_hidden_range(5, 7, true)
        .unwrap();

    hist.execute(
        Box::new(SetCustomPartCommand::new(
            "_xmlsignatures/origin.sigs",
            b"".to_vec(),
            None,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetCustomPartCommand::new(
            "_xmlsignatures/sig1.xml",
            b"<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"/>".to_vec(),
            None,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetCustomPartCommand::new(
            "docProps/core.xml",
            b"<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"/>".to_vec(),
            None,
            None,
        )),
        &mut wb,
    )
    .unwrap();

    let summary = wb.inspect_document();
    assert_eq!(summary.comments_count, 1);
    assert_eq!(summary.threaded_comments_count, 1);
    assert_eq!(summary.ink_strokes_count, 2);
    assert_eq!(summary.hidden_sheets_count, 1);
    assert_eq!(summary.hidden_rows_cols_count, 3);
    assert_eq!(summary.xml_signatures_count, 1);
    assert_eq!(summary.doc_props_parts_count, 1);

    let saved = write_xlsx_bytes(&wb).unwrap();
    let mut wb2 = read_xlsx_bytes(&saved).unwrap();
    assert_eq!(wb2.sheet("Sheet1").unwrap().ink_strokes().len(), 2);
    let summary2 = wb2.inspect_document();
    assert_eq!(summary2.xml_signatures_count, 1);
    assert_eq!(summary2.doc_props_parts_count, 1);

    let mut hist2 = CommandHistory::new();
    hist2
        .execute(
            Box::new(ScrubDocumentCommand::new(vec!["all".into()])),
            &mut wb2,
        )
        .unwrap();
    let scrubbed = wb2.inspect_document();
    assert_eq!(scrubbed.comments_count, 0);
    assert_eq!(scrubbed.threaded_comments_count, 0);
    assert_eq!(scrubbed.ink_strokes_count, 0);
    assert_eq!(scrubbed.hidden_sheets_count, 0);
    assert_eq!(scrubbed.hidden_rows_cols_count, 0);
    assert_eq!(scrubbed.xml_signatures_count, 0);
    assert_eq!(scrubbed.doc_props_parts_count, 0);

    let resaved = write_xlsx_bytes(&wb2).unwrap();
    let wb3 = read_xlsx_bytes(&resaved).unwrap();
    assert_eq!(wb3.inspect_document().ink_strokes_count, 0);
    assert_eq!(wb3.inspect_document().xml_signatures_count, 0);

    // Undo scrub restores pre-scrub state cleanly
    hist2.undo(&mut wb2).unwrap();
    assert_eq!(wb2.inspect_document().ink_strokes_count, 2);
    assert_eq!(wb2.inspect_document().hidden_sheets_count, 1);

    hist.execute(Box::new(ClearInkStrokesCommand::new("Sheet1")), &mut wb)
        .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().ink_strokes().is_empty());
}
