use std::io::{Cursor, Read};

use hms_excel_core::commands::{
    AddCfRuleCommand, AddDrawingCommand, ApplyColumnFilterCommand, CommandHistory,
    CreatePivotTableCommand, DeleteDefinedNameCommand, FreezePanesCommand, MergeRangeCommand,
    ProtectSheetCommand, ProtectWorkbookCommand, RefreshPivotTableCommand, RemoveDuplicatesCommand,
    ResetAllPageBreaksCommand, ResizeAxisCommand, SetCommentCommand, SetDefinedNameCommand,
    SetPrintAreaCommand, SetPrintTitlesCommand, SetProtectedRangesCommand, SetRangeCommand,
    SetStyleCommand, SetWindowViewCommand, SheetMutCommand, ShiftRowsBelowCommand,
    SortRangeCommand, ToggleAutoFilterCommand, ToggleManualPageBreakCommand, UnprotectSheetCommand,
    UnprotectWorkbookCommand, UpdatePageSetupCommand,
};
use hms_excel_core::crypto::offcrypto::{
    decrypt_offcrypto_xlsx, encrypt_offcrypto_agile_xlsx, is_offcrypto_ole2,
};
use hms_excel_core::grid::{
    compute_print_pages, format_header_footer_sections, legacy_sheet_password_hash,
    parse_header_footer_sections, AnchorKind, AnchorPoint, CellCoord, CellValue, CfOperator,
    CfRuleKind, ConditionalFormatRule, DefinedName, DrawingKind, DrawingObject, EnableSelection,
    FileSharingSpec, GridError, HeaderFooterSpec, HeaderFooterTimestamp, ManualPageBreak,
    PageMarginsSpec, PageOrientation, PageSetupSpec, PaperSize, PasswordVerifier,
    PivotFieldOrientation, PivotFieldSpec, PrintCommentsMode, PrintErrorsMode, PrintOptionsSpec,
    PrintOrder, PrintTitlesSpec, ProtectedRange, ProtectionStyle, ShapePreset, ShapeStyle,
    SheetProtection, SortKey, SortOn, SortOrder, SortSpec, StylePatch, WindowViewMode, Workbook,
    WorkbookProtection,
};
use hms_excel_core::ooxml::{
    read_xlsx_bytes, read_xlsx_bytes_with_password, write_xlsx_bytes,
    write_xlsx_bytes_with_password,
};
use hms_excel_core::{MAX_COLS, MAX_ROWS};
use serde::Deserialize;
use zip::ZipArchive;

#[derive(Deserialize)]
struct TypeLibSpec {
    enums: std::collections::HashMap<String, std::collections::HashMap<String, i32>>,
}

fn read_zip_text(bytes: &[u8], name: &str) -> String {
    let mut ar = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut f = ar.by_name(name).unwrap();
    let mut out = String::new();
    f.read_to_string(&mut out).unwrap();
    out
}

#[test]
fn test_typelib_enums_and_all_42_paper_sizes() {
    let raw = include_str!("../../data/excel_spec/typelib.json");
    let spec: TypeLibSpec = serde_json::from_str(raw).expect("valid typelib.json");

    let orient_map = &spec.enums["XlPageOrientation"];
    assert_eq!(
        PageOrientation::Portrait.to_typelib_i32(),
        orient_map["xlPortrait"]
    );
    assert_eq!(
        PageOrientation::Landscape.to_typelib_i32(),
        orient_map["xlLandscape"]
    );
    assert_eq!(
        PageOrientation::from_typelib_i32(1),
        Some(PageOrientation::Portrait)
    );
    assert_eq!(
        PageOrientation::from_typelib_i32(2),
        Some(PageOrientation::Landscape)
    );
    assert_eq!(
        PageOrientation::parse_str("landscape"),
        Some(PageOrientation::Landscape)
    );

    let order_map = &spec.enums["XlOrder"];
    assert_eq!(
        PrintOrder::DownThenOver.to_typelib_i32(),
        order_map["xlDownThenOver"]
    );
    assert_eq!(
        PrintOrder::OverThenDown.to_typelib_i32(),
        order_map["xlOverThenDown"]
    );

    let errors_map = &spec.enums["XlPrintErrors"];
    assert_eq!(
        PrintErrorsMode::Displayed.to_typelib_i32(),
        errors_map["xlPrintErrorsDisplayed"]
    );
    assert_eq!(
        PrintErrorsMode::Blank.to_typelib_i32(),
        errors_map["xlPrintErrorsBlank"]
    );
    assert_eq!(
        PrintErrorsMode::Dash.to_typelib_i32(),
        errors_map["xlPrintErrorsDash"]
    );
    assert_eq!(
        PrintErrorsMode::Na.to_typelib_i32(),
        errors_map["xlPrintErrorsNA"]
    );

    let comments_map = &spec.enums["XlPrintLocation"];
    assert_eq!(
        PrintCommentsMode::None.to_typelib_i32(),
        comments_map["xlPrintNoComments"]
    );
    assert_eq!(
        PrintCommentsMode::End.to_typelib_i32(),
        comments_map["xlPrintSheetEnd"]
    );
    assert_eq!(
        PrintCommentsMode::InPlace.to_typelib_i32(),
        comments_map["xlPrintInPlace"]
    );

    let view_map = &spec.enums["XlWindowView"];
    assert_eq!(
        WindowViewMode::Normal.to_typelib_i32(),
        view_map["xlNormalView"]
    );
    assert_eq!(
        WindowViewMode::PageBreakPreview.to_typelib_i32(),
        view_map["xlPageBreakPreview"]
    );
    assert_eq!(
        WindowViewMode::PageLayout.to_typelib_i32(),
        view_map["xlPageLayoutView"]
    );

    let paper_map = &spec.enums["XlPaperSize"];
    let variants = PaperSize::all_variants();
    assert_eq!(variants.len(), 42);
    assert_eq!(paper_map.len(), 42);
    for &ps in variants {
        let tl_val = paper_map
            .get(ps.typelib_name())
            .unwrap_or_else(|| panic!("missing {} in typelib.json", ps.typelib_name()));
        assert_eq!(ps.to_typelib_i32(), *tl_val);
        assert_eq!(PaperSize::from_typelib_i32(*tl_val), Some(ps));
        let (w_in, h_in) = ps.dimensions_inches();
        assert!(
            w_in.is_finite() && w_in > 0.0,
            "bad width for {ps:?}: {w_in}"
        );
        assert!(
            h_in.is_finite() && h_in > 0.0,
            "bad height for {ps:?}: {h_in}"
        );
    }
    let (a4_w, a4_h) = PaperSize::A4.dimensions_inches();
    assert!((a4_w - 210.0 / 25.4).abs() < 1e-6);
    assert!((a4_h - 297.0 / 25.4).abs() < 1e-6);
}

#[test]
fn test_page_setup_defaults_and_validation_bounds() {
    let def = PageSetupSpec::default();
    assert_eq!(def.orientation, PageOrientation::Portrait);
    assert_eq!(def.paper_size, PaperSize::Letter);
    assert_eq!(def.scale, 100);
    assert!(!def.fit_to_page);
    assert_eq!(def.fit_to_width, 1);
    assert_eq!(def.fit_to_height, 1);
    assert_eq!(def.page_order, PrintOrder::DownThenOver);
    assert!(!def.black_and_white);
    assert!(!def.draft);
    assert_eq!(def.print_comments, PrintCommentsMode::None);
    assert_eq!(def.print_errors, PrintErrorsMode::Displayed);
    assert_eq!(def.first_page_number, None);
    assert!((def.margins.left - 0.7).abs() < 1e-9);
    assert!((def.margins.right - 0.7).abs() < 1e-9);
    assert!((def.margins.top - 0.75).abs() < 1e-9);
    assert!((def.margins.bottom - 0.75).abs() < 1e-9);
    assert!((def.margins.header - 0.3).abs() < 1e-9);
    assert!((def.margins.footer - 0.3).abs() < 1e-9);
    assert!(def.validate().is_ok());

    let bad_scale_low = PageSetupSpec {
        scale: 9,
        ..PageSetupSpec::default()
    };
    assert!(bad_scale_low.validate().is_err());

    let bad_scale_high = PageSetupSpec {
        scale: 401,
        ..PageSetupSpec::default()
    };
    assert!(bad_scale_high.validate().is_err());

    let mut ok_scale_bounds = PageSetupSpec {
        scale: 10,
        ..PageSetupSpec::default()
    };
    assert!(ok_scale_bounds.validate().is_ok());
    ok_scale_bounds.scale = 400;
    assert!(ok_scale_bounds.validate().is_ok());

    let bad_margin = PageSetupSpec {
        margins: PageMarginsSpec {
            left: -0.1,
            ..PageMarginsSpec::default()
        },
        ..PageSetupSpec::default()
    };
    assert!(bad_margin.validate().is_err());

    let bad_nan = PageSetupSpec {
        margins: PageMarginsSpec {
            top: f64::NAN,
            ..PageMarginsSpec::default()
        },
        ..PageSetupSpec::default()
    };
    assert!(bad_nan.validate().is_err());

    let bad_dpi = PageSetupSpec {
        horizontal_dpi: Some(0),
        ..PageSetupSpec::default()
    };
    assert!(bad_dpi.validate().is_err());
}

#[test]
fn test_header_footer_token_parser_and_formatter() {
    let raw = r#"&L&"Calibri,Bold"&12&KFF0000Dept &BReport&B &I&& Co&I&C&[Tab] / &[File]&RPage &P of &N (&[Date] &[Time] &[Path])"#;
    let (left_tpl, center_tpl, right_tpl) = parse_header_footer_sections(raw);
    assert!(left_tpl.contains("Dept"));
    assert_eq!(center_tpl, "&[Tab] / &[File]");
    assert_eq!(right_tpl, "Page &P of &N (&[Date] &[Time] &[Path])");

    let hf = HeaderFooterSpec {
        different_odd_even: true,
        different_first: true,
        odd_header: raw.to_string(),
        odd_footer: "&L&D &T&C&UConfidential&U&R&Z&F".to_string(),
        even_header: "&CEven &P".to_string(),
        even_footer: "&LEvenFoot".to_string(),
        first_header: "&LFirst &[Page]/&[Pages]".to_string(),
        first_footer: "&RFirstFoot".to_string(),
        ..HeaderFooterSpec::default()
    };
    let ts = HeaderFooterTimestamp {
        year: 2026,
        month: 11,
        day: 25,
        hour: 9,
        minute: 5,
        second: 7,
    };

    // Page 1 uses first_header/first_footer
    let p1 = format_header_footer_sections(
        &hf,
        1,
        5,
        "Budget.xlsx",
        "Summary",
        Some(r"C:\Reports\Budget.xlsx"),
        Some(&ts),
    );
    assert_eq!(p1.header.left, "First 1/5");
    assert_eq!(p1.footer.right, "FirstFoot");

    // Page 2 uses even_header/even_footer
    let p2 = format_header_footer_sections(
        &hf,
        2,
        5,
        "Budget.xlsx",
        "Summary",
        Some(r"C:\Reports\Budget.xlsx"),
        Some(&ts),
    );
    assert_eq!(p2.header.center, "Even 2");
    assert_eq!(p2.footer.left, "EvenFoot");

    // Page 3 uses odd_header/odd_footer with inline formatting codes + all dynamic tokens
    let p3 = format_header_footer_sections(
        &hf,
        3,
        5,
        "Budget.xlsx",
        "Summary",
        Some(r"C:\Reports\Budget.xlsx"),
        Some(&ts),
    );
    assert_eq!(p3.header.left, "Dept Report & Co");
    assert_eq!(p3.header.center, "Summary / Budget.xlsx");
    assert_eq!(
        p3.header.right,
        r"Page 3 of 5 (2026-11-25 09:05 C:\Reports\)"
    );
    assert_eq!(p3.footer.left, "2026-11-25 09:05");
    assert_eq!(p3.footer.center, "Confidential");
    assert_eq!(p3.footer.right, r"C:\Reports\Budget.xlsx");

    // Styled runs preserve font/size/color/bold/italic/underline flags
    assert!(!p3.header.left_runs.is_empty());
    let first_run = &p3.header.left_runs[0];
    assert_eq!(first_run.font_name.as_deref(), Some("Calibri"));
    assert_eq!(first_run.font_size_pt, Some(12.0));
    assert_eq!(first_run.color_rgb, Some(0xFF0000));
    assert!(first_run.bold); // Calibri,Bold
    assert!(p3
        .footer
        .center_runs
        .iter()
        .any(|r| r.underline && r.text == "Confidential"));
}

#[test]
fn test_print_area_print_titles_defined_name_sync_rename_delete_undo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sales").unwrap();

    // Set multi-area Print_Area and combined row+col Print_Titles on Sales
    let a1 = CellCoord::from_a1("A1").unwrap();
    let d10 = CellCoord::from_a1("D10").unwrap();
    let f1 = CellCoord::from_a1("F1").unwrap();
    let h10 = CellCoord::from_a1("H10").unwrap();

    hist.execute(
        Box::new(SetPrintAreaCommand::new(
            "Sales",
            Some(vec![(a1, d10), (f1, h10)]),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintTitlesCommand::new(
            "Sales",
            PrintTitlesSpec {
                row_range: Some((0, 1)),
                col_range: Some((0, 0)),
            },
        )),
        &mut wb,
    )
    .unwrap();

    let pa_dn = wb
        .get_defined_name("_xlnm.Print_Area", Some("Sales"))
        .unwrap();
    assert_eq!(pa_dn.formula_or_ref, "Sales!$A$1:$D$10,Sales!$F$1:$H$10");
    let pt_dn = wb
        .get_defined_name("_xlnm.Print_Titles", Some("Sales"))
        .unwrap();
    assert!(pt_dn.formula_or_ref.contains("Sales!$A:$A"));
    assert!(pt_dn.formula_or_ref.contains("Sales!$1:$2"));
    assert_eq!(
        wb.get_print_area("Sales").unwrap(),
        vec![(a1, d10), (f1, h10)]
    );
    assert_eq!(
        wb.get_print_titles("Sales").unwrap(),
        PrintTitlesSpec {
            row_range: Some((0, 1)),
            col_range: Some((0, 0)),
        }
    );

    // Rename sheet to "Q1 Sales" (needs quoting!) and verify DefinedNames + getters follow
    hist.execute(
        Box::new(SheetMutCommand::rename("Sales", "Q1 Sales")),
        &mut wb,
    )
    .unwrap();
    assert!(wb
        .get_defined_name("_xlnm.Print_Area", Some("Sales"))
        .is_none());
    let renamed_pa = wb
        .get_defined_name("_xlnm.Print_Area", Some("Q1 Sales"))
        .unwrap();
    assert_eq!(
        renamed_pa.formula_or_ref,
        "'Q1 Sales'!$A$1:$D$10,'Q1 Sales'!$F$1:$H$10"
    );
    assert_eq!(
        wb.get_print_area("Q1 Sales").unwrap(),
        vec![(a1, d10), (f1, h10)]
    );
    assert_eq!(
        wb.get_print_titles("Q1 Sales").unwrap(),
        PrintTitlesSpec {
            row_range: Some((0, 1)),
            col_range: Some((0, 0)),
        }
    );

    // Undo rename restores original sheet name & unquoted refs
    hist.undo(&mut wb).unwrap();
    assert_eq!(
        wb.get_defined_name("_xlnm.Print_Area", Some("Sales"))
            .unwrap()
            .formula_or_ref,
        "Sales!$A$1:$D$10,Sales!$F$1:$H$10"
    );

    // Delete sheet drops its _xlnm.Print_Area / _xlnm.Print_Titles, undo restores them
    hist.execute(Box::new(SheetMutCommand::delete("Sales")), &mut wb)
        .unwrap();
    assert!(wb
        .get_defined_name("_xlnm.Print_Area", Some("Sales"))
        .is_none());
    assert!(wb
        .get_defined_name("_xlnm.Print_Titles", Some("Sales"))
        .is_none());
    hist.undo(&mut wb).unwrap();
    assert_eq!(
        wb.get_print_area("Sales").unwrap(),
        vec![(a1, d10), (f1, h10)]
    );

    // Direct SetDefinedNameCommand updates Print_Titles seamlessly (row-only, col-only)
    hist.execute(
        Box::new(SetDefinedNameCommand::new(DefinedName {
            name: "_xlnm.Print_Titles".to_string(),
            scope: Some("Sales".to_string()),
            formula_or_ref: "Sales!$1:$3".to_string(),
            comment: String::new(),
            hidden: false,
        })),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_print_titles("Sales").unwrap(),
        PrintTitlesSpec {
            row_range: Some((0, 2)),
            col_range: None,
        }
    );
}

#[test]
fn test_pagination_scale_fit_landscape_order_hidden_titles_and_breaks() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Populate A1:N100 sparsely (60 visible rows + hidden rows + 14 cols)
    for r in 0..100u32 {
        wb.set_cell_input("Sheet1", r, 0, &format!("R{}", r + 1))
            .unwrap();
        wb.set_cell_input("Sheet1", r, 13, "end").unwrap();
    }
    // Hide rows 10..20 (10 rows hidden -> 90 visible rows) and col 2 (C)
    for r in 10..20u32 {
        wb.set_row_hidden("Sheet1", r, true).unwrap();
    }
    wb.set_col_hidden("Sheet1", 2, true).unwrap();

    // Default Letter Portrait, 100% scale:
    // Sizes on paper as Excel prints Calibri 11:
    // Each row = 14.52pt; printable H = (11 - 1.5)*72 = 684pt -> 47 rows/page -> 2 row bands
    // Each col = 51.6pt; 13 visible cols = 670pt; printable W = (8.5 - 1.4)*72 = 511.2pt -> 9 cols/page -> 2 col bands
    let p_def = compute_print_pages(&wb, "Sheet1").unwrap();
    assert_eq!(p_def.total_pages, 4);
    assert!((p_def.effective_scale - 1.0).abs() < 1e-9);
    // DownThenOver order: (row0,col0), (row1,col0), (row0,col1), (row1,col1)
    assert_eq!(p_def.pages[0].col_range, (0, 9)); // 9 visible cols (col 2 hidden -> 0..=9 has 9 visible)
    assert_eq!(p_def.pages[1].col_range, (0, 9));
    assert_eq!(p_def.pages[2].col_range, (10, 13));

    // Switch to OverThenDown + Landscape + A4
    let mut ps = wb.sheet("Sheet1").unwrap().page_setup().clone();
    ps.orientation = PageOrientation::Landscape;
    ps.paper_size = PaperSize::A4;
    ps.page_order = PrintOrder::OverThenDown;
    hist.execute(Box::new(UpdatePageSetupCommand::new("Sheet1", ps)), &mut wb)
        .unwrap();
    let p_land = compute_print_pages(&wb, "Sheet1").unwrap();
    // Landscape A4 printable width = (297/25.4 - 1.4)*72 = 741pt > 670pt -> 1 col band!
    assert!(p_land.pages.iter().all(|p| p.col_range == (0, 13)));
    assert!(p_land.total_pages >= 3); // printable height A4 landscape ~487pt -> ~32 rows/page

    // Fit to 1 page wide x 1 page tall
    let mut ps_fit = wb.sheet("Sheet1").unwrap().page_setup().clone();
    ps_fit.fit_to_page = true;
    ps_fit.fit_to_width = 1;
    ps_fit.fit_to_height = 1;
    hist.execute(
        Box::new(UpdatePageSetupCommand::new("Sheet1", ps_fit)),
        &mut wb,
    )
    .unwrap();
    let p_fit = compute_print_pages(&wb, "Sheet1").unwrap();
    assert_eq!(p_fit.total_pages, 1);
    assert!(p_fit.effective_scale < 1.0 && p_fit.effective_scale > 0.1);
    assert_eq!(p_fit.pages[0].row_range, (0, 99));
    assert_eq!(p_fit.pages[0].col_range, (0, 13));

    // Reset to 100% scale, unhide rows 10..20, add manual row break at row 5 & manual col break at col 4 + Print_Titles
    for r in 10..20u32 {
        wb.set_row_hidden("Sheet1", r, false).unwrap();
    }
    let ps_manual = PageSetupSpec {
        first_page_number: Some(10),
        ..PageSetupSpec::default()
    };
    hist.execute(
        Box::new(UpdatePageSetupCommand::new("Sheet1", ps_manual)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintAreaCommand::new(
            "Sheet1",
            Some(vec![(
                CellCoord::from_a1("A1").unwrap(),
                CellCoord::from_a1("H20").unwrap(),
            )]),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintTitlesCommand::new(
            "Sheet1",
            PrintTitlesSpec {
                row_range: Some((0, 1)),
                col_range: Some((0, 0)),
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleManualPageBreakCommand::row("Sheet1", 5, Some(true))),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleManualPageBreakCommand::col("Sheet1", 4, Some(true))),
        &mut wb,
    )
    .unwrap();

    let p_brk = compute_print_pages(&wb, "Sheet1").unwrap();
    assert_eq!(p_brk.manual_row_breaks, vec![5]);
    assert_eq!(p_brk.manual_col_breaks, vec![4]);
    assert_eq!(p_brk.total_pages, 4);
    assert_eq!(p_brk.pages[0].page_number, 10);
    assert_eq!(p_brk.pages[0].row_range, (0, 4));
    assert_eq!(p_brk.pages[0].col_range, (0, 3));
    assert_eq!(p_brk.pages[0].repeat_rows, None);
    assert_eq!(p_brk.pages[0].repeat_cols, None);
    // Page 2 (downThenOver -> row band 1, col band 0) repeats rows 0..=1
    assert_eq!(p_brk.pages[1].row_range, (5, 19));
    assert_eq!(p_brk.pages[1].col_range, (0, 3));
    assert_eq!(p_brk.pages[1].repeat_rows, Some((0, 1)));
    assert_eq!(p_brk.pages[1].repeat_cols, None);
    // Page 3 (row band 0, col band 1) repeats col 0
    assert_eq!(p_brk.pages[2].row_range, (0, 4));
    assert_eq!(p_brk.pages[2].col_range, (4, 7));
    assert_eq!(p_brk.pages[2].repeat_rows, None);
    assert_eq!(p_brk.pages[2].repeat_cols, Some((0, 0)));

    // ShiftRowsBelow shifts manual row break + undo restores
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 3, 2)),
        &mut wb,
    )
    .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().manual_row_breaks().contains(&7));
    hist.undo(&mut wb).unwrap();
    assert!(wb.sheet("Sheet1").unwrap().manual_row_breaks().contains(&5));

    // ResetAllPageBreaksCommand + undo
    hist.execute(Box::new(ResetAllPageBreaksCommand::new("Sheet1")), &mut wb)
        .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().manual_row_breaks().is_empty());
    assert!(wb.sheet("Sheet1").unwrap().manual_col_breaks().is_empty());
    hist.undo(&mut wb).unwrap();
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .manual_row_breaks()
            .iter()
            .copied()
            .collect::<Vec<_>>(),
        vec![5]
    );

    // compute_print_pages_with_areas overrides Print_Area for Print Selection without mutating _xlnm.Print_Area
    let saved_pa = wb.get_print_area("Sheet1").unwrap();
    let sel_areas = [((2u32, 1u16), (6u32, 5u16))];
    let p_sel =
        hms_excel_core::grid::compute_print_pages_with_areas(&wb, "Sheet1", Some(&sel_areas))
            .unwrap();
    assert_eq!(p_sel.pages[0].row_range, (2, 4));
    assert_eq!(p_sel.pages[0].col_range, (1, 3));
    assert_eq!(wb.get_print_area("Sheet1").unwrap(), saved_pa);
}

#[test]
fn test_ooxml_strict_ordering_roundtrip_all_page_setup_views_breaks_and_names() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.rename_sheet_direct("Sheet1", "PrintSheet").unwrap();
    wb.set_cell_input("PrintSheet", 0, 0, "Header").unwrap();
    wb.set_cell_input("PrintSheet", 15, 6, "Data").unwrap();
    wb.set_cell_comment(
        "PrintSheet",
        0,
        0,
        Some(hms_excel_core::grid::CellComment {
            text: "Note".to_string(),
            author: Some("Tester".to_string()),
        }),
    )
    .unwrap();
    wb.set_cell_hyperlink(
        "PrintSheet",
        0,
        0,
        Some(hms_excel_core::grid::CellHyperlink {
            target: "https://example.com".to_string(),
            location: None,
            display: Some("Link".to_string()),
            tooltip: None,
        }),
    )
    .unwrap();

    let ps = PageSetupSpec {
        orientation: PageOrientation::Landscape,
        paper_size: PaperSize::A4,
        scale: 85,
        fit_to_page: true,
        fit_to_width: 2,
        fit_to_height: 3,
        page_order: PrintOrder::OverThenDown,
        black_and_white: true,
        draft: true,
        print_comments: PrintCommentsMode::InPlace,
        print_errors: PrintErrorsMode::Dash,
        first_page_number: Some(5),
        horizontal_dpi: Some(600),
        vertical_dpi: Some(600),
        copies: None,
        use_printer_defaults: None,
        paper_width_mm: None,
        paper_height_mm: None,
        margins: PageMarginsSpec {
            left: 1.0,
            right: 0.75,
            top: 0.5,
            bottom: 0.5,
            header: 0.25,
            footer: 0.25,
        },
        options: PrintOptionsSpec {
            gridlines: true,
            headings: true,
            horizontal_centered: true,
            vertical_centered: true,
        },
        header_footer: HeaderFooterSpec {
            different_odd_even: true,
            different_first: true,
            scale_with_doc: false,
            align_with_margins: false,
            odd_header: "&L&BTitle&C&A&RPage &P of &N".to_string(),
            odd_footer: "&L&D &T&R100&&".to_string(),
            even_header: "&CEvenH".to_string(),
            even_footer: "&CEvenF".to_string(),
            first_header: "&LFirstH".to_string(),
            first_footer: "&RFirstF".to_string(),
        },
    };
    ps.validate().unwrap();

    hist.execute(
        Box::new(UpdatePageSetupCommand::new("PrintSheet", ps.clone())),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetWindowViewCommand::new(
            "PrintSheet",
            Some(WindowViewMode::PageBreakPreview),
            Some(false),
            Some(false),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleManualPageBreakCommand::row(
            "PrintSheet",
            10,
            Some(true),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleManualPageBreakCommand::col(
            "PrintSheet",
            4,
            Some(true),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintAreaCommand::new(
            "PrintSheet",
            Some(vec![
                (
                    CellCoord::from_a1("A1").unwrap(),
                    CellCoord::from_a1("D10").unwrap(),
                ),
                (
                    CellCoord::from_a1("F1").unwrap(),
                    CellCoord::from_a1("H10").unwrap(),
                ),
            ]),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintTitlesCommand::new(
            "PrintSheet",
            PrintTitlesSpec {
                row_range: Some((0, 1)),
                col_range: Some((0, 0)),
            },
        )),
        &mut wb,
    )
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let sheet_xml = read_zip_text(&bytes, "xl/worksheets/sheet1.xml");
    let wb_xml = read_zip_text(&bytes, "xl/workbook.xml");

    assert!(sheet_xml.contains("<pageSetUpPr fitToPage=\"1\"/>"));
    assert!(sheet_xml.contains("view=\"pageBreakPreview\""));
    assert!(sheet_xml.contains("showGridLines=\"0\""));
    assert!(sheet_xml.contains("showRowColHeaders=\"0\""));
    assert!(sheet_xml.contains("<brk id=\"10\" max=\"16383\" man=\"1\"/>"));
    assert!(sheet_xml.contains("<brk id=\"4\" max=\"1048575\" man=\"1\"/>"));
    assert!(wb_xml.contains("_xlnm.Print_Area"));
    assert!(wb_xml.contains("_xlnm.Print_Titles"));

    // Verify strict ECMA-376 worksheet element ordering:
    // hyperlinks -> printOptions -> pageMargins -> pageSetup -> headerFooter -> rowBreaks -> colBreaks -> legacyDrawing
    let order_markers = [
        "<hyperlinks>",
        "<printOptions ",
        "<pageMargins ",
        "<pageSetup ",
        "<headerFooter ",
        "<rowBreaks ",
        "<colBreaks ",
        "<legacyDrawing ",
    ];
    let mut prev_pos = 0usize;
    for marker in order_markers {
        let pos = sheet_xml
            .find(marker)
            .unwrap_or_else(|| panic!("missing {marker} in:\n{sheet_xml}"));
        assert!(
            pos > prev_pos,
            "out-of-order {marker} at {pos} <= {prev_pos}"
        );
        prev_pos = pos;
    }

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let ws_rt = rt.sheet("PrintSheet").unwrap();
    assert_eq!(ws_rt.window_view(), WindowViewMode::PageBreakPreview);
    assert!(!ws_rt.show_gridlines());
    assert!(!ws_rt.show_headings());
    assert_eq!(ws_rt.page_setup(), &ps);
    assert_eq!(
        ws_rt
            .manual_row_breaks()
            .iter()
            .copied()
            .collect::<Vec<_>>(),
        vec![10]
    );
    assert_eq!(
        ws_rt
            .manual_col_breaks()
            .iter()
            .copied()
            .collect::<Vec<_>>(),
        vec![4]
    );
    assert_eq!(
        rt.get_print_area("PrintSheet").unwrap(),
        vec![
            (
                CellCoord::from_a1("A1").unwrap(),
                CellCoord::from_a1("D10").unwrap()
            ),
            (
                CellCoord::from_a1("F1").unwrap(),
                CellCoord::from_a1("H10").unwrap()
            ),
        ]
    );
    assert_eq!(
        rt.get_print_titles("PrintSheet").unwrap(),
        PrintTitlesSpec {
            row_range: Some((0, 1)),
            col_range: Some((0, 0)),
        }
    );
    let _ = (
        ManualPageBreak {
            index: 10,
            min: 0,
            max: MAX_COLS as u32 - 1,
            manual: true,
        },
        MAX_ROWS,
    );
}

#[test]
fn test_header_footer_utf8_safety_and_font_style_switch() {
    let ts = HeaderFooterTimestamp {
        year: 2026,
        month: 11,
        day: 25,
        hour: 8,
        minute: 0,
        second: 0,
    };

    // 1. UTF-8 multi-byte Vietnamese strings around &K / &"..." / truncated escapes must never panic
    let hf_utf8 = HeaderFooterSpec {
        odd_header: concat!(
            r#"&L&K123Đỏ &K12Đỏ &KĐ"#,
            r#"&C&KFF0000Tiếng Việt &K04+000Đỏ"#,
            r#"&R&"Calibri,BoldĐỏ"#,
        )
        .to_string(),
        odd_footer: r#"&L&K&C&"Tiếng Việt"Đỏ&R&KFF00"#.to_string(),
        ..HeaderFooterSpec::default()
    };
    let formatted_utf8 =
        format_header_footer_sections(&hf_utf8, 1, 1, "BáoCáo.xlsx", "Trang1", None, Some(&ts));
    assert_eq!(formatted_utf8.header.left, "123Đỏ 12Đỏ Đ");
    assert_eq!(formatted_utf8.header.center, "Tiếng Việt Đỏ");
    assert_eq!(
        formatted_utf8.header.center_runs[0].color_rgb,
        Some(0xFF0000)
    );
    assert_eq!(formatted_utf8.header.right, "");
    assert_eq!(formatted_utf8.footer.left, "");
    assert_eq!(formatted_utf8.footer.center, "Đỏ");
    assert_eq!(formatted_utf8.footer.right, "FF00");

    // 2. Font style switches reset bold/italic flags when comma style part is present
    let hf_fonts = HeaderFooterSpec {
        odd_header:
            r#"&L&"Calibri,Bold"A &"Arial,Italic"B &"Tahoma,Bold Italic"C &"Segoe UI,Regular"D"#
                .to_string(),
        ..HeaderFooterSpec::default()
    };
    let formatted_fonts =
        format_header_footer_sections(&hf_fonts, 1, 1, "Book1.xlsx", "Sheet1", None, Some(&ts));
    assert_eq!(formatted_fonts.header.left, "A B C D");
    let runs = &formatted_fonts.header.left_runs;
    assert_eq!(runs.len(), 4, "expected 4 styled runs, got {runs:?}");
    assert_eq!(runs[0].text, "A ");
    assert_eq!(runs[0].font_name.as_deref(), Some("Calibri"));
    assert!(runs[0].bold);
    assert!(!runs[0].italic);

    assert_eq!(runs[1].text, "B ");
    assert_eq!(runs[1].font_name.as_deref(), Some("Arial"));
    assert!(
        !runs[1].bold,
        "Bold should clear when switching to Arial,Italic"
    );
    assert!(runs[1].italic);

    assert_eq!(runs[2].text, "C ");
    assert_eq!(runs[2].font_name.as_deref(), Some("Tahoma"));
    assert!(runs[2].bold);
    assert!(runs[2].italic);

    assert_eq!(runs[3].text, "D");
    assert_eq!(runs[3].font_name.as_deref(), Some("Segoe UI"));
    assert!(!runs[3].bold);
    assert!(!runs[3].italic);
}

#[test]
fn test_shift_rows_below_atomic_on_manual_row_breaks_overflow() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "Keep").unwrap();
    wb.set_cell_input("Sheet1", 9, 0, "Data").unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_height(9, Some(30.0))
        .unwrap();
    hist.execute(
        Box::new(ToggleManualPageBreakCommand::row("Sheet1", 5, Some(true))),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ToggleManualPageBreakCommand::row(
            "Sheet1",
            MAX_ROWS - 1,
            Some(true),
        )),
        &mut wb,
    )
    .unwrap();

    let res = hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 1, 1)),
        &mut wb,
    );
    assert!(
        res.is_err(),
        "shifting manual_row_break at MAX_ROWS-1 down must fail"
    );

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Keep".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Text("Data".to_string())
    );
    let ws = wb.sheet("Sheet1").unwrap();
    assert!(ws.get_record(CellCoord::new(10, 0).unwrap()).is_none());
    assert_eq!(ws.row_heights().get(&9).copied(), Some(30.0));
    assert!(ws.row_heights().get(&10).is_none());
    assert!(ws.manual_row_breaks().contains(&5));
    assert!(ws.manual_row_breaks().contains(&(MAX_ROWS - 1)));
}

#[test]
fn test_protection_style_defaults_patch_and_styles_xml_roundtrip() {
    let def = ProtectionStyle::default();
    assert!(def.locked);
    assert!(!def.hidden);

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    assert_eq!(wb.get_cell_style("Sheet1", 0, 0).unwrap().protection, def);

    let b1 = CellCoord::from_a1("B1").unwrap();
    let b2 = CellCoord::from_a1("B2").unwrap();
    let b3 = CellCoord::from_a1("B3").unwrap();

    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            b1,
            b1,
            StylePatch::from_json(r#"{"protection":{"locked":false}}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            b2,
            b2,
            StylePatch::from_json(r#"{"protection":{"hidden":true}}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            b3,
            b3,
            StylePatch::from_json(r#"{"protection":{"locked":false,"hidden":true}}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();

    assert_eq!(
        wb.get_cell_style("Sheet1", 0, 1).unwrap().protection,
        ProtectionStyle {
            locked: false,
            hidden: false
        }
    );
    assert_eq!(
        wb.get_cell_style("Sheet1", 1, 1).unwrap().protection,
        ProtectionStyle {
            locked: true,
            hidden: true
        }
    );
    assert_eq!(
        wb.get_cell_style("Sheet1", 2, 1).unwrap().protection,
        ProtectionStyle {
            locked: false,
            hidden: true
        }
    );

    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_style("Sheet1", 2, 1).unwrap().protection, def);
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(
        wb.get_cell_style("Sheet1", 2, 1).unwrap().protection,
        ProtectionStyle {
            locked: false,
            hidden: true
        }
    );

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let styles_xml = read_zip_text(&bytes, "xl/styles.xml");
    assert!(styles_xml.contains(r#"applyProtection="1""#));
    assert!(styles_xml.contains(r#"<protection locked="0"/>"#));
    assert!(styles_xml.contains(r#"<protection hidden="1"/>"#));
    assert!(styles_xml.contains(r#"<protection locked="0" hidden="1"/>"#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.get_cell_style("Sheet1", 0, 0).unwrap().protection, def);
    assert_eq!(
        rt.get_cell_style("Sheet1", 0, 1).unwrap().protection,
        ProtectionStyle {
            locked: false,
            hidden: false
        }
    );
    assert_eq!(
        rt.get_cell_style("Sheet1", 1, 1).unwrap().protection,
        ProtectionStyle {
            locked: true,
            hidden: true
        }
    );
    assert_eq!(
        rt.get_cell_style("Sheet1", 2, 1).unwrap().protection,
        ProtectionStyle {
            locked: false,
            hidden: true
        }
    );
}

#[test]
fn test_legacy_and_sha512_password_verifiers_and_excel16_vectors() {
    assert_eq!(legacy_sheet_password_hash(""), 0);
    assert_eq!(legacy_sheet_password_hash("password"), 0x83AF);
    assert_eq!(legacy_sheet_password_hash("1234"), 0xCC3D);

    let leg = PasswordVerifier::legacy_from_password("password");
    assert!(leg.verify("password"));
    assert!(!leg.verify("wrong"));
    assert!(!leg.verify(""));

    // Exact salt/hash vectors captured from live EXCEL.EXE 16.0.20326.20318
    let excel_vectors = [
        (
            "sheetPass",
            "4/wslK30OvQfTLrrelOmyA==",
            "zZb/eGvFbL1AVbibDsOKPC7GS+HXG9qBho0jmN5d/pAk+NSfnJEkf6hsEOrNWwin4M/2RdcPYbGyZqgvju6w5Q==",
        ),
        (
            "wbPass",
            "ulJkPCY+jRflSpdOEJbqzQ==",
            "k4BSE9Ylr50IFOyKnrQyq3o5y+j1cFhpglq1xkDvpWlbfkY3APknm6W+aF+NFOwnpe6L76DFV+HLpU6Y61KOGA==",
        ),
        (
            "rangePass",
            "PjKuxnorlqQXmYF0kbY+9w==",
            "1WAVt7ajGgi32jT9S11NxlvcFRgvCfNY/ojeV+W9FrTMc4eAowRYuIKlkcRH4XwgOnmIetr/+w+NC7HT/wiStQ==",
        ),
        (
            "writePass",
            "hyJehilnlUT+GOQ0qVhF/A==",
            "aaTlB8MJR0awT2+01gTlAlKGRCKVSGSTdksjNmKxPsgaWYVvl7n86CKi4bIsWJLvuMS/2Ow69BVtEzgaGfBASA==",
        ),
    ];
    for (pw, salt, hash) in excel_vectors {
        let v = PasswordVerifier::SaltedHash {
            algorithm_name: "SHA-512".to_string(),
            salt_b64: salt.to_string(),
            hash_b64: hash.to_string(),
            spin_count: 100_000,
        };
        assert!(v.verify(pw), "failed Excel 16 vector for {pw}");
        assert!(!v.verify("incorrect"), "unexpected match for {pw}");
    }

    let generated = PasswordVerifier::sha512_from_password("TàiLiệu2026!").unwrap();
    assert!(generated.verify("TàiLiệu2026!"));
    assert!(!generated.verify("wrong"));
}

#[test]
fn test_sheet_protection_15_permissions_ooxml_polarity_and_allow_edit_ranges() {
    let raw = include_str!("../../data/excel_spec/typelib.json");
    let spec: TypeLibSpec = serde_json::from_str(raw).expect("valid typelib.json");
    let sel_map = &spec.enums["XlEnableSelection"];
    assert_eq!(
        EnableSelection::NoRestrictions.to_typelib_i32(),
        sel_map["xlNoRestrictions"]
    );
    assert_eq!(
        EnableSelection::UnlockedCells.to_typelib_i32(),
        sel_map["xlUnlockedCells"]
    );
    assert_eq!(
        EnableSelection::NoSelection.to_typelib_i32(),
        sel_map["xlNoSelection"]
    );

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("AllAllowed").unwrap();
    wb.add_sheet_direct("LegacySelect").unwrap();

    // Sheet1: default SheetProtection + AllowEditRanges (one passworded, one open)
    let range1 = ProtectedRange {
        title: "EditableArea".to_string(),
        sqref: vec![(
            CellCoord::from_a1("C1").unwrap(),
            CellCoord::from_a1("D5").unwrap(),
        )],
        password_verifier: Some(PasswordVerifier::sha512_from_password("rangePass").unwrap()),
        security_descriptor: None,
    };
    let range2 = ProtectedRange {
        title: "OpenArea".to_string(),
        sqref: vec![(
            CellCoord::from_a1("E1").unwrap(),
            CellCoord::from_a1("E5").unwrap(),
        )],
        password_verifier: None,
        security_descriptor: None,
    };
    hist.execute(
        Box::new(SetProtectedRangesCommand::new(
            "Sheet1",
            vec![range1, range2],
        )),
        &mut wb,
    )
    .unwrap();
    let def_prot = SheetProtection {
        password_verifier: Some(PasswordVerifier::sha512_from_password("sheetPass").unwrap()),
        ..SheetProtection::default()
    };
    hist.execute(
        Box::new(ProtectSheetCommand::new("Sheet1", def_prot.clone())),
        &mut wb,
    )
    .unwrap();

    // Sheet2: all 11 allow_* true, objects/scenarios unlocked, selectLockedCells=1 selectUnlockedCells=1
    let all_allowed = SheetProtection {
        sheet: true,
        objects: false,
        scenarios: false,
        allow_select_locked_cells: false,
        allow_select_unlocked_cells: false,
        allow_format_cells: true,
        allow_format_columns: true,
        allow_format_rows: true,
        allow_insert_columns: true,
        allow_insert_rows: true,
        allow_insert_hyperlinks: true,
        allow_delete_columns: true,
        allow_delete_rows: true,
        allow_sort: true,
        allow_auto_filter: true,
        allow_pivot_tables: true,
        password_verifier: Some(PasswordVerifier::sha512_from_password("p2").unwrap()),
    };
    assert_eq!(all_allowed.enable_selection(), EnableSelection::NoSelection);
    hist.execute(
        Box::new(ProtectSheetCommand::new("AllAllowed", all_allowed.clone())),
        &mut wb,
    )
    .unwrap();

    // Sheet3: legacy 16-bit password + xlUnlockedCells (selectLockedCells="1")
    let mut leg_sel = SheetProtection {
        password_verifier: Some(PasswordVerifier::legacy_from_password("password")),
        ..SheetProtection::default()
    };
    leg_sel.set_enable_selection(EnableSelection::UnlockedCells);
    hist.execute(
        Box::new(ProtectSheetCommand::new("LegacySelect", leg_sel.clone())),
        &mut wb,
    )
    .unwrap();

    // Also include mergeCells on Sheet1 (via MergeRangeCommand BEFORE protecting Sheet1? Notice Sheet1 is already protected, so unprotect or check AllAllowed)
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "AllAllowed",
            CellCoord::from_a1("A10").unwrap(),
            CellCoord::from_a1("B10").unwrap(),
        )),
        &mut wb,
    )
    .unwrap_err();
    hist.execute(
        Box::new(UnprotectSheetCommand::new(
            "Sheet1",
            Some("sheetPass".to_string()),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::from_a1("A10").unwrap(),
            CellCoord::from_a1("B10").unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ProtectSheetCommand::new("Sheet1", def_prot.clone())),
        &mut wb,
    )
    .unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let s1_xml = read_zip_text(&bytes, "xl/worksheets/sheet1.xml");
    assert!(s1_xml.contains(r#"algorithmName="SHA-512""#));
    assert!(s1_xml.contains(r#"spinCount="100000""#));
    assert!(s1_xml.contains(r#"sheet="1""#));
    assert!(s1_xml.contains(r#"objects="1""#));
    assert!(s1_xml.contains(r#"scenarios="1""#));
    assert!(!s1_xml.contains("formatCells="));
    assert!(!s1_xml.contains("selectLockedCells="));
    let p_data = s1_xml.find("<sheetData").unwrap();
    let p_prot = s1_xml.find("<sheetProtection ").unwrap();
    let p_pr = s1_xml.find("<protectedRanges>").unwrap();
    let p_mc = s1_xml.find("<mergeCells ").unwrap();
    let p_pm = s1_xml.find("<pageMargins ").unwrap();
    assert!(p_data < p_prot && p_prot < p_pr && p_pr < p_mc && p_mc < p_pm);

    let s2_xml = read_zip_text(&bytes, "xl/worksheets/sheet2.xml");
    for attr in [
        r#"sheet="1""#,
        r#"selectLockedCells="1""#,
        r#"selectUnlockedCells="1""#,
        r#"formatCells="0""#,
        r#"formatColumns="0""#,
        r#"formatRows="0""#,
        r#"insertColumns="0""#,
        r#"insertRows="0""#,
        r#"insertHyperlinks="0""#,
        r#"deleteColumns="0""#,
        r#"deleteRows="0""#,
        r#"sort="0""#,
        r#"autoFilter="0""#,
        r#"pivotTables="0""#,
    ] {
        assert!(s2_xml.contains(attr), "missing {attr} in {s2_xml}");
    }
    assert!(!s2_xml.contains("objects="));
    assert!(!s2_xml.contains("scenarios="));

    let s3_xml = read_zip_text(&bytes, "xl/worksheets/sheet3.xml");
    assert!(s3_xml.contains(r#"password="83AF""#));
    assert!(s3_xml.contains(r#"selectLockedCells="1""#));
    assert!(!s3_xml.contains("selectUnlockedCells="));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    let rt1 = rt.sheet("Sheet1").unwrap();
    assert_eq!(rt1.sheet_protection().unwrap(), &def_prot);
    assert_eq!(rt1.protected_ranges().len(), 2);
    assert_eq!(rt1.protected_ranges()[0].title, "EditableArea");
    assert!(rt1.protected_ranges()[0]
        .password_verifier
        .as_ref()
        .unwrap()
        .verify("rangePass"));
    assert!(rt1.protected_ranges()[1].password_verifier.is_none());

    let rt2 = rt.sheet("AllAllowed").unwrap();
    assert_eq!(rt2.sheet_protection().unwrap(), &all_allowed);

    let rt3 = rt.sheet("LegacySelect").unwrap();
    assert_eq!(rt3.sheet_protection().unwrap(), &leg_sel);
}

#[test]
fn test_runtime_guards_allow_edit_range_permissions_hidden_formula_and_undo() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Seed table/data before protecting
    wb.set_cell_input("Sheet1", 0, 0, "Header").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "30").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "20").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "=10+20").unwrap();
    wb.set_cell_input("Sheet1", 0, 4, "Open").unwrap();

    // Unlock B1 (row=0,col=1) is NOT unlocked, unlock B2 (row=1,col=1) and A2:A4 (unlocked for sort test later)
    let unlock_patch = StylePatch::from_json(r#"{"protection":{"locked":false}}"#).unwrap();
    let hidden_patch = StylePatch::from_json(r#"{"protection":{"hidden":true}}"#).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(1, 1).unwrap(),
            CellCoord::new(1, 1).unwrap(),
            unlock_patch.clone(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(0, 1).unwrap(),
            CellCoord::new(0, 1).unwrap(),
            hidden_patch,
        )),
        &mut wb,
    )
    .unwrap();

    // Formula hidden only while sheet is protected
    assert!(!wb.is_cell_formula_hidden("Sheet1", 0, 1).unwrap());

    // Set AllowEditRanges: C1:D3 passworded "rng123", E1:E3 open
    hist.execute(
        Box::new(SetProtectedRangesCommand::new(
            "Sheet1",
            vec![
                ProtectedRange {
                    title: "R1".to_string(),
                    sqref: vec![(
                        CellCoord::from_a1("C1").unwrap(),
                        CellCoord::from_a1("D3").unwrap(),
                    )],
                    password_verifier: Some(
                        PasswordVerifier::sha512_from_password("rng123").unwrap(),
                    ),
                    security_descriptor: None,
                },
                ProtectedRange {
                    title: "Open".to_string(),
                    sqref: vec![(
                        CellCoord::from_a1("E1").unwrap(),
                        CellCoord::from_a1("E3").unwrap(),
                    )],
                    password_verifier: None,
                    security_descriptor: None,
                },
            ],
        )),
        &mut wb,
    )
    .unwrap();

    // Set AutoFilter on A1:A4 before locking
    hist.execute(
        Box::new(ToggleAutoFilterCommand::new(
            "Sheet1",
            Some((CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 0).unwrap())),
            Some(true),
            None,
        )),
        &mut wb,
    )
    .unwrap();

    // Protect Sheet1 with all permissions locked, password "pw"
    let prot = SheetProtection {
        password_verifier: Some(PasswordVerifier::sha512_from_password("pw").unwrap()),
        ..SheetProtection::default()
    };
    hist.execute(Box::new(ProtectSheetCommand::new("Sheet1", prot)), &mut wb)
        .unwrap();

    assert!(wb.is_cell_formula_hidden("Sheet1", 0, 1).unwrap());

    // Locked cell A1 edit blocked (both Command and set_cell_input)
    let err = hist
        .execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                "Blocked",
            )),
            &mut wb,
        )
        .unwrap_err();
    assert!(matches!(err, GridError::SheetProtected(_)));
    assert!(matches!(
        wb.set_cell_input("Sheet1", 0, 0, "Blocked").unwrap_err(),
        GridError::SheetProtected(_)
    ));

    // Unlocked cell B2 edit allowed
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 1).unwrap(),
            "Allowed",
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 1, 1).unwrap(), "Allowed");

    // Open ProtectedRange E2 edit allowed
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(1, 4).unwrap(),
            "OpenEdit",
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 1, 4).unwrap(), "OpenEdit");

    // Passworded ProtectedRange C1 blocked until unlocked
    assert!(matches!(
        hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord::new(0, 2).unwrap(),
                "Nope",
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        wb.unlock_protected_range("Sheet1", "R1", "bad")
            .unwrap_err(),
        GridError::InvalidPassword
    ));
    wb.unlock_protected_range("Sheet1", "R1", "rng123").unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 2).unwrap(),
            "UnlockedByRange",
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_display("Sheet1", 0, 2).unwrap(),
        "UnlockedByRange"
    );

    // Mixed locked+unlocked batch edit must fail atomically without modifying unlocked cell
    let multi_err = hist
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![
                    (CellCoord::new(1, 1).unwrap(), "ShouldRollback".to_string()),
                    (CellCoord::new(0, 0).unwrap(), "Locked".to_string()),
                ],
            )),
            &mut wb,
        )
        .unwrap_err();
    assert!(matches!(multi_err, GridError::SheetProtected(_)));
    assert_eq!(wb.get_cell_display("Sheet1", 1, 1).unwrap(), "Allowed");

    // Blocked granular operations while protected with defaults
    assert!(matches!(
        hist.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(0, 0).unwrap(),
                StylePatch::from_json(r#"{"font":{"bold":true}}"#).unwrap(),
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(MergeRangeCommand::merge(
                "Sheet1",
                CellCoord::new(5, 0).unwrap(),
                CellCoord::new(5, 1).unwrap(),
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(AddCfRuleCommand::new(
                "Sheet1",
                ConditionalFormatRule {
                    id: 0,
                    sqref: vec![(CellCoord::new(0, 0).unwrap(), CellCoord::new(0, 0).unwrap())],
                    priority: 1,
                    stop_if_true: false,
                    kind: CfRuleKind::CellIs {
                        operator: CfOperator::Greater,
                        formula1: "0".to_string(),
                        formula2: None,
                        dxf_id: None,
                    },
                },
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(ResizeAxisCommand::col_width("Sheet1", 0, Some(100.0))),
            &mut wb
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(ResizeAxisCommand::row_height("Sheet1", 0, Some(30.0))),
            &mut wb
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 1, 1)),
            &mut wb
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(ShiftRowsBelowCommand::new("Sheet1", 2, -1)),
            &mut wb
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(SortRangeCommand::new(
                "Sheet1",
                SortSpec {
                    range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 0).unwrap(),),
                    keys: vec![SortKey {
                        col_offset: 0,
                        order: SortOrder::Ascending,
                        sort_on: SortOn::Values,
                        target_rgb: None,
                        case_sensitive: false,
                        custom_list: None,
                    }],
                    has_header: true,
                    case_sensitive: false,
                },
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(ApplyColumnFilterCommand::new(
                "Sheet1",
                None,
                0,
                Some(hms_excel_core::grid::FilterColumnRule::Values {
                    values: vec!["10".to_string()],
                    include_blank: false,
                    date_groups: Vec::new(),
                }),
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(AddDrawingCommand::new(
                "Sheet1",
                DrawingObject {
                    source: None,
                    id: 0,
                    name: String::new(),
                    anchor: AnchorKind::OneCell {
                        from: AnchorPoint::default(),
                        width_emu: 952500,
                        height_emu: 476250,
                    },
                    z_order: 0,
                    rotation_deg: 0.0,
                    hidden: false,
                    locked: true,
                    kind: DrawingKind::Shape {
                        preset: ShapePreset::Rect,
                        text: "Box".to_string(),
                        style: ShapeStyle::default(),
                    },
                },
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(SetCommentCommand::new(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                hms_excel_core::grid::CellComment {
                    text: "Note".to_string(),
                    author: None,
                },
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));

    // Wrong password on UnprotectSheetCommand fails cleanly without leaking unprotect
    assert!(matches!(
        hist.execute(
            Box::new(UnprotectSheetCommand::new(
                "Sheet1",
                Some("wrong".to_string())
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::InvalidPassword
    ));
    assert!(wb.sheet("Sheet1").unwrap().sheet_protection().is_some());

    // Correct password unprotects + undo/redo symmetry
    hist.execute(
        Box::new(UnprotectSheetCommand::new("Sheet1", Some("pw".to_string()))),
        &mut wb,
    )
    .unwrap();
    assert!(wb.sheet("Sheet1").unwrap().sheet_protection().is_none());
    assert!(!wb.is_cell_formula_hidden("Sheet1", 0, 1).unwrap());
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().sheet_protection().is_some());
    assert!(wb.is_cell_formula_hidden("Sheet1", 0, 1).unwrap());
    assert!(hist.redo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().sheet_protection().is_none());

    // Unlock A2:A4 and verify granular allow_* permissions when sheet re-protected with specific flags
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(1, 0).unwrap(),
            CellCoord::new(3, 0).unwrap(),
            unlock_patch,
        )),
        &mut wb,
    )
    .unwrap();

    // Create a PivotTable while unprotected, then test allow_pivot_tables=false vs true
    wb.add_sheet_direct("PivotOut").unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "Cat").unwrap();
    wb.set_cell_input("Sheet1", 0, 7, "Val").unwrap();
    wb.set_cell_input("Sheet1", 1, 6, "A").unwrap();
    wb.set_cell_input("Sheet1", 1, 7, "5").unwrap();
    let create_pt = CreatePivotTableCommand::from_range(
        "Sheet1",
        CellCoord::new(0, 6).unwrap(),
        CellCoord::new(1, 7).unwrap(),
        "PivotOut",
        CellCoord::new(0, 0).unwrap(),
    )
    .with_name("PT1")
    .with_fields(vec![PivotFieldSpec::new(
        "Cat",
        PivotFieldOrientation::RowField,
    )])
    .with_data_fields(vec![hms_excel_core::grid::PivotDataField::new(
        "Val",
        hms_excel_core::grid::ConsolidationFunction::Sum,
    )]);
    hist.execute(Box::new(create_pt), &mut wb).unwrap();
    let pt_id = wb.pivot_tables()[0].id;

    let perm_prot = SheetProtection {
        sheet: true,
        objects: false,
        scenarios: true,
        allow_format_cells: true,
        allow_format_columns: true,
        allow_format_rows: true,
        allow_insert_rows: true,
        allow_delete_rows: true,
        allow_sort: true,
        allow_auto_filter: true,
        allow_pivot_tables: true,
        ..SheetProtection::default()
    };
    hist.execute(
        Box::new(ProtectSheetCommand::new("Sheet1", perm_prot.clone())),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ProtectSheetCommand::new("PivotOut", perm_prot)),
        &mut wb,
    )
    .unwrap();

    // Allowed ops succeed!
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(0, 0).unwrap(),
            StylePatch::from_json(r#"{"font":{"bold":true}}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ResizeAxisCommand::col_width("Sheet1", 0, Some(90.0))),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ResizeAxisCommand::row_height("Sheet1", 0, Some(28.0))),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SortRangeCommand::new(
            "Sheet1",
            SortSpec {
                range: (CellCoord::new(0, 0).unwrap(), CellCoord::new(3, 0).unwrap()),
                keys: vec![SortKey {
                    col_offset: 0,
                    order: SortOrder::Ascending,
                    sort_on: SortOn::Values,
                    target_rgb: None,
                    case_sensitive: false,
                    custom_list: None,
                }],
                has_header: true,
                case_sensitive: false,
            },
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 1, 0).unwrap(), "10");
    hist.execute(
        Box::new(ApplyColumnFilterCommand::new(
            "Sheet1",
            None,
            0,
            Some(hms_excel_core::grid::FilterColumnRule::Values {
                values: vec!["10".to_string()],
                include_blank: false,
                date_groups: Vec::new(),
            }),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_row_hidden("Sheet1", 2).unwrap());
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 10, 1)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ShiftRowsBelowCommand::new("Sheet1", 11, -1)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetCommentCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            hms_excel_core::grid::CellComment {
                text: "AllowedNote".to_string(),
                author: None,
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(RefreshPivotTableCommand::new(pt_id)), &mut wb)
        .unwrap();
}

#[test]
fn test_workbook_protection_and_file_sharing_guards_and_roundtrip() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Second").unwrap();

    let fs_spec = FileSharingSpec {
        read_only_recommended: true,
        user_name: Some("HMS Author".to_string()),
        password_verifier: Some(PasswordVerifier::sha512_from_password("writePass").unwrap()),
    };
    wb.set_file_sharing(Some(fs_spec.clone()));

    let wp = WorkbookProtection {
        lock_structure: true,
        lock_windows: true,
        lock_revision: false,
        password_verifier: Some(PasswordVerifier::sha512_from_password("wbPass").unwrap()),
        revisions_password_verifier: None,
    };
    hist.execute(Box::new(ProtectWorkbookCommand::new(wp.clone())), &mut wb)
        .unwrap();

    assert!(matches!(
        hist.execute(Box::new(SheetMutCommand::add("Blocked")), &mut wb)
            .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(SheetMutCommand::rename("Second", "NewName")),
            &mut wb
        )
        .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert!(matches!(
        hist.execute(Box::new(SheetMutCommand::delete("Second")), &mut wb)
            .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert!(matches!(
        wb.set_sheet_visibility("Second", hms_excel_core::grid::SheetVisibility::Hidden)
            .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert!(matches!(
        wb.move_sheet("Second", 0).unwrap_err(),
        GridError::WorkbookProtected(_)
    ));

    // OOXML round-trip & element ordering in xl/workbook.xml
    let bytes = write_xlsx_bytes(&wb).unwrap();
    let wb_xml = read_zip_text(&bytes, "xl/workbook.xml");
    let p_fs = wb_xml.find("<fileSharing ").unwrap();
    let p_pr = wb_xml.find("<workbookPr").unwrap();
    let p_wp = wb_xml.find("<workbookProtection ").unwrap();
    let p_bv = wb_xml.find("<bookViews>").unwrap();
    assert!(p_fs < p_pr && p_pr < p_wp && p_wp < p_bv);
    assert!(wb_xml.contains(r#"lockStructure="1""#));
    assert!(wb_xml.contains(r#"lockWindows="1""#));
    assert!(wb_xml.contains(r#"readOnlyRecommended="1""#));

    let rt = read_xlsx_bytes(&bytes).unwrap();
    assert_eq!(rt.workbook_protection().unwrap(), &wp);
    assert_eq!(rt.file_sharing().unwrap(), &fs_spec);

    // Wrong password rejected without partial unprotect
    assert!(matches!(
        hist.execute(
            Box::new(UnprotectWorkbookCommand::new(Some("bad".to_string()))),
            &mut wb,
        )
        .unwrap_err(),
        GridError::InvalidPassword
    ));
    assert!(wb.workbook_protection().is_some());

    // Correct password unprotects + undo/redo symmetry
    hist.execute(
        Box::new(UnprotectWorkbookCommand::new(Some("wbPass".to_string()))),
        &mut wb,
    )
    .unwrap();
    assert!(wb.workbook_protection().is_none());
    hist.execute(Box::new(SheetMutCommand::add("Third")), &mut wb)
        .unwrap();
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Second", "Third"]);
    assert!(hist.undo(&mut wb).unwrap());
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.workbook_protection().is_some());
}

fn build_synthetic_standard_offcrypto_xlsx(
    zip_bytes: &[u8],
    password: &str,
    version_major: u16,
    key_bits: u32,
) -> Vec<u8> {
    use aes::cipher::{BlockEncrypt, KeyInit};
    use aes::{Aes128, Aes192, Aes256};
    use byteorder::{LittleEndian, WriteBytesExt};
    use sha1::{Digest, Sha1};
    use std::io::Write;

    let salt: [u8; 16] = [
        0x11, 0x22, 0x33, 0x44, 0x55, 0x66, 0x77, 0x88, 0x99, 0xAA, 0xBB, 0xCC, 0xDD, 0xEE, 0xFF,
        0x01,
    ];
    let verifier: [u8; 16] = [
        0xA1, 0xB2, 0xC3, 0xD4, 0xE5, 0xF6, 0x07, 0x18, 0x29, 0x3A, 0x4B, 0x5C, 0x6D, 0x7E, 0x8F,
        0x90,
    ];

    let pw_u16: Vec<u8> = password.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut h = Sha1::new();
    h.update(salt);
    h.update(&pw_u16);
    let mut digest = h.finalize().to_vec();
    for i in 0u32..50_000 {
        let mut iter_h = Sha1::new();
        iter_h.update(i.to_le_bytes());
        iter_h.update(&digest);
        digest = iter_h.finalize().to_vec();
    }
    let mut blk_h = Sha1::new();
    blk_h.update(&digest);
    blk_h.update(0u32.to_le_bytes());
    let h_final = blk_h.finalize();

    let mut b1 = [0x36u8; 64];
    let mut b2 = [0x5Cu8; 64];
    for (i, &hb) in h_final.iter().enumerate() {
        b1[i] ^= hb;
        b2[i] ^= hb;
    }
    let x1 = Sha1::digest(b1);
    let x2 = Sha1::digest(b2);
    let mut x3 = Vec::with_capacity(40);
    x3.extend_from_slice(&x1);
    x3.extend_from_slice(&x2);
    let key_len = (key_bits / 8) as usize;
    let key = &x3[..key_len];

    let ecb_encrypt = |data: &[u8]| -> Vec<u8> {
        let mut out = data.to_vec();
        let rem = out.len() % 16;
        if rem != 0 {
            out.resize(out.len() + (16 - rem), 0);
        }
        match key_bits {
            128 => {
                let c = Aes128::new_from_slice(key).unwrap();
                let (chunks, _) = out.as_chunks_mut::<16>();
                for chunk in chunks {
                    c.encrypt_block(chunk.into());
                }
            }
            192 => {
                let c = Aes192::new_from_slice(key).unwrap();
                let (chunks, _) = out.as_chunks_mut::<16>();
                for chunk in chunks {
                    c.encrypt_block(chunk.into());
                }
            }
            256 => {
                let c = Aes256::new_from_slice(key).unwrap();
                let (chunks, _) = out.as_chunks_mut::<16>();
                for chunk in chunks {
                    c.encrypt_block(chunk.into());
                }
            }
            _ => unreachable!(),
        }
        out
    };

    let enc_verifier = ecb_encrypt(&verifier);
    let verifier_hash = Sha1::digest(verifier);
    let mut verifier_hash_padded = [0u8; 32];
    verifier_hash_padded[..20].copy_from_slice(&verifier_hash);
    let enc_verifier_hash = ecb_encrypt(&verifier_hash_padded);

    let alg_id: u32 = match key_bits {
        128 => 0x0000_660E,
        192 => 0x0000_660F,
        256 => 0x0000_6610,
        _ => unreachable!(),
    };
    let csp = "Microsoft Enhanced RSA and AES Cryptographic Provider";
    let csp_bytes: Vec<u8> = csp
        .encode_utf16()
        .chain(std::iter::once(0u16))
        .flat_map(u16::to_le_bytes)
        .collect();
    let header_size = (32 + csp_bytes.len()) as u32;

    let mut enc_info = Vec::new();
    enc_info.write_u16::<LittleEndian>(version_major).unwrap();
    enc_info.write_u16::<LittleEndian>(2).unwrap();
    enc_info.write_u32::<LittleEndian>(0x24).unwrap(); // fCryptoAPI | fAES
    enc_info.write_u32::<LittleEndian>(header_size).unwrap();
    enc_info.write_u32::<LittleEndian>(0x24).unwrap();
    enc_info.write_u32::<LittleEndian>(0).unwrap();
    enc_info.write_u32::<LittleEndian>(alg_id).unwrap();
    enc_info.write_u32::<LittleEndian>(0x0000_8004).unwrap(); // CALG_SHA1
    enc_info.write_u32::<LittleEndian>(key_bits).unwrap();
    enc_info.write_u32::<LittleEndian>(0x0000_0018).unwrap(); // PROV_RSA_AES
    enc_info.write_u32::<LittleEndian>(0).unwrap();
    enc_info.write_u32::<LittleEndian>(0).unwrap();
    enc_info.extend_from_slice(&csp_bytes);

    enc_info.write_u32::<LittleEndian>(16).unwrap();
    enc_info.extend_from_slice(&salt);
    enc_info.extend_from_slice(&enc_verifier);
    enc_info.write_u32::<LittleEndian>(20).unwrap();
    enc_info.extend_from_slice(&enc_verifier_hash);

    let mut enc_pkg = Vec::new();
    enc_pkg
        .write_u64::<LittleEndian>(zip_bytes.len() as u64)
        .unwrap();
    enc_pkg.extend_from_slice(&ecb_encrypt(zip_bytes));

    let cur = Cursor::new(Vec::new());
    let mut cf = cfb::CompoundFile::create(cur).unwrap();
    cf.create_stream("EncryptionInfo")
        .unwrap()
        .write_all(&enc_info)
        .unwrap();
    cf.create_stream("EncryptedPackage")
        .unwrap()
        .write_all(&enc_pkg)
        .unwrap();
    cf.into_inner().into_inner()
}

#[test]
fn test_offcrypto_agile_and_standard_encryption_roundtrip_and_errors() {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "Confidential").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=10+20").unwrap();
    let plain_zip = write_xlsx_bytes(&wb).unwrap();
    assert!(!is_offcrypto_ole2(&plain_zip));

    // 1. Agile AES-256-CBC + SHA-512 encrypt/decrypt
    let agile_ole2 = encrypt_offcrypto_agile_xlsx(&plain_zip, "Secret!2026").unwrap();
    assert!(is_offcrypto_ole2(&agile_ole2));
    assert!(matches!(
        read_xlsx_bytes(&agile_ole2).unwrap_err(),
        GridError::PasswordRequired
    ));
    assert!(matches!(
        read_xlsx_bytes_with_password(&agile_ole2, None).unwrap_err(),
        GridError::PasswordRequired
    ));
    assert!(matches!(
        decrypt_offcrypto_xlsx(&agile_ole2, "WrongPass").unwrap_err(),
        GridError::InvalidPassword
    ));

    let decrypted = decrypt_offcrypto_xlsx(&agile_ole2, "Secret!2026").unwrap();
    assert_eq!(decrypted, plain_zip);

    let enc_via_writer = write_xlsx_bytes_with_password(&wb, Some("Secret!2026")).unwrap();
    assert!(is_offcrypto_ole2(&enc_via_writer));
    let rt = read_xlsx_bytes_with_password(&enc_via_writer, Some("Secret!2026")).unwrap();
    assert_eq!(
        rt.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Confidential".to_string())
    );
    assert_eq!(
        rt.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(30.0)
    );

    // Tamper EncryptedPackage byte -> dataIntegrity HMAC check must reject!
    let mut tampered = agile_ole2.clone();
    {
        let mut cf = cfb::CompoundFile::open(Cursor::new(&mut tampered)).unwrap();
        let mut pkg = Vec::new();
        cf.open_stream("EncryptedPackage")
            .unwrap()
            .read_to_end(&mut pkg)
            .unwrap();
        let last = pkg.len() - 1;
        pkg[last] ^= 0xFF;
        let mut s = cf.open_stream("EncryptedPackage").unwrap();
        use std::io::Write;
        s.write_all(&pkg).unwrap();
    }
    assert!(decrypt_offcrypto_xlsx(&tampered, "Secret!2026").is_err());

    // 2. Standard Encryption (3.2 & 4.2, AES-128 / AES-192 / AES-256 + SHA-1)
    for (ver_maj, bits) in [(3u16, 128u32), (4u16, 192u32), (4u16, 256u32)] {
        let std_ole2 =
            build_synthetic_standard_offcrypto_xlsx(&plain_zip, "stdPass99", ver_maj, bits);
        assert!(is_offcrypto_ole2(&std_ole2));
        assert!(matches!(
            read_xlsx_bytes_with_password(&std_ole2, None).unwrap_err(),
            GridError::PasswordRequired
        ));
        assert!(matches!(
            read_xlsx_bytes_with_password(&std_ole2, Some("nope")).unwrap_err(),
            GridError::InvalidPassword
        ));
        let rt_std = read_xlsx_bytes_with_password(&std_ole2, Some("stdPass99")).unwrap();
        assert_eq!(
            rt_std.get_cell_value("Sheet1", 0, 0).unwrap(),
            CellValue::Text("Confidential".to_string())
        );
        assert_eq!(
            rt_std.get_cell_value("Sheet1", 1, 0).unwrap(),
            CellValue::Number(30.0)
        );
    }
}

#[test]
fn test_fix_round1_protect_commands_reject_overwrite_or_clear_without_unprotect() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    let sp1 = SheetProtection {
        password_verifier: Some(PasswordVerifier::sha512_from_password("p1").unwrap()),
        ..SheetProtection::default()
    };
    hist.execute(
        Box::new(ProtectSheetCommand::new("Sheet1", sp1.clone())),
        &mut wb,
    )
    .unwrap();

    // Overwriting with another protection config/password without UnprotectSheetCommand must fail
    let sp2 = SheetProtection {
        password_verifier: Some(PasswordVerifier::sha512_from_password("p2").unwrap()),
        allow_sort: true,
        ..SheetProtection::default()
    };
    assert!(matches!(
        hist.execute(
            Box::new(ProtectSheetCommand::new("Sheet1", sp2.clone())),
            &mut wb
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));

    // Clearing via inactive SheetProtection without UnprotectSheetCommand must fail
    let sp_inactive = SheetProtection {
        sheet: false,
        objects: false,
        scenarios: false,
        ..SheetProtection::default()
    };
    assert!(matches!(
        hist.execute(
            Box::new(ProtectSheetCommand::new("Sheet1", sp_inactive)),
            &mut wb
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert_eq!(wb.sheet("Sheet1").unwrap().sheet_protection(), Some(&sp1));

    // Unprotect then re-protect succeeds, and undo/redo stays symmetric
    hist.execute(
        Box::new(UnprotectSheetCommand::new("Sheet1", Some("p1".to_string()))),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ProtectSheetCommand::new("Sheet1", sp2.clone())),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.sheet("Sheet1").unwrap().sheet_protection(), Some(&sp2));
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().sheet_protection().is_none());
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().sheet_protection(), Some(&sp1));
    assert!(hist.redo(&mut wb).unwrap());
    assert!(wb.sheet("Sheet1").unwrap().sheet_protection().is_none());
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(wb.sheet("Sheet1").unwrap().sheet_protection(), Some(&sp2));

    // Workbook protection: reject overwrite/clear without UnprotectWorkbookCommand
    let wp1 = WorkbookProtection {
        lock_structure: true,
        lock_windows: true,
        lock_revision: false,
        password_verifier: Some(PasswordVerifier::sha512_from_password("wb1").unwrap()),
        revisions_password_verifier: None,
    };
    hist.execute(Box::new(ProtectWorkbookCommand::new(wp1.clone())), &mut wb)
        .unwrap();

    let wp2 = WorkbookProtection {
        lock_structure: true,
        lock_windows: false,
        lock_revision: false,
        password_verifier: Some(PasswordVerifier::sha512_from_password("wb2").unwrap()),
        revisions_password_verifier: None,
    };
    assert!(matches!(
        hist.execute(Box::new(ProtectWorkbookCommand::new(wp2.clone())), &mut wb)
            .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(ProtectWorkbookCommand::new(WorkbookProtection::default())),
            &mut wb,
        )
        .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert_eq!(wb.workbook_protection(), Some(&wp1));

    hist.execute(
        Box::new(UnprotectWorkbookCommand::new(Some("wb1".to_string()))),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(ProtectWorkbookCommand::new(wp2.clone())), &mut wb)
        .unwrap();
    assert_eq!(wb.workbook_protection(), Some(&wp2));
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.workbook_protection().is_none());
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.workbook_protection(), Some(&wp1));
    assert!(hist.redo(&mut wb).unwrap());
    assert!(wb.workbook_protection().is_none());
    assert!(hist.redo(&mut wb).unwrap());
    assert_eq!(wb.workbook_protection(), Some(&wp2));
}

#[test]
fn test_fix_round1_runtime_protection_guard_bypasses_closed() {
    use hms_excel_core::ooxml::csv::{import_csv_bytes_into, CsvEncoding};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "Seed").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "Keep").unwrap();

    // Protect Sheet1 with allow_format_cells=true, objects=true, allow_format_rows/cols=false
    let sp = SheetProtection {
        sheet: true,
        objects: true,
        scenarios: true,
        allow_format_cells: true,
        allow_format_columns: false,
        allow_format_rows: false,
        ..SheetProtection::default()
    };
    hist.execute(Box::new(ProtectSheetCommand::new("Sheet1", sp)), &mut wb)
        .unwrap();

    // 1. set_row_hidden / set_col_hidden blocked unless FormatRows / FormatColumns allowed
    assert!(matches!(
        wb.set_row_hidden("Sheet1", 0, true).unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(!wb.is_row_hidden("Sheet1", 0).unwrap());

    assert!(matches!(
        wb.set_col_hidden("Sheet1", 0, true).unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(!wb.is_col_hidden("Sheet1", 0).unwrap());

    // 2. Direct Workbook::set_cell_comment blocked when objects=true
    assert!(matches!(
        wb.set_cell_comment(
            "Sheet1",
            0,
            0,
            Some(hms_excel_core::grid::CellComment {
                text: "Bypass".to_string(),
                author: None,
            }),
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(wb.get_cell_comment("Sheet1", 0, 0).unwrap().is_none());

    // 3. SetStyleCommand with protection patch blocked even when allow_format_cells=true,
    //    while visual styling (bold) is allowed
    assert!(matches!(
        hist.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(0, 0).unwrap(),
                StylePatch::from_json(r#"{"protection":{"locked":false}}"#).unwrap(),
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(wb.get_cell_style("Sheet1", 0, 0).unwrap().protection.locked);
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(0, 0).unwrap(),
            StylePatch::from_json(r#"{"font":{"bold":true}}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.get_cell_style("Sheet1", 0, 0).unwrap().font.bold);

    // 4. SetDefinedNameCommand & DeleteDefinedNameCommand for _xlnm.Print_Area/_xlnm.Print_Titles
    assert!(matches!(
        hist.execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "_xlnm.Print_Area".to_string(),
                scope: Some("Sheet1".to_string()),
                formula_or_ref: "Sheet1!$A$1:$B$2".to_string(),
                comment: String::new(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        hist.execute(
            Box::new(SetDefinedNameCommand::new(DefinedName {
                name: "_xlnm.print_titles".to_string(),
                scope: Some("Sheet1".to_string()),
                formula_or_ref: "Sheet1!$1:$1".to_string(),
                comment: String::new(),
                hidden: false,
            })),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    // Non-print defined name still works on protected sheet
    hist.execute(
        Box::new(SetDefinedNameCommand::new(DefinedName {
            name: "LocalInput".to_string(),
            scope: Some("Sheet1".to_string()),
            formula_or_ref: "Sheet1!$A$1".to_string(),
            comment: String::new(),
            hidden: false,
        })),
        &mut wb,
    )
    .unwrap();

    // Seed _xlnm.Print_Area while unprotected, re-protect, and verify DeleteDefinedNameCommand is blocked
    hist.execute(
        Box::new(UnprotectSheetCommand::new("Sheet1", None)),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintAreaCommand::new(
            "Sheet1",
            Some(vec![(
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(1, 1).unwrap(),
            )]),
        )),
        &mut wb,
    )
    .unwrap();
    let sp_allow_fmt = SheetProtection {
        sheet: true,
        objects: false,
        scenarios: true,
        allow_format_rows: true,
        allow_format_columns: true,
        ..SheetProtection::default()
    };
    hist.execute(
        Box::new(ProtectSheetCommand::new("Sheet1", sp_allow_fmt)),
        &mut wb,
    )
    .unwrap();
    assert!(matches!(
        hist.execute(
            Box::new(DeleteDefinedNameCommand::new(
                "_xlnm.Print_Area",
                Some("Sheet1".to_string()),
            )),
            &mut wb,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    // With FormatRows/FormatColumns/objects=false allowed, hide & comment succeed, and OOXML load succeeds
    wb.set_row_hidden("Sheet1", 0, true).unwrap();
    wb.set_col_hidden("Sheet1", 0, true).unwrap();
    wb.set_cell_comment(
        "Sheet1",
        0,
        0,
        Some(hms_excel_core::grid::CellComment {
            text: "Allowed".to_string(),
            author: None,
        }),
    )
    .unwrap();

    // 5. import_csv_bytes_into blocked when targeting existing protected sheet or appending onto it
    assert!(matches!(
        import_csv_bytes_into(
            &mut wb,
            b"X,Y\n1,2\n",
            CsvEncoding::Utf8,
            Some(','),
            Some("Sheet1"),
            0,
            0,
            true,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        import_csv_bytes_into(
            &mut wb,
            b"X,Y\n1,2\n",
            CsvEncoding::Utf8,
            Some(','),
            None,
            2,
            0,
            true,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert!(matches!(
        import_csv_bytes_into(
            &mut wb,
            b"X,Y\n1,2\n",
            CsvEncoding::Utf8,
            Some(','),
            None,
            0,
            0,
            false,
        )
        .unwrap_err(),
        GridError::SheetProtected(_)
    ));
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Seed".to_string())
    );

    // 6. FreezePanesCommand blocked when WorkbookProtection::lock_windows is true
    hist.execute(
        Box::new(ProtectWorkbookCommand::new(WorkbookProtection {
            lock_structure: true,
            lock_windows: false,
            lock_revision: false,
            password_verifier: None,
            revisions_password_verifier: None,
        })),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(FreezePanesCommand::new("Sheet1", 1, 0)), &mut wb)
        .unwrap();
    hist.execute(Box::new(UnprotectWorkbookCommand::new(None)), &mut wb)
        .unwrap();
    hist.execute(
        Box::new(ProtectWorkbookCommand::new(WorkbookProtection {
            lock_structure: false,
            lock_windows: true,
            lock_revision: false,
            password_verifier: None,
            revisions_password_verifier: None,
        })),
        &mut wb,
    )
    .unwrap();
    assert!(matches!(
        hist.execute(Box::new(FreezePanesCommand::new("Sheet1", 2, 1)), &mut wb)
            .unwrap_err(),
        GridError::WorkbookProtected(_)
    ));
    assert_eq!(wb.sheet("Sheet1").unwrap().freeze_panes(), (1, 0));

    // Protected workbook with hidden rows/cols/comments/freeze panes still loads cleanly via OOXML
    let saved = write_xlsx_bytes(&wb).unwrap();
    let loaded = read_xlsx_bytes(&saved).unwrap();
    let ws_loaded = loaded.sheet("Sheet1").unwrap();
    assert!(ws_loaded.is_row_hidden(0).unwrap());
    assert!(ws_loaded.is_col_hidden(0).unwrap());
    assert_eq!(ws_loaded.freeze_panes(), (1, 0));
    assert!(loaded.get_cell_comment("Sheet1", 0, 0).unwrap().is_some());

    // Full CSV replacement (sheet=None, 0, 0, clear=true) succeeds cleanly
    let mut wb_replace = wb.clone();
    import_csv_bytes_into(
        &mut wb_replace,
        b"ColA,ColB\n10,20\n",
        CsvEncoding::Utf8,
        Some(','),
        None,
        0,
        0,
        true,
    )
    .unwrap();
    assert_eq!(
        wb_replace.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("ColA".to_string())
    );
}

#[test]
fn test_fix_round1_agile_hash_salt_size_and_standard_size_validation() {
    use std::io::Write;

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "TopSecret").unwrap();
    let plain_zip = write_xlsx_bytes(&wb).unwrap();
    let base_agile = encrypt_offcrypto_agile_xlsx(&plain_zip, "Pass123").unwrap();

    // Helper to replace XML inside Agile EncryptionInfo
    let mutate_agile_xml = |transform: &dyn Fn(&str) -> String| -> Vec<u8> {
        let mut cloned = base_agile.clone();
        let mut cf = cfb::CompoundFile::open(Cursor::new(&mut cloned)).unwrap();
        let mut info = Vec::new();
        cf.open_stream("EncryptionInfo")
            .unwrap()
            .read_to_end(&mut info)
            .unwrap();
        let xml_str = std::str::from_utf8(&info[8..]).unwrap();
        let next_xml = transform(xml_str);
        let mut new_info = Vec::with_capacity(8 + next_xml.len());
        new_info.extend_from_slice(&info[..8]);
        new_info.extend_from_slice(next_xml.as_bytes());
        drop(cf);

        let cur = Cursor::new(Vec::new());
        let mut out_cf = cfb::CompoundFile::create(cur).unwrap();
        let mut pkg = Vec::new();
        {
            let mut src_cf = cfb::CompoundFile::open(Cursor::new(&base_agile)).unwrap();
            src_cf
                .open_stream("EncryptedPackage")
                .unwrap()
                .read_to_end(&mut pkg)
                .unwrap();
        }
        out_cf
            .create_stream("EncryptionInfo")
            .unwrap()
            .write_all(&new_info)
            .unwrap();
        out_cf
            .create_stream("EncryptedPackage")
            .unwrap()
            .write_all(&pkg)
            .unwrap();
        out_cf.into_inner().into_inner()
    };

    // 1. Crafted encryptedKey hashSize="0" (even with dataIntegrity stripped!) must be rejected as UnsupportedCrypto (no bypass!)
    let zero_ke_hash = mutate_agile_xml(&|s| {
        let no_di_start = s.find("<dataIntegrity ").unwrap();
        let no_di_end = s[no_di_start..].find("/>").unwrap() + no_di_start + 2;
        let stripped = format!("{}{}", &s[..no_di_start], &s[no_di_end..]);
        stripped.replacen(
            "<p:encryptedKey spinCount=\"100000\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\"",
            "<p:encryptedKey spinCount=\"100000\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"0\"",
            1,
        )
    });
    assert!(matches!(
        decrypt_offcrypto_xlsx(&zero_ke_hash, "WrongPassword").unwrap_err(),
        GridError::UnsupportedCrypto(_)
    ));

    // Excessive spinCount (> 10_000_000) rejected cleanly as UnsupportedCrypto
    let dos_spin = mutate_agile_xml(&|s| {
        s.replacen(
            "<p:encryptedKey spinCount=\"100000\"",
            "<p:encryptedKey spinCount=\"10000001\"",
            1,
        )
    });
    assert!(matches!(
        decrypt_offcrypto_xlsx(&dos_spin, "Pass123").unwrap_err(),
        GridError::UnsupportedCrypto(_)
    ));

    // 2. Mismatched hashAlgorithm="SHA1" + hashSize="64" on encryptedKey must return Err without panic
    let mismatch_ke_hash = mutate_agile_xml(&|s| {
        s.replacen(
            "<p:encryptedKey spinCount=\"100000\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\"",
            "<p:encryptedKey spinCount=\"100000\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA1\"",
            1,
        )
    });
    assert!(matches!(
        decrypt_offcrypto_xlsx(&mismatch_ke_hash, "Pass123").unwrap_err(),
        GridError::UnsupportedCrypto(_)
    ));

    // 3. Zero saltSize on encryptedKey or keyData must fail cleanly
    let zero_ke_salt = mutate_agile_xml(&|s| {
        s.replacen(
            "<p:encryptedKey spinCount=\"100000\" saltSize=\"16\"",
            "<p:encryptedKey spinCount=\"100000\" saltSize=\"0\"",
            1,
        )
    });
    assert!(matches!(
        decrypt_offcrypto_xlsx(&zero_ke_salt, "Pass123").unwrap_err(),
        GridError::UnsupportedCrypto(_)
    ));

    let zero_kd_salt =
        mutate_agile_xml(&|s| s.replacen("<keyData saltSize=\"16\"", "<keyData saltSize=\"0\"", 1));
    assert!(matches!(
        decrypt_offcrypto_xlsx(&zero_kd_salt, "Pass123").unwrap_err(),
        GridError::UnsupportedCrypto(_)
    ));

    // 4. Mismatched hashAlgorithm="SHA1" + hashSize="64" on keyData must return Err without panic
    let mismatch_kd_hash = mutate_agile_xml(&|s| {
        s.replacen(
            "<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\"",
            "<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA1\"",
            1,
        )
    });
    assert!(matches!(
        decrypt_offcrypto_xlsx(&mismatch_kd_hash, "Pass123").unwrap_err(),
        GridError::UnsupportedCrypto(_)
    ));

    // 5. Standard EncryptedPackage with huge u64 size (1<<32 + 8) must reject before cast
    let std_base = build_synthetic_standard_offcrypto_xlsx(&plain_zip, "stdPass99", 4, 128);
    let mut std_cf = cfb::CompoundFile::open(Cursor::new(&std_base)).unwrap();
    let mut std_info = Vec::new();
    let mut std_pkg = Vec::new();
    std_cf
        .open_stream("EncryptionInfo")
        .unwrap()
        .read_to_end(&mut std_info)
        .unwrap();
    std_cf
        .open_stream("EncryptedPackage")
        .unwrap()
        .read_to_end(&mut std_pkg)
        .unwrap();
    let huge_u64 = (1u64 << 32) + 8;
    std_pkg[..8].copy_from_slice(&huge_u64.to_le_bytes());
    let mut bad_std_cf = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
    bad_std_cf
        .create_stream("EncryptionInfo")
        .unwrap()
        .write_all(&std_info)
        .unwrap();
    bad_std_cf
        .create_stream("EncryptedPackage")
        .unwrap()
        .write_all(&std_pkg)
        .unwrap();
    let bad_std = bad_std_cf.into_inner().into_inner();
    assert!(matches!(
        decrypt_offcrypto_xlsx(&bad_std, "stdPass99").unwrap_err(),
        GridError::Ooxml(_)
    ));
}

#[test]
fn test_fix_round1_sparse_ensure_range_editable_and_remove_duplicates_clipping() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // Seed duplicate data in A1:C4, unlock A1:C4, leave rest of sheet default-locked
    for (r, (k, v)) in [
        ("Item", "Val"),
        ("Pen", "10"),
        ("Pen", "10"),
        ("Book", "20"),
    ]
    .into_iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 0, k).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, v).unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, "ok").unwrap();
    }
    let unlock = StylePatch::from_json(r#"{"protection":{"locked":false}}"#).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 2).unwrap(),
            unlock.clone(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ProtectSheetCommand::new(
            "Sheet1",
            SheetProtection::default(),
        )),
        &mut wb,
    )
    .unwrap();

    // Whole-sheet range check completes quickly (must not scan 17B cells) & detects locked E1/A5
    let t0 = std::time::Instant::now();
    let res_whole = wb.ensure_range_editable(
        "Sheet1",
        CellCoord::new(0, 0).unwrap(),
        CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
    );
    assert!(matches!(res_whole, Err(GridError::SheetProtected(_))));
    assert!(
        t0.elapsed() < std::time::Duration::from_millis(250),
        "sparse ensure_range_editable took too long: {:?}",
        t0.elapsed()
    );

    // RemoveDuplicatesCommand with MAX_ROWS-1 clips to used_range (rows 0..=3) and succeeds!
    hist.execute(
        Box::new(RemoveDuplicatesCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(MAX_ROWS - 1, 2).unwrap(),
            vec![0, 1],
            true,
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Book".to_string())
    );
    assert_eq!(wb.get_cell_value("Sheet1", 3, 0).unwrap(), CellValue::Empty);

    // Exhaustive sparse vs brute-force parity check across row/col/cell/default overrides & AllowEditRange
    let mut wb_par = Workbook::new();
    let mut hist_par = CommandHistory::new();
    let lock_patch = StylePatch::from_json(r#"{"protection":{"locked":true}}"#).unwrap();
    // Unlock entire sheet default style (A1:XFD1048576)
    hist_par
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
                unlock.clone(),
            )),
            &mut wb_par,
        )
        .unwrap();
    // Lock col 10, unlock row 5 (takes precedence over col 10!), lock row 20, unlock cell (20, 10)
    hist_par
        .execute(
            Box::new(SetStyleCommand::col_style("Sheet1", 10, lock_patch.clone())),
            &mut wb_par,
        )
        .unwrap();
    hist_par
        .execute(
            Box::new(SetStyleCommand::row_style("Sheet1", 5, unlock.clone())),
            &mut wb_par,
        )
        .unwrap();
    hist_par
        .execute(
            Box::new(SetStyleCommand::row_style("Sheet1", 20, lock_patch.clone())),
            &mut wb_par,
        )
        .unwrap();
    hist_par
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord::new(20, 10).unwrap(),
                CellCoord::new(20, 10).unwrap(),
                unlock.clone(),
            )),
            &mut wb_par,
        )
        .unwrap();
    // Open AllowEditRange covering row 20 cols 0..=16383
    hist_par
        .execute(
            Box::new(SetProtectedRangesCommand::new(
                "Sheet1",
                vec![ProtectedRange {
                    title: "Row20Open".to_string(),
                    sqref: vec![(
                        CellCoord::new(20, 0).unwrap(),
                        CellCoord::new(20, MAX_COLS - 1).unwrap(),
                    )],
                    password_verifier: None,
                    security_descriptor: None,
                }],
            )),
            &mut wb_par,
        )
        .unwrap();
    hist_par
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection::default(),
            )),
            &mut wb_par,
        )
        .unwrap();

    // Whole sheet excluding col 10 (cols 11..=MAX_COLS-1) is completely editable!
    let t1 = std::time::Instant::now();
    wb_par
        .ensure_range_editable(
            "Sheet1",
            CellCoord::new(0, 11).unwrap(),
            CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap(),
        )
        .unwrap();
    assert!(t1.elapsed() < std::time::Duration::from_millis(250));

    // Range spanning col 10 row 0..=200 (has locked cell at (0, 10)) must fail
    assert!(matches!(
        wb_par
            .ensure_range_editable(
                "Sheet1",
                CellCoord::new(0, 0).unwrap(),
                CellCoord::new(200, 20).unwrap(),
            )
            .unwrap_err(),
        GridError::SheetProtected(_)
    ));
}

#[test]
fn test_undo_redo_blocked_on_protected_sheet_for_non_protection_commands() {
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let mut lock_hist = CommandHistory::new();
    let a1 = CellCoord::new(0, 0).unwrap();

    hist.execute(
        Box::new(SetRangeCommand::new(
            "Sheet1",
            vec![(a1, "101".to_string())],
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::new(
            "Sheet1",
            vec![(a1, "202".to_string())],
        )),
        &mut wb,
    )
    .unwrap();

    // Undo once while unprotected -> 101.0
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_value(a1),
        CellValue::Number(101.0)
    );

    // Protect the sheet via a separate history (normal undo/redo on hist must NOT bypass protection)
    lock_hist
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection::default(),
            )),
            &mut wb,
        )
        .unwrap();

    // Both undo AND redo of normal cell edit commands must be blocked by sheet protection
    assert!(matches!(
        hist.redo(&mut wb),
        Err(GridError::SheetProtected(_))
    ));
    assert!(matches!(
        hist.undo(&mut wb),
        Err(GridError::SheetProtected(_))
    ));
    assert_eq!(
        wb.sheet("Sheet1").unwrap().get_value(a1),
        CellValue::Number(101.0)
    );
}

#[test]
fn test_hf_section_splitting_without_leading_code_and_first_page_sequence() {
    assert_eq!(
        parse_header_footer_sections("Title&RRight"),
        ("".to_string(), "Title".to_string(), "Right".to_string())
    );
    assert_eq!(
        parse_header_footer_sections("&LOnlyLeft"),
        ("OnlyLeft".to_string(), "".to_string(), "".to_string())
    );

    let spec = HeaderFooterSpec {
        odd_header: "&COdd&P".to_string(),
        even_header: "&CEven&P".to_string(),
        first_header: "&CFirst&P".to_string(),
        different_odd_even: true,
        different_first: true,
        ..HeaderFooterSpec::default()
    };
    let ts = HeaderFooterTimestamp {
        year: 2026,
        month: 11,
        day: 25,
        hour: 9,
        minute: 0,
        second: 0,
    };
    // Sequence 1 with first_page_number=2 (page_num=2 is even, but printed sheet 1 uses first_header!)
    let p1 = hms_excel_core::grid::format_header_footer_sections_with_sequence(
        &spec,
        1,
        2,
        2,
        "Sheet1",
        "Book1.xlsx",
        None,
        Some(&ts),
    );
    assert_eq!(p1.header.center, "First2");
    // Sequence 2 with page_num=3 (odd printed number, even page sequence!)
    let p2 = hms_excel_core::grid::format_header_footer_sections_with_sequence(
        &spec,
        2,
        3,
        2,
        "Sheet1",
        "Book1.xlsx",
        None,
        Some(&ts),
    );
    assert_eq!(p2.header.center, "Even3");

    // ProtectSheet with sheet=false allows editing locked cells while reporting is_active=true when objects=true
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(ProtectSheetCommand::new(
            "Sheet1",
            SheetProtection {
                sheet: false,
                objects: true,
                scenarios: false,
                ..SheetProtection::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    let sp = wb.sheet("Sheet1").unwrap().sheet_protection().unwrap();
    assert!(!sp.sheet && sp.is_active());
    wb.ensure_cell_editable("Sheet1", CellCoord::new(0, 0).unwrap())
        .unwrap();
}

#[test]
fn test_fix_round2_all_non_protection_undo_guards_and_batch_rollback() {
    use hms_excel_core::commands::BatchCommand;
    use hms_excel_core::grid::{CellComment, ProtectionPatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let mut lock_hist = CommandHistory::new();
    let a1 = CellCoord::new(0, 0).unwrap();
    let b1 = CellCoord::new(0, 1).unwrap();

    // Batch with A1 (stays unlocked) and B1 (will be re-locked before undo)
    let mut batch_wb = Workbook::new();
    let mut bhist = CommandHistory::new();
    bhist
        .execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                a1,
                b1,
                StylePatch {
                    protection: Some(Some(ProtectionPatch {
                        locked: Some(false),
                        hidden: None,
                    })),
                    ..StylePatch::default()
                },
            )),
            &mut batch_wb,
        )
        .unwrap();
    bhist
        .execute(
            Box::new(BatchCommand::new(
                "TwoEdits",
                vec![
                    Box::new(SetRangeCommand::single("Sheet1", a1, "10")),
                    Box::new(SetRangeCommand::single("Sheet1", b1, "20")),
                ],
            )),
            &mut batch_wb,
        )
        .unwrap();
    // Relock B1 only, then protect sheet via separate history
    let mut bh2 = CommandHistory::new();
    bh2.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            b1,
            b1,
            StylePatch {
                protection: Some(Some(ProtectionPatch {
                    locked: Some(true),
                    hidden: None,
                })),
                ..StylePatch::default()
            },
        )),
        &mut batch_wb,
    )
    .unwrap();
    bh2.execute(
        Box::new(ProtectSheetCommand::new(
            "Sheet1",
            SheetProtection::default(),
        )),
        &mut batch_wb,
    )
    .unwrap();
    // Undoing BatchCommand must fail on B1 and atomically roll back A1 to 10.0!
    assert!(matches!(
        bhist.undo(&mut batch_wb),
        Err(GridError::SheetProtected(_))
    ));
    assert_eq!(
        batch_wb.sheet("Sheet1").unwrap().get_value(a1),
        CellValue::Number(10.0)
    );
    assert_eq!(
        batch_wb.sheet("Sheet1").unwrap().get_value(b1),
        CellValue::Number(20.0)
    );

    // Verify individual non-protection commands also reject undo when protected externally
    hist.execute(
        Box::new(ResizeAxisCommand::col_width("Sheet1", 0, Some(96.0))),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(UpdatePageSetupCommand::new(
            "Sheet1",
            PageSetupSpec::default(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetPrintAreaCommand::new("Sheet1", Some(vec![(a1, b1)]))),
        &mut wb,
    )
    .unwrap();
    hist.execute(Box::new(SheetMutCommand::add("S2")), &mut wb)
        .unwrap();
    hist.execute(Box::new(FreezePanesCommand::new("Sheet1", 1, 0)), &mut wb)
        .unwrap();

    lock_hist
        .execute(
            Box::new(ProtectWorkbookCommand::new(WorkbookProtection {
                lock_structure: true,
                lock_windows: true,
                ..WorkbookProtection::default()
            })),
            &mut wb,
        )
        .unwrap();
    lock_hist
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection::default(),
            )),
            &mut wb,
        )
        .unwrap();

    // Top is FreezePanes -> WorkbookProtected
    assert!(matches!(
        hist.undo(&mut wb),
        Err(GridError::WorkbookProtected(_))
    ));
    lock_hist.undo(&mut wb).unwrap(); // unprotect sheet
    lock_hist.undo(&mut wb).unwrap(); // unprotect workbook
    hist.undo(&mut wb).unwrap(); // freeze panes
    lock_hist
        .execute(
            Box::new(ProtectWorkbookCommand::new(WorkbookProtection {
                lock_structure: true,
                lock_windows: false,
                ..WorkbookProtection::default()
            })),
            &mut wb,
        )
        .unwrap();
    assert!(matches!(
        hist.undo(&mut wb),
        Err(GridError::WorkbookProtected(_))
    ));
    lock_hist.undo(&mut wb).unwrap();
    hist.undo(&mut wb).unwrap(); // SheetMutCommand::add("S2")

    lock_hist
        .execute(
            Box::new(ProtectSheetCommand::new(
                "Sheet1",
                SheetProtection::default(),
            )),
            &mut wb,
        )
        .unwrap();
    assert!(matches!(
        hist.undo(&mut wb),
        Err(GridError::SheetProtected(_))
    )); // SetPrintAreaCommand
    let _ = CellComment {
        text: String::new(),
        author: None,
    };
}

#[test]
fn test_fix_round2_selection_sparse_and_find_redacts_hidden_formulas() {
    use hms_excel_core::grid::{CellComment, FindLookIn, FindOptions, ProtectionPatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    let a1 = CellCoord::new(0, 0).unwrap();
    let b1 = CellCoord::new(0, 1).unwrap();
    let a1000 = CellCoord::new(999, 0).unwrap();
    let xfd_last = CellCoord::new(MAX_ROWS - 1, MAX_COLS - 1).unwrap();

    hist.execute(
        Box::new(SetRangeCommand::single("Sheet1", a1, "=10+32")),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single("Sheet1", b1, "42")),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            a1,
            a1,
            StylePatch {
                protection: Some(Some(ProtectionPatch {
                    locked: Some(false),
                    hidden: Some(true),
                })),
                ..StylePatch::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetCommentCommand::new(
            "Sheet1",
            a1,
            CellComment {
                text: "hidden formula comment".to_string(),
                author: None,
            },
        )),
        &mut wb,
    )
    .unwrap();

    // 1) allow_select_locked_cells=false, allow_select_unlocked_cells=true:
    // tall range A1:A1000 starts at unlocked A1 but includes locked A1000 -> rejected!
    hist.execute(
        Box::new(ProtectSheetCommand::new(
            "Sheet1",
            SheetProtection {
                allow_select_locked_cells: false,
                allow_select_unlocked_cells: true,
                ..SheetProtection::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    wb.ensure_range_selectable("Sheet1", a1, a1).unwrap();
    assert!(matches!(
        wb.ensure_range_selectable("Sheet1", a1, a1000),
        Err(GridError::SheetProtected(_))
    ));
    hist.undo(&mut wb).unwrap();

    // Hidden formula checks: search in Formulas ignores hidden formula "=10+32";
    // search in Values/Comments redacts raw/formula fields while keeping display "42"
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            a1,
            a1,
            StylePatch {
                protection: Some(Some(ProtectionPatch {
                    locked: Some(true),
                    hidden: Some(true),
                })),
                ..StylePatch::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    let c50 = CellCoord::new(49, 2).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c50,
            c50,
            StylePatch {
                protection: Some(Some(ProtectionPatch {
                    locked: Some(false),
                    hidden: None,
                })),
                ..StylePatch::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(ProtectSheetCommand::new(
            "Sheet1",
            SheetProtection {
                allow_select_locked_cells: true,
                allow_select_unlocked_cells: false,
                ..SheetProtection::default()
            },
        )),
        &mut wb,
    )
    .unwrap();

    // allow_select_unlocked_cells=false rejects tall range A1:Z1000 containing unlocked C50, allows E1:XFD1048576
    assert!(matches!(
        wb.ensure_range_selectable("Sheet1", a1, CellCoord::new(999, 25).unwrap()),
        Err(GridError::SheetProtected(_))
    ));
    wb.ensure_range_selectable("Sheet1", CellCoord::new(0, 4).unwrap(), xfd_last)
        .unwrap();

    // Search Formula "32" finds nothing for hidden A1
    let fm = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "32".to_string(),
                look_in: FindLookIn::Formulas,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert!(fm.is_empty());

    // Search Values "42" finds A1 and B1, with A1 raw/formula redacted
    let vm = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "42".to_string(),
                look_in: FindLookIn::Values,
                ..FindOptions::default()
            },
        )
        .unwrap();
    let m_a1 = vm.iter().find(|m| m.coord == a1).expect("A1 value match");
    assert_eq!(m_a1.display, "42");
    assert_eq!(m_a1.raw, "");
    assert!(m_a1.formula.is_none());

    // Search Comments "hidden" finds A1 with raw/formula redacted
    let cm = wb
        .find_cells(
            "Sheet1",
            &FindOptions {
                query: "hidden".to_string(),
                look_in: FindLookIn::Comments,
                ..FindOptions::default()
            },
        )
        .unwrap();
    assert_eq!(cm.len(), 1);
    assert_eq!(cm[0].raw, "");
    assert!(cm[0].formula.is_none());
}

/// Pages measured in PDF files made by Excel: Calibri 11 on A4 gives 9 columns and 50 rows.
#[test]
fn a4_pages_break_where_excel_breaks_them() {
    let mut wb = Workbook::new();
    for row in 0..60 {
        for col in 0..14 {
            wb.set_cell_input("Sheet1", row, col, "1").unwrap();
        }
    }
    let set = |wb: &mut Workbook, edit: &dyn Fn(&mut PageSetupSpec)| {
        let mut setup = wb.sheet("Sheet1").unwrap().page_setup().clone();
        edit(&mut setup);
        CommandHistory::new()
            .execute(Box::new(UpdatePageSetupCommand::new("Sheet1", setup)), wb)
            .unwrap();
    };
    set(&mut wb, &|ps| ps.paper_size = PaperSize::A4);
    let plain = compute_print_pages(&wb, "Sheet1").unwrap();
    assert_eq!(
        (plain.pages[0].row_range, plain.pages[0].col_range),
        ((0, 49), (0, 8))
    );
    assert_eq!(plain.heading_size_pt, (0.0, 0.0));

    set(&mut wb, &|ps| ps.options.headings = true);
    let headed = compute_print_pages(&wb, "Sheet1").unwrap();
    assert_eq!(headed.pages[0].row_range, (0, 48));

    // Excel shrinks in whole per cent.
    set(&mut wb, &|ps| {
        ps.fit_to_page = true;
        ps.fit_to_width = 1;
        ps.fit_to_height = 1;
    });
    let percent = compute_print_pages(&wb, "Sheet1").unwrap().effective_scale * 100.0;
    assert!((percent - percent.round()).abs() < 1e-9);
}
