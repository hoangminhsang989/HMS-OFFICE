use hms_excel_core::commands::{CommandHistory, MergeRangeCommand};
use hms_excel_core::grid::{CellCoord, CellValue, ExcelError, Workbook};

#[test]
fn image_formula_scalar_compat_and_trust_gate() {
    let mut wb = Workbook::new();
    wb.set_cell_input(
        "Sheet1",
        0,
        0,
        r#"=IMAGE("https://example.com/logo.png", "Logo")"#,
    )
    .unwrap();

    // Scalar result must stay backward compatible with Phase 12B expectations.
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Logo".to_string())
    );
    assert_eq!(
        wb.blocked_webservice_urls(),
        vec!["https://example.com/logo.png".to_string()]
    );

    // Viewport entry for external URL is blocked while Trust Gate is disabled.
    let vis = wb.evaluate_image_viewport("Sheet1", 0, 0, 10, 10).unwrap();
    assert_eq!(vis.len(), 1);
    let (r, c, entry) = &vis[0];
    assert_eq!((*r, *c), (0, 0));
    assert_eq!(entry.source, "https://example.com/logo.png");
    assert_eq!(entry.alt_text, "Logo");
    assert_eq!(entry.sizing, 0);
    assert!(entry.blocked);

    // Enabling external webservice trust clears blocks and allows download.
    wb.set_webservice_enabled(true);
    assert!(wb.blocked_webservice_urls().is_empty());
    let vis2 = wb.evaluate_image_viewport("Sheet1", 0, 0, 10, 10).unwrap();
    assert_eq!(vis2.len(), 1);
    assert!(!vis2[0].2.blocked);
}

#[test]
fn image_inline_data_uri_and_sizing_modes() {
    let mut wb = Workbook::new();
    let uri = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    wb.set_cell_input(
        "Sheet1",
        1,
        2,
        &format!(r#"=_xlfn.IMAGE("{uri}", "RedDot", 3, 24, 36)"#),
    )
    .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Text("RedDot".to_string())
    );
    // Inline data URIs require no network call and must never trigger Trust Gate.
    assert!(wb.blocked_webservice_urls().is_empty());

    let vis = wb.evaluate_image_viewport("Sheet1", 0, 0, 5, 5).unwrap();
    assert_eq!(vis.len(), 1);
    let (_, _, e) = &vis[0];
    assert_eq!(e.source, uri);
    assert_eq!(e.alt_text, "RedDot");
    assert_eq!(e.sizing, 3);
    assert_eq!(e.height, Some(24.0));
    assert_eq!(e.width, Some(36.0));
    assert!(!e.blocked);
}

#[test]
fn image_conditional_wrappers_and_merged_anchor_scrolling() {
    let mut wb = Workbook::new();
    let uri = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
    wb.set_cell_input("Sheet1", 0, 3, "1").unwrap();
    wb.set_cell_input(
        "Sheet1",
        0,
        0,
        &format!(r#"=IF(D1=1, IMAGE("{uri}", "Banner", 1), "Off")"#),
    )
    .unwrap();
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(MergeRangeCommand::merge(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 2).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();

    // Scrolled past (0,0) -> overlapping merged cell region (1,1)..(5,5) must still surface anchor (0,0).
    let vis = wb.evaluate_image_viewport("Sheet1", 1, 1, 5, 5).unwrap();
    assert_eq!(vis.len(), 1);
    assert_eq!(vis[0].0, 0);
    assert_eq!(vis[0].1, 0);
    assert_eq!(vis[0].2.sizing, 1);

    // Switching IF condition off removes image metadata cleanly.
    wb.set_cell_input("Sheet1", 0, 3, "0").unwrap();
    let vis_off = wb.evaluate_image_viewport("Sheet1", 0, 0, 5, 5).unwrap();
    assert!(vis_off.is_empty());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Text("Off".to_string())
    );
}

#[test]
fn image_rejects_invalid_schemes_and_bad_args() {
    let mut wb = Workbook::new();
    wb.set_cell_input(
        "Sheet1",
        0,
        0,
        r#"=IMAGE("data:text/plain;base64,SGVsbG8=")"#,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 1, r#"=IMAGE("javascript:alert(1)")"#)
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        0,
        2,
        r#"=IMAGE("https://example.com/a.png", "Alt", 9)"#,
    )
    .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    // Invalid =IMAGE() arguments must not record the URL in Trust Gate blocked_urls.
    assert!(wb.blocked_webservice_urls().is_empty());
    assert!(wb
        .evaluate_image_viewport("Sheet1", 0, 0, 5, 5)
        .unwrap()
        .is_empty());
}
