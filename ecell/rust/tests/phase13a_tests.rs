use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::Arc;

use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
use hms_excel_core::grid::{
    AlignmentPatch, CellCoord, CellValue, ExcelError, HorizontalAlign, ProtectionPatch, StylePatch,
    Workbook,
};

#[test]
fn webservice_trust_gate_cache_prevalidation_and_32k_limit() {
    let calls = Arc::new(AtomicUsize::new(0));
    let calls_cb = Arc::clone(&calls);

    let mut wb = Workbook::new();
    wb.set_web_fetch_fn(Some(Arc::new(move |url: &str| {
        calls_cb.fetch_add(1, Ordering::SeqCst);
        if url == "https://data.example.test/ok.xml" {
            Ok("<feed><item id=\"1\"><val>125</val></item><item id=\"2\"><val>250</val></item></feed>".to_string())
        } else if url == "https://data.example.test/max32k.txt" {
            Ok("x".repeat(32_767))
        } else if url == "https://data.example.test/over32k.txt" {
            Ok("x".repeat(32_768))
        } else {
            Err(ExcelError::Value)
        }
    })));

    // 1. Default trust gate MUST keep external webservice disabled and record blocked URL
    wb.set_cell_input(
        "Sheet1",
        0,
        0,
        r#"=WEBSERVICE("https://data.example.test/ok.xml")"#,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 0, 1, r#"=FILTERXML(A1, "//item[@id='2']/val")"#)
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0),
        Ok(CellValue::Error(ExcelError::Value))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1),
        Ok(CellValue::Error(ExcelError::Value))
    );
    assert_eq!(calls.load(Ordering::SeqCst), 0);
    assert_eq!(
        wb.blocked_webservice_urls(),
        vec!["https://data.example.test/ok.xml".to_string()]
    );

    // 2. Enabling external webservice clears blocked banner list and evaluates live + downstream FILTERXML
    wb.set_webservice_enabled(true);
    assert!(wb.blocked_webservice_urls().is_empty());
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1),
        Ok(CellValue::Number(250.0))
    );
    assert_eq!(calls.load(Ordering::SeqCst), 1);

    // 3. Cached response prevents duplicate fetches on unrelated edits
    wb.set_cell_input("Sheet1", 1, 0, "42").unwrap();
    assert_eq!(calls.load(Ordering::SeqCst), 1);

    // Explicit cache clear re-fetches cleanly on recalculate
    wb.clear_webservice_cache();
    wb.recalculate();
    assert_eq!(calls.load(Ordering::SeqCst), 2);

    // 4. Invalid URL schemes / credentials / whitespace / non-ASCII boundary / bad IPv6 / port 0 MUST fail in Rust without invoking fetcher
    let prev_calls = calls.load(Ordering::SeqCst);
    for (row, bad) in [
        (2u32, r#"=WEBSERVICE("file:///C:/Windows/win.ini")"#),
        (3u32, r#"=WEBSERVICE("ftp://data.example.test/a")"#),
        (
            4u32,
            r#"=WEBSERVICE("https://user:pass@data.example.test/ok.xml")"#,
        ),
        (
            5u32,
            r#"=WEBSERVICE("https://data.example.test/has space")"#,
        ),
        (6u32, r#"=WEBSERVICE("")"#),
        (9u32, r#"=WEBSERVICE("abcdefé://data.example.test/x")"#),
        (10u32, r#"=WEBSERVICE("abcdefgé://data.example.test/x")"#),
        (11u32, r#"=WEBSERVICE("http://::1/x")"#),
        (12u32, r#"=WEBSERVICE("http://data.example.test:0/x")"#),
    ] {
        wb.set_cell_input("Sheet1", row, 0, bad).unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", row, 0),
            Ok(CellValue::Error(ExcelError::Value))
        );
    }
    assert_eq!(calls.load(Ordering::SeqCst), prev_calls);

    // 5. Excel 32,767-character limit enforced strictly
    wb.set_cell_input(
        "Sheet1",
        7,
        0,
        r#"=LEN(WEBSERVICE("https://data.example.test/max32k.txt"))"#,
    )
    .unwrap();
    wb.set_cell_input(
        "Sheet1",
        8,
        0,
        r#"=WEBSERVICE("https://data.example.test/over32k.txt")"#,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0),
        Ok(CellValue::Number(32_767.0))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 0),
        Ok(CellValue::Error(ExcelError::Value))
    );
}

#[test]
fn webservice_wave_over_parallel_threshold_stays_sequential_on_caller_thread() {
    let caller_tid = std::thread::current().id();
    let mismatch = Arc::new(AtomicUsize::new(0));
    let mismatch_cb = Arc::clone(&mismatch);
    let hits = Arc::new(AtomicUsize::new(0));
    let hits_cb = Arc::clone(&hits);

    let mut wb = Workbook::new();
    wb.set_web_fetch_fn(Some(Arc::new(move |url: &str| {
        if std::thread::current().id() != caller_tid {
            mismatch_cb.fetch_add(1, Ordering::SeqCst);
        }
        hits_cb.fetch_add(1, Ordering::SeqCst);
        Ok(url.to_string())
    })));
    wb.set_webservice_enabled(true);

    let entries: Vec<(u32, u16, String)> = (0..150u32)
        .map(|r| {
            (
                r,
                0u16,
                format!(r#"=WEBSERVICE("https://seq.example.test/item/{r}")"#),
            )
        })
        .collect();
    wb.set_cells_bulk_raw("Sheet1", &entries).unwrap();
    wb.recalculate();

    assert_eq!(hits.load(Ordering::SeqCst), 150);
    assert_eq!(mismatch.load(Ordering::SeqCst), 0);
    assert_eq!(
        wb.get_cell_value("Sheet1", 149, 0),
        Ok(CellValue::Text(
            "https://seq.example.test/item/149".to_string()
        ))
    );
}

#[test]
fn filterxml_xpath_predicates_and_xxe_rejection() {
    let mut wb = Workbook::new();
    let xml_wrapped = r#"<root><row id="a">10</row><row id="b">20</row><row id="c">30</row><msg><![CDATA[hello & world]]></msg></root>"#;
    wb.set_cell_input("Sheet1", 0, 0, xml_wrapped).unwrap();
    wb.set_cell_input("Sheet1", 0, 1, r#"=FILTERXML(A1, "//row[last()-1]")"#)
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        1,
        1,
        r#"=FILTERXML(A1, "//row[position()>1][2]")"#,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 2, 1, r#"=FILTERXML(A1, "//msg")"#)
        .unwrap();
    wb.set_cell_input(
        "Sheet1",
        4,
        1,
        r#"=FILTERXML(A1, "//row[text()='20']/@id")"#,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 5, 1, r#"=FILTERXML(A1, "//msg/text()")"#)
        .unwrap();

    // XXE / DOCTYPE payloads MUST fail safely with #VALUE!
    wb.set_cell_input(
        "Sheet1",
        3,
        0,
        r#"<!DOCTYPE foo [<!ENTITY xxe "secret">]><r><x>&xxe;</x></r>"#,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 3, 1, r#"=FILTERXML(A4, "//x")"#)
        .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1),
        Ok(CellValue::Number(20.0))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1),
        Ok(CellValue::Number(30.0))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 1),
        Ok(CellValue::Text("hello & world".to_string()))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1),
        Ok(CellValue::Text("b".to_string()))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 1),
        Ok(CellValue::Error(ExcelError::Value))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1),
        Ok(CellValue::Error(ExcelError::Value))
    );
}

#[test]
fn cell_protect_and_filename_parity() {
    let mut wb = Workbook::new();
    wb.rename_sheet_direct("Sheet1", "My Sheet").unwrap();

    // Unsaved workbook -> CELL("filename", A1) == ""
    wb.set_cell_input("My Sheet", 1, 0, r#"=CELL("filename", A1)"#)
        .unwrap();
    assert_eq!(
        wb.get_cell_value("My Sheet", 1, 0),
        Ok(CellValue::Text(String::new()))
    );

    // Locked vs unlocked protection flag
    let mut hist = CommandHistory::new();
    let patch = StylePatch {
        protection: Some(Some(ProtectionPatch {
            locked: Some(false),
            hidden: None,
        })),
        alignment: Some(Some(AlignmentPatch {
            horizontal: Some(HorizontalAlign::Right),
            ..AlignmentPatch::default()
        })),
        ..StylePatch::default()
    };
    let a1 = CellCoord::new(0, 0).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("My Sheet", a1, a1, patch)),
        &mut wb,
    )
    .unwrap();

    wb.set_cell_input("My Sheet", 2, 0, r#"=CELL("protect", A1)"#)
        .unwrap();
    wb.set_cell_input("My Sheet", 3, 0, r#"=CELL("protect", B1)"#)
        .unwrap();
    assert_eq!(
        wb.get_cell_value("My Sheet", 2, 0),
        Ok(CellValue::Number(0.0))
    );
    assert_eq!(
        wb.get_cell_value("My Sheet", 3, 0),
        Ok(CellValue::Number(1.0))
    );

    // Saved path -> dir\[file.xlsx]SheetName
    wb.set_source_path(Some(r"C:\work dir\budget.xlsx".to_string()));
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("My Sheet", 1, 0),
        Ok(CellValue::Text(
            r"C:\work dir\[budget.xlsx]My Sheet".to_string()
        ))
    );
}
