//! Differential Golden Oracle test harness for `word-page-layout-breaks`
//! comparing `hms_office_core::word_page_layout` against all 20 live Microsoft Word 16 COM
//! ground-truth outputs recorded in `tests/golden/word-page-layout-breaks/manifest.json`.

use hms_office_core::word_page_layout::evaluate_docx_file_layout;
use serde::Deserialize;
use std::fs;
use std::path::PathBuf;

#[derive(Debug, Deserialize)]
struct GoldenManifest {
    fixtures: Vec<GoldenFixtureEntry>,
}

#[derive(Debug, Deserialize)]
struct GoldenFixtureEntry {
    fixture_id: String,
    input_path: String,
    expected_output_path: String,
    two_run_deterministic: bool,
}

#[derive(Debug, Deserialize)]
struct Word16GoldenOutput {
    section_count: usize,
    sections: Vec<Word16GoldenSection>,
}

#[derive(Debug, Deserialize)]
struct Word16GoldenSection {
    section_index: usize,
    section_start_enum: i32,
    orientation: i32,
    page_width_pt: f64,
    page_height_pt: f64,
    top_margin_pt: f64,
    bottom_margin_pt: f64,
    left_margin_pt: f64,
    right_margin_pt: f64,
    gutter_pt: f64,
    gutter_pos_enum: i32,
    mirror_margins: i32,
    book_fold_printing: i32,
    book_fold_rev_printing: i32,
    two_pages_on_one: i32,
    vertical_alignment_enum: i32,
    text_columns_count: i32,
    start_physical_page: u32,
    start_adjusted_page: u32,
    start_x_pt: f64,
    start_y_pt: f64,
}

#[test]
fn differential_word16_golden_oracle_all_20_fixtures_exact_parity() {
    let golden_root = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("golden")
        .join("word-page-layout-breaks");
    let manifest_raw =
        fs::read_to_string(golden_root.join("manifest.json")).expect("read golden manifest.json");
    let manifest: GoldenManifest =
        serde_json::from_str(&manifest_raw).expect("parse golden manifest.json");
    assert_eq!(
        manifest.fixtures.len(),
        20,
        "expected 20 Golden Oracle fixtures"
    );

    for entry in &manifest.fixtures {
        assert!(
            entry.two_run_deterministic,
            "fixture {} must be 2-run deterministic",
            entry.fixture_id
        );
        let docx_path = golden_root.join(&entry.input_path);
        let expected_raw = fs::read_to_string(golden_root.join(&entry.expected_output_path))
            .expect("read expected Word 16 output JSON");
        let expected: Word16GoldenOutput =
            serde_json::from_str(&expected_raw).expect("parse expected Word 16 output JSON");

        let actual = evaluate_docx_file_layout(&docx_path)
            .unwrap_or_else(|e| panic!("Rust evaluation failed on {}: {e}", entry.fixture_id));

        assert_eq!(
            actual.section_count, expected.section_count,
            "[{}] section_count mismatch",
            entry.fixture_id
        );

        for (act, exp) in actual.sections.iter().zip(expected.sections.iter()) {
            let ctx = format!("{} sec#{}", entry.fixture_id, exp.section_index);
            assert_eq!(act.section_index, exp.section_index, "{ctx} section_index");
            assert_eq!(
                act.section_start_enum, exp.section_start_enum,
                "{ctx} section_start_enum"
            );
            assert_eq!(act.orientation, exp.orientation, "{ctx} orientation");
            assert!(
                (act.page_width_pt - exp.page_width_pt).abs() < 0.05,
                "{ctx} page_width_pt: actual={} expected={}",
                act.page_width_pt,
                exp.page_width_pt
            );
            assert!(
                (act.page_height_pt - exp.page_height_pt).abs() < 0.05,
                "{ctx} page_height_pt: actual={} expected={}",
                act.page_height_pt,
                exp.page_height_pt
            );
            assert!(
                (act.top_margin_pt - exp.top_margin_pt).abs() < 0.05,
                "{ctx} top_margin_pt: actual={} expected={}",
                act.top_margin_pt,
                exp.top_margin_pt
            );
            assert!(
                (act.bottom_margin_pt - exp.bottom_margin_pt).abs() < 0.05,
                "{ctx} bottom_margin_pt: actual={} expected={}",
                act.bottom_margin_pt,
                exp.bottom_margin_pt
            );
            assert!(
                (act.left_margin_pt - exp.left_margin_pt).abs() < 0.05,
                "{ctx} left_margin_pt: actual={} expected={}",
                act.left_margin_pt,
                exp.left_margin_pt
            );
            assert!(
                (act.right_margin_pt - exp.right_margin_pt).abs() < 0.05,
                "{ctx} right_margin_pt: actual={} expected={}",
                act.right_margin_pt,
                exp.right_margin_pt
            );
            assert!(
                (act.gutter_pt - exp.gutter_pt).abs() < 0.05,
                "{ctx} gutter_pt: actual={} expected={}",
                act.gutter_pt,
                exp.gutter_pt
            );
            assert_eq!(
                act.gutter_pos_enum, exp.gutter_pos_enum,
                "{ctx} gutter_pos_enum"
            );
            assert_eq!(
                act.mirror_margins, exp.mirror_margins,
                "{ctx} mirror_margins"
            );
            assert_eq!(
                act.book_fold_printing, exp.book_fold_printing,
                "{ctx} book_fold_printing"
            );
            assert_eq!(
                act.book_fold_rev_printing, exp.book_fold_rev_printing,
                "{ctx} book_fold_rev_printing"
            );
            assert_eq!(
                act.two_pages_on_one, exp.two_pages_on_one,
                "{ctx} two_pages_on_one"
            );
            assert_eq!(
                act.vertical_alignment_enum, exp.vertical_alignment_enum,
                "{ctx} vertical_alignment_enum"
            );
            assert_eq!(
                act.text_columns_count, exp.text_columns_count,
                "{ctx} text_columns_count"
            );
            assert_eq!(
                act.start_physical_page, exp.start_physical_page,
                "{ctx} start_physical_page"
            );
            assert_eq!(
                act.start_adjusted_page, exp.start_adjusted_page,
                "{ctx} start_adjusted_page"
            );

            // Live Word 16 physical text-origin verification (`content_left` / `content_top`)
            // on ALL horizontal-flow column-1 starts (zero fixture exclusions!).
            if act.dimensions_twips.is_horizontal_flow
                && !act.column_break_in_place
                && act.start_column == 1
                && exp.start_x_pt >= 0.0
            {
                let rust_left_pt = f64::from(act.dimensions_twips.content_left) / 20.0;
                assert!(
                    (rust_left_pt - exp.start_x_pt).abs() < 0.5,
                    "{ctx} start_x_pt vs content_left: rust={rust_left_pt} expected={}",
                    exp.start_x_pt
                );
            }
            if act.dimensions_twips.is_horizontal_flow
                && !act.merged_with_previous
                && exp.vertical_alignment_enum == 0
                && exp.start_y_pt >= 0.0
            {
                let rust_top_pt = f64::from(act.dimensions_twips.content_top) / 20.0;
                assert!(
                    (rust_top_pt - exp.start_y_pt).abs() < 0.5,
                    "{ctx} start_y_pt vs content_top: rust={rust_top_pt} expected={}",
                    exp.start_y_pt
                );
            }
        }
    }
}
