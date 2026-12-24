//! Differential Golden Oracle test suite for `excel-formula-xll-calc` (`EXCEL.EXE`).
//! Verifies 100% parity against ALL 232 live headless Excel 16 COM fixtures in
//! `tests/golden/excel_formula_xll_calc_oracle.json` (0 exclusions, 0 `#[ignore]`)
//! plus `OBL-XLC-008` XLL C-API `XLOPER12`/`XLOPER` struct ABI checks.

use hms_excel_core::formula::excel_formula_xll_calc::{
    excel_xll_abi_descriptor, xll_fn_bypasses_fpu_guard, XL_DISABLE_XL_MSGS, XL_ENABLE_XL_MSGS,
};
use hms_excel_core::grid::{CellValue, ExcelError, Workbook};
use hms_excel_core::xll::xloper::{
    XlOper, XlOper12, XLERR_DIV0, XLERR_GETTING_DATA, XLERR_NA, XLERR_NAME, XLERR_NULL, XLERR_NUM,
    XLERR_REF, XLERR_VALUE, XLRET_ABORT, XLRET_FAILED, XLRET_INV_COUNT, XLRET_INV_XLFN,
    XLRET_INV_XLOPER, XLRET_NOT_THREAD_SAFE, XLRET_STACK_OVFL, XLRET_SUCCESS, XLRET_UNCALCED,
};
use serde::Deserialize;
use std::path::PathBuf;

#[derive(Deserialize)]
struct OracleFile {
    runs_verified: usize,
    inter_run_diffs: usize,
    case_count: usize,
    cases: Vec<OracleCase>,
}

#[derive(Deserialize)]
struct OracleCase {
    id: String,
    obligation: String,
    formula: String,
    expected: ExpectedVal,
}

#[derive(Deserialize, Debug)]
#[serde(tag = "kind", rename_all = "snake_case")]
enum ExpectedVal {
    Number { value: f64, bits_hex: String },
    Bool { value: bool },
    Text { value: String },
    Error { code: String },
    Empty,
}

fn oracle_path() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../tests/golden/excel_formula_xll_calc_oracle.json")
}

fn error_code_str(err: ExcelError) -> &'static str {
    match err {
        ExcelError::Null => "#NULL!",
        ExcelError::Div0 => "#DIV/0!",
        ExcelError::Value => "#VALUE!",
        ExcelError::Ref => "#REF!",
        ExcelError::Name => "#NAME?",
        ExcelError::Num => "#NUM!",
        ExcelError::Na => "#N/A",
        ExcelError::Spill => "#SPILL!",
        ExcelError::Calc => "#CALC!",
    }
}

fn build_seeded_workbook() -> Result<Workbook, String> {
    let mut wb = Workbook::new();
    // A1:C6
    let rows_abc: [(&str, Option<&str>, &str); 6] = [
        ("alpha", Some("10"), "100"),
        ("Beta", Some("20"), "200"),
        ("a*c", Some("30"), "300"),
        ("axc", Some("40"), "400"),
        ("010", Some("10"), "500"),
        ("=\"\"", None, "600"),
    ];
    for (r, (a, b, c)) in rows_abc.iter().enumerate() {
        if *a == "010" {
            // Set as text "010" directly (matching Excel `'010` text cell)
            wb.set_cell_input("Sheet1", r as u32, 0, "=\"010\"")
                .map_err(|e| format!("seed A{}: {e}", r + 1))?;
        } else {
            wb.set_cell_input("Sheet1", r as u32, 0, a)
                .map_err(|e| format!("seed A{}: {e}", r + 1))?;
        }
        if let Some(bv) = b {
            wb.set_cell_input("Sheet1", r as u32, 1, bv)
                .map_err(|e| format!("seed B{}: {e}", r + 1))?;
        }
        wb.set_cell_input("Sheet1", r as u32, 2, c)
            .map_err(|e| format!("seed C{}: {e}", r + 1))?;
    }

    // E1:F5 XIRR classic
    let ef = [
        ("-10000", "39448"),
        ("2750", "39508"),
        ("4250", "39751"),
        ("3250", "39859"),
        ("2750", "39904"),
    ];
    for (r, (cf, dt)) in ef.iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 4, cf)
            .map_err(|e| format!("seed E{}: {e}", r + 1))?;
        wb.set_cell_input("Sheet1", r as u32, 5, dt)
            .map_err(|e| format!("seed F{}: {e}", r + 1))?;
    }

    // G1:G6 IRR classic
    for (r, cf) in ["-70000", "12000", "15000", "18000", "21000", "26000"]
        .iter()
        .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 6, cf)
            .map_err(|e| format!("seed G{}: {e}", r + 1))?;
    }

    // H1:H3 holidays
    for (r, dt) in ["45292", "45306", "45341"].iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 7, dt)
            .map_err(|e| format!("seed H{}: {e}", r + 1))?;
    }

    // I1:J5 descending / ascending
    for (r, (dv, av)) in [
        ("500", "10"),
        ("400", "20"),
        ("300", "30"),
        ("200", "40"),
        ("100", "50"),
    ]
    .iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 8, dv)
            .map_err(|e| format!("seed I{}: {e}", r + 1))?;
        wb.set_cell_input("Sheet1", r as u32, 9, av)
            .map_err(|e| format!("seed J{}: {e}", r + 1))?;
    }

    // K1:L4 negative XIRR
    for (r, (cf, dt)) in [
        ("-1000", "44927"),
        ("300", "45017"),
        ("300", "45108"),
        ("300", "45292"),
    ]
    .iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 10, cf)
            .map_err(|e| format!("seed K{}: {e}", r + 1))?;
        wb.set_cell_input("Sheet1", r as u32, 11, dt)
            .map_err(|e| format!("seed L{}: {e}", r + 1))?;
    }

    // M1:N5 unordered XIRR dates
    for (r, (cf, dt)) in [
        ("-10000", "39448"),
        ("4250", "39751"),
        ("2750", "39508"),
        ("3250", "39859"),
        ("2750", "39904"),
    ]
    .iter()
    .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 12, cf)
            .map_err(|e| format!("seed M{}: {e}", r + 1))?;
        wb.set_cell_input("Sheet1", r as u32, 13, dt)
            .map_err(|e| format!("seed N{}: {e}", r + 1))?;
    }

    // O1:O3 KB78113 sum range
    for (r, v) in ["1.1", "-1.0", "-0.1"].iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 14, v)
            .map_err(|e| format!("seed O{}: {e}", r + 1))?;
    }

    Ok(wb)
}

#[test]
fn golden_excel16_all_232_formula_cases_zero_diffs() -> Result<(), String> {
    let raw = std::fs::read_to_string(oracle_path())
        .map_err(|e| format!("read oracle json failed: {e}"))?;
    let oracle: OracleFile =
        serde_json::from_str(&raw).map_err(|e| format!("parse oracle json failed: {e}"))?;
    if oracle.runs_verified < 2 || oracle.inter_run_diffs != 0 {
        return Err("oracle must be 2-run deterministic with 0 inter-run diffs".to_string());
    }
    if oracle.case_count != oracle.cases.len() || oracle.cases.len() < 232 {
        return Err(format!(
            "unexpected oracle case count: {}",
            oracle.cases.len()
        ));
    }

    let mut wb = build_seeded_workbook()?;
    for (idx, c) in oracle.cases.iter().enumerate() {
        wb.set_cell_input("Sheet1", idx as u32, 16, &c.formula)
            .map_err(|e| format!("set formula {} ({}): {e}", c.id, c.formula))?;
    }

    let mut diffs = Vec::new();
    for (idx, c) in oracle.cases.iter().enumerate() {
        let got = wb
            .get_cell_value("Sheet1", idx as u32, 16)
            .map_err(|e| format!("get value {}: {e}", c.id))?;
        let matched = match (&c.expected, &got) {
            (ExpectedVal::Number { value, bits_hex }, CellValue::Number(g)) => {
                let exp_bits = u64::from_str_radix(bits_hex.trim_start_matches("0x"), 16)
                    .map_err(|e| format!("bad hex {bits_hex}: {e}"))?;
                let got_bits = g.to_bits();
                exp_bits == got_bits && (g.to_bits() == value.to_bits())
            }
            (ExpectedVal::Bool { value }, CellValue::Bool(g)) => value == g,
            (ExpectedVal::Text { value }, CellValue::Text(g)) => value == g,
            (ExpectedVal::Error { code }, CellValue::Error(e)) => code == error_code_str(*e),
            (ExpectedVal::Empty, CellValue::Empty) => true,
            _ => false,
        };
        if !matched {
            diffs.push(format!(
                "[{}] {} ({}) => expected {:?}, got {:?}",
                c.obligation, c.id, c.formula, c.expected, got
            ));
        }
    }

    if !diffs.is_empty() {
        return Err(format!(
            "Golden Excel 16 parity diffs ({}/{}):\n{}",
            diffs.len(),
            oracle.cases.len(),
            diffs.join("\n")
        ));
    }
    Ok(())
}

#[test]
fn golden_obl_xlc_008_xll_abi_and_constants_parity() {
    let abi = excel_xll_abi_descriptor();
    assert_eq!(abi.rgfn_table_va, 0x02cc_057c);
    assert_eq!(abi.rgfn_slot_count, 737);
    assert_eq!(abi.rgfn_slot_stride, 52);
    assert_eq!(abi.mdcallback12_va, 0x00f9_2559);
    assert_eq!(abi.mdcallback12_ordinal, 46);
    assert_eq!(abi.mdcallback4_va, 0x01ad_3b42);
    assert_eq!(abi.mdcallback4_ordinal, 36);
    assert!(xll_fn_bypasses_fpu_guard(XL_ENABLE_XL_MSGS));
    assert!(xll_fn_bypasses_fpu_guard(XL_DISABLE_XL_MSGS));
    assert!(!xll_fn_bypasses_fpu_guard(0x4002));

    // Verify x64 Windows XLL ABI struct layout & error/status constants match EXCEL.EXE
    assert_eq!(std::mem::size_of::<XlOper12>(), abi.xloper12_x64_size);
    assert_eq!(std::mem::size_of::<XlOper>(), 24);
    assert_eq!(XLERR_NULL, 0);
    assert_eq!(XLERR_DIV0, 7);
    assert_eq!(XLERR_VALUE, 15);
    assert_eq!(XLERR_REF, 23);
    assert_eq!(XLERR_NAME, 29);
    assert_eq!(XLERR_NUM, 36);
    assert_eq!(XLERR_NA, 42);
    assert_eq!(XLERR_GETTING_DATA, 43);
    assert_eq!(XLRET_SUCCESS, 0);
    assert_eq!(XLRET_ABORT, 1);
    assert_eq!(XLRET_INV_XLFN, 2);
    assert_eq!(XLRET_INV_COUNT, 4);
    assert_eq!(XLRET_INV_XLOPER, 8);
    assert_eq!(XLRET_STACK_OVFL, 16);
    assert_eq!(XLRET_FAILED, 32);
    assert_eq!(XLRET_UNCALCED, 64);
    assert_eq!(XLRET_NOT_THREAD_SAFE, 128);
}
