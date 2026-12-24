//! Differential Golden Oracle test suite for `excel-formula-xll-calc` (`EXCEL.EXE`)
//! inside `hms_office_core`. Verifies exact IEEE-754 bit parity against the 2-run
//! deterministic live Excel 16 COM oracle (`tests/golden/excel_formula_xll_calc_oracle.json`).

use hms_office_core::excel_formula_xll_calc::{
    evaluate_calc_probe_json, excel_add_sub_kb78113, excel_ceiling_legacy, excel_ceiling_math,
    excel_coerce_text_to_number, excel_compare_f64, excel_date_serial, excel_datedif,
    excel_escape_wildcard_utf16_capped, excel_floor_legacy, excel_floor_math, excel_int, excel_irr,
    excel_mod, excel_mround, excel_norm_15_sig_fig, excel_parse_numeric_literal_15, excel_pmt,
    excel_power, excel_round_15, excel_sum_finalize, excel_xirr, excel_xll_abi_descriptor,
    excel_yearfrac, xll_fn_bypasses_fpu_guard, CalcError, ExcelRoundMode, XL_DISABLE_XL_MSGS,
    XL_ENABLE_XL_MSGS,
};
use serde::Deserialize;
use std::cmp::Ordering;
use std::collections::BTreeMap;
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

fn assert_bool(map: &BTreeMap<String, ExpectedVal>, id: &str, got: bool) -> Result<(), String> {
    match map.get(id) {
        Some(ExpectedVal::Bool { value }) if *value == got => Ok(()),
        other => Err(format!("{id}: expected Bool({got}), got {other:?}")),
    }
}

fn assert_text(map: &BTreeMap<String, ExpectedVal>, id: &str, got: &str) -> Result<(), String> {
    match map.get(id) {
        Some(ExpectedVal::Text { value }) if value == got => Ok(()),
        other => Err(format!("{id}: expected Text({got:?}), got {other:?}")),
    }
}

fn load_oracle_map() -> Result<BTreeMap<String, ExpectedVal>, String> {
    let p = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("tests")
        .join("golden")
        .join("excel_formula_xll_calc_oracle.json");
    let raw = std::fs::read_to_string(&p).map_err(|e| format!("read oracle: {e}"))?;
    let file: OracleFile = serde_json::from_str(&raw).map_err(|e| format!("parse oracle: {e}"))?;
    if file.runs_verified < 2 || file.inter_run_diffs != 0 || file.case_count != file.cases.len() {
        return Err("oracle header failed determinism invariant".to_string());
    }
    let mut map = BTreeMap::new();
    for c in file.cases {
        map.insert(c.id, c.expected);
    }
    Ok(map)
}

fn assert_num_bits(
    map: &BTreeMap<String, ExpectedVal>,
    id: &str,
    got: Result<f64, CalcError>,
) -> Result<(), String> {
    let Some(exp) = map.get(id) else {
        return Err(format!("missing oracle id {id}"));
    };
    match (exp, got) {
        (ExpectedVal::Number { bits_hex, value }, Ok(g)) => {
            let exp_bits = u64::from_str_radix(bits_hex.trim_start_matches("0x"), 16)
                .map_err(|e| format!("bad bits_hex {bits_hex}: {e}"))?;
            let got_bits = g.to_bits();
            if exp_bits != got_bits {
                return Err(format!(
                    "{id}: expected {value:?} ({bits_hex}), got {g:?} (0x{got_bits:016x})"
                ));
            }
            Ok(())
        }
        (ExpectedVal::Error { code }, Err(e)) if e.as_str() == code => Ok(()),
        (exp, got) => Err(format!("{id}: expected {exp:?}, got {got:?}")),
    }
}

#[test]
fn golden_canonical_leaf_functions_bit_exact_against_excel16_oracle() -> Result<(), String> {
    let map = load_oracle_map()?;

    // OBL-XLC-001: KB78113, 15-sig-fig compare, 15-sig-fig literal, POWER
    assert_num_bits(
        &map,
        "kb78113_sub_1_1_minus_1_minus_0_1",
        excel_add_sub_kb78113(1.1 - 1.0, 0.1, true, true),
    )?;
    assert_num_bits(
        &map,
        "kb78113_parens_blocks_snap",
        excel_add_sub_kb78113(1.1 - 1.0, 0.1, true, false),
    )?;
    assert_num_bits(
        &map,
        "kb78113_exp_drop_50_pow2_snaps",
        excel_add_sub_kb78113(1.0 + 2.0_f64.powi(-50), 1.0, true, true),
    )?;
    assert_num_bits(
        &map,
        "kb78113_exp_drop_49_pow2_no_snap",
        excel_add_sub_kb78113(1.0 + 2.0_f64.powi(-49), 1.0, true, true),
    )?;
    assert_num_bits(
        &map,
        "kb78113_sum_args_snaps",
        excel_sum_finalize(1.1 + (-1.0) + (-0.1), Some(1023), 3),
    )?;
    assert_num_bits(
        &map,
        "lit15_16digits_trunc",
        excel_parse_numeric_literal_15("1234567890123456").ok_or(CalcError::Value),
    )?;
    assert_num_bits(
        &map,
        "lit15_16nines_trunc",
        excel_parse_numeric_literal_15("9999999999999999").ok_or(CalcError::Value),
    )?;
    assert_num_bits(
        &map,
        "lit15_decimal_19digits",
        excel_parse_numeric_literal_15("0.1234567890123456789").ok_or(CalcError::Value),
    )?;
    assert_num_bits(
        &map,
        "lit15_sci_16digits",
        excel_parse_numeric_literal_15("1.234567890123456E+20").ok_or(CalcError::Value),
    )?;
    assert_bool(
        &map,
        "cmp15_0_3_minus_0_2_eq_0_1",
        excel_compare_f64(0.3 - 0.2, 0.1) == Ordering::Equal,
    )?;
    assert_bool(
        &map,
        "cmp15_1_1_minus_1_eq_0_1",
        excel_compare_f64(1.1 - 1.0, 0.1) == Ordering::Equal,
    )?;
    assert_eq!(excel_norm_15_sig_fig(0.3 / 0.1), 3.0);
    assert_num_bits(&map, "pow_0_0_caret", excel_power(0.0, 0.0))?;
    assert_num_bits(&map, "pow_0_neg1", excel_power(0.0, -1.0))?;
    assert_num_bits(&map, "pow_neg8_third", excel_power(-8.0, 1.0 / 3.0))?;
    assert_num_bits(&map, "pow_neg8_neg_third", excel_power(-8.0, -1.0 / 3.0))?;
    assert_num_bits(
        &map,
        "pow_neg8_two_thirds_num",
        excel_power(-8.0, 2.0 / 3.0),
    )?;
    assert_num_bits(&map, "pow_neg27_third", excel_power(-27.0, 1.0 / 3.0))?;
    assert_num_bits(&map, "pow_neg32_fifth", excel_power(-32.0, 1.0 / 5.0))?;
    assert_num_bits(&map, "pow_overflow_10_309", excel_power(10.0, 309.0))?;

    // OBL-XLC-002: ROUND/ROUNDUP/ROUNDDOWN/TRUNC/INT/MOD/MROUND/CEILING/FLOOR
    assert_num_bits(
        &map,
        "round_0_145_2",
        excel_round_15(0.145, 2, ExcelRoundMode::Nearest),
    )?;
    assert_num_bits(
        &map,
        "round_1_005_2",
        excel_round_15(1.005, 2, ExcelRoundMode::Nearest),
    )?;
    assert_num_bits(
        &map,
        "round_35_855_2",
        excel_round_15(35.855, 2, ExcelRoundMode::Nearest),
    )?;
    assert_num_bits(
        &map,
        "roundup_0_3_div_0_1_0",
        excel_round_15(0.3 / 0.1, 0, ExcelRoundMode::Up),
    )?;
    assert_num_bits(
        &map,
        "rounddown_0_3_div_0_1_0",
        excel_round_15(0.3 / 0.1, 0, ExcelRoundMode::Down),
    )?;
    assert_num_bits(&map, "int_0_3_div_0_1", excel_int(0.3 / 0.1))?;
    assert_num_bits(
        &map,
        "mod_just_below_limit",
        excel_mod(1_125_899_999_999.0, 1.0),
    )?;
    assert_num_bits(
        &map,
        "mod_at_limit_num",
        excel_mod(1_125_900_000_000.0, 1.0),
    )?;
    assert_num_bits(&map, "mod_1e15_3_num", excel_mod(1e15, 3.0))?;
    assert_num_bits(&map, "mod_div0", excel_mod(5.0, 0.0))?;
    assert_num_bits(&map, "mround_0_15_0_1", excel_mround(0.15, 0.1))?;
    assert_num_bits(&map, "ceiling_neg5_5_2", excel_ceiling_legacy(-5.5, 2.0))?;
    assert_num_bits(
        &map,
        "ceiling_5_5_neg2_num",
        excel_ceiling_legacy(5.5, -2.0),
    )?;
    assert_num_bits(
        &map,
        "ceiling_math_neg5_5_2_1",
        excel_ceiling_math(-5.5, 2.0, 1.0),
    )?;
    assert_num_bits(&map, "floor_neg5_5_2", excel_floor_legacy(-5.5, 2.0))?;
    assert_num_bits(&map, "floor_5_0_div0", excel_floor_legacy(5.0, 0.0))?;
    assert_num_bits(
        &map,
        "floor_math_neg5_5_2_1",
        excel_floor_math(-5.5, 2.0, 1.0),
    )?;

    // OBL-XLC-003: DATE, DATEDIF, YEARFRAC
    assert_num_bits(
        &map,
        "date_year0_plus1900",
        excel_date_serial(0, 1, 1, false).map(|s| s as f64),
    )?;
    assert_num_bits(
        &map,
        "date_1900_02_29_lotus",
        excel_date_serial(1900, 2, 29, false).map(|s| s as f64),
    )?;
    let d23_0131 = excel_date_serial(2023, 1, 31, false).map_err(|e| e.as_str().to_string())?;
    let d23_0301 = excel_date_serial(2023, 3, 1, false).map_err(|e| e.as_str().to_string())?;
    assert_num_bits(
        &map,
        "datedif_jan31_mar1_2023_md_neg2",
        excel_datedif(d23_0131, d23_0301, "MD", false).map(|v| v as f64),
    )?;
    let d1900_0131 = excel_date_serial(1900, 1, 31, false).map_err(|e| e.as_str().to_string())?;
    let d1900_0301 = excel_date_serial(1900, 3, 1, false).map_err(|e| e.as_str().to_string())?;
    assert_num_bits(
        &map,
        "datedif_1900_jan31_mar1_md",
        excel_datedif(d1900_0131, d1900_0301, "MD", false).map(|v| v as f64),
    )?;
    let d2100_0131 = excel_date_serial(2100, 1, 31, false).map_err(|e| e.as_str().to_string())?;
    let d2100_0301 = excel_date_serial(2100, 3, 1, false).map_err(|e| e.as_str().to_string())?;
    assert_num_bits(
        &map,
        "datedif_2100_jan31_mar1_md",
        excel_datedif(d2100_0131, d2100_0301, "MD", false).map(|v| v as f64),
    )?;
    let d20_0229 = excel_date_serial(2020, 2, 29, false).map_err(|e| e.as_str().to_string())?;
    let d21_0228 = excel_date_serial(2021, 2, 28, false).map_err(|e| e.as_str().to_string())?;
    assert_num_bits(
        &map,
        "yearfrac_b1_feb29_to_feb28",
        excel_yearfrac(d20_0229, d21_0228, 1, false),
    )?;

    // OBL-XLC-004 & OBL-XLC-005: Text coercion & wildcard escaping
    assert_num_bits(
        &map,
        "coerce_parens_neg_plus",
        excel_coerce_text_to_number("(100)").ok_or(CalcError::Value),
    )?;
    assert_num_bits(
        &map,
        "value_currency",
        excel_coerce_text_to_number("$1,234.50").ok_or(CalcError::Value),
    )?;
    assert_eq!(excel_escape_wildcard_utf16_capped("a*b?~c"), "a~*b~?~~c");
    assert_text(&map, "prec_concat_after_add", "15")?;

    // OBL-XLC-006: XIRR, IRR, PMT exact 64-bit parity
    assert_num_bits(
        &map,
        "xirr_ms_docs_classic",
        excel_xirr(
            &[-10000.0, 2750.0, 4250.0, 3250.0, 2750.0],
            &[39448, 39508, 39751, 39859, 39904],
            0.1,
        ),
    )?;
    assert_num_bits(
        &map,
        "xirr_neg_return",
        excel_xirr(
            &[-1000.0, 300.0, 300.0, 300.0],
            &[44927, 45017, 45108, 45292],
            0.1,
        ),
    )?;
    assert_num_bits(
        &map,
        "pmt_std_type0",
        excel_pmt(0.08 / 12.0, 10.0, 10000.0, 0.0, 0.0),
    )?;
    assert_num_bits(
        &map,
        "pmt_std_type1",
        excel_pmt(0.08 / 12.0, 10.0, 10000.0, 0.0, 1.0),
    )?;
    assert_num_bits(
        &map,
        "irr_classic",
        excel_irr(
            &[-70000.0, 12000.0, 15000.0, 18000.0, 21000.0, 26000.0],
            0.1,
        ),
    )?;
    assert_num_bits(
        &map,
        "irr_with_guess_neg",
        excel_irr(
            &[-70000.0, 12000.0, 15000.0, 18000.0, 21000.0, 26000.0],
            -0.1,
        ),
    )?;

    // OBL-XLC-007 & OBL-XLC-008: ABI metadata & JSON entrypoint
    let abi = excel_xll_abi_descriptor();
    assert_eq!(abi.rgfn_slot_count, 737);
    assert_eq!(abi.mdcallback12_ordinal, 46);
    assert!(xll_fn_bypasses_fpu_guard(XL_ENABLE_XL_MSGS));
    assert!(xll_fn_bypasses_fpu_guard(XL_DISABLE_XL_MSGS));
    let json_resp =
        evaluate_calc_probe_json(r#"{"op":"power","base":-8.0,"exp":0.3333333333333333}"#)
            .map_err(|e| format!("probe json failed: {e}"))?;
    let serialized = serde_json::to_string(&json_resp).map_err(|e| e.to_string())?;
    assert!(serialized.contains("0xbfffffffffffffff"));

    // P66-T01: BINOM.DIST(0, 66, 0.01, TRUE) exact 0-ULP bit match (`0x3fe07c00d6094f73`)
    let p66_binom =
        hms_office_core::excel_formula_xll_calc::excel_binom_dist_f64(0.0, 66.0, 0.01, true)
            .map_err(|e| format!("p66 binom failed: {e:?}"))?;
    assert_eq!(p66_binom.to_bits(), 0x3fe0_7c00_d609_4f73);

    Ok(())
}
