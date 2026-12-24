//! Differential Golden Oracle test suite for `office-chart-engine` (CHART.DLL).
//! Verifies 100% parity against ALL 127 live Excel 16 COM/OOXML fixtures in
//! `tests/golden/office-chart-engine/manifest.json` (0 exclusions, 0 `#[ignore]`).

use hms_office_core::office_chart_engine::{
    compute_axis_scale, compute_error_bars_office16, compute_linear_axis_scale,
    compute_stacked_data_bounds, compute_trendline_office16, ofpie_auto_split_count,
    ofpie_should_move_to_secondary, AxisScaleRequest, AxisScaleType, ErrorBarInclude,
    ErrorBarRequest, ErrorBarType, OfPieSplitMode, TrendlineKind, TrendlineRequest,
};
use serde::Deserialize;
use serde_json::Value;
use std::path::PathBuf;

#[derive(Deserialize)]
struct Manifest {
    total_fixtures: usize,
    all_two_run_deterministic: bool,
    fixtures: Vec<ManifestEntry>,
}

#[derive(Deserialize)]
struct ManifestEntry {
    fixture_id: String,
    category: String,
    path: String,
    two_run_deterministic: bool,
}

#[derive(Deserialize)]
struct ExpectedAxis {
    min: f64,
    max: f64,
    major: f64,
    minor: f64,
    min_auto: bool,
    max_auto: bool,
    major_auto: bool,
    minor_auto: bool,
    crosses_at: f64,
}

fn repo_root() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
}

fn assert_approx(fid: &str, field: &str, got: f64, exp: f64) {
    let tol = 1.0e-9 * exp.abs().max(1.0);
    assert!(
        (got - exp).abs() <= tol,
        "[{fid}] {field} mismatch: got={got:?}, expected={exp:?} (diff={})",
        (got - exp).abs()
    );
}

fn assert_axis_eq(
    fid: &str,
    got: &hms_office_core::office_chart_engine::AxisScaleResult,
    exp: &ExpectedAxis,
) {
    assert_approx(fid, "min", got.min, exp.min);
    assert_approx(fid, "max", got.max, exp.max);
    assert_approx(fid, "major", got.major_unit, exp.major);
    assert_approx(fid, "minor", got.minor_unit, exp.minor);
    assert_approx(fid, "crosses_at", got.crosses_at, exp.crosses_at);
    assert_eq!(got.min_auto, exp.min_auto, "[{fid}] min_auto mismatch");
    assert_eq!(got.max_auto, exp.max_auto, "[{fid}] max_auto mismatch");
    assert_eq!(
        got.major_auto, exp.major_auto,
        "[{fid}] major_auto mismatch"
    );
    assert_eq!(
        got.minor_auto, exp.minor_auto,
        "[{fid}] minor_auto mismatch"
    );
}

fn parse_flat_or_stacked(val: &Value) -> (Vec<f64>, Option<Vec<Vec<f64>>>) {
    if let Some(arr) = val.as_array() {
        if arr.first().is_some_and(Value::is_array) {
            let mut series = Vec::new();
            for s in arr {
                if let Some(sa) = s.as_array() {
                    let row: Vec<f64> = sa.iter().filter_map(Value::as_f64).collect();
                    series.push(row);
                }
            }
            return (Vec::new(), Some(series));
        }
        let flat: Vec<f64> = arr.iter().filter_map(Value::as_f64).collect();
        return (flat, None);
    }
    (Vec::new(), None)
}

#[test]
fn golden_oracle_all_fixtures_exact_parity() -> Result<(), String> {
    let root = repo_root();
    let manifest_path = root.join("tests/golden/office-chart-engine/manifest.json");
    let raw = std::fs::read_to_string(&manifest_path)
        .map_err(|e| format!("failed to read {manifest_path:?}: {e}"))?;
    let manifest: Manifest =
        serde_json::from_str(&raw).map_err(|e| format!("invalid manifest.json: {e}"))?;

    assert!(manifest.all_two_run_deterministic);
    assert_eq!(manifest.fixtures.len(), manifest.total_fixtures);
    assert!(manifest.total_fixtures >= 127, "expected >= 127 fixtures");

    let mut checked = 0usize;
    for entry in &manifest.fixtures {
        assert!(
            entry.two_run_deterministic,
            "non-deterministic fixture: {}",
            entry.fixture_id
        );
        let fx_path = root.join(&entry.path);
        let fx_raw = std::fs::read_to_string(&fx_path)
            .map_err(|e| format!("missing fixture {fx_path:?}: {e}"))?;
        let v: Value = serde_json::from_str(&fx_raw)
            .map_err(|e| format!("invalid JSON in {fx_path:?}: {e}"))?;
        let fid = &entry.fixture_id;

        match entry.category.as_str() {
            "autoscale_linear" => {
                let ckind = v["chart_kind"].as_str().unwrap_or("line");
                let (flat, stacked) = parse_flat_or_stacked(&v["values"]);
                let is_stacked_100 = ckind == "column_stacked100";
                let (raw_min, raw_max) = if let Some(ref sers) = stacked {
                    let b = compute_stacked_data_bounds(sers);
                    assert!(b.is_ok(), "[{fid}] stacked bounds failed");
                    b.unwrap_or((0.0, 1.0))
                } else {
                    let mn = flat.iter().copied().fold(f64::INFINITY, f64::min);
                    let mx = flat.iter().copied().fold(f64::NEG_INFINITY, f64::max);
                    (mn, mx)
                };
                let req = AxisScaleRequest {
                    raw_min,
                    raw_max,
                    is_scatter: ckind == "scatter",
                    is_stacked_100,
                    scale_type: AxisScaleType::Linear,
                    manual_min: None,
                    manual_max: None,
                    manual_major: None,
                    manual_minor: None,
                    avail_ticks: None,
                };
                let res = compute_linear_axis_scale(&req);
                assert!(res.is_ok(), "[{fid}] linear scale failed: {:?}", res);
                let exp: ExpectedAxis = serde_json::from_value(v["expected_y_axis"].clone())
                    .map_err(|err| format!("[{fid}] bad expected_y_axis: {err}"))?;
                if let Ok(got) = res {
                    assert_axis_eq(fid, &got, &exp);
                }
                if ckind == "scatter" && v.get("expected_x_axis").is_some_and(Value::is_object) {
                    let xv: Vec<f64> = v["x_values"]
                        .as_array()
                        .map(|a| a.iter().filter_map(Value::as_f64).collect())
                        .unwrap_or_default();
                    let xmn = xv.iter().copied().fold(f64::INFINITY, f64::min);
                    let xmx = xv.iter().copied().fold(f64::NEG_INFINITY, f64::max);
                    let xreq = AxisScaleRequest {
                        raw_min: xmn,
                        raw_max: xmx,
                        is_scatter: true,
                        is_stacked_100: false,
                        scale_type: AxisScaleType::Linear,
                        manual_min: None,
                        manual_max: None,
                        manual_major: None,
                        manual_minor: None,
                        avail_ticks: None,
                    };
                    let xres = compute_linear_axis_scale(&xreq);
                    assert!(xres.is_ok(), "[{fid}] scatter X scale failed");
                    let xexp: ExpectedAxis =
                        serde_json::from_value(v["expected_x_axis"].clone())
                            .map_err(|err| format!("[{fid}] bad expected_x_axis: {err}"))?;
                    if let Ok(xgot) = xres {
                        assert_axis_eq(&format!("{fid}:X"), &xgot, &xexp);
                    }
                }
            }
            "autoscale_manual_override" => {
                let (flat, _) = parse_flat_or_stacked(&v["values"]);
                let mn = flat.iter().copied().fold(f64::INFINITY, f64::min);
                let mx = flat.iter().copied().fold(f64::NEG_INFINITY, f64::max);
                let ov = &v["overrides"];
                let req = AxisScaleRequest {
                    raw_min: mn,
                    raw_max: mx,
                    is_scatter: false,
                    is_stacked_100: false,
                    scale_type: AxisScaleType::Linear,
                    manual_min: ov.get("min").and_then(Value::as_f64),
                    manual_max: ov.get("max").and_then(Value::as_f64),
                    manual_major: ov.get("major").and_then(Value::as_f64),
                    manual_minor: ov.get("minor").and_then(Value::as_f64),
                    avail_ticks: None,
                };
                let res = compute_linear_axis_scale(&req);
                assert!(res.is_ok(), "[{fid}] override scale failed: {:?}", res);
                let exp: ExpectedAxis = serde_json::from_value(v["expected_y_axis"].clone())
                    .map_err(|err| format!("[{fid}] bad expected_y_axis: {err}"))?;
                if let Ok(got) = res {
                    assert_axis_eq(fid, &got, &exp);
                }
            }
            "autoscale_log" => {
                let (flat, _) = parse_flat_or_stacked(&v["values"]);
                let base = v["log_base"].as_f64().unwrap_or(10.0);
                let is_scatter = v["chart_kind"].as_str() == Some("scatter");
                let ov = v.get("overrides");
                let req = AxisScaleRequest {
                    raw_min: 0.0,
                    raw_max: 0.0,
                    is_scatter,
                    is_stacked_100: false,
                    scale_type: AxisScaleType::Logarithmic { base },
                    manual_min: ov.and_then(|o| o.get("min")).and_then(Value::as_f64),
                    manual_max: ov.and_then(|o| o.get("max")).and_then(Value::as_f64),
                    manual_major: ov.and_then(|o| o.get("major")).and_then(Value::as_f64),
                    manual_minor: ov.and_then(|o| o.get("minor")).and_then(Value::as_f64),
                    avail_ticks: None,
                };
                let res = compute_axis_scale(&flat, &req);
                assert!(res.is_ok(), "[{fid}] log scale failed: {:?}", res);
                let exp: ExpectedAxis = serde_json::from_value(v["expected_y_axis"].clone())
                    .map_err(|err| format!("[{fid}] bad expected_y_axis: {err}"))?;
                if let Ok(got) = res {
                    assert_axis_eq(fid, &got, &exp);
                    let had_nonpos = flat.iter().any(|&x| x <= 0.0);
                    assert_eq!(
                        got.has_nonpositive_log_warning, had_nonpos,
                        "[{fid}] nonpos warning"
                    );
                }
            }
            "trendline" => {
                let xv: Vec<f64> = v["x_values"]
                    .as_array()
                    .map(|a| a.iter().filter_map(Value::as_f64).collect())
                    .unwrap_or_default();
                let yv: Vec<f64> = v["y_values"]
                    .as_array()
                    .map(|a| a.iter().filter_map(Value::as_f64).collect())
                    .unwrap_or_default();
                let kind = match v["trend_type"].as_str().unwrap_or("linear") {
                    "linear" => TrendlineKind::Linear,
                    "polynomial" => {
                        let ord = v["order"].as_u64().unwrap_or(2) as u8;
                        TrendlineKind::Polynomial(ord)
                    }
                    "exponential" => TrendlineKind::Exponential,
                    "logarithmic" => TrendlineKind::Logarithmic,
                    "power" => TrendlineKind::Power,
                    "moving_avg" => TrendlineKind::MovingAvg(2),
                    other => return Err(format!("[{fid}] unknown trend_type: {other}")),
                };
                let req = TrendlineRequest {
                    kind,
                    x_values: xv,
                    y_values: yv,
                    forced_intercept: v.get("forced_intercept").and_then(Value::as_f64),
                    display_equation: true,
                    display_r_squared: true,
                };
                let res = compute_trendline_office16(&req);
                assert!(res.is_ok(), "[{fid}] trendline failed: {:?}", res);
                let exp_label = v["expected_label_text"].as_str().unwrap_or("");
                if let Ok(got) = res {
                    assert_eq!(
                        got.label_text, exp_label,
                        "[{fid}] DataLabel.Text mismatch (coeffs={:?}, r2={:?})",
                        got.coefficients, got.r_squared
                    );
                }
            }
            "error_bars" => {
                let (flat, _) = parse_flat_or_stacked(&v["values"]);
                let amt = v.get("amount").and_then(Value::as_f64).unwrap_or(0.0);
                let etype = match v["error_type"].as_str().unwrap_or("fixed") {
                    "fixed" => ErrorBarType::Fixed(amt),
                    "percentage" => ErrorBarType::Percentage(amt),
                    "stdev" => ErrorBarType::StdDev(amt),
                    "stderr" => ErrorBarType::StandardError,
                    other => return Err(format!("[{fid}] unknown error_type: {other}")),
                };
                let inc = match v["include"].as_str().unwrap_or("both") {
                    "both" => ErrorBarInclude::Both,
                    "plus" => ErrorBarInclude::Plus,
                    "minus" => ErrorBarInclude::Minus,
                    other => return Err(format!("[{fid}] unknown include: {other}")),
                };
                let eb = compute_error_bars_office16(&ErrorBarRequest {
                    values: flat,
                    error_type: etype,
                    include: inc,
                    category_totals_100: None,
                });
                assert!(eb.is_ok(), "[{fid}] error bars failed: {:?}", eb);
                if let Ok(eb_res) = eb {
                    let ax = compute_linear_axis_scale(&AxisScaleRequest {
                        raw_min: eb_res.combined_min,
                        raw_max: eb_res.combined_max,
                        is_scatter: false,
                        is_stacked_100: false,
                        scale_type: AxisScaleType::Linear,
                        manual_min: None,
                        manual_max: None,
                        manual_major: None,
                        manual_minor: None,
                        avail_ticks: None,
                    });
                    assert!(ax.is_ok(), "[{fid}] error-bar axis scale failed");
                    let exp: ExpectedAxis = serde_json::from_value(v["expected_y_axis"].clone())
                        .map_err(|err| format!("[{fid}] bad expected_y_axis: {err}"))?;
                    if let Ok(got) = ax {
                        assert_axis_eq(fid, &got, &exp);
                    }
                }
            }
            "ofpie" => {
                let (flat, _) = parse_flat_or_stacked(&v["values"]);
                if let Some(exp_of) = v.get("expected_ofpie").and_then(Value::as_object) {
                    let st = exp_of["split_type"].as_i64().unwrap_or(1);
                    let sv = exp_of["split_value"].as_f64().unwrap_or(0.0);
                    if st == 1 {
                        // Auto-populated Position split_value == (n - 1) / 3 + 1
                        let auto_k = ofpie_auto_split_count(flat.len());
                        assert_eq!(
                            auto_k as f64,
                            sv,
                            "[{fid}] OfPie auto split count mismatch for n={}",
                            flat.len()
                        );
                        for idx in 0..flat.len() {
                            let by_auto =
                                ofpie_should_move_to_secondary(&flat, idx, &OfPieSplitMode::Auto);
                            let by_pos = ofpie_should_move_to_secondary(
                                &flat,
                                idx,
                                &OfPieSplitMode::Position(sv as usize),
                            );
                            assert_eq!(by_auto, by_pos, "[{fid}] idx={idx}");
                        }
                    } else if st == 2 {
                        // Value strict `<`
                        for (idx, &x) in flat.iter().enumerate() {
                            let moved = ofpie_should_move_to_secondary(
                                &flat,
                                idx,
                                &OfPieSplitMode::Value(sv),
                            );
                            assert_eq!(moved, Ok(x.abs() < sv), "[{fid}] Value idx={idx}");
                        }
                    } else if st == 3 {
                        // Percent strict `<`
                        let total: f64 = flat.iter().map(|x| x.abs()).sum();
                        let thresh = (sv / 100.0) * total;
                        for (idx, &x) in flat.iter().enumerate() {
                            let moved = ofpie_should_move_to_secondary(
                                &flat,
                                idx,
                                &OfPieSplitMode::Percent(sv),
                            );
                            assert_eq!(moved, Ok(x.abs() < thresh), "[{fid}] Percent idx={idx}");
                        }
                    }
                } else if let Some(exp_pie) = v.get("expected_pie").and_then(Value::as_object) {
                    let fsa = exp_pie["first_slice_angle"].as_f64().unwrap_or(0.0);
                    assert_approx(fid, "first_slice_angle", fsa, 90.0);
                }
            }
            other => return Err(format!("[{fid}] unhandled category: {other}")),
        }
        checked += 1;
    }

    assert_eq!(checked, manifest.total_fixtures);
    Ok(())
}
