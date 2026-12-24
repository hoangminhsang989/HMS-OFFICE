//! Clean-room 1:1 Safe Rust replication of Microsoft Office 16 `CHART.DLL`
//! (`16.0.20326.20318`, PE32 x86, SHA-256 `25ddc76865e223121e399a4b40d6936dda90fb1adcd936dc68754ff74cb25627`).
//!
//! Covers all 4 binary-verified chart math engines:
//! 1. Linear & Logarithmic Value-Axis Auto-Scaling (`0x1012e930`, `0x1012f2d8`, `0x1012b7a2`, `0x1012e352`, `0x104990b7`, `0x1010bf9c`)
//! 2. Trendline Regression, R-Squared & Equation Formatting (`0x10427421`..`0x10428985`, `0x100c0a16`)
//! 3. Error Bars Engine (`0x104a3835`: Fixed, Percentage, Custom, mean-centered StdDev, point-centered StandardError)
//! 4. Pie / PieOfPie / BarOfPie Split, Two-Plot Geometry & Slice Angles (`0x1016162b`, `0x1016172e`, `0x101549e4`, `0x10153e20`)
//!
//! Zero `unsafe`, zero `unwrap()`/`expect()`/`panic!()`, zero `HashMap`.

use serde::{Deserialize, Serialize};
use std::fmt;

/// Exact 7-entry `i32` major unit lookup table at `CHART.DLL:0x1012f2bc`
/// (`read_bytes` evidence `ev_48ff6fa48af41b77fd4f80b4d7849538c87f299db553b06c097f5006cd31e99c`).
pub const MAJOR_UNIT_TABLE: [i32; 7] = [10, 20, 50, 100, 200, 500, 1000];

/// Degenerate span & distinct-x tolerance (`0x3d06849b86a12b9b`, `CHART.DLL:0x1012e352`, `0x10423faa`).
pub const CHART_EPS_1E14: f64 = 1.0e-14;

/// Unit-coefficient suppression tolerance in `Trend_FormatEquation` (`CHART.DLL:0x104277d2`).
pub const TREND_UNIT_COEFF_EPS: f64 = 1.5e-14;

/// Zero-coefficient suppression threshold in `Trend_FormatEquation` (`CHART.DLL:0x104277d2`).
pub const TREND_ZERO_COEFF_EPS: f64 = f64::MIN_POSITIVE;

/// Binomial unshift factorial table (`CHART.DLL:0x1042752c`).
const FACTORIAL_TABLE: [f64; 7] = [1.0, 1.0, 2.0, 6.0, 24.0, 120.0, 720.0];

/// Safety cap on tick count (`CHART.DLL:0x1012f2d8`).
const MAX_TICKS_SAFETY_CAP: f64 = 500.0;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub enum ChartEngineError {
    EmptyData,
    NonFiniteInput,
    InvalidLogBase,
    NoPositiveLogValues,
    InvalidTrendlineDomain,
    SingularSystem,
    InvalidJson(String),
}

impl fmt::Display for ChartEngineError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::EmptyData => write!(f, "chart series data is empty"),
            Self::NonFiniteInput => write!(f, "non-finite floating-point value in chart input"),
            Self::InvalidLogBase => write!(f, "logarithmic axis base must be finite and > 1.0"),
            Self::NoPositiveLogValues => {
                write!(f, "logarithmic axis requires at least one positive value")
            }
            Self::InvalidTrendlineDomain => {
                write!(f, "insufficient valid points for requested trendline model")
            }
            Self::SingularSystem => write!(f, "trendline normal-equation matrix is singular"),
            Self::InvalidJson(msg) => write!(f, "invalid chart engine JSON: {msg}"),
        }
    }
}

impl std::error::Error for ChartEngineError {}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub enum AxisScaleType {
    Linear,
    Logarithmic { base: f64 },
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct AxisScaleRequest {
    pub raw_min: f64,
    pub raw_max: f64,
    #[serde(default)]
    pub is_scatter: bool,
    #[serde(default)]
    pub is_stacked_100: bool,
    pub scale_type: AxisScaleType,
    #[serde(default)]
    pub manual_min: Option<f64>,
    #[serde(default)]
    pub manual_max: Option<f64>,
    #[serde(default)]
    pub manual_major: Option<f64>,
    #[serde(default)]
    pub manual_minor: Option<f64>,
    #[serde(default)]
    pub avail_ticks: Option<u32>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct AxisScaleResult {
    pub min: f64,
    pub max: f64,
    pub major_unit: f64,
    pub minor_unit: f64,
    pub min_auto: bool,
    pub max_auto: bool,
    pub major_auto: bool,
    pub minor_auto: bool,
    pub crosses_at: f64,
    pub has_nonpositive_log_warning: bool,
}

/// Computes cumulative stacked data range `(raw_min, raw_max)` across multiple series
/// matching Excel 16 `xlColumnStacked` / `xlAreaStacked`.
pub fn compute_stacked_data_bounds(series: &[Vec<f64>]) -> Result<(f64, f64), ChartEngineError> {
    let n_cats = series.iter().map(Vec::len).max().unwrap_or(0);
    if n_cats == 0 || series.is_empty() {
        return Err(ChartEngineError::EmptyData);
    }
    let mut mn = f64::INFINITY;
    let mut mx = f64::NEG_INFINITY;
    for cat in 0..n_cats {
        let mut pos_acc = 0.0_f64;
        let mut neg_acc = 0.0_f64;
        for ser in series {
            if let Some(&v) = ser.get(cat) {
                if !v.is_finite() {
                    return Err(ChartEngineError::NonFiniteInput);
                }
                if v >= 0.0 {
                    pos_acc += v;
                    if pos_acc < mn {
                        mn = pos_acc;
                    }
                    if pos_acc > mx {
                        mx = pos_acc;
                    }
                } else {
                    neg_acc += v;
                    if neg_acc < mn {
                        mn = neg_acc;
                    }
                    if neg_acc > mx {
                        mx = neg_acc;
                    }
                }
            }
        }
    }
    if !mn.is_finite() || !mx.is_finite() {
        return Err(ChartEngineError::EmptyData);
    }
    Ok((mn, mx))
}

/// 15-significant-digit ULP-safe snap down/up relative to `anchor`
/// (`CHART.DLL:0x1012b7a2`, `ev_98e756caba7c7b8334f92a49c46500ec668d847f6c77435d00e44acdc164f6e3`).
fn snap_bound_to_unit(value: f64, anchor: f64, unit: f64, snap_up: bool) -> f64 {
    if !unit.is_finite() || unit <= 0.0 {
        return value;
    }
    let q = (value - anchor) / unit;
    let nearest = q.round();
    // 15-significant-digit precision tolerance eliminates IEEE-754 ULP drift
    let tol = 1.0e-12 * q.abs().max(1.0);
    let snapped_q = if (q - nearest).abs() <= tol {
        nearest
    } else if snap_up {
        q.ceil()
    } else {
        q.floor()
    };
    let out = anchor + snapped_q * unit;
    if out == 0.0 {
        0.0
    } else {
        out
    }
}

/// Selects Excel 16 linear major unit from `[10, 20, 50, 100, 200, 500, 1000]`
/// (`CHART.DLL:0x1012ef16..0x1012efae`, `0x1012f2bc`, `0x1012f2d8`).
pub fn select_linear_major_unit(span: f64, avail_ticks: u32) -> f64 {
    let abs_span = span.abs();
    if !abs_span.is_finite() || abs_span <= 0.0 {
        return 1.0;
    }
    let ticks = avail_ticks.clamp(2, 11);
    let intervals = (ticks - 1) as f64;
    let log_span = abs_span.log10();
    // Snap exact integer powers of 10 cleanly before ceil
    let log_near = log_span.round();
    let ceil_log = if (log_span - log_near).abs() <= 1.0e-12 * log_span.abs().max(1.0) {
        log_near
    } else {
        log_span.ceil()
    };
    let scale = 10.0_f64.powf(ceil_log - 1.0);
    let raw_norm = ((abs_span / intervals) / scale) * 100.0;
    let near_norm = raw_norm.round();
    let norm = if (raw_norm - near_norm).abs() <= 1.0e-10 * raw_norm.abs().max(1.0) {
        near_norm as i32
    } else {
        raw_norm.ceil() as i32
    };
    let mut chosen = MAJOR_UNIT_TABLE[MAJOR_UNIT_TABLE.len() - 1];
    for &entry in &MAJOR_UNIT_TABLE {
        if entry >= norm {
            chosen = entry;
            break;
        }
    }
    let mut unit = (f64::from(chosen) / 100.0) * scale;
    if !unit.is_finite() || unit <= 0.0 {
        unit = 1.0;
    }
    if abs_span / unit > MAX_TICKS_SAFETY_CAP {
        unit = abs_span / MAX_TICKS_SAFETY_CAP;
    }
    unit
}

/// Computes linear value-axis auto-scale matching `CHART.DLL:0x1012e930`, `0x1012f2d8`,
/// `0x1012b7a2`, `0x1012e352`.
///
/// - Obligation: `OBL-CHT-001` (`ev_117d8b52590aaf3127424671e080c812c28af9e940ecc586528ad1d8a6c14464`,
///   `ev_48ff6fa48af41b77fd4f80b4d7849538c87f299db553b06c097f5006cd31e99c`,
///   `ev_98e756caba7c7b8334f92a49c46500ec668d847f6c77435d00e44acdc164f6e3`,
///   `ev_82a43dd2b0f9f0cc25012fe39edb5d132356842f5cc6c1e66cda26d4af2d465e`).
pub fn compute_linear_axis_scale(
    req: &AxisScaleRequest,
) -> Result<AxisScaleResult, ChartEngineError> {
    if !req.raw_min.is_finite() || !req.raw_max.is_finite() {
        return Err(ChartEngineError::NonFiniteInput);
    }
    if let Some(v) = req.manual_min {
        if !v.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
    }
    if let Some(v) = req.manual_max {
        if !v.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
    }
    if let Some(v) = req.manual_major {
        if !v.is_finite() || v <= 0.0 {
            return Err(ChartEngineError::NonFiniteInput);
        }
    }
    if let Some(v) = req.manual_minor {
        if !v.is_finite() || v <= 0.0 {
            return Err(ChartEngineError::NonFiniteInput);
        }
    }

    let min_auto = req.manual_min.is_none();
    let max_auto = req.manual_max.is_none();
    let major_auto = req.manual_major.is_none();
    let minor_auto = req.manual_minor.is_none();

    if req.is_stacked_100 && min_auto && max_auto && major_auto && minor_auto {
        return Ok(AxisScaleResult {
            min: 0.0,
            max: 1.0,
            major_unit: 0.1,
            minor_unit: 0.02,
            min_auto: true,
            max_auto: true,
            major_auto: true,
            minor_auto: true,
            crosses_at: 0.0,
            has_nonpositive_log_warning: false,
        });
    }

    let raw_min = req.raw_min.min(req.raw_max);
    let raw_max = req.raw_min.max(req.raw_max);

    let mut cur_min = req.manual_min.unwrap_or(raw_min);
    let mut cur_max = req.manual_max.unwrap_or(raw_max);

    let mut pre_min = cur_min;
    let mut pre_max = cur_max;

    // Step 1: Equal / degenerate / crossed-manual span (`CHART.DLL:0x1012e930` L113-273)
    // Only equal-both-auto (`L113-135`) skips `LAB_1012ea6b`; crossed/equal manual recovery (`L137-238`)
    // falls straight through into Step 2 (`5/6` zero-anchor & `!is_scatter` `0.5*span` back-off).
    if (cur_max - cur_min) == 0.0 && min_auto && max_auto {
        if cur_min == 0.0 {
            cur_min = 0.0;
            cur_max = 1.0;
        } else if cur_min >= 0.0 {
            cur_min = 0.0;
        } else {
            cur_max = 0.0;
        }
        pre_min = cur_min;
        pre_max = cur_max;
    } else {
        if (cur_max - cur_min) <= 0.0 {
            // Exact `CHART.DLL:0x1012e930` L137-214 (`FIX-CHT-021` / `FIX-CHT-022`):
            // L140 checks `!min_auto` even when `!max_auto`, deriving working `cur_max = d(u = cur_min)`
            // for `span`/`major_unit`/`minor_unit` while preserving manual bounds at write-back (`L693-714`).
            let neg_flag = min_auto;
            let u = if neg_flag { -cur_max } else { cur_min };
            let d = if let Some(manual_maj) = req.manual_major {
                let sum = u + manual_maj;
                if sum > f64::MAX {
                    0.0
                } else {
                    sum
                }
            } else if u < 0.0 {
                0.0
            } else if u == 0.0 {
                1.0
            } else {
                let cap = f64::MAX;
                let step = if cap - u > u { u } else { (cap - u) * 0.5 };
                u + step
            };
            if neg_flag {
                cur_min = if d == 0.0 { 0.0 } else { -d };
            } else {
                cur_max = d;
            }
            pre_min = cur_min;
            pre_max = cur_max;
        }

        // Step 2: Exact 5/6 zero-anchor & 0.5*span back-off (`0x1012e930` L240-273 `LAB_1012ea6b`, `FIX-CHT-020`)
        // `Chart_AutoScalePrePass` (`0x1012e352`) applies 5/6 zero-anchor without 0.5*span back-off.
        if min_auto && cur_min > 0.0 {
            let span = cur_max - cur_min;
            if cur_max / 6.0 - span < 0.0 {
                cur_min = 0.0;
                pre_min = 0.0;
            } else if !req.is_scatter {
                cur_min -= span * 0.5;
            }
        } else if max_auto && cur_max < 0.0 {
            let span = cur_max - cur_min;
            if cur_min.abs() / 6.0 - span < 0.0 {
                cur_max = 0.0;
                pre_max = 0.0;
            } else if !req.is_scatter {
                cur_max += span * 0.5;
            }
        }
    }

    // Step 3: Exact 5% (1/20) padding (`0x1012e930` L339-350 & `0x1012e352` pre-pass)
    // Applied when the data endpoint is within 5% of the current scale endpoint.
    let pre_pad = (pre_max - pre_min) / 20.0;
    if max_auto && pre_max != 0.0 && (pre_max - raw_max) - pre_pad < 0.0 {
        pre_max = raw_max + pre_pad;
    }
    if min_auto && pre_min != 0.0 && (pre_min - raw_min) + pre_pad > 0.0 {
        pre_min = raw_min - pre_pad;
    }
    let pad = (cur_max - cur_min) / 20.0;
    if max_auto && cur_max != 0.0 && (cur_max - raw_max) - pad < 0.0 {
        cur_max = raw_max + pad;
    }
    if min_auto && cur_min != 0.0 && (cur_min - raw_min) + pad > 0.0 {
        cur_min = raw_min - pad;
    }

    // Step 4: Major & minor unit selection (`0x1012ef16..0x1012efae`, `0x1012e930` L601-651, `0x1012f2d8`)
    let span = (cur_max - cur_min).abs();
    let ticks = req.avail_ticks.unwrap_or(11);
    let mut major_unit = match req.manual_major {
        Some(m) => m,
        None => select_linear_major_unit(span, ticks),
    };
    let mut snap_major = if major_unit <= 0.0 { 1.0 } else { major_unit };
    // `CHART.DLL:0x1012e930` L635-639 (`FIX-CHT-018`):
    // When major is auto and manual minor > auto major, promote both snap_major and axis major_unit.
    if major_auto {
        if let Some(m_min) = req.manual_minor {
            if snap_major < m_min {
                snap_major = m_min;
                major_unit = m_min;
            }
        }
    }
    let minor_unit = match req.manual_minor {
        Some(m) => m,
        None => {
            let m = snap_major / 5.0;
            if m.is_finite() && m > 0.0 {
                m
            } else {
                1.0
            }
        }
    };
    // `CHART.DLL:0x1012e930` L650 + `0x1012f2d8` (`FIX-CHT-017`):
    // 500-tick safety cap mutates ONLY internal `snap_major` (`in_ECX + 0x118`) used for
    // `Chart_SnapBoundsToUnit`, never overwriting axis `major_unit` (+0xd8) or `minor_unit` (+0xe0).
    let pre_span = (pre_max - pre_min).abs();
    if pre_span > 0.0 {
        if (pre_max + snap_major) - pre_max == 0.0 && (pre_min + snap_major) - pre_min == 0.0 {
            snap_major = pre_span;
        } else if pre_span / snap_major > MAX_TICKS_SAFETY_CAP {
            snap_major = pre_span / MAX_TICKS_SAFETY_CAP;
        }
    }

    // Step 5: Bounds snapping (`0x1012b7a2`) & write-back (`0x1012e930` L693-714, `FIX-CHT-021`)
    // Manual bounds are preserved verbatim at write-back even when crossed working bounds were expanded.
    let final_min = if min_auto {
        let anchor = if !max_auto { cur_max } else { 0.0 };
        snap_bound_to_unit(cur_min, anchor, snap_major, false)
    } else {
        req.manual_min.unwrap_or(cur_min)
    };
    let final_max = if max_auto {
        let anchor = if !min_auto { final_min } else { 0.0 };
        snap_bound_to_unit(cur_max, anchor, snap_major, true)
    } else {
        req.manual_max.unwrap_or(cur_max)
    };

    let crosses_at = if final_min > 0.0 {
        final_min
    } else if final_max < 0.0 {
        final_max
    } else {
        0.0
    };

    Ok(AxisScaleResult {
        min: final_min,
        max: final_max,
        major_unit,
        minor_unit,
        min_auto,
        max_auto,
        major_auto,
        minor_auto,
        crosses_at,
        has_nonpositive_log_warning: false,
    })
}

/// Computes logarithmic value-axis auto-scale from raw data values matching
/// `CHART.DLL:0x104990b7`, `0x1012e930`, `0x1010bf9c`.
///
/// - Obligation: `OBL-CHT-002` (`ev_765f6b56951a9d99a8e39e0bd7cb40efbe78c618392dcd5345a59fe3896bb2a6`,
///   `ev_272771b8b7c817c3feffffc432531f16d64f47227c3f959b00203b703f919e8e`).
pub fn compute_log_axis_scale(
    values: &[f64],
    base: f64,
    req: &AxisScaleRequest,
) -> Result<AxisScaleResult, ChartEngineError> {
    let is_scatter = req.is_scatter;
    let manual_min = req.manual_min;
    let manual_max = req.manual_max;
    let manual_major = req.manual_major;
    let manual_minor = req.manual_minor;
    let avail_ticks = req.avail_ticks;
    if !base.is_finite() || base <= 1.0 {
        return Err(ChartEngineError::InvalidLogBase);
    }
    if values.is_empty() {
        return Err(ChartEngineError::EmptyData);
    }
    let mut pos_min = f64::INFINITY;
    let mut pos_max = f64::NEG_INFINITY;
    let mut has_nonpositive = false;
    for &v in values {
        if !v.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
        if v <= 0.0 {
            has_nonpositive = true;
            continue;
        }
        if v < pos_min {
            pos_min = v;
        }
        if v > pos_max {
            pos_max = v;
        }
    }
    if !pos_min.is_finite() || !pos_max.is_finite() {
        return Err(ChartEngineError::NoPositiveLogValues);
    }

    let ln_base = base.ln();
    let log_floor = |v: f64| -> f64 {
        let lv = v.ln() / ln_base;
        let near = lv.round();
        let f = if (lv - near).abs() <= 1.0e-12 * lv.abs().max(1.0) {
            near
        } else {
            lv.floor()
        };
        f.clamp(-308.0, 308.0)
    };
    let log_ceil = |v: f64| -> f64 {
        let lv = v.ln() / ln_base;
        let near = lv.round();
        let c = if (lv - near).abs() <= 1.0e-12 * lv.abs().max(1.0) {
            near
        } else {
            lv.ceil()
        };
        c.clamp(-308.0, 308.0)
    };

    let min_auto = manual_min.is_none();
    let max_auto = manual_max.is_none();
    let major_auto = manual_major.is_none();
    let minor_auto = manual_minor.is_none();

    let mut lmin = match manual_min {
        Some(m) if m.is_finite() && m > 0.0 => m.ln() / ln_base,
        Some(_) => return Err(ChartEngineError::NoPositiveLogValues),
        None => log_floor(pos_min),
    };
    let mut lmax = match manual_max {
        Some(m) if m.is_finite() && m > 0.0 => m.ln() / ln_base,
        Some(_) => return Err(ChartEngineError::NoPositiveLogValues),
        None => log_ceil(pos_max),
    };

    // Equal log-power rule (`0x1012e930` L120-128) & crossed-manual recovery (`0x1012e930` L147-238)
    // Crossed-manual recovery falls straight through into `LAB_1012ea6b` (`FIX-CHT-020`).
    if (lmax - lmin).abs() == 0.0 && min_auto && max_auto {
        if lmin < 0.0 {
            lmax = lmin + 1.0;
        } else {
            lmin -= 1.0;
        }
    } else {
        if lmax - lmin <= 0.0 {
            if !min_auto {
                if lmin < 307.0 {
                    lmax = lmin + 1.0;
                } else {
                    lmax = lmin;
                    lmin -= 1.0;
                }
            } else if lmax > -307.0 {
                lmin = lmax - 1.0;
            } else {
                lmin = lmax;
                lmax += 1.0;
            }
        }
        // 5/6 zero-anchor & non-scatter 0.5*span back-off in log-power space (`0x1012e930` L240-272 `LAB_1012ea6b`)
        if min_auto && lmin > 0.0 {
            let lspan = lmax - lmin;
            if lmax / 6.0 - lspan < 0.0 {
                lmin = 0.0;
            } else if !is_scatter {
                lmin -= lspan * 0.5;
            }
        } else if max_auto && lmax < 0.0 {
            let lspan = lmax - lmin;
            if lmin.abs() / 6.0 - lspan < 0.0 {
                lmax = 0.0;
            } else if !is_scatter {
                lmax += lspan * 0.5;
            }
        }
    }

    // Major & minor log unit (`0x104991f6..0x10499235`)
    // Default AddChart2 (360x216 pt) has 14 tick slots (13 intervals): exp=13 -> maj=10, exp=14 -> maj=100.
    let log_span = ((lmax - lmin).round() as i32).max(1);
    let intervals = (avail_ticks.unwrap_or(14) as i32 - 1).max(1);
    let step_exp = ((log_span - 1) / intervals + 1).max(1);
    let major_unit = match manual_major {
        Some(m) if m.is_finite() && m >= base => m,
        Some(_) => return Err(ChartEngineError::InvalidLogBase),
        None => base.powi(step_exp),
    };
    let minor_unit = match manual_minor {
        Some(m) if m.is_finite() && m >= base => m,
        Some(_) => return Err(ChartEngineError::InvalidLogBase),
        None => major_unit.max(base),
    };

    let final_min = manual_min.unwrap_or_else(|| base.powf(lmin));
    let final_max = manual_max.unwrap_or_else(|| base.powf(lmax));
    let crosses_at = if final_min > 1.0 {
        final_min
    } else if final_max < 1.0 {
        final_max
    } else {
        1.0
    };

    Ok(AxisScaleResult {
        min: final_min,
        max: final_max,
        major_unit,
        minor_unit,
        min_auto,
        max_auto,
        major_auto,
        minor_auto,
        crosses_at,
        has_nonpositive_log_warning: has_nonpositive,
    })
}

/// Unified value-axis scale dispatcher (`Linear` vs `Logarithmic`).
pub fn compute_axis_scale(
    values: &[f64],
    req: &AxisScaleRequest,
) -> Result<AxisScaleResult, ChartEngineError> {
    match req.scale_type {
        AxisScaleType::Linear => compute_linear_axis_scale(req),
        AxisScaleType::Logarithmic { base } => compute_log_axis_scale(values, base, req),
    }
}

// ============================================================================
// 2. TRENDLINE ENGINE (`0x10427421`..`0x10428985`, `0x100c0a16`)
// ============================================================================

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum TrendlineKind {
    Exponential,
    Linear,
    Logarithmic,
    Polynomial(u8),
    Power,
    MovingAvg(usize),
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TrendlineRequest {
    pub kind: TrendlineKind,
    pub x_values: Vec<f64>,
    pub y_values: Vec<f64>,
    #[serde(default)]
    pub forced_intercept: Option<f64>,
    #[serde(default = "default_true")]
    pub display_equation: bool,
    #[serde(default = "default_true")]
    pub display_r_squared: bool,
}

fn default_true() -> bool {
    true
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct TrendlineResult {
    pub kind: TrendlineKind,
    pub effective_degree: usize,
    pub coefficients: Vec<f64>,
    pub r_squared: Option<f64>,
    pub equation_text: String,
    pub r_squared_text: String,
    pub label_text: String,
    pub moving_avg_points: Vec<(f64, f64)>,
}

/// Scaled partial-pivoting Crout LU decomposition matching `CHART.DLL:0x104281dc`
/// (`ev_f64a96f4813a9819e7cc542dd3ffce1b1316a3a57ecb95158dac671124a04e5b`).
fn lu_decompose_scaled(a: &mut [f64], n: usize) -> Result<Vec<usize>, ChartEngineError> {
    let mut vv = vec![0.0_f64; n];
    for i in 0..n {
        let mut big = 0.0_f64;
        for j in 0..n {
            let temp = a[i * n + j].abs();
            if temp > big {
                big = temp;
            }
        }
        if big == 0.0 || !big.is_finite() {
            return Err(ChartEngineError::SingularSystem);
        }
        vv[i] = 1.0 / big;
    }

    let mut perm = vec![0usize; n];
    for j in 0..n {
        for i in 0..j {
            let mut sum = a[i * n + j];
            for k in 0..i {
                sum -= a[i * n + k] * a[k * n + j];
            }
            a[i * n + j] = sum;
        }
        let mut big = 0.0_f64;
        let mut imax = j;
        for i in j..n {
            let mut sum = a[i * n + j];
            for k in 0..j {
                sum -= a[i * n + k] * a[k * n + j];
            }
            a[i * n + j] = sum;
            let dum = vv[i] * sum.abs();
            if dum > big {
                big = dum;
                imax = i;
            }
        }
        if j != imax {
            for k in 0..n {
                a.swap(imax * n + k, j * n + k);
            }
            vv[imax] = vv[j];
        }
        perm[j] = imax;
        let diag = a[j * n + j];
        if diag == 0.0 || !diag.is_finite() {
            return Err(ChartEngineError::SingularSystem);
        }
        if j + 1 < n {
            let inv_diag = 1.0 / diag;
            for i in (j + 1)..n {
                a[i * n + j] *= inv_diag;
            }
        }
    }
    let last = a[(n - 1) * n + (n - 1)];
    if last == 0.0 || !last.is_finite() {
        return Err(ChartEngineError::SingularSystem);
    }
    Ok(perm)
}

/// LU forward/backward substitution matching `CHART.DLL:0x10423dc9`
/// (`ev_dcce5f997a8f3ca9ac6f49428ed93bbfc585ed545f281c4d998338c4e14fdfbf`).
fn lu_back_sub(lu: &[f64], n: usize, perm: &[usize], b: &mut [f64]) {
    let mut ii: Option<usize> = None;
    for i in 0..n {
        let ip = perm[i];
        let mut sum = b[ip];
        b[ip] = b[i];
        if let Some(start) = ii {
            for j in start..i {
                sum -= lu[i * n + j] * b[j];
            }
        } else if sum != 0.0 {
            ii = Some(i);
        }
        b[i] = sum;
    }
    for i in (0..n).rev() {
        let mut sum = b[i];
        for j in (i + 1)..n {
            sum -= lu[i * n + j] * b[j];
        }
        b[i] = sum / lu[i * n + i];
    }
}

/// Binomial unshift using exact factorial table `[1, 1, 2, 6, 24, 120, 720]`
/// matching `CHART.DLL:0x1042752c`
/// (`ev_966cb9a3dc4825fb6f8cb5ea8ed254b4b354a934ee4acf05cae3f16c869f3477`).
fn binomial_unshift_poly(shifted: &[f64], shift: f64) -> Vec<f64> {
    let deg_plus_1 = shifted.len();
    let mut out = vec![0.0_f64; deg_plus_1];
    for (j, &cj) in shifted.iter().enumerate() {
        let mut s_pow = 1.0_f64;
        for k in (0..=j).rev() {
            let binom = FACTORIAL_TABLE[j] / (FACTORIAL_TABLE[k] * FACTORIAL_TABLE[j - k]);
            out[k] += cj * binom * s_pow;
            s_pow *= shift;
        }
    }
    out
}

fn eval_poly_ascending(coeffs: &[f64], x: f64) -> f64 {
    let mut acc = 0.0_f64;
    for &c in coeffs.iter().rev() {
        acc = acc * x + c;
    }
    acc
}

/// Counts distinct `x` values separated by more than `1e-14` (`CHART.DLL:0x10423faa`).
fn count_distinct_x(xs: &[f64]) -> usize {
    let mut distinct: Vec<f64> = Vec::new();
    for &x in xs {
        if !distinct.iter().any(|&d| (x - d).abs() <= CHART_EPS_1E14) {
            distinct.push(x);
        }
    }
    distinct.len()
}

fn parse_15_sigfigs(abs_v: f64) -> Option<([u8; 15], i32)> {
    let s = format!("{abs_v:.14e}");
    let (mant, exp_str) = s.split_once('e')?;
    let exp: i32 = exp_str.parse().ok()?;
    let mut digits = [0_u8; 15];
    let mut idx = 0usize;
    for b in mant.bytes() {
        if b.is_ascii_digit() && idx < 15 {
            digits[idx] = b - b'0';
            idx += 1;
        }
    }
    if idx != 15 {
        return None;
    }
    Some((digits, exp))
}

fn round_sigfigs_half_up(digits: &[u8; 15], keep: usize) -> ([u8; 15], bool) {
    let mut out = [0_u8; 15];
    let k = keep.clamp(1, 15);
    out[..k].copy_from_slice(&digits[..k]);
    if k < 15 && digits[k] >= 5 {
        let mut carry = 1_u8;
        for i in (0..k).rev() {
            let sum = out[i] + carry;
            if sum >= 10 {
                out[i] = sum - 10;
                carry = 1;
            } else {
                out[i] = sum;
                carry = 0;
                break;
            }
        }
        if carry != 0 {
            out = [0_u8; 15];
            out[0] = 1;
            return (out, true);
        }
    }
    (out, false)
}

fn format_sci_width6(sign: &str, digits: &[u8; 15], exp: i32) -> String {
    // Inside width=6, `E±ee` consumes 4 chars leaving 1 integer digit (0 decimal places),
    // rounded half-away-from-zero on Excel's 15-sig-fig decimal representation (`0x100c0a16`).
    // `CHART.DLL:0x100c0a16` L184-186 clips output to 6 chars (so `-1E+100` -> `-1E+10`).
    let (rd, carry) = round_sigfigs_half_up(digits, 1);
    let final_exp = if carry { exp + 1 } else { exp };
    let final_m = rd[0];
    let exp_sign = if final_exp >= 0 { '+' } else { '-' };
    let exp_abs = final_exp.unsigned_abs();
    let mut out = format!("{sign}{final_m}E{exp_sign}{exp_abs:02}");
    if out.len() > 6 {
        out.truncate(6);
    }
    out
}

/// Formats a floating-point value with `CHART.DLL:0x100c0a16` General width=6 rules
/// (`ev_c8b1459244185837a0cc12776b41474d87c1f08dfcc31fad6f81bddbbd1a9d2d`), normalizing
/// first to Excel's 15 significant decimal digits before half-away-from-zero width-6 rounding.
/// Leading `'-'` consumes 1 character of the 6-character budget (`w = 5` for negative, `w = 6` for positive).
pub fn format_general_width6(value: f64) -> String {
    if !value.is_finite() {
        return "#N/A".to_string();
    }
    if value == 0.0 {
        return "0".to_string();
    }
    let neg = value < 0.0;
    let abs_v = value.abs();
    let sign = if neg { "-" } else { "" };
    let w: usize = if neg { 5 } else { 6 };
    let w_i32: i32 = w as i32;

    let (digits, mut exp) = match parse_15_sigfigs(abs_v) {
        Some(pair) => pair,
        None => return "#N/A".to_string(),
    };

    if !(-(w_i32 - 2)..=(w_i32 - 1)).contains(&exp) {
        return format_sci_width6(sign, &digits, exp);
    }

    if exp >= 0 {
        let int_digits = (exp + 1) as usize;
        let max_frac = if int_digits + 2 <= w {
            w - int_digits - 1
        } else {
            0
        };
        let keep = int_digits + max_frac;
        let (rd, carry) = round_sigfigs_half_up(&digits, keep);
        if carry {
            exp += 1;
            if exp >= w_i32 {
                return format_sci_width6(sign, &rd, exp);
            }
            let mut out = String::with_capacity(sign.len() + (exp as usize) + 1);
            out.push_str(sign);
            out.push('1');
            for _ in 0..exp {
                out.push('0');
            }
            return out;
        }
        let mut frac_len = max_frac;
        while frac_len > 0 && rd[int_digits + frac_len - 1] == 0 {
            frac_len -= 1;
        }
        let mut out = String::with_capacity(sign.len() + int_digits + frac_len + 1);
        out.push_str(sign);
        for &d in &rd[..int_digits] {
            out.push((b'0' + d) as char);
        }
        if frac_len > 0 {
            out.push('.');
            for &d in &rd[int_digits..int_digits + frac_len] {
                out.push((b'0' + d) as char);
            }
        }
        return out;
    }

    // Negative exponent within fixed-point window (`0.xxx...` fits in width `w`)
    let keep = ((w_i32 - 1) + exp) as usize;
    let (rd, carry) = round_sigfigs_half_up(&digits, keep);
    if carry {
        exp += 1;
        if exp == 0 {
            return format!("{sign}1");
        }
        let lead_zeros = (-exp - 1) as usize;
        let mut out = String::with_capacity(sign.len() + lead_zeros + 3);
        out.push_str(sign);
        out.push_str("0.");
        for _ in 0..lead_zeros {
            out.push('0');
        }
        out.push('1');
        return out;
    }
    let mut sig_len = keep;
    while sig_len > 0 && rd[sig_len - 1] == 0 {
        sig_len -= 1;
    }
    if sig_len == 0 {
        return "0".to_string();
    }
    let lead_zeros = (-exp - 1) as usize;
    let mut out = String::with_capacity(sign.len() + lead_zeros + sig_len + 2);
    out.push_str(sign);
    out.push_str("0.");
    for _ in 0..lead_zeros {
        out.push('0');
    }
    for &d in &rd[..sig_len] {
        out.push((b'0' + d) as char);
    }
    out
}

/// Formats trendline equation & R² label matching `CHART.DLL:0x104277d2` & `0x10428985`.
///
/// - Obligation: `OBL-CHT-005` (`ev_6d926fcf9c8c7396f3a44fa84ecb0a4a6f6a0545c26c839f0038396ad77e71b2`,
///   `ev_83b3bd0d20910254a01f376a4a009d8a42aa8bbe9f856fe81852c6f4da20e645`,
///   `ev_c8b1459244185837a0cc12776b41474d87c1f08dfcc31fad6f81bddbbd1a9d2d`).
pub fn format_trendline_label(
    kind: TrendlineKind,
    coeffs: &[f64],
    r_squared: Option<f64>,
    display_equation: bool,
    display_r_squared: bool,
) -> (String, String, String) {
    let eq = match kind {
        TrendlineKind::MovingAvg(_) => String::new(),
        TrendlineKind::Exponential if coeffs.len() >= 2 => {
            let a = coeffs[0];
            let b = coeffs[1];
            let mut s = String::from("y = ");
            if (a - 1.0).abs() > TREND_UNIT_COEFF_EPS || b.abs() <= TREND_ZERO_COEFF_EPS {
                s.push_str(&format_general_width6(a));
            }
            if b.abs() > TREND_ZERO_COEFF_EPS {
                s.push('e');
                if (b - 1.0).abs() > TREND_UNIT_COEFF_EPS {
                    s.push_str(&format_general_width6(b));
                }
                s.push('x');
            }
            s
        }
        TrendlineKind::Power if coeffs.len() >= 2 => {
            let a = coeffs[0];
            let b = coeffs[1];
            let mut s = String::from("y = ");
            if (a - 1.0).abs() > TREND_UNIT_COEFF_EPS || b.abs() <= TREND_ZERO_COEFF_EPS {
                s.push_str(&format_general_width6(a));
            }
            if b.abs() > TREND_ZERO_COEFF_EPS {
                s.push('x');
                if (b - 1.0).abs() > TREND_UNIT_COEFF_EPS {
                    s.push_str(&format_general_width6(b));
                }
            }
            s
        }
        TrendlineKind::Logarithmic if coeffs.len() >= 2 => {
            let intercept = coeffs[0];
            let slope = coeffs[1];
            let mut s = String::from("y = ");
            // `0x104277d2` L3827 checks signed `|slope - 1.0| > 1.5e-14`, so `-1.0` prints `-1ln(x)`.
            if (slope - 1.0).abs() > TREND_UNIT_COEFF_EPS && slope.abs() > TREND_ZERO_COEFF_EPS {
                s.push_str(&format_general_width6(slope));
            }
            if slope.abs() <= TREND_ZERO_COEFF_EPS {
                s.push_str(&format_general_width6(intercept));
            } else {
                s.push_str("ln(x)");
                if intercept.abs() > TREND_ZERO_COEFF_EPS {
                    if intercept > 0.0 {
                        s.push_str(" + ");
                    } else {
                        s.push_str(" - ");
                    }
                    s.push_str(&format_general_width6(intercept.abs()));
                }
            }
            s
        }
        TrendlineKind::Linear | TrendlineKind::Polynomial(_) if !coeffs.is_empty() => {
            let highest = coeffs.len() - 1;
            let mut s = String::from("y = ");
            let mut first_unprinted = true;
            for deg in (0..=highest).rev() {
                let c = coeffs[deg];
                if c.abs() <= TREND_ZERO_COEFF_EPS && !(first_unprinted && deg == 0) {
                    continue;
                }
                if first_unprinted || c <= 0.0 {
                    if c < 0.0 {
                        if deg == highest {
                            s.push('-');
                        } else {
                            s.push_str(" - ");
                        }
                    }
                    first_unprinted = false;
                } else if deg == highest {
                    s.push('+');
                } else {
                    s.push_str(" + ");
                }

                // `0x104277d2` L3798: print `|c|` if `||c| - 1.0| > 1.5e-14 || deg == 0`
                if (c.abs() - 1.0).abs() > TREND_UNIT_COEFF_EPS || deg == 0 {
                    s.push_str(&format_general_width6(c.abs()));
                }
                if deg == 1 {
                    s.push('x');
                } else if deg >= 2 {
                    s.push('x');
                    s.push_str(&deg.to_string());
                }
            }
            s
        }
        _ => String::new(),
    };

    let r2_text = match r_squared {
        Some(v) if v.is_finite() => format!("R\u{00b2} = {}", format_general_width6(v)),
        _ => "R\u{00b2} = #N/A".to_string(),
    };

    let label = match (display_equation && !eq.is_empty(), display_r_squared) {
        (true, true) => format!("{eq}\u{000b}{r2_text}"),
        (true, false) => eq.clone(),
        (false, true) => r2_text.clone(),
        (false, false) => String::new(),
    };

    (eq, r2_text, label)
}

/// Computes 2-parameter regression (`Linear`, `Exponential`, `Logarithmic`, `Power`)
/// matching `CHART.DLL:0x10424718`, `0x10425c10`, `0x10426ea6`, `0x10425390`.
///
/// - Obligation: `OBL-CHT-003` (`ev_b7154c7c04b9decc5bbc97c98d132f9b0b027ae68c2c6655a0688b9a4e9a62a1`,
///   `ev_8a313576e99ca9149801c587d5ec37d08cb6df9f232b36fb587bfc8f436d17db`,
///   `ev_143144b993bcb5941f92736a65f9066a1893a79537ff4f99b119de580fe4768a`,
///   `ev_9ed2aa6b5be500794c5d034923f6ae481051a801b6be242feb815b97b52ea1c4`).
pub fn solve_trendline_2param(req: &TrendlineRequest) -> Result<TrendlineResult, ChartEngineError> {
    let n_raw = req.x_values.len().min(req.y_values.len());
    if n_raw == 0 {
        return Err(ChartEngineError::EmptyData);
    }

    let use_ln_x = matches!(req.kind, TrendlineKind::Logarithmic | TrendlineKind::Power);
    let use_ln_y = matches!(req.kind, TrendlineKind::Exponential | TrendlineKind::Power);

    // Naive left-to-right `+=` moment accumulation matching `CHART.DLL:0x10424718`
    let mut sx = 0.0_f64;
    let mut sxx = 0.0_f64;
    let mut sy_t = 0.0_f64;
    let mut sxy_t = 0.0_f64;
    let mut sy_raw = 0.0_f64;
    let mut syy_raw = 0.0_f64;
    let mut valid_pts: Vec<(f64, f64)> = Vec::with_capacity(n_raw);

    for i in 0..n_raw {
        let x = req.x_values[i];
        let y = req.y_values[i];
        if !x.is_finite() || !y.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
        if use_ln_x && x <= 0.0 {
            return Err(ChartEngineError::InvalidTrendlineDomain);
        }
        if use_ln_y && y <= 0.0 {
            return Err(ChartEngineError::InvalidTrendlineDomain);
        }
        let u = if use_ln_x { x.ln() } else { x };
        let v = if use_ln_y { y.ln() } else { y };
        sx += u;
        sxx += u * u;
        sy_t += v;
        sxy_t += u * v;
        sy_raw += y;
        syy_raw += y * y;
        valid_pts.push((x, y));
    }

    if valid_pts.len() < 2 {
        return Err(ChartEngineError::InvalidTrendlineDomain);
    }
    let n = valid_pts.len() as f64;

    let forced_allowed = matches!(req.kind, TrendlineKind::Linear | TrendlineKind::Exponential);
    let forced = if forced_allowed {
        req.forced_intercept
    } else {
        None
    };

    let (a, b) = if let Some(c) = forced {
        if !c.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
        if use_ln_y && c <= 0.0 {
            return Err(ChartEngineError::InvalidTrendlineDomain);
        }
        if sxx == 0.0 {
            return Err(ChartEngineError::SingularSystem);
        }
        let vc = if use_ln_y { c.ln() } else { c };
        let slope = (sxy_t - vc * sx) / sxx;
        (c, slope)
    } else {
        let den = n * sxx - sx * sx;
        if den == 0.0 || !den.is_finite() {
            return Err(ChartEngineError::SingularSystem);
        }
        let intercept_t = (sxx * sy_t - sx * sxy_t) / den;
        let slope = (n * sxy_t - sx * sy_t) / den;
        let a_val = if use_ln_y {
            intercept_t.exp()
        } else {
            intercept_t
        };
        (a_val, slope)
    };

    // R² via `CHART.DLL:0x10425c10` L2826-2864 + `0x10426ea6` + `0x10425390`
    let s_yy = n * syy_raw - sy_raw * sy_raw;
    let r_squared = if s_yy == 0.0 || !s_yy.is_finite() {
        None
    } else {
        let mut syh = 0.0_f64;
        let mut syh2 = 0.0_f64;
        let mut syyh = 0.0_f64;
        let mut ss_res = 0.0_f64;
        for &(x, y) in &valid_pts {
            let yh = match req.kind {
                TrendlineKind::Linear => b * x + a,
                TrendlineKind::Exponential => a * (b * x).exp(),
                TrendlineKind::Logarithmic => b * x.ln() + a,
                TrendlineKind::Power => a * x.powf(b),
                TrendlineKind::Polynomial(_) | TrendlineKind::MovingAvg(_) => b * x + a,
            };
            syh += yh;
            syh2 += yh * yh;
            syyh += y * yh;
            let resid = y - yh;
            ss_res += resid * resid;
        }
        let is_linear_forced_zero = req.kind == TrendlineKind::Linear && forced == Some(0.0);
        if is_linear_forced_zero {
            if syy_raw == 0.0 {
                None
            } else {
                Some(1.0 - ss_res / syy_raw)
            }
        } else {
            let s_hh = n * syh2 - syh * syh;
            let s_yh = n * syyh - sy_raw * syh;
            let denom = s_yy * s_hh;
            let num = s_yh * s_yh;
            if !denom.is_finite()
                || !num.is_finite()
                || (denom.to_bits() & 0x7ff0_0000_0000_0000) == 0
            {
                // `CHART.DLL:0x10425c10` L182-189 -> `0x101dbf66` / `0x101dc054` + `0x101dba6f`:
                // once `s_yy` is finite & non-zero, overflow (`Inf`) or zero/subnormal divisor
                // traps via checked float helpers and stores `0.0` (so R² = 0, not #N/A).
                Some(0.0)
            } else {
                let r2 = num / denom;
                if !r2.is_finite() || r2 == 0.0 {
                    Some(0.0)
                } else {
                    Some(r2)
                }
            }
        }
    };

    let coeffs = vec![a, b];
    let (equation_text, r_squared_text, label_text) = format_trendline_label(
        req.kind,
        &coeffs,
        r_squared,
        req.display_equation,
        req.display_r_squared,
    );

    Ok(TrendlineResult {
        kind: req.kind,
        effective_degree: 1,
        coefficients: coeffs,
        r_squared,
        equation_text,
        r_squared_text,
        label_text,
        moving_avg_points: Vec::new(),
    })
}

/// Computes polynomial regression (orders `2..=6`) with exact `-min_x` shift, rank reduction,
/// scaled partial-pivoting LU + matrix inverse, binomial unshift, and exact forced/unforced R²
/// matching `CHART.DLL:0x104253f9`, `0x10423faa`, `0x104281dc`, `0x10423dc9`, `0x1042752c`, `0x10426a74`.
///
/// - Obligation: `OBL-CHT-004` (`ev_0f76884686ddc896d3f603983d37d14e461361884e122e8158c8073ae38ac263`,
///   `ev_92780c4f2f5d52ca88520409596926be7c499cc90f694a078da399c5d792c33b`,
///   `ev_f64a96f4813a9819e7cc542dd3ffce1b1316a3a57ecb95158dac671124a04e5b`,
///   `ev_dcce5f997a8f3ca9ac6f49428ed93bbfc585ed545f281c4d998338c4e14fdfbf`,
///   `ev_966cb9a3dc4825fb6f8cb5ea8ed254b4b354a934ee4acf05cae3f16c869f3477`,
///   `ev_28ec9bc4014d2dcddb8e2f9ae2162bf09dd07a3bf496a680ef24c56f141e1c7a`).
pub fn solve_trendline_polynomial(
    req: &TrendlineRequest,
    order: u8,
) -> Result<TrendlineResult, ChartEngineError> {
    let n_pts = req.x_values.len().min(req.y_values.len());
    if n_pts < 2 {
        return Err(ChartEngineError::InvalidTrendlineDomain);
    }
    for i in 0..n_pts {
        if !req.x_values[i].is_finite() || !req.y_values[i].is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
    }

    let requested = (order as usize).clamp(2, 6);
    let distinct = count_distinct_x(&req.x_values[..n_pts]);
    let effective_deg = requested.min(distinct.saturating_sub(1));
    if effective_deg < 2 {
        let mut lin_req = req.clone();
        lin_req.kind = TrendlineKind::Linear;
        return solve_trendline_2param(&lin_req);
    }

    let forced = req.forced_intercept;
    if let Some(c) = forced {
        if !c.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
    }

    let (shift, m, col_offset) = if forced.is_some() {
        (0.0_f64, effective_deg, 1usize)
    } else {
        let mut min_x = f64::INFINITY;
        for &x in &req.x_values[..n_pts] {
            if x < min_x {
                min_x = x;
            }
        }
        (-min_x, effective_deg + 1, 0usize)
    };

    // Build normal equation moments `s[0..=2*deg]` and `rhs[0..m]` in exact `CHART.DLL:0x10423faa` order:
    // - `rhs` iterates `term *= u` starting from `y` (or `y - c` when forced), NOT `pows[r] * y_adj` (`0x10423faa` L229-263)
    // - `s[k]` accumulates `u^k` sequentially into 1D array before filling symmetric Hankel matrix `A` (`0x10423faa` L267-293, L334-340)
    let max_pow = (effective_deg * 2).min(12);
    let mut s = [0.0_f64; 13];
    let mut rhs = vec![0.0_f64; m];
    let mut sy_raw = 0.0_f64;
    let mut syy_raw = 0.0_f64;

    for i in 0..n_pts {
        let u = req.x_values[i] + shift;
        let y = req.y_values[i];
        sy_raw += y;
        syy_raw += y * y;

        if let Some(c) = forced {
            let mut term_adj = y - c;
            for slot in rhs.iter_mut().take(effective_deg) {
                term_adj *= u;
                *slot += term_adj;
            }
        } else {
            rhs[0] += y;
            let mut term = y;
            for slot in rhs.iter_mut().take(effective_deg + 1).skip(1) {
                term *= u;
                *slot += term;
            }
        }

        let mut up = u;
        s[1] += up;
        for slot in s.iter_mut().take(max_pow + 1).skip(2) {
            up *= u;
            *slot += up;
        }
    }
    s[0] = n_pts as f64;

    let mut a = vec![0.0_f64; m * m];
    for r in 0..m {
        for c in 0..m {
            a[r * m + c] = s[r + c + col_offset * 2];
        }
    }

    // Solve via LU (`0x104281dc`) + column-by-column A^{-1} (`0x10423dc9`) + A^{-1} * rhs (`0x104253f9` L1421-1476)
    let perm = lu_decompose_scaled(&mut a, m)?;
    let mut inv_cols = vec![0.0_f64; m * m];
    for col in 0..m {
        let mut e = vec![0.0_f64; m];
        e[col] = 1.0;
        lu_back_sub(&a, m, &perm, &mut e);
        for row in 0..m {
            inv_cols[row * m + col] = e[row];
        }
    }

    let mut solved = vec![0.0_f64; m];
    for row in 0..m {
        let mut acc = 0.0_f64;
        for col in 0..m {
            acc += inv_cols[row * m + col] * rhs[col];
        }
        solved[row] = acc;
    }

    let n = n_pts as f64;
    let (coeffs, r_squared) = if let Some(c0) = forced {
        let mut full = Vec::with_capacity(effective_deg + 1);
        full.push(c0);
        full.extend_from_slice(&solved);

        // Forced polynomial R² (`0x10426a74`): raw-y CORREL(y, y_hat)^2
        let s_yy = n * syy_raw - sy_raw * sy_raw;
        let r2 = if s_yy == 0.0 || !s_yy.is_finite() {
            None
        } else {
            let mut syh = 0.0_f64;
            let mut syh2 = 0.0_f64;
            let mut syyh = 0.0_f64;
            for i in 0..n_pts {
                let yh = eval_poly_ascending(&full, req.x_values[i]);
                let y = req.y_values[i];
                syh += yh;
                syh2 += yh * yh;
                syyh += y * yh;
            }
            let s_hh = n * syh2 - syh * syh;
            let s_yh = n * syyh - sy_raw * syh;
            let denom = s_yy * s_hh;
            if denom <= 0.0 || !denom.is_finite() {
                None
            } else {
                Some((s_yh * s_yh) / denom)
            }
        };
        (full, r2)
    } else {
        // Unforced polynomial R² (`0x104253f9` L1479-1518): 1 - SS_res / SS_tot (computed in shifted coords!)
        let mut ss_res = syy_raw;
        for r in 0..m {
            ss_res -= solved[r] * rhs[r];
        }
        let ss_tot = syy_raw - (sy_raw * sy_raw) / n;
        let r2 = if ss_tot <= 0.0 || !ss_tot.is_finite() {
            None
        } else {
            Some(1.0 - ss_res / ss_tot)
        };
        let unshifted = binomial_unshift_poly(&solved, shift);
        (unshifted, r2)
    };

    let (equation_text, r_squared_text, label_text) = format_trendline_label(
        TrendlineKind::Polynomial(effective_deg as u8),
        &coeffs,
        r_squared,
        req.display_equation,
        req.display_r_squared,
    );

    Ok(TrendlineResult {
        kind: req.kind,
        effective_degree: effective_deg,
        coefficients: coeffs,
        r_squared,
        equation_text,
        r_squared_text,
        label_text,
        moving_avg_points: Vec::new(),
    })
}

/// Unified Trendline dispatcher matching `CHART.DLL:0x10427421`.
pub fn compute_trendline_office16(
    req: &TrendlineRequest,
) -> Result<TrendlineResult, ChartEngineError> {
    match req.kind {
        TrendlineKind::MovingAvg(period) => {
            let n_pts = req.x_values.len().min(req.y_values.len());
            if n_pts == 0 {
                return Err(ChartEngineError::EmptyData);
            }
            for i in 0..n_pts {
                if !req.x_values[i].is_finite() || !req.y_values[i].is_finite() {
                    return Err(ChartEngineError::NonFiniteInput);
                }
            }
            let p = period.max(2);
            let mut pts = Vec::new();
            if n_pts >= p {
                let mut sum = 0.0_f64;
                for &v in &req.y_values[..p] {
                    sum += v;
                }
                pts.push((req.x_values[p - 1], sum / (p as f64)));
                for i in p..n_pts {
                    sum += req.y_values[i] - req.y_values[i - p];
                    pts.push((req.x_values[i], sum / (p as f64)));
                }
            }
            Ok(TrendlineResult {
                kind: req.kind,
                effective_degree: 0,
                coefficients: Vec::new(),
                r_squared: None,
                equation_text: String::new(),
                r_squared_text: String::new(),
                label_text: String::new(),
                moving_avg_points: pts,
            })
        }
        TrendlineKind::Polynomial(order) => solve_trendline_polynomial(req, order),
        TrendlineKind::Linear
        | TrendlineKind::Exponential
        | TrendlineKind::Logarithmic
        | TrendlineKind::Power => solve_trendline_2param(req),
    }
}

// ============================================================================
// 3. ERROR BARS ENGINE (`CHART.DLL:0x104a3835`)
// ============================================================================

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum ErrorBarType {
    Fixed(f64),
    Percentage(f64),
    Custom { plus: Vec<f64>, minus: Vec<f64> },
    StdDev(f64),
    StandardError,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum ErrorBarInclude {
    Both,
    Plus,
    Minus,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ErrorBarRequest {
    pub values: Vec<f64>,
    pub error_type: ErrorBarType,
    pub include: ErrorBarInclude,
    #[serde(default)]
    pub category_totals_100: Option<Vec<f64>>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ErrorBarSpan {
    pub center: f64,
    pub minus_end: f64,
    pub plus_end: f64,
    pub valid: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ErrorBarResult {
    pub spans: Vec<ErrorBarSpan>,
    pub combined_min: f64,
    pub combined_max: f64,
}

/// Computes exact Office 16 Error Bar spans & combined axis bounds matching
/// `CHART.DLL:0x104a3835` (`ev_ac0439c0b80be1c0d35f99d38cb61de8eeabc915f221e681ab345e37071e214b`).
///
/// Key binary behaviors:
/// - `StdDev(k)` (`type == 3`): **MEAN-CENTERED** (`mean ± k * STDEV.S`), skipped when `n <= 1`.
/// - `StandardError` (`type == 4`): **POINT-CENTERED** (`val ± sqrt(SS / (n*(n-1)))`), skipped when `n <= 1`.
/// - `Percentage(pct)` (`type == 1`): uses signed `val` (`val ± (pct / 100) * val`).
/// - `Custom` (`type == 2`): broadcasts single-element array `len == 1` across all points.
///
/// - Obligation: `OBL-CHT-006`.
pub fn compute_error_bars_office16(
    req: &ErrorBarRequest,
) -> Result<ErrorBarResult, ChartEngineError> {
    if req.values.is_empty() {
        return Err(ChartEngineError::EmptyData);
    }
    let mut data_min = f64::INFINITY;
    let mut data_max = f64::NEG_INFINITY;
    for &v in &req.values {
        if !v.is_finite() {
            return Err(ChartEngineError::NonFiniteInput);
        }
        if v < data_min {
            data_min = v;
        }
        if v > data_max {
            data_max = v;
        }
    }

    let has_plus = matches!(req.include, ErrorBarInclude::Both | ErrorBarInclude::Plus);
    let has_minus = matches!(req.include, ErrorBarInclude::Both | ErrorBarInclude::Minus);
    let n = req.values.len();

    // Pass 1 & 2 for StdDev / StandardError (`0x104a3835` L1606-1680)
    let (series_mean, stat_delta) = match req.error_type {
        ErrorBarType::StdDev(mult) => {
            if !mult.is_finite() {
                return Err(ChartEngineError::NonFiniteInput);
            }
            if n <= 1 {
                return Ok(ErrorBarResult {
                    spans: Vec::new(),
                    combined_min: data_min,
                    combined_max: data_max,
                });
            }
            let mut sum = 0.0_f64;
            for &v in &req.values {
                sum += v;
            }
            let mean = sum / (n as f64);
            let mut ss = 0.0_f64;
            for &v in &req.values {
                let d = v - mean;
                ss += d * d;
            }
            let denom = (n - 1) as f64;
            let delta = (ss / denom).sqrt() * mult;
            (mean, delta)
        }
        ErrorBarType::StandardError => {
            if n <= 1 {
                return Ok(ErrorBarResult {
                    spans: Vec::new(),
                    combined_min: data_min,
                    combined_max: data_max,
                });
            }
            let mut sum = 0.0_f64;
            for &v in &req.values {
                sum += v;
            }
            let mean = sum / (n as f64);
            let mut ss = 0.0_f64;
            for &v in &req.values {
                let d = v - mean;
                ss += d * d;
            }
            let denom = ((n - 1) * n) as f64;
            let delta = (ss / denom).sqrt();
            (mean, delta)
        }
        _ => (0.0, 0.0),
    };

    let mut spans = Vec::with_capacity(n);
    let mut combined_min = data_min;
    let mut combined_max = data_max;

    for (idx, &val) in req.values.iter().enumerate() {
        let cat_div = req
            .category_totals_100
            .as_ref()
            .and_then(|t| t.get(idx).copied())
            .filter(|&d| d.is_finite() && d != 0.0);

        let (center, minus_end, plus_end) = match &req.error_type {
            ErrorBarType::Fixed(amt) => {
                if !amt.is_finite() {
                    return Err(ChartEngineError::NonFiniteInput);
                }
                let delta = match cat_div {
                    Some(d) => amt / d,
                    None => *amt,
                };
                (
                    val,
                    if has_minus { val - delta } else { val },
                    if has_plus { val + delta } else { val },
                )
            }
            ErrorBarType::Percentage(pct) => {
                if !pct.is_finite() {
                    return Err(ChartEngineError::NonFiniteInput);
                }
                // `0x104a3835` L1790/L1794: uses signed `val`
                let delta = (*pct / 100.0) * val;
                (
                    val,
                    if has_minus { val - delta } else { val },
                    if has_plus { val + delta } else { val },
                )
            }
            ErrorBarType::Custom { plus, minus } => {
                let fetch = |arr: &[f64]| -> Result<f64, ChartEngineError> {
                    let raw = if idx < arr.len() {
                        arr[idx]
                    } else if arr.len() == 1 {
                        arr[0]
                    } else {
                        0.0
                    };
                    if !raw.is_finite() {
                        return Err(ChartEngineError::NonFiniteInput);
                    }
                    Ok(match cat_div {
                        Some(d) => raw / d,
                        None => raw,
                    })
                };
                let m_d = if has_minus { fetch(minus)? } else { 0.0 };
                let p_d = if has_plus { fetch(plus)? } else { 0.0 };
                (
                    val,
                    if has_minus { val - m_d } else { val },
                    if has_plus { val + p_d } else { val },
                )
            }
            ErrorBarType::StdDev(_) => (
                // `0x104a3835` L1914-1927: MEAN-CENTERED
                series_mean,
                if has_minus {
                    series_mean - stat_delta
                } else {
                    series_mean
                },
                if has_plus {
                    series_mean + stat_delta
                } else {
                    series_mean
                },
            ),
            ErrorBarType::StandardError => (
                // `0x104a3835` L1929-1936: POINT-CENTERED
                val,
                if has_minus { val - stat_delta } else { val },
                if has_plus { val + stat_delta } else { val },
            ),
        };

        for &bound in &[minus_end, plus_end] {
            if bound < combined_min {
                combined_min = bound;
            }
            if bound > combined_max {
                combined_max = bound;
            }
        }
        spans.push(ErrorBarSpan {
            center,
            minus_end,
            plus_end,
            valid: true,
        });
    }

    Ok(ErrorBarResult {
        spans,
        combined_min,
        combined_max,
    })
}

// ============================================================================
// 4. PIE / PIE-OF-PIE / BAR-OF-PIE ENGINE (`0x1016162b`, `0x1016172e`, `0x101549e4`, `0x10153e20`)
// ============================================================================

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum OfPieSplitMode {
    Position(usize),
    Value(f64),
    Percent(f64),
    Custom(Option<Vec<u8>>),
    Auto,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OfPieLayoutInput {
    pub width: f64,
    pub height: f64,
    pub gap_width_pct: f64,
    pub second_plot_size_pct: f64,
    pub is_bar_of_pie: bool,
    pub first_slice_angle: f64,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct OfPieLayoutResult {
    pub primary_radius: f64,
    pub secondary_radius_px: i32,
    pub gap_px: i32,
}

/// Exact Office 16 OfPie Auto split count matching `CHART.DLL:0x1016172e`
/// (`(*piVar1 + -1) / 3 + 1`, `ev_f6babad8660341f7e3e89c7f083bd499a5d7c15be1ba820b43138c678da93fca`).
///
/// - Obligation: `OBL-CHT-007`.
pub fn ofpie_auto_split_count(point_count: usize) -> usize {
    if point_count == 0 {
        return 0;
    }
    (point_count - 1) / 3 + 1
}

/// Secondary-plot membership predicate matching `CHART.DLL:0x1016162b`
/// (`ev_434f03ccea6d74b6d64562f183d8ad473fbbc28501f962865a49a0f28d5e01ea`).
///
/// - Obligation: `OBL-CHT-007`.
pub fn ofpie_should_move_to_secondary(
    values: &[f64],
    index: usize,
    mode: &OfPieSplitMode,
) -> Result<bool, ChartEngineError> {
    if index >= values.len() {
        return Ok(false);
    }
    let val = values[index];
    if !val.is_finite() {
        return Err(ChartEngineError::NonFiniteInput);
    }
    let count = values.len();
    match mode {
        OfPieSplitMode::Position(k) => {
            let split_start = count.saturating_sub(*k);
            Ok(index >= split_start)
        }
        OfPieSplitMode::Auto => {
            let k = ofpie_auto_split_count(count);
            let split_start = count.saturating_sub(k);
            Ok(index >= split_start)
        }
        OfPieSplitMode::Value(threshold) => {
            if !threshold.is_finite() {
                return Err(ChartEngineError::NonFiniteInput);
            }
            // Strict `<` (`0x1016162b` L3439)
            Ok(val.abs() < *threshold)
        }
        OfPieSplitMode::Percent(pct) => {
            if !pct.is_finite() {
                return Err(ChartEngineError::NonFiniteInput);
            }
            let mut total = 0.0_f64;
            for &v in values {
                if !v.is_finite() {
                    return Err(ChartEngineError::NonFiniteInput);
                }
                total += v.abs();
            }
            let threshold = (*pct / 100.0) * total;
            Ok(val.abs() < threshold)
        }
        OfPieSplitMode::Custom(Some(mask)) => Ok(mask.get(index).copied() == Some(b'2')),
        OfPieSplitMode::Custom(None) => Ok(index <= count / 3),
    }
}

/// Computes PieOfPie / BarOfPie two-plot radii & gap matching `CHART.DLL:0x101549e4`
/// (`ev_3fa2c3b0e3e345a852cd81773cac401ef6246b8e0e8e576b35c61050ec43bb80`).
///
/// - Obligation: `OBL-CHT-008`.
pub fn ofpie_layout_two_plots(
    input: &OfPieLayoutInput,
) -> Result<OfPieLayoutResult, ChartEngineError> {
    if !input.width.is_finite()
        || !input.height.is_finite()
        || !input.gap_width_pct.is_finite()
        || !input.second_plot_size_pct.is_finite()
    {
        return Err(ChartEngineError::NonFiniteInput);
    }
    let gap_factor = if input.is_bar_of_pie {
        (input.gap_width_pct / 100.0) * 0.5
    } else {
        input.gap_width_pct / 100.0
    };
    let sec_ratio = input.second_plot_size_pct / 100.0;
    let sec_w_factor = if input.is_bar_of_pie {
        sec_ratio
    } else {
        2.0 * sec_ratio
    };
    let half_h = input.height * 0.5;
    let mut r1 = (input.width / (sec_w_factor + gap_factor + 2.0)).min(half_h);
    let mut gap_px = (gap_factor * r1) as i32;
    let mut r2 = (sec_ratio * r1) as i32;
    if input.is_bar_of_pie && f64::from(r2) > half_h {
        r1 = half_h * 0.5;
        gap_px = (gap_factor * r1) as i32;
        r2 = half_h as i32;
    }
    Ok(OfPieLayoutResult {
        primary_radius: r1,
        secondary_radius_px: r2,
        gap_px,
    })
}

/// Transforms normalized slice fractions `[start_frac, end_frac]` into degree angles
/// matching `CHART.DLL:0x10153e20`
/// (`ev_4c467adc28e9f35ea3a29e7bf73cf33cd0816780c08387fb13f7155cb21c069d`).
///
/// - Obligation: `OBL-CHT-008`.
pub fn pie_transform_slice_angles(
    start_frac: f64,
    end_frac: f64,
    first_slice_angle: f64,
    is_of_pie: bool,
) -> Result<(f64, f64), ChartEngineError> {
    if !start_frac.is_finite() || !end_frac.is_finite() || !first_slice_angle.is_finite() {
        return Err(ChartEngineError::NonFiniteInput);
    }
    let offset = if is_of_pie { 0.0 } else { first_slice_angle };
    let deg_start = (1.0 - end_frac) * 360.0 + offset;
    let deg_end = (1.0 - start_frac) * 360.0 + offset;
    Ok((deg_start, deg_end))
}

// ============================================================================
// JSON ENTRY POINTS (FOR PyO3 BRIDGE)
// ============================================================================

pub fn evaluate_axis_scale_json(req_json: &str) -> Result<AxisScaleResult, ChartEngineError> {
    #[derive(Deserialize)]
    struct JsonAxisReq {
        #[serde(default)]
        values: Vec<f64>,
        #[serde(flatten)]
        req: AxisScaleRequest,
    }
    let parsed: JsonAxisReq =
        serde_json::from_str(req_json).map_err(|e| ChartEngineError::InvalidJson(e.to_string()))?;
    compute_axis_scale(&parsed.values, &parsed.req)
}

pub fn evaluate_trendline_json(req_json: &str) -> Result<TrendlineResult, ChartEngineError> {
    let req: TrendlineRequest =
        serde_json::from_str(req_json).map_err(|e| ChartEngineError::InvalidJson(e.to_string()))?;
    compute_trendline_office16(&req)
}

pub fn evaluate_error_bars_json(req_json: &str) -> Result<ErrorBarResult, ChartEngineError> {
    let req: ErrorBarRequest =
        serde_json::from_str(req_json).map_err(|e| ChartEngineError::InvalidJson(e.to_string()))?;
    compute_error_bars_office16(&req)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn approx(a: f64, b: f64, tol: f64) -> bool {
        (a - b).abs() <= tol
    }

    #[test]
    fn obl_cht_001_linear_autoscale_5_6_and_padding() {
        // Non-scatter 5/6 back-off (Column/Bar/Area/Line [85..100] -> 75..105, major=5)
        let r = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 85.0,
            raw_max: 100.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: None,
            manual_max: None,
            manual_major: None,
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r.is_ok());
        if let Ok(res) = r {
            assert!(approx(res.min, 75.0, 1e-12));
            assert!(approx(res.max, 105.0, 1e-12));
            assert!(approx(res.major_unit, 5.0, 1e-12));
            assert!(approx(res.minor_unit, 1.0, 1e-12));
            assert!(approx(res.crosses_at, 75.0, 1e-12));
        }

        // Scatter skips 0.5*span back-off -> 84..102, major=2
        let rs = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 85.0,
            raw_max: 100.0,
            is_scatter: true,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: None,
            manual_max: None,
            manual_major: None,
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(rs.is_ok());
        if let Ok(res) = rs {
            assert!(approx(res.min, 84.0, 1e-12));
            assert!(approx(res.max, 102.0, 1e-12));
            assert!(approx(res.major_unit, 2.0, 1e-12));
            assert!(approx(res.minor_unit, 0.4, 1e-12));
        }
        // FIX-CHT-021 & FIX-CHT-022: OOXML equal/crossed manual bounds preserve both manual flags
        // and compute working span from `u = cur_min` (`0x1012e930` L137-214 & L693-714).
        let r_eq_neg = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 10.0,
            raw_max: 30.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: Some(-10.0),
            manual_max: Some(-10.0),
            manual_major: None,
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_eq_neg.is_ok());
        if let Ok(res) = r_eq_neg {
            assert!(approx(res.min, -10.0, 1e-12));
            assert!(approx(res.max, -10.0, 1e-12));
            assert!(approx(res.major_unit, 1.0, 1e-12));
            assert!(!res.min_auto);
            assert!(!res.max_auto);
        }
        let r_crossed_both = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 10.0,
            raw_max: 30.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: Some(100.0),
            manual_max: Some(95.0),
            manual_major: None,
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_crossed_both.is_ok());
        if let Ok(res) = r_crossed_both {
            assert!(approx(res.min, 100.0, 1e-12));
            assert!(approx(res.max, 95.0, 1e-12));
            assert!(approx(res.major_unit, 10.0, 1e-12));
            assert!(approx(res.minor_unit, 2.0, 1e-12));
            assert!(!res.min_auto && !res.max_auto);
        }
        // FIX-CHT-020: crossed-bound recovery falls through into `LAB_1012ea6b` (5/6 zero-anchor & 0.5*span back-off)
        let r_fall_neg = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: -100.0,
            raw_max: -80.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: Some(-50.0),
            manual_max: None,
            manual_major: Some(0.5),
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_fall_neg.is_ok());
        if let Ok(res) = r_fall_neg {
            assert!(approx(res.min, -50.0, 1e-12));
            assert!(approx(res.max, -49.0, 1e-12));
            assert!(approx(res.crosses_at, -49.0, 1e-12));
        }
        let r_fall_zero = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 100.0,
            raw_max: 200.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: None,
            manual_max: Some(50.0),
            manual_major: Some(10.0),
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_fall_zero.is_ok());
        if let Ok(res) = r_fall_zero {
            assert!(approx(res.min, 0.0, 1e-12));
            assert!(approx(res.max, 50.0, 1e-12));
            assert!(approx(res.crosses_at, 0.0, 1e-12));
        }
        let r_min_above = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 10.0,
            raw_max: 30.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: Some(50.0),
            manual_max: None,
            manual_major: None,
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_min_above.is_ok());
        if let Ok(res) = r_min_above {
            assert!(approx(res.min, 50.0, 1e-12));
            assert!(approx(res.max, 100.0, 1e-12));
            assert!(approx(res.major_unit, 5.0, 1e-12));
        }
        let r_min_maj = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 10.0,
            raw_max: 30.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: Some(50.0),
            manual_max: None,
            manual_major: Some(0.5),
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_min_maj.is_ok());
        if let Ok(res) = r_min_maj {
            assert!(approx(res.min, 50.0, 1e-12));
            assert!(approx(res.max, 50.5, 1e-12));
            assert!(approx(res.major_unit, 0.5, 1e-12));
        }
        // FIX-CHT-017: 500-tick safety cap updates only internal snap_major, preserving major/minor
        let r_cap_auto = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 0.0,
            raw_max: 1001.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: None,
            manual_max: None,
            manual_major: Some(0.5),
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_cap_auto.is_ok());
        if let Ok(res) = r_cap_auto {
            assert!(approx(res.min, 0.0, 1e-12));
            assert!(approx(res.max, 1051.05, 1e-12));
            assert!(approx(res.major_unit, 0.5, 1e-12));
            assert!(approx(res.minor_unit, 0.1, 1e-12));
        }
        let r_cap_high = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 900.0,
            raw_max: 1000.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: None,
            manual_max: None,
            manual_major: Some(0.2),
            manual_minor: None,
            avail_ticks: None,
        });
        assert!(r_cap_high.is_ok());
        if let Ok(res) = r_cap_high {
            assert!(approx(res.min, 849.86, 1e-9));
            assert!(approx(res.max, 1007.6, 1e-9));
            assert!(approx(res.major_unit, 0.2, 1e-12));
            assert!(approx(res.minor_unit, 0.04, 1e-12));
        }
        // FIX-CHT-018: manual_minor > auto_major promotes both major_unit and snap_major
        let r_min_promote = compute_linear_axis_scale(&AxisScaleRequest {
            raw_min: 0.0,
            raw_max: 100.0,
            is_scatter: false,
            is_stacked_100: false,
            scale_type: AxisScaleType::Linear,
            manual_min: None,
            manual_max: None,
            manual_major: None,
            manual_minor: Some(50.0),
            avail_ticks: None,
        });
        assert!(r_min_promote.is_ok());
        if let Ok(res) = r_min_promote {
            assert!(approx(res.min, 0.0, 1e-12));
            assert!(approx(res.max, 150.0, 1e-12));
            assert!(approx(res.major_unit, 50.0, 1e-12));
            assert!(approx(res.minor_unit, 50.0, 1e-12));
            assert!(res.major_auto);
            assert!(!res.minor_auto);
        }
    }

    #[test]
    fn obl_cht_002_log_autoscale_rules() {
        let base_req = |is_scatter: bool| AxisScaleRequest {
            raw_min: 1.0,
            raw_max: 1000.0,
            is_scatter,
            is_stacked_100: false,
            scale_type: AxisScaleType::Logarithmic { base: 10.0 },
            manual_min: None,
            manual_max: None,
            manual_major: None,
            manual_minor: None,
            avail_ticks: None,
        };
        let r = compute_log_axis_scale(&[3.5, 45.0, 820.0], 10.0, &base_req(false));
        assert!(r.is_ok());
        if let Ok(res) = r {
            assert!(approx(res.min, 1.0, 1e-12));
            assert!(approx(res.max, 1000.0, 1e-12));
            assert!(approx(res.major_unit, 10.0, 1e-12));
            assert!(!res.has_nonpositive_log_warning);
        }
        let r_warn = compute_log_axis_scale(&[0.0, 10.0, 100.0], 10.0, &base_req(false));
        assert!(r_warn.is_ok());
        if let Ok(res) = r_warn {
            assert!(res.has_nonpositive_log_warning);
            assert!(approx(res.min, 1.0, 1e-12));
            assert!(approx(res.max, 100.0, 1e-12));
        }
        // FIX-CHT-002: Line log 5/6 exact boundary backs off by 0.5*lspan -> 10^4.5; Scatter skips back-off
        let r_line = compute_log_axis_scale(&[200_000.0, 800_000.0], 10.0, &base_req(false));
        assert!(r_line.is_ok());
        if let Ok(res) = r_line {
            assert!(approx(res.min, 10.0_f64.powf(4.5), 1e-9));
            assert!(approx(res.max, 1_000_000.0, 1e-9));
        }
        let r_scat = compute_log_axis_scale(&[200_000.0, 800_000.0], 10.0, &base_req(true));
        assert!(r_scat.is_ok());
        if let Ok(res) = r_scat {
            assert!(approx(res.min, 100_000.0, 1e-9));
            assert!(approx(res.max, 1_000_000.0, 1e-9));
        }
        let r_err = compute_log_axis_scale(&[0.0, -5.0], 10.0, &base_req(false));
        assert_eq!(r_err, Err(ChartEngineError::NoPositiveLogValues));
        // FIX-CHT-020: Log crossed-manual recovery falls through into `LAB_1012ea6b`
        let mut req_log_cross_zero = base_req(false);
        req_log_cross_zero.manual_max = Some(100.0);
        let r_lc0 = compute_log_axis_scale(&[1000.0, 10_000.0], 10.0, &req_log_cross_zero);
        assert!(r_lc0.is_ok());
        if let Ok(res) = r_lc0 {
            assert!(approx(res.min, 1.0, 1e-12));
            assert!(approx(res.max, 100.0, 1e-12));
        }
        let mut req_log_cross_hi = base_req(false);
        req_log_cross_hi.manual_max = Some(1.0e8);
        let r_lchi = compute_log_axis_scale(&[1.0e9, 1.0e10], 10.0, &req_log_cross_hi);
        assert!(r_lchi.is_ok());
        if let Ok(res) = r_lchi {
            assert!(approx(res.min, 10.0_f64.powf(6.5), 1e-6));
            assert!(approx(res.max, 1.0e8, 1e-6));
        }
    }

    #[test]
    fn obl_cht_003_trendline_2param_and_r2() {
        let req = TrendlineRequest {
            kind: TrendlineKind::Linear,
            x_values: vec![1.0, 2.0, 3.0, 4.0],
            y_values: vec![1.0 + 1e-7, 1.0 + 2e-7, 1.0 + 3e-7, 1.0 + 4e-7],
            forced_intercept: None,
            display_equation: true,
            display_r_squared: true,
        };
        let res = solve_trendline_2param(&req);
        assert!(res.is_ok());
        if let Ok(tl) = res {
            assert_eq!(tl.label_text, "y = 1E-07x + 1\u{000b}R\u{00b2} = 0.9825");
        }

        // FIX-CHT-003: zero-slope / constant prediction with nonzero s_yy yields R² = 0 (not #N/A)
        let req_zero = TrendlineRequest {
            kind: TrendlineKind::Linear,
            x_values: vec![1.0, 2.0, 3.0],
            y_values: vec![1.0, 0.0, 1.0],
            forced_intercept: None,
            display_equation: true,
            display_r_squared: true,
        };
        let res_zero = solve_trendline_2param(&req_zero);
        assert!(res_zero.is_ok());
        if let Ok(tl) = res_zero {
            assert_eq!(tl.label_text, "y = 0.6667\u{000b}R\u{00b2} = 0");
        }
        let req_zero_f1 = TrendlineRequest {
            kind: TrendlineKind::Linear,
            x_values: vec![1.0, 2.0, 3.0],
            y_values: vec![3.0, 0.0, 1.0],
            forced_intercept: Some(1.0),
            display_equation: true,
            display_r_squared: true,
        };
        let res_zero_f1 = solve_trendline_2param(&req_zero_f1);
        assert!(res_zero_f1.is_ok());
        if let Ok(tl) = res_zero_f1 {
            assert_eq!(tl.label_text, "y = 1\u{000b}R\u{00b2} = 0");
        }
        // FIX-CHT-013 & FIX-CHT-016: s_yy finite & non-zero with s_yy*s_hh overflow -> R² = 0,
        // and exact unforced linear intercept on [-1e100, -2e100, -3e100] == 0.0
        let req_1e100 = TrendlineRequest {
            kind: TrendlineKind::Linear,
            x_values: vec![1.0, 2.0, 3.0],
            y_values: vec![-1.0e100, -2.0e100, -3.0e100],
            forced_intercept: None,
            display_equation: true,
            display_r_squared: true,
        };
        let res_1e100 = solve_trendline_2param(&req_1e100);
        assert!(res_1e100.is_ok());
        if let Ok(tl) = res_1e100 {
            assert_eq!(tl.label_text, "y = -1E+100x\u{000b}R\u{00b2} = 0");
        }
    }

    #[test]
    fn obl_cht_004_polynomial_lu_and_rank_reduction() {
        let req = TrendlineRequest {
            kind: TrendlineKind::Polynomial(3),
            x_values: vec![1.0, 2.0, 3.0, 4.0, 5.0, 6.0],
            y_values: vec![2.0, 5.0, 16.0, 41.0, 86.0, 157.0],
            forced_intercept: None,
            display_equation: true,
            display_r_squared: true,
        };
        let res = solve_trendline_polynomial(&req, 3);
        assert!(res.is_ok());
        if let Ok(tl) = res {
            assert_eq!(tl.label_text, "y = 1x3 - 2x2 + 2x + 1\u{000b}R\u{00b2} = 1");
        }

        // FIX-CHT-005: ill-conditioned degree-6 with y ~ 1e7 matches CHART.DLL:0x10423faa `term *= u`
        let req_adv37 = TrendlineRequest {
            kind: TrendlineKind::Polynomial(6),
            x_values: vec![1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0],
            y_values: vec![
                1.0e7 + 0.1,
                1.0e7 + 0.4,
                1.0e7 + 0.2,
                1.0e7 + 0.9,
                1.0e7 + 1.5,
                1.0e7 + 1.1,
                1.0e7 + 2.0,
                1.0e7 + 2.8,
            ],
            forced_intercept: None,
            display_equation: true,
            display_r_squared: true,
        };
        let res_adv37 = solve_trendline_polynomial(&req_adv37, 6);
        assert!(res_adv37.is_ok());
        if let Ok(tl) = res_adv37 {
            assert_eq!(
                tl.label_text,
                "y = -0.0065x6 + 0.1783x5 - 1.9031x4 + 10.021x3 - 26.941x2 + 34.431x + 1E+07\u{000b}R\u{00b2} = 133892"
            );
        }
    }

    #[test]
    fn obl_cht_005_equation_formatting_signed_log_and_na() {
        let (_, _, lbl_log) = format_trendline_label(
            TrendlineKind::Logarithmic,
            &[5.0, -1.0],
            Some(1.0),
            true,
            true,
        );
        assert_eq!(lbl_log, "y = -1ln(x) + 5\u{000b}R\u{00b2} = 1");

        let (_, _, lbl_na) =
            format_trendline_label(TrendlineKind::Linear, &[5.0, 0.0], None, true, true);
        assert_eq!(lbl_na, "y = 5\u{000b}R\u{00b2} = #N/A");

        assert_eq!(format_general_width6(12.34567), "12.346");
        assert_eq!(format_general_width6(123.4567), "123.46");
        assert_eq!(format_general_width6(1234.567), "1234.6");
        assert_eq!(format_general_width6(12345.67), "12346");
        assert_eq!(format_general_width6(123456.7), "123457");
        assert_eq!(format_general_width6(999_999.9), "1E+06");
        assert_eq!(format_general_width6(1.0e6), "1E+06");
        assert_eq!(format_general_width6(0.0001), "0.0001");
        assert_eq!(format_general_width6(0.00009), "9E-05");
        assert_eq!(format_general_width6(0.000012345), "1E-05");
        // FIX-CHT-004: 15-sig-fig normalization before width-6 rounding
        assert_eq!(format_general_width6(9.499999999999996e-5), "1E-04");
        assert_eq!(format_general_width6(9.49e-5), "9E-05");
        assert_eq!(format_general_width6(9.99e-5), "1E-04");
        assert_eq!(format_general_width6(1.49e6), "1E+06");
        assert_eq!(format_general_width6(1.50e6), "2E+06");
        // FIX-CHT-010: negative sign consumes 1 char of 6-char budget (w = 5)
        assert_eq!(format_general_width6(-0.123456), "-0.123");
        assert_eq!(format_general_width6(-12.3456), "-12.35");
        assert_eq!(format_general_width6(-1.23456), "-1.235");
        assert_eq!(format_general_width6(-1234.56), "-1235");
        assert_eq!(format_general_width6(-0.0001), "-1E-04");
        assert_eq!(format_general_width6(-0.00095), "-1E-03");
        assert_eq!(format_general_width6(-0.001234), "-0.001");
        assert_eq!(format_general_width6(-0.9995), "-1");
        assert_eq!(format_general_width6(-99_999.5), "-1E+05");
        assert_eq!(format_general_width6(-123_456.0), "-1E+05");
        // FIX-CHT-014: 6-char hard clip on negative 3-digit exponents (`0x100c0a16` L184-186)
        assert_eq!(format_general_width6(-1.23e100), "-1E+10");
        assert_eq!(format_general_width6(-2.5e200), "-3E+20");
        assert_eq!(format_general_width6(-1.23e-100), "-1E-10");
        assert_eq!(format_general_width6(-2.5e-200), "-3E-20");
        assert_eq!(format_general_width6(1.23e100), "1E+100");
        assert_eq!(format_general_width6(2.5e-200), "3E-200");
    }

    #[test]
    fn obl_cht_006_error_bars_mean_centered_stdev() {
        let res = compute_error_bars_office16(&ErrorBarRequest {
            values: vec![10.0, 20.0, 30.0, 100.0],
            error_type: ErrorBarType::StdDev(1.0),
            include: ErrorBarInclude::Both,
            category_totals_100: None,
        });
        assert!(res.is_ok());
        if let Ok(eb) = res {
            // mean = 40.0, STDEV.S = 40.824829046386306 -> min = -0.8248..., max = 100.0
            assert!(approx(eb.spans[0].center, 40.0, 1e-12));
            assert!(approx(
                eb.combined_min,
                40.0 - (5000.0_f64 / 3.0).sqrt(),
                1e-12
            ));
            assert!(approx(eb.combined_max, 100.0, 1e-12));
        }
    }

    #[test]
    fn obl_cht_007_ofpie_auto_and_split_predicates() {
        assert_eq!(ofpie_auto_split_count(3), 1);
        assert_eq!(ofpie_auto_split_count(4), 2);
        assert_eq!(ofpie_auto_split_count(5), 2);
        assert_eq!(ofpie_auto_split_count(6), 2);
        assert_eq!(ofpie_auto_split_count(7), 3);

        let vals = [50.0, 20.0, 15.0, 15.0, 5.0];
        // Strict `<`: 15.0 is NOT moved for Value(15.0), only 5.0 is moved
        assert_eq!(
            ofpie_should_move_to_secondary(&vals, 2, &OfPieSplitMode::Value(15.0)),
            Ok(false)
        );
        assert_eq!(
            ofpie_should_move_to_secondary(&vals, 4, &OfPieSplitMode::Value(15.0)),
            Ok(true)
        );
    }

    #[test]
    fn obl_cht_008_ofpie_layout_and_slice_angles() {
        let lay = ofpie_layout_two_plots(&OfPieLayoutInput {
            width: 400.0,
            height: 200.0,
            gap_width_pct: 150.0,
            second_plot_size_pct: 75.0,
            is_bar_of_pie: false,
            first_slice_angle: 90.0,
        });
        assert!(lay.is_ok());
        if let Ok(l) = lay {
            // 400 / (1.5 + 1.5 + 2.0) = 80.0 <= 100.0 -> r1=80, gap=120, r2=60
            assert!(approx(l.primary_radius, 80.0, 1e-12));
            assert_eq!(l.gap_px, 120);
            assert_eq!(l.secondary_radius_px, 60);
        }

        // FIX-CHT-019: BarOfPie height-cap (`CHART.DLL:0x101549e4`) recomputes gap_px after r1 = half_h * 0.5
        let lay_cap = ofpie_layout_two_plots(&OfPieLayoutInput {
            width: 600.0,
            height: 200.0,
            gap_width_pct: 150.0,
            second_plot_size_pct: 200.0,
            is_bar_of_pie: true,
            first_slice_angle: 0.0,
        });
        assert!(lay_cap.is_ok());
        if let Ok(l) = lay_cap {
            assert!(approx(l.primary_radius, 50.0, 1e-12));
            assert_eq!(l.secondary_radius_px, 100);
            assert_eq!(l.gap_px, 37);
        }

        let ang_pie = pie_transform_slice_angles(0.0, 0.25, 90.0, false);
        assert_eq!(ang_pie, Ok((360.0, 450.0)));
        let ang_ofpie = pie_transform_slice_angles(0.0, 0.25, 90.0, true);
        assert_eq!(ang_ofpie, Ok((270.0, 360.0)));
    }
}
