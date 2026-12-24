use std::collections::BTreeMap;
use std::ops::ControlFlow;

use crate::grid::{CellValue, ExcelError};

use super::ast::Expr;
use super::eval::{
    coerce_to_bool, coerce_to_number_in_epoch, eval_expr, eval_to_array_grid, EvalContext,
    EvalValue,
};
use super::functions::{
    eval_arg_scalar, f64_to_i64_finite, for_each_numeric_arg, for_each_numeric_arg_a,
    normalize_zero, parse_criteria_pairs, resolve_cell, single_sheet_area,
};

pub fn is_stats_function(name: &str) -> bool {
    matches!(
        name,
        "AVEDEV"
            | "AVERAGEIFS"
            | "BETA.DIST"
            | "BETA.INV"
            | "BETADIST"
            | "BETAINV"
            | "BINOM.DIST"
            | "BINOM.DIST.RANGE"
            | "BINOM.INV"
            | "BINOMDIST"
            | "CHIDIST"
            | "CHIINV"
            | "CHISQ.DIST"
            | "CHISQ.DIST.RT"
            | "CHISQ.INV"
            | "CHISQ.INV.RT"
            | "CHISQ.TEST"
            | "CHITEST"
            | "CONFIDENCE"
            | "CONFIDENCE.NORM"
            | "CONFIDENCE.T"
            | "CORREL"
            | "COVAR"
            | "COVARIANCE.P"
            | "COVARIANCE.S"
            | "CRITBINOM"
            | "DEVSQ"
            | "EXPON.DIST"
            | "EXPONDIST"
            | "F.DIST"
            | "F.DIST.RT"
            | "F.INV"
            | "F.INV.RT"
            | "F.TEST"
            | "FDIST"
            | "FINV"
            | "FISHER"
            | "FISHERINV"
            | "FORECAST"
            | "FORECAST.ETS"
            | "FORECAST.ETS.CONFINT"
            | "FORECAST.ETS.SEASONALITY"
            | "FORECAST.ETS.STAT"
            | "FORECAST.LINEAR"
            | "FREQUENCY"
            | "FTEST"
            | "GAMMA"
            | "GAMMA.DIST"
            | "GAMMA.INV"
            | "GAMMADIST"
            | "GAMMAINV"
            | "GAMMALN"
            | "GAMMALN.PRECISE"
            | "GAUSS"
            | "GEOMEAN"
            | "GROWTH"
            | "HARMEAN"
            | "HYPGEOM.DIST"
            | "HYPGEOMDIST"
            | "INTERCEPT"
            | "KURT"
            | "LARGE"
            | "LINEST"
            | "LOGEST"
            | "LOGINV"
            | "LOGNORM.DIST"
            | "LOGNORM.INV"
            | "LOGNORMDIST"
            | "MAXIFS"
            | "MEDIAN"
            | "MINIFS"
            | "MODE"
            | "MODE.MULT"
            | "MODE.SNGL"
            | "NEGBINOM.DIST"
            | "NEGBINOMDIST"
            | "NORM.DIST"
            | "NORM.INV"
            | "NORM.S.DIST"
            | "NORM.S.INV"
            | "NORMDIST"
            | "NORMINV"
            | "NORMSDIST"
            | "NORMSINV"
            | "PEARSON"
            | "PERCENTILE"
            | "PERCENTILE.EXC"
            | "PERCENTILE.INC"
            | "PERCENTRANK"
            | "PERCENTRANK.EXC"
            | "PERCENTRANK.INC"
            | "PERMUT"
            | "PERMUTATIONA"
            | "PHI"
            | "POISSON"
            | "POISSON.DIST"
            | "PROB"
            | "QUARTILE"
            | "QUARTILE.EXC"
            | "QUARTILE.INC"
            | "RANK"
            | "RANK.AVG"
            | "RANK.EQ"
            | "RSQ"
            | "SKEW"
            | "SKEW.P"
            | "SLOPE"
            | "SMALL"
            | "STANDARDIZE"
            | "STDEV"
            | "STDEV.P"
            | "STDEV.S"
            | "STDEVA"
            | "STDEVP"
            | "STDEVPA"
            | "STEYX"
            | "T.DIST"
            | "T.DIST.2T"
            | "T.DIST.RT"
            | "T.INV"
            | "T.INV.2T"
            | "T.TEST"
            | "TDIST"
            | "TINV"
            | "TREND"
            | "TRIMMEAN"
            | "TTEST"
            | "VAR"
            | "VAR.P"
            | "VAR.S"
            | "VARA"
            | "VARP"
            | "VARPA"
            | "WEIBULL"
            | "WEIBULL.DIST"
            | "Z.TEST"
            | "ZTEST"
    )
}

pub fn dispatch_stats_function(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    Some(match name {
        // Descriptive & Conditional
        "AVEDEV" => EvalValue::Scalar(fn_avedev(args, ctx)),
        "DEVSQ" => EvalValue::Scalar(fn_devsq(args, ctx)),
        "GEOMEAN" => EvalValue::Scalar(fn_geomean(args, ctx)),
        "HARMEAN" => EvalValue::Scalar(fn_harmean(args, ctx)),
        "MEDIAN" => EvalValue::Scalar(fn_median(args, ctx)),
        "TRIMMEAN" => EvalValue::Scalar(fn_trimmean(args, ctx)),
        "MODE" | "MODE.SNGL" => EvalValue::Scalar(fn_mode_sngl(args, ctx)),
        "MODE.MULT" => fn_mode_mult(args, ctx),
        "LARGE" => EvalValue::Scalar(fn_kth(args, ctx, true)),
        "SMALL" => EvalValue::Scalar(fn_kth(args, ctx, false)),
        "AVERAGEIFS" => EvalValue::Scalar(fn_agg_ifs(args, ctx, IfsOp::Avg)),
        "MAXIFS" => EvalValue::Scalar(fn_agg_ifs(args, ctx, IfsOp::Max)),
        "MINIFS" => EvalValue::Scalar(fn_agg_ifs(args, ctx, IfsOp::Min)),
        "STDEV" | "STDEV.S" => EvalValue::Scalar(fn_stdev_var(args, ctx, true, true)),
        "STDEVA" => EvalValue::Scalar(fn_stdev_var_a(args, ctx, true, true)),
        "STDEVP" | "STDEV.P" => EvalValue::Scalar(fn_stdev_var(args, ctx, false, true)),
        "STDEVPA" => EvalValue::Scalar(fn_stdev_var_a(args, ctx, false, true)),
        "VAR" | "VAR.S" => EvalValue::Scalar(fn_stdev_var(args, ctx, true, false)),
        "VARA" => EvalValue::Scalar(fn_stdev_var_a(args, ctx, true, false)),
        "VARP" | "VAR.P" => EvalValue::Scalar(fn_stdev_var(args, ctx, false, false)),
        "VARPA" => EvalValue::Scalar(fn_stdev_var_a(args, ctx, false, false)),
        "SKEW" => EvalValue::Scalar(fn_skew(args, ctx, true)),
        "SKEW.P" => EvalValue::Scalar(fn_skew(args, ctx, false)),
        "KURT" => EvalValue::Scalar(fn_kurt(args, ctx)),
        "STANDARDIZE" => EvalValue::Scalar(fn_standardize(args, ctx)),
        "PERMUT" => EvalValue::Scalar(fn_permut(args, ctx, false)),
        "PERMUTATIONA" => EvalValue::Scalar(fn_permut(args, ctx, true)),
        "FISHER" => EvalValue::Scalar(fn_fisher(args, ctx)),
        "FISHERINV" => EvalValue::Scalar(fn_fisherinv(args, ctx)),
        "PHI" => EvalValue::Scalar(fn_phi(args, ctx)),
        "GAUSS" => EvalValue::Scalar(fn_gauss(args, ctx)),
        "PERCENTILE" | "PERCENTILE.INC" => EvalValue::Scalar(fn_percentile(args, ctx, true)),
        "PERCENTILE.EXC" => EvalValue::Scalar(fn_percentile(args, ctx, false)),
        "QUARTILE" | "QUARTILE.INC" => EvalValue::Scalar(fn_quartile(args, ctx, true)),
        "QUARTILE.EXC" => EvalValue::Scalar(fn_quartile(args, ctx, false)),
        "PERCENTRANK" | "PERCENTRANK.INC" => EvalValue::Scalar(fn_percentrank(args, ctx, true)),
        "PERCENTRANK.EXC" => EvalValue::Scalar(fn_percentrank(args, ctx, false)),
        "RANK" | "RANK.EQ" => EvalValue::Scalar(fn_rank(args, ctx, false)),
        "RANK.AVG" => EvalValue::Scalar(fn_rank(args, ctx, true)),
        "FREQUENCY" => fn_frequency(args, ctx),
        "PROB" => EvalValue::Scalar(fn_prob(args, ctx)),

        // Bivariate & Regression & ETS
        "COVAR" | "COVARIANCE.P" => EvalValue::Scalar(fn_covar(args, ctx, false)),
        "COVARIANCE.S" => EvalValue::Scalar(fn_covar(args, ctx, true)),
        "CORREL" | "PEARSON" => EvalValue::Scalar(fn_bivar(args, ctx, BivarOp::Correl)),
        "RSQ" => EvalValue::Scalar(fn_bivar(args, ctx, BivarOp::Rsq)),
        "SLOPE" => EvalValue::Scalar(fn_bivar(args, ctx, BivarOp::Slope)),
        "INTERCEPT" => EvalValue::Scalar(fn_bivar(args, ctx, BivarOp::Intercept)),
        "STEYX" => EvalValue::Scalar(fn_bivar(args, ctx, BivarOp::Steyx)),
        "FORECAST" | "FORECAST.LINEAR" => EvalValue::Scalar(fn_forecast_linear(args, ctx)),
        "LINEST" => fn_linest_logest(args, ctx, false),
        "LOGEST" => fn_linest_logest(args, ctx, true),
        "TREND" => fn_trend_growth(args, ctx, false),
        "GROWTH" => fn_trend_growth(args, ctx, true),
        "FORECAST.ETS" => EvalValue::Scalar(fn_forecast_ets(args, ctx)),
        "FORECAST.ETS.CONFINT" => EvalValue::Scalar(fn_forecast_ets_confint(args, ctx)),
        "FORECAST.ETS.SEASONALITY" => EvalValue::Scalar(fn_forecast_ets_seasonality(args, ctx)),
        "FORECAST.ETS.STAT" => EvalValue::Scalar(fn_forecast_ets_stat(args, ctx)),

        // Continuous Distributions
        "CONFIDENCE" | "CONFIDENCE.NORM" => EvalValue::Scalar(fn_confidence_norm(args, ctx)),
        "CONFIDENCE.T" => EvalValue::Scalar(fn_confidence_t(args, ctx)),
        "NORM.DIST" | "NORMDIST" => EvalValue::Scalar(fn_norm_dist(args, ctx)),
        "NORM.INV" | "NORMINV" => EvalValue::Scalar(fn_norm_inv(args, ctx)),
        "NORM.S.DIST" => EvalValue::Scalar(fn_norm_s_dist(args, ctx, false)),
        "NORMSDIST" => EvalValue::Scalar(fn_norm_s_dist(args, ctx, true)),
        "NORM.S.INV" | "NORMSINV" => EvalValue::Scalar(fn_norm_s_inv(args, ctx)),
        "LOGNORM.DIST" => EvalValue::Scalar(fn_lognorm_dist(args, ctx, false)),
        "LOGNORMDIST" => EvalValue::Scalar(fn_lognorm_dist(args, ctx, true)),
        "LOGNORM.INV" | "LOGINV" => EvalValue::Scalar(fn_lognorm_inv(args, ctx)),
        "EXPON.DIST" | "EXPONDIST" => EvalValue::Scalar(fn_expon_dist(args, ctx)),
        "WEIBULL.DIST" | "WEIBULL" => EvalValue::Scalar(fn_weibull_dist(args, ctx)),
        "GAMMA" => EvalValue::Scalar(fn_gamma(args, ctx)),
        "GAMMALN" | "GAMMALN.PRECISE" => EvalValue::Scalar(fn_gammaln(args, ctx)),
        "GAMMA.DIST" | "GAMMADIST" => EvalValue::Scalar(fn_gamma_dist(args, ctx)),
        "GAMMA.INV" | "GAMMAINV" => EvalValue::Scalar(fn_gamma_inv(args, ctx)),
        "BETA.DIST" => EvalValue::Scalar(fn_beta_dist(args, ctx, false)),
        "BETADIST" => EvalValue::Scalar(fn_beta_dist(args, ctx, true)),
        "BETA.INV" | "BETAINV" => EvalValue::Scalar(fn_beta_inv(args, ctx)),
        "CHISQ.DIST" => EvalValue::Scalar(fn_chisq_dist(args, ctx)),
        "CHISQ.DIST.RT" | "CHIDIST" => EvalValue::Scalar(fn_chisq_dist_rt(args, ctx)),
        "CHISQ.INV" => EvalValue::Scalar(fn_chisq_inv(args, ctx, false)),
        "CHISQ.INV.RT" | "CHIINV" => EvalValue::Scalar(fn_chisq_inv(args, ctx, true)),
        "CHISQ.TEST" | "CHITEST" => EvalValue::Scalar(fn_chisq_test(args, ctx)),
        "T.DIST" => EvalValue::Scalar(fn_t_dist(args, ctx)),
        "T.DIST.2T" => EvalValue::Scalar(fn_t_dist_2t(args, ctx)),
        "T.DIST.RT" => EvalValue::Scalar(fn_t_dist_rt(args, ctx)),
        "TDIST" => EvalValue::Scalar(fn_tdist_legacy(args, ctx)),
        "T.INV" => EvalValue::Scalar(fn_t_inv(args, ctx, false)),
        "T.INV.2T" | "TINV" => EvalValue::Scalar(fn_t_inv(args, ctx, true)),
        "T.TEST" | "TTEST" => EvalValue::Scalar(fn_t_test(args, ctx)),
        "F.DIST" => EvalValue::Scalar(fn_f_dist(args, ctx)),
        "F.DIST.RT" | "FDIST" => EvalValue::Scalar(fn_f_dist_rt(args, ctx)),
        "F.INV" => EvalValue::Scalar(fn_f_inv(args, ctx, false)),
        "F.INV.RT" | "FINV" => EvalValue::Scalar(fn_f_inv(args, ctx, true)),
        "F.TEST" | "FTEST" => EvalValue::Scalar(fn_f_test(args, ctx)),
        "Z.TEST" | "ZTEST" => EvalValue::Scalar(fn_z_test(args, ctx)),

        // Discrete Distributions
        "BINOM.DIST" | "BINOMDIST" => EvalValue::Scalar(fn_binom_dist(args, ctx)),
        "BINOM.DIST.RANGE" => EvalValue::Scalar(fn_binom_dist_range(args, ctx)),
        "BINOM.INV" | "CRITBINOM" => EvalValue::Scalar(fn_binom_inv(args, ctx)),
        "NEGBINOM.DIST" => EvalValue::Scalar(fn_negbinom_dist(args, ctx, false)),
        "NEGBINOMDIST" => EvalValue::Scalar(fn_negbinom_dist(args, ctx, true)),
        "POISSON.DIST" | "POISSON" => EvalValue::Scalar(fn_poisson_dist(args, ctx)),
        "HYPGEOM.DIST" => EvalValue::Scalar(fn_hypgeom_dist(args, ctx, false)),
        "HYPGEOMDIST" => EvalValue::Scalar(fn_hypgeom_dist(args, ctx, true)),

        _ => return None,
    })
}

// ============================================================================
// Exact Excel 16 Special Functions Bridge (`excel_formula_xll_calc`)
// ============================================================================

fn map_calc_err_stat(e: super::excel_formula_xll_calc::CalcError) -> ExcelError {
    match e {
        super::excel_formula_xll_calc::CalcError::Null => ExcelError::Null,
        super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
        super::excel_formula_xll_calc::CalcError::Value => ExcelError::Value,
        super::excel_formula_xll_calc::CalcError::Ref => ExcelError::Ref,
        super::excel_formula_xll_calc::CalcError::Name => ExcelError::Name,
        super::excel_formula_xll_calc::CalcError::Num => ExcelError::Num,
        super::excel_formula_xll_calc::CalcError::Na => ExcelError::Na,
        super::excel_formula_xll_calc::CalcError::GettingData => ExcelError::Value,
        super::excel_formula_xll_calc::CalcError::Spill => ExcelError::Spill,
        super::excel_formula_xll_calc::CalcError::Calc => ExcelError::Calc,
    }
}

#[inline]
pub(crate) fn norm_inv(p: f64) -> Result<f64, ExcelError> {
    super::excel_formula_xll_calc::excel_norm_s_inv_f64(p).map_err(map_calc_err_stat)
}

// ============================================================================
// Argument Extraction Helpers
// ============================================================================

fn collect_numbers(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<Vec<f64>, ExcelError> {
    let mut out = Vec::new();
    for_each_numeric_arg(args, ctx, false, |n| out.push(n))?;
    Ok(out)
}

fn eval_val_outer_dims(v: &EvalValue) -> Result<(usize, usize), ExcelError> {
    match v {
        EvalValue::Missing => Ok((1, 1)),
        EvalValue::Scalar(CellValue::Error(e)) => Err(*e),
        EvalValue::Scalar(_) => Ok((1, 1)),
        EvalValue::Array(g) => {
            let r = g.len();
            let c = g.first().map_or(0, Vec::len);
            if r == 0 || c == 0 {
                Err(ExcelError::Value)
            } else {
                Ok((r, c))
            }
        }
        EvalValue::Ref(rv) => {
            if rv.areas.len() != 1 || rv.areas[0].sheet_indices.len() != 1 {
                Err(ExcelError::Value)
            } else {
                let a = &rv.areas[0];
                Ok((
                    (a.max_row - a.min_row + 1) as usize,
                    (a.max_col - a.min_col + 1) as usize,
                ))
            }
        }
        EvalValue::RefArray { rows, cols, .. } => {
            if *rows == 0 || *cols == 0 {
                Err(ExcelError::Value)
            } else {
                Ok((*rows, *cols))
            }
        }
        EvalValue::Lambda(_) => Err(ExcelError::Value),
    }
}

fn collect_paired_numbers(
    arg_y: Option<&Expr>,
    arg_x: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<(Vec<f64>, Vec<f64>), ExcelError> {
    let vy = eval_expr(arg_y.ok_or(ExcelError::Value)?, ctx);
    let vx = eval_expr(arg_x.ok_or(ExcelError::Value)?, ctx);
    // P36-T07: Paired/bivariate functions (`T.TEST` Type 1, `CORREL`, `PEARSON`, `SLOPE`,
    // `INTERCEPT`, `RSQ`, `STEYX`, `COVARIANCE.*`, `FORECAST`) check outer element count
    // equality FIRST (`#N/A` on mismatch), then return `#NUM!` on matched-length `RefArray`.
    if matches!(vy, EvalValue::RefArray { .. }) || matches!(vx, EvalValue::RefArray { .. }) {
        let (ry, cy) = eval_val_outer_dims(&vy)?;
        let (rx, cx) = eval_val_outer_dims(&vx)?;
        if ry.saturating_mul(cy) != rx.saturating_mul(cx) {
            return Err(ExcelError::Na);
        }
        return Err(ExcelError::Num);
    }
    let gy = eval_to_array_grid(vy, ctx)?;
    let gx = eval_to_array_grid(vx, ctx)?;
    let fy: Vec<CellValue> = gy.into_iter().flatten().collect();
    let fx: Vec<CellValue> = gx.into_iter().flatten().collect();
    if fy.len() != fx.len() {
        return Err(ExcelError::Na);
    }
    let mut ys = Vec::new();
    let mut xs = Vec::new();
    for (vy, vx) in fy.into_iter().zip(fx) {
        if let CellValue::Error(e) = vy {
            return Err(e);
        }
        if let CellValue::Error(e) = vx {
            return Err(e);
        }
        if let (CellValue::Number(y), CellValue::Number(x)) = (vy, vx) {
            ys.push(y);
            xs.push(x);
        }
    }
    if ys.is_empty() {
        return Err(ExcelError::Div0);
    }
    Ok((ys, xs))
}

fn mark_missing_sheet_refs_in_args(args: &[Option<Expr>], ctx: &EvalContext<'_>) {
    for arg in args.iter().flatten() {
        if let EvalValue::Ref(r) = eval_expr(arg, ctx) {
            for area in &r.areas {
                if area.sheet_indices.is_empty() {
                    if let Some(ref mk) = area.missing_sheet_key {
                        ctx.wb.mark_missing_sheet_materialized(mk);
                    }
                }
            }
        }
    }
}

fn eval_array_numbers(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Result<Vec<f64>, ExcelError> {
    let expr = arg.ok_or(ExcelError::Value)?;
    match eval_expr(expr, ctx) {
        EvalValue::Ref(r) => {
            let mut out = Vec::new();
            for area in r.areas {
                if area.sheet_indices.is_empty() {
                    if let Some(ref mk) = area.missing_sheet_key {
                        ctx.wb.mark_missing_sheet_materialized(mk);
                    }
                    return Err(ExcelError::Ref);
                }
                for &s_idx in &area.sheet_indices {
                    let ws = ctx.wb.sheet_by_index(s_idx);
                    let ov_hit = ctx.override_cell.as_ref().and_then(|(os, oc, ov)| {
                        (*os == s_idx
                            && oc.row >= area.min_row
                            && oc.row <= area.max_row
                            && oc.col >= area.min_col
                            && oc.col <= area.max_col)
                            .then_some((*oc, ov))
                    });
                    let flow = ws.visit_range_non_empty(
                        area.min_row,
                        area.max_row,
                        area.min_col,
                        area.max_col,
                        |coord, rec| {
                            if ov_hit.is_some_and(|(oc, _)| coord == oc) {
                                return ControlFlow::Continue(());
                            }
                            let val = ctx.wb.resolve_value(&rec.value);
                            match val {
                                CellValue::Number(n) => out.push(n),
                                CellValue::Error(e) => return ControlFlow::Break(e),
                                _ => {}
                            }
                            ControlFlow::Continue(())
                        },
                    );
                    if let ControlFlow::Break(e) = flow {
                        return Err(e);
                    }
                    if let Some((_, ov)) = ov_hit {
                        match ov {
                            CellValue::Number(n) => out.push(*n),
                            CellValue::Error(e) => return Err(*e),
                            _ => {}
                        }
                    }
                }
            }
            Ok(out)
        }
        other => {
            let grid = eval_to_array_grid(other, ctx)?;
            let mut out = Vec::new();
            for row in grid {
                for cell in row {
                    match cell {
                        CellValue::Number(n) => out.push(n),
                        CellValue::Error(e) => return Err(e),
                        _ => {}
                    }
                }
            }
            Ok(out)
        }
    }
}

// ============================================================================
// Public Helpers Reused by functions_math.rs (SUBTOTAL / AGGREGATE)
// ============================================================================

#[inline]
fn finite_number_cell(v: f64) -> CellValue {
    if v.is_finite() {
        CellValue::Number(normalize_zero(v))
    } else {
        CellValue::Error(ExcelError::Num)
    }
}

pub(crate) fn sample_stdev_var(nums: &[f64], sample: bool, stdev: bool) -> Result<f64, ExcelError> {
    super::excel_formula_xll_calc::excel_var_f64(nums, sample, stdev).map_err(map_calc_err_stat)
}

pub(crate) fn sample_median(nums: &[f64]) -> Result<f64, ExcelError> {
    if nums.is_empty() {
        return Err(ExcelError::Num);
    }
    let mut sorted = nums.to_vec();
    sorted.sort_by(f64::total_cmp);
    let m = sorted.len();
    if m % 2 == 1 {
        Ok(sorted[m / 2])
    } else {
        super::excel_formula_xll_calc::excel_median_pair_f64(sorted[m / 2 - 1], sorted[m / 2])
            .map_err(map_calc_err_stat)
    }
}

pub(crate) fn sample_modes(nums: &[f64]) -> Result<Vec<f64>, ExcelError> {
    let mut counts: BTreeMap<u64, (usize, usize, f64)> = BTreeMap::new();
    for (idx, &v) in nums.iter().enumerate() {
        let norm = normalize_zero(v);
        let key = norm.to_bits();
        counts
            .entry(key)
            .and_modify(|(c, _, _)| *c += 1)
            .or_insert((1, idx, norm));
    }
    let max_c = counts.values().map(|&(c, _, _)| c).max().unwrap_or(0);
    if max_c <= 1 {
        return Err(ExcelError::Na);
    }
    let mut modes: Vec<(usize, f64)> = counts
        .values()
        .filter(|&&(c, _, _)| c == max_c)
        .map(|&(_, idx, v)| (idx, v))
        .collect();
    modes.sort_by_key(|&(idx, _)| idx);
    Ok(modes.into_iter().map(|(_, v)| v).collect())
}

pub(crate) fn percentile_inc(nums: &[f64], p: f64) -> Result<f64, ExcelError> {
    if nums.is_empty() || !p.is_finite() || !(0.0..=1.0).contains(&p) {
        return Err(ExcelError::Num);
    }
    let mut sorted = nums.to_vec();
    sorted.sort_by(f64::total_cmp);
    let n = sorted.len();
    if n == 1 {
        return Ok(sorted[0]);
    }
    // P28-T06: Excel computes 1-based `rank = p * (n - 1) + 1.0`, so `frac = rank - floor(rank)`
    // reflects the `+ 1.0` exponent shift across powers of 2.
    let rank = p * ((n - 1) as f64) + 1.0;
    let k = rank.floor() as usize;
    let frac = rank - (k as f64);
    if k >= n {
        Ok(sorted[n - 1])
    } else if frac == 0.0 {
        Ok(sorted[k - 1])
    } else {
        let delta = sorted[k] - sorted[k - 1];
        let out = sorted[k - 1] + super::excel_formula_xll_calc::excel_mul_subflush(frac, delta);
        if out.is_finite() {
            Ok(out)
        } else {
            Err(ExcelError::Num)
        }
    }
}

pub(crate) fn percentile_exc(nums: &[f64], p: f64) -> Result<f64, ExcelError> {
    let n = nums.len();
    if n == 0 || !p.is_finite() {
        return Err(ExcelError::Num);
    }
    let nf = (n + 1) as f64;
    if p <= 0.0 || p >= 1.0 || p < 1.0 / nf || p > (n as f64) / nf {
        return Err(ExcelError::Num);
    }
    let mut sorted = nums.to_vec();
    sorted.sort_by(f64::total_cmp);
    let pos = p * nf - 1.0;
    let lo = pos.floor() as usize;
    let frac = pos - (lo as f64);
    if lo + 1 >= n {
        Ok(sorted[n - 1])
    } else if frac == 0.0 {
        Ok(sorted[lo])
    } else {
        let delta = sorted[lo + 1] - sorted[lo];
        let out = sorted[lo] + super::excel_formula_xll_calc::excel_mul_subflush(frac, delta);
        if out.is_finite() {
            Ok(out)
        } else {
            Err(ExcelError::Num)
        }
    }
}

// ============================================================================
// Descriptive, Positional, & Conditional Statistics
// ============================================================================

fn fn_avedev(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if nums.is_empty() {
        return CellValue::Error(ExcelError::Num);
    }
    let nf = nums.len() as f64;
    let mean = match super::excel_formula_xll_calc::excel_div_subflush(nums.iter().sum::<f64>(), nf)
    {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let dev_sum = nums.iter().map(|x| (x - mean).abs()).sum::<f64>();
    match super::excel_formula_xll_calc::excel_div_subflush(dev_sum, nf) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_devsq(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if nums.is_empty() {
        return CellValue::Error(ExcelError::Num);
    }
    let nf = nums.len() as f64;
    let mean = match super::excel_formula_xll_calc::excel_div_subflush(nums.iter().sum::<f64>(), nf)
    {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let ss: f64 = nums
        .iter()
        .map(|&x| {
            let d = x - mean;
            super::excel_formula_xll_calc::excel_mul_subflush(d, d)
        })
        .sum();
    finite_number_cell(ss)
}

fn fn_geomean(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let nums = match collect_numbers(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_geomean_f64(&nums) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn reject_ref_array_args(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<(), ExcelError> {
    if args
        .iter()
        .flatten()
        .any(|e| matches!(eval_expr(e, ctx), EvalValue::RefArray { .. }))
    {
        return Err(ExcelError::Value);
    }
    Ok(())
}

fn fn_harmean(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if let Err(e) = reject_ref_array_args(args, ctx) {
        return CellValue::Error(e);
    }
    let nums = match collect_numbers(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_harmean_f64(&nums) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_median(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if let Err(e) = reject_ref_array_args(args, ctx) {
        return CellValue::Error(e);
    }
    mark_missing_sheet_refs_in_args(args, ctx);
    match collect_numbers(args, ctx).and_then(|v| sample_median(&v)) {
        Ok(m) => CellValue::Number(normalize_zero(m)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_trimmean(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let nums = match eval_array_numbers(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let pct =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(p) => p,
            Err(e) => return CellValue::Error(e),
        };
    if nums.is_empty() || !(0.0..1.0).contains(&pct) {
        return CellValue::Error(ExcelError::Num);
    }
    // Exact `EXCEL.EXE` `TrimMean_0232e5dc` (`0x0232e5dc` `ev_a14409d0a33bb` + `0x0232d18e` `ev_83d042a45ba06`):
    // find `lo = k`-th smallest and `hi = k`-th largest, accumulate values in `[lo, hi]` in
    // original input order, then subtract excess boundary ties equal to `lo` and `hi`.
    let n = nums.len();
    let trim_each = ((n as f64 * pct) / 2.0).floor() as usize;
    let mut sorted = nums.clone();
    sorted.sort_by(f64::total_cmp);
    let lo = sorted[trim_each];
    let hi = sorted[n - 1 - trim_each];
    let mut sum = 0.0_f64;
    let mut cnt_lt = 0usize;
    let mut cnt_gt = 0usize;
    let mut cnt_in = 0usize;
    for &x in &nums {
        if x < lo {
            cnt_lt += 1;
        } else if x > hi {
            cnt_gt += 1;
        } else {
            sum += x;
            cnt_in += 1;
        }
    }
    let rem_lo = trim_each.saturating_sub(cnt_lt);
    let rem_hi = trim_each.saturating_sub(cnt_gt);
    let kept = cnt_in.saturating_sub(rem_lo).saturating_sub(rem_hi);
    if kept == 0 {
        return CellValue::Error(ExcelError::Num);
    }
    for _ in 0..rem_lo {
        sum -= lo;
    }
    for _ in 0..rem_hi {
        sum -= hi;
    }
    match super::excel_formula_xll_calc::excel_div_subflush(sum, kept as f64) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn reject_multi_area_or_3d_ref(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Result<(), ExcelError> {
    for expr in args.iter().flatten() {
        match eval_expr(expr, ctx) {
            EvalValue::Ref(r) => {
                if r.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                    return Err(ExcelError::Ref);
                }
                if r.areas.len() > 1 {
                    return Err(ExcelError::Value);
                }
            }
            EvalValue::RefArray { .. } => return Err(ExcelError::Value),
            _ => {}
        }
    }
    Ok(())
}

fn fn_mode_sngl(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if let Err(e) = reject_multi_area_or_3d_ref(args, ctx) {
        return CellValue::Error(e);
    }
    mark_missing_sheet_refs_in_args(args, ctx);
    match collect_numbers(args, ctx).and_then(|v| sample_modes(&v)) {
        Ok(m) => CellValue::Number(m[0]),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_mode_mult(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if let Err(e) = reject_multi_area_or_3d_ref(args, ctx) {
        return EvalValue::Scalar(CellValue::Error(e));
    }
    mark_missing_sheet_refs_in_args(args, ctx);
    match collect_numbers(args, ctx).and_then(|v| sample_modes(&v)) {
        Ok(m) => EvalValue::Array(m.into_iter().map(|v| vec![CellValue::Number(v)]).collect()),
        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
    }
}

fn fn_kth(args: &[Option<Expr>], ctx: &EvalContext<'_>, largest: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let mut nums = match eval_array_numbers(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let k_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) if v.is_finite() => v,
            Ok(_) => return CellValue::Error(ExcelError::Num),
            Err(e) => return CellValue::Error(e),
        };
    if k_f < 1.0 || k_f > (nums.len() as f64) {
        return CellValue::Error(ExcelError::Num);
    }
    let k = if largest {
        k_f.ceil() as usize
    } else {
        k_f.trunc() as usize
    };
    if largest {
        nums.sort_by(|a, b| b.total_cmp(a));
    } else {
        nums.sort_by(f64::total_cmp);
    }
    CellValue::Number(normalize_zero(nums[k - 1]))
}

#[derive(Clone, Copy)]
enum IfsOp {
    Avg,
    Max,
    Min,
}

fn fn_agg_ifs(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: IfsOp) -> CellValue {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return CellValue::Error(ExcelError::Value);
    }
    let target = match single_sheet_area(args[0].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return CellValue::Error(e),
    };
    let pairs = match parse_criteria_pairs(&args[1..], ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let rows = target.max_row - target.min_row + 1;
    let cols = target.max_col - target.min_col + 1;
    for (area, _) in &pairs {
        if (area.max_row - area.min_row + 1) != rows || (area.max_col - area.min_col + 1) != cols {
            return CellValue::Error(ExcelError::Value);
        }
    }
    ctx.check_area_self_cycle(
        target.sheet_indices[0],
        target.min_row,
        target.max_row,
        target.min_col,
        target.max_col,
    );
    for (area, _) in &pairs {
        ctx.check_area_self_cycle(
            area.sheet_indices[0],
            area.min_row,
            area.max_row,
            area.min_col,
            area.max_col,
        );
    }
    let ws = ctx.wb.sheet_by_index(target.sheet_indices[0]);
    let mut sum = 0.0;
    let mut count = 0u64;
    let mut best: Option<f64> = None;
    let mut err_out: Option<ExcelError> = None;
    let _ = ws.visit_range_non_empty(
        target.min_row,
        target.max_row,
        target.min_col,
        target.max_col,
        |coord, rec| {
            let dr = coord.row - target.min_row;
            let dc = coord.col - target.min_col;
            if pairs.iter().all(|(a, c)| {
                c.matches(&resolve_cell(
                    ctx,
                    a.sheet_indices[0],
                    a.min_row + dr,
                    a.min_col + dc,
                ))
            }) {
                match ctx.wb.resolve_value(&rec.value) {
                    CellValue::Number(n) => {
                        sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
                        count += 1;
                        best = Some(match (best, op) {
                            (None, _) => n,
                            (Some(cur), IfsOp::Max) => cur.max(n),
                            (Some(cur), IfsOp::Min) => cur.min(n),
                            (Some(cur), IfsOp::Avg) => cur,
                        });
                    }
                    CellValue::Error(e) => {
                        err_out = Some(e);
                        return ControlFlow::Break(());
                    }
                    _ => {}
                }
            }
            ControlFlow::Continue(())
        },
    );
    if let Some(e) = err_out {
        return CellValue::Error(e);
    }
    match op {
        IfsOp::Avg => {
            if count == 0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                match super::excel_formula_xll_calc::excel_div_f64(sum, count as f64) {
                    Ok(v) => finite_number_cell(v),
                    Err(_) => CellValue::Error(ExcelError::Num),
                }
            }
        }
        IfsOp::Max | IfsOp::Min => finite_number_cell(best.unwrap_or(0.0)),
    }
}

fn fn_stdev_var(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    sample: bool,
    stdev: bool,
) -> CellValue {
    match collect_numbers(args, ctx).and_then(|v| sample_stdev_var(&v, sample, stdev)) {
        Ok(r) => CellValue::Number(r),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_stdev_var_a(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    sample: bool,
    stdev: bool,
) -> CellValue {
    let mut nums = Vec::new();
    if let Err(e) = for_each_numeric_arg_a(args, ctx, |n| nums.push(n)) {
        return CellValue::Error(e);
    }
    match sample_stdev_var(&nums, sample, stdev) {
        Ok(r) => CellValue::Number(r),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_skew(args: &[Option<Expr>], ctx: &EvalContext<'_>, sample: bool) -> CellValue {
    if let Err(e) = reject_ref_array_args(args, ctx) {
        return CellValue::Error(e);
    }
    let nums = match collect_numbers(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_skew_f64(&nums, sample) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_kurt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if let Err(e) = reject_ref_array_args(args, ctx) {
        return CellValue::Error(e);
    }
    let nums = match collect_numbers(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_kurt_f64(&nums) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_standardize(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let mean =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sd =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sd_hi = (sd.to_bits() >> 32) as u32;
    if (sd_hi & 0xffff_0000) == 0 || (sd_hi as i32) < 0 {
        return CellValue::Error(ExcelError::Num);
    }
    let diff = super::excel_formula_xll_calc::excel_sub_f64_x87(x, mean);
    if !diff.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    match super::excel_formula_xll_calc::excel_div_f64(diff, sd) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_permut(args: &[Option<Expr>], ctx: &EvalContext<'_>, with_rep: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let k_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let res = if with_rep {
        super::excel_formula_xll_calc::excel_permutationa_f64_raw(n_f, k_f)
    } else {
        super::excel_formula_xll_calc::excel_permut_f64_raw(n_f, k_f)
    };
    match res {
        Ok(r) if r.is_finite() => CellValue::Number(r),
        _ => CellValue::Error(ExcelError::Num),
    }
}

fn fn_fisher(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_fisher_f64(x) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_fisherinv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let y =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_fisherinv_f64(y) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_phi(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_norm_s_pdf_f64(x) {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_gauss(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let z =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_gauss_f64(z) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_percentile(args: &[Option<Expr>], ctx: &EvalContext<'_>, inc: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let nums = match eval_array_numbers(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let k =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let r = if inc {
        percentile_inc(&nums, k)
    } else {
        percentile_exc(&nums, k)
    };
    match r {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_quartile(args: &[Option<Expr>], ctx: &EvalContext<'_>, inc: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let nums = match eval_array_numbers(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let q_raw =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !q_raw.is_finite() || q_raw < 0.0 {
        return CellValue::Error(ExcelError::Num);
    }
    let q = match f64_to_i64_finite(q_raw) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let valid = if inc {
        (0..=4).contains(&q)
    } else {
        (1..=3).contains(&q)
    };
    if !valid {
        return CellValue::Error(ExcelError::Num);
    }
    let p = (q as f64) / 4.0;
    let r = if inc {
        percentile_inc(&nums, p)
    } else {
        percentile_exc(&nums, p)
    };
    match r {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_percentrank(args: &[Option<Expr>], ctx: &EvalContext<'_>, inc: bool) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let mut nums = match eval_array_numbers(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig = match super::eval::eval_opt_arg_scalar(args.get(2).and_then(|o| o.as_ref()), ctx) {
        Some(sv) => {
            match coerce_to_number_in_epoch(&sv, ctx.date_1904()).and_then(f64_to_i64_finite) {
                Ok(v) => v,
                Err(e) => return CellValue::Error(e),
            }
        }
        None => 3,
    };
    if nums.is_empty() || sig < 1 {
        return CellValue::Error(ExcelError::Num);
    }
    nums.sort_by(f64::total_cmp);
    let n = nums.len();
    if x < nums[0] || x > nums[n - 1] {
        return CellValue::Error(ExcelError::Na);
    }
    let raw = if n == 1 {
        // `0x0148319b`: single matching element returns 1.0 for BOTH `.INC` and `.EXC`
        1.0
    } else {
        let mut exact_idx = None;
        for (i, &val) in nums.iter().enumerate() {
            if val == x {
                exact_idx = Some(i);
                break;
            }
        }
        if let Some(i) = exact_idx {
            if inc {
                (i as f64) / ((n - 1) as f64)
            } else {
                ((i + 1) as f64) / ((n + 1) as f64)
            }
        } else {
            let hi = nums.partition_point(|&v| v < x);
            let lo = hi - 1;
            let span = nums[hi] - nums[lo];
            if !span.is_finite() || span == 0.0 {
                return CellValue::Error(ExcelError::Div0);
            }
            let diff = x - nums[lo];
            if !diff.is_finite() {
                return CellValue::Error(ExcelError::Num);
            }
            let frac = diff / span;
            if !frac.is_finite() {
                return CellValue::Error(ExcelError::Div0);
            }
            if inc {
                ((lo as f64) + frac) / ((n - 1) as f64)
            } else {
                (((lo + 1) as f64) + frac) / ((n + 1) as f64)
            }
        }
    };
    match super::excel_formula_xll_calc::excel_percentrank_round_f64(raw, sig) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_rank(args: &[Option<Expr>], ctx: &EvalContext<'_>, avg: bool) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let mut nums = match eval_array_numbers(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let ascending = match opt_num_arg_missing(args, 2, ctx, 0.0) {
        Ok(v) => v != 0.0,
        Err(e) => return CellValue::Error(e),
    };
    if ascending {
        nums.sort_by(f64::total_cmp);
    } else {
        nums.sort_by(|a, b| b.total_cmp(a));
    }
    let mut matches = Vec::new();
    for (i, &val) in nums.iter().enumerate() {
        if val == x {
            matches.push((i + 1) as f64);
        }
    }
    if matches.is_empty() {
        CellValue::Error(ExcelError::Na)
    } else if avg {
        CellValue::Number(matches.iter().sum::<f64>() / matches.len() as f64)
    } else {
        CellValue::Number(matches[0])
    }
}

fn eval_frequency_bins(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Result<Vec<f64>, ExcelError> {
    let Some(expr) = arg else {
        return Ok(Vec::new());
    };
    let mut out = Vec::new();
    match eval_expr(expr, ctx) {
        EvalValue::Missing => {}
        EvalValue::Scalar(CellValue::Number(n)) => out.push(n),
        EvalValue::Scalar(CellValue::Error(e)) => return Err(e),
        EvalValue::Scalar(_) => {}
        EvalValue::Array(rows) => {
            // Excel 16 `FREQUENCY` ignores errors/text/bools/blanks inside `bins_array`.
            for row in rows {
                for cell in row {
                    if let CellValue::Number(n) = cell {
                        out.push(n);
                    }
                }
            }
        }
        EvalValue::Ref(r) => {
            for area in r.areas {
                for &s_idx in &area.sheet_indices {
                    let ws = ctx.wb.sheet_by_index(s_idx);
                    let _ = ws.visit_range_non_empty(
                        area.min_row,
                        area.max_row,
                        area.min_col,
                        area.max_col,
                        |_, rec| {
                            if let CellValue::Number(n) = ctx.wb.resolve_value(&rec.value) {
                                out.push(n);
                            }
                            ControlFlow::<()>::Continue(())
                        },
                    );
                }
            }
        }
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => return Err(ExcelError::Value),
    }
    Ok(out)
}

fn fn_frequency(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let data = match eval_array_numbers(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let mut bins = match eval_frequency_bins(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    // Excel 16 `FREQUENCY` with zero numeric bins uses a single implicit bin `[0.0]`,
    // spilling a 2x1 column `[count(x <= 0.0); count(x > 0.0)]`.
    if bins.is_empty() {
        bins.push(0.0);
    }
    let mut sorted_bins: Vec<(usize, f64)> = bins.iter().copied().enumerate().collect();
    sorted_bins.sort_by(|a, b| a.1.total_cmp(&b.1));

    let mut counts = vec![0usize; bins.len() + 1];
    for val in data {
        let mut placed = false;
        for &(orig_idx, edge) in &sorted_bins {
            if val <= edge {
                counts[orig_idx] += 1;
                placed = true;
                break;
            }
        }
        if !placed {
            counts[bins.len()] += 1;
        }
    }
    EvalValue::Array(
        counts
            .into_iter()
            .map(|c| vec![CellValue::Number(c as f64)])
            .collect(),
    )
}

fn fn_prob(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let (xs, ps) = match collect_paired_numbers(args[0].as_ref(), args[1].as_ref(), ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let lo =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let hi = match super::eval::eval_opt_arg_scalar(args.get(3).and_then(|o| o.as_ref()), ctx) {
        Some(sv) => match coerce_to_number_in_epoch(&sv, ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        },
        None => lo,
    };
    // Exact `0x0145c255..0x0145c2b3` & `0x00ce7826..0x00ce7846` & P61-T06: Excel 16 sums
    // `prob_range` via x87 PC=64 and checks ONLY `excel_norm_15_sig_fig(sum_p) == 1.0` without
    // rejecting individual negative or `> 1` elements.
    let mut sum_p = 0.0_f64;
    for &p in &ps {
        if !p.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        sum_p = super::excel_formula_xll_calc::excel_add_f64_x87(sum_p, p);
    }
    if super::excel_formula_xll_calc::excel_norm_15_sig_fig(sum_p) != 1.0 {
        return CellValue::Error(ExcelError::Num);
    }
    let mut ans = 0.0_f64;
    for (&x, &p) in xs.iter().zip(ps.iter()) {
        if x >= lo && x <= hi {
            ans = super::excel_formula_xll_calc::excel_add_f64_x87(ans, p);
        }
    }
    CellValue::Number(normalize_zero(ans))
}

// ============================================================================
// Bivariate, OLS Regression, & Holt-Winters ETS
// ============================================================================

#[derive(Clone, Copy)]
enum BivarOp {
    Correl,
    Rsq,
    Slope,
    Intercept,
    Steyx,
}

fn fn_covar(args: &[Option<Expr>], ctx: &EvalContext<'_>, sample: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let (ys, xs) = match collect_paired_numbers(args[0].as_ref(), args[1].as_ref(), ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let n = ys.len();
    if (sample && n < 2) || n == 0 {
        return CellValue::Error(ExcelError::Div0);
    }
    let nf = n as f64;
    let my = match super::excel_formula_xll_calc::excel_div_subflush(ys.iter().sum::<f64>(), nf) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let mx = match super::excel_formula_xll_calc::excel_div_subflush(xs.iter().sum::<f64>(), nf) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let sxy: f64 = ys
        .iter()
        .zip(&xs)
        .map(|(&y, &x)| super::excel_formula_xll_calc::excel_mul_subflush(y - my, x - mx))
        .sum();
    let denom = if sample { nf - 1.0 } else { nf };
    match super::excel_formula_xll_calc::excel_div_subflush(sxy, denom) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_bivar(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: BivarOp) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let (ys, xs) = match collect_paired_numbers(args[0].as_ref(), args[1].as_ref(), ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let n = ys.len();
    if matches!(op, BivarOp::Steyx) && n < 3 {
        return CellValue::Error(ExcelError::Div0);
    }
    let nf = n as f64;
    let my = match super::excel_formula_xll_calc::excel_div_subflush(ys.iter().sum::<f64>(), nf) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let mx = match super::excel_formula_xll_calc::excel_div_subflush(xs.iter().sum::<f64>(), nf) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    if !my.is_finite() || !mx.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let mut sxx = 0.0;
    let mut syy = 0.0;
    let mut sxy = 0.0;
    for (&y, &x) in ys.iter().zip(&xs) {
        let dx = x - mx;
        let dy = y - my;
        sxx += super::excel_formula_xll_calc::excel_mul_subflush(dx, dx);
        syy += super::excel_formula_xll_calc::excel_mul_subflush(dy, dy);
        sxy += super::excel_formula_xll_calc::excel_mul_subflush(dx, dy);
    }
    match op {
        BivarOp::Slope => {
            if !sxx.is_finite() || !sxy.is_finite() {
                CellValue::Error(ExcelError::Num)
            } else {
                match super::excel_formula_xll_calc::excel_div_subflush(sxy, sxx) {
                    Ok(v) => finite_number_cell(v),
                    Err(e) => CellValue::Error(map_calc_err_stat(e)),
                }
            }
        }
        BivarOp::Intercept => {
            if !sxx.is_finite() || !sxy.is_finite() {
                CellValue::Error(ExcelError::Num)
            } else {
                let b = match super::excel_formula_xll_calc::excel_div_subflush(sxy, sxx) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(map_calc_err_stat(e)),
                };
                finite_number_cell(my - super::excel_formula_xll_calc::excel_mul_subflush(b, mx))
            }
        }
        BivarOp::Correl => {
            match super::excel_formula_xll_calc::excel_bivar_correl_rsq_f64(&ys, &xs, false) {
                Ok(v) => CellValue::Number(v),
                Err(e) => CellValue::Error(map_calc_err_stat(e)),
            }
        }
        BivarOp::Rsq => {
            match super::excel_formula_xll_calc::excel_bivar_correl_rsq_f64(&ys, &xs, true) {
                Ok(v) => CellValue::Number(v),
                Err(e) => CellValue::Error(map_calc_err_stat(e)),
            }
        }
        BivarOp::Steyx => {
            if !sxx.is_finite() || !syy.is_finite() || !sxy.is_finite() {
                CellValue::Error(ExcelError::Num)
            } else {
                let sxy2 = super::excel_formula_xll_calc::excel_mul_subflush(sxy, sxy);
                let proj = match super::excel_formula_xll_calc::excel_div_subflush(sxy2, sxx) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(map_calc_err_stat(e)),
                };
                let raw_ss = syy - proj;
                if !raw_ss.is_finite() {
                    return CellValue::Error(ExcelError::Num);
                }
                let ss_res = raw_ss.max(0.0);
                match super::excel_formula_xll_calc::excel_div_subflush(ss_res, nf - 2.0) {
                    Ok(v) => finite_number_cell(v.sqrt()),
                    Err(e) => CellValue::Error(map_calc_err_stat(e)),
                }
            }
        }
    }
}

fn fn_forecast_linear(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let x_new =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let (ys, xs) = match collect_paired_numbers(args[1].as_ref(), args[2].as_ref(), ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let nf = ys.len() as f64;
    let my = match super::excel_formula_xll_calc::excel_div_subflush(ys.iter().sum::<f64>(), nf) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let mx = match super::excel_formula_xll_calc::excel_div_subflush(xs.iter().sum::<f64>(), nf) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    if !my.is_finite() || !mx.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let mut sxx = 0.0;
    let mut sxy = 0.0;
    for (&y, &x) in ys.iter().zip(&xs) {
        let dx = x - mx;
        let dy = y - my;
        sxx += super::excel_formula_xll_calc::excel_mul_subflush(dx, dx);
        sxy += super::excel_formula_xll_calc::excel_mul_subflush(dx, dy);
    }
    if !sxx.is_finite() || !sxy.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let slope = match super::excel_formula_xll_calc::excel_div_subflush(sxy, sxx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    let intercept = my - super::excel_formula_xll_calc::excel_mul_subflush(slope, mx);
    let term = super::excel_formula_xll_calc::excel_mul_subflush(slope, x_new);
    finite_number_cell(intercept + term)
}

fn inspect_reg_shape_with_ctx(
    ev: &EvalValue,
    ctx: &EvalContext<'_>,
) -> Result<(usize, usize), ExcelError> {
    // P55-T02 & P57-T04D (`EXCEL.EXE 20468` `0x014520e6`, `rgfn_desc 0x02cd1b80`,
    // `ev_fd7533d7600abaf9f906edf5000b4f09a3c147185b31a3fd798f553bd8d21f85`,
    // `ev_d5bbe923435d90e2d3cb4ce50cd9f9134b80ab4b30b0a53c12185938bf7f2d6d`):
    // Multi-area unions (`(K1:K6,K7:K12)`) return `#REF!`, while 3D refs (`Sheet1:Sheet2!...`)
    // and missing-sheet refs (`NoSheet!...`) return `#VALUE!` (and missing single-sheet refs
    // materialize the workbook's external-sheet cache block).
    match ev {
        EvalValue::Ref(r) => {
            if r.areas.len() > 1 {
                return Err(ExcelError::Ref);
            }
            let Some(a) = r.areas.first() else {
                return Err(ExcelError::Value);
            };
            if a.sheet_indices.len() != 1 {
                if a.sheet_indices.is_empty() {
                    if let Some(ref mk) = a.missing_sheet_key {
                        ctx.wb.mark_missing_sheet_materialized(mk);
                    }
                }
                return Err(ExcelError::Value);
            }
            Ok((
                (a.max_row - a.min_row + 1) as usize,
                (a.max_col - a.min_col + 1) as usize,
            ))
        }
        EvalValue::Array(rows) => {
            if rows.is_empty() || rows[0].is_empty() {
                Err(ExcelError::Value)
            } else {
                Ok((rows.len(), rows[0].len()))
            }
        }
        EvalValue::Scalar(CellValue::Error(e)) => Err(*e),
        EvalValue::Scalar(_) => Ok((1, 1)),
        EvalValue::Missing | EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            Err(ExcelError::Value)
        }
    }
}

fn check_known_x_shape(yr: usize, yc: usize, xr: usize, xc: usize) -> Result<(), ExcelError> {
    if yr > 1 && yc > 1 {
        if xr != yr || xc != yc {
            return Err(ExcelError::Ref);
        }
    } else if yr == 1 && yc > 1 {
        if xc != yc {
            return Err(ExcelError::Ref);
        }
    } else if yc == 1 && yr > 1 {
        if xr != yr {
            return Err(ExcelError::Ref);
        }
    } else if xr != 1 && xc != 1 {
        return Err(ExcelError::Ref);
    }
    Ok(())
}

fn parse_num_grid_val(ev: EvalValue, ctx: &EvalContext<'_>) -> Result<Vec<Vec<f64>>, ExcelError> {
    let _ = inspect_reg_shape_with_ctx(&ev, ctx)?;
    let raw = eval_to_array_grid(ev, ctx)?;
    if raw.is_empty() || raw[0].is_empty() {
        return Err(ExcelError::Value);
    }
    let mut out = Vec::with_capacity(raw.len());
    for row in raw {
        let mut r = Vec::with_capacity(row.len());
        for cell in row {
            // P57-T02A (`EXCEL.EXE 20468` `0x014520e6`): errors read out of `Ref` cells or
            // `Array` elements in `known_y`/`known_x`/`new_x` collapse to `#VALUE!`, whereas
            // direct scalar error arguments already propagated in `pre_eval_reg_arg`.
            match cell {
                CellValue::Number(n) if n.is_finite() => r.push(n),
                _ => return Err(ExcelError::Value),
            }
        }
        out.push(r);
    }
    Ok(out)
}

enum RegBoolArg {
    Scalar(bool),
    Array(Vec<Vec<Result<bool, ExcelError>>>),
}

fn pre_eval_opt_bool_reg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Option<EvalValue>, ExcelError> {
    let Some(expr) = arg else {
        return Ok(None);
    };
    if ctx.is_arg_omitted(Some(expr)) {
        return Ok(None);
    }
    let ev = eval_expr(expr, ctx);
    match ev {
        EvalValue::Missing => Ok(None),
        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
        // P60-T01A: Direct scalar text arguments on `const`/`stats` (e.g. `"bad60"`, `""`)
        // coerce via `rgfn` pre-call bool conversion BEFORE `known_x` shape `#REF!`, while
        // worksheet `Ref` cells remain deferred until after `check_known_x_shape`.
        EvalValue::Scalar(v @ CellValue::Text(_)) => Ok(Some(EvalValue::Scalar(CellValue::Bool(
            coerce_to_bool(&v)?,
        )))),
        EvalValue::Ref(ref r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1) => {
            Err(ExcelError::Value)
        }
        other => Ok(Some(other)),
    }
}

fn eval_reg_bool_array(rows: Vec<Vec<CellValue>>) -> Result<RegBoolArg, ExcelError> {
    if rows.is_empty() || rows[0].is_empty() {
        return Err(ExcelError::Value);
    }
    let mut out = Vec::with_capacity(rows.len());
    for row in rows {
        let mut r_out = Vec::with_capacity(row.len());
        for cell in row {
            let v = match cell {
                CellValue::Error(e) => Err(e),
                other => coerce_to_bool(&other),
            };
            r_out.push(v);
        }
        out.push(r_out);
    }
    Ok(RegBoolArg::Array(out))
}

fn resolve_opt_bool_reg(
    ev_opt: Option<EvalValue>,
    ctx: &EvalContext<'_>,
    default: bool,
) -> Result<RegBoolArg, ExcelError> {
    let Some(ev) = ev_opt else {
        return Ok(RegBoolArg::Scalar(default));
    };
    match ev {
        EvalValue::Missing => Ok(RegBoolArg::Scalar(default)),
        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
        EvalValue::Scalar(v) => Ok(RegBoolArg::Scalar(coerce_to_bool(&v)?)),
        EvalValue::Ref(r) => {
            // P57-T02A/2B & P58-T02A (`EXCEL.EXE 20468` `0x014520e6`): multi-area/3D/missing-sheet
            // `Ref` on `const`/`stats` -> `#VALUE!`; single-area single-sheet `Ref` (even
            // multi-cell like `A7:A8`) reads its top-left cell and collapses any worksheet cell
            // error to `#VALUE!` AFTER `known_y`/`known_x` multi-area `#REF!` checks.
            if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                if let Some(a) = r.areas.first() {
                    if a.sheet_indices.is_empty() {
                        if let Some(ref mk) = a.missing_sheet_key {
                            ctx.wb.mark_missing_sheet_materialized(mk);
                        }
                    }
                }
                return Err(ExcelError::Value);
            }
            let a = &r.areas[0];
            let top_left = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
            if matches!(top_left, CellValue::Error(_)) {
                return Err(ExcelError::Value);
            }
            Ok(RegBoolArg::Scalar(coerce_to_bool(&top_left)?))
        }
        EvalValue::Array(rows) => eval_reg_bool_array(rows),
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => Err(ExcelError::Value),
    }
}

pub(crate) struct OlsSolution {
    pub(crate) betas: Vec<f64>, // [b_1, ..., b_p, intercept] (or intercept=0 if !with_const)
    pub(crate) se_betas: Vec<f64>,
    pub(crate) r2: f64,
    pub(crate) sey: f64,
    pub(crate) f_stat: Option<f64>,
    pub(crate) df: f64,
    pub(crate) ss_reg: f64,
    pub(crate) ss_res: f64,
}

/// Mean-centered Householder QR OLS solver matching `EXCEL.EXE` `LinestMean` (`0x01451dc0`),
/// `LinestQR` (`0x01452100`), and `LinestBackSub` (`0x01453643`).
pub(crate) fn solve_ols(
    ys: &[f64],
    xs_rows: &[Vec<f64>],
    with_const: bool,
) -> Result<OlsSolution, ExcelError> {
    use super::excel_formula_xll_calc::{
        excel_x87_add_ovf0 as xadd, excel_x87_div_ovf0 as xdiv, excel_x87_mul_ovf0 as xmul,
    };
    let n = ys.len();
    let p = xs_rows.first().map_or(0, Vec::len);
    if n == 0 || p == 0 {
        return Err(ExcelError::Value);
    }
    let nf = n as f64;
    let mut mean_x = vec![0.0_f64; p];
    let mut mean_y = 0.0_f64;
    if with_const {
        let mut sy = 0.0_f64;
        for &y in ys {
            sy = xadd(y, sy);
        }
        mean_y = xdiv(sy, nf);
        for (c, mx) in mean_x.iter_mut().enumerate() {
            let mut sx = 0.0_f64;
            for row in xs_rows {
                sx = xadd(row[c], sx);
            }
            *mx = xdiv(sx, nf);
        }
    }

    // Exact EXCEL.EXE LinestQR (0x014514c6 / 0x01452100 / 0x01453643):
    // Augmented matrix `[X - mean_x, 1.0 (if with_const), y - mean_y]` with column pivoting
    // (const column forced first on step 0) and x87 PC=64 Householder reflections.
    let k_cols = p + usize::from(with_const);
    let tot_cols = k_cols + 1;
    let mut a = vec![vec![0.0_f64; tot_cols]; n];
    for r in 0..n {
        for c in 0..p {
            a[r][c] = if with_const {
                xadd(xs_rows[r][c], -mean_x[c])
            } else {
                xs_rows[r][c]
            };
        }
        if with_const {
            a[r][p] = 1.0;
        }
        a[r][k_cols] = if with_const {
            xadd(ys[r], -mean_y)
        } else {
            ys[r]
        };
    }

    let mut orig_norms = vec![0.0_f64; k_cols];
    for (j, onorm) in orig_norms.iter_mut().enumerate() {
        let mut s = 0.0_f64;
        for row in &a {
            s = xadd(xmul(row[j], row[j]), s);
        }
        *onorm = s;
    }

    // P57-T02E (`EXCEL.EXE 20468` `0x01452fcf..0x01453f3a`): maintain live downdated column norms
    // `cur_norms` alongside `orig_norms` so pivot tie-breaking at `k > 0` matches Excel's exact
    // LINPACK norm downdate `cur_norms[j] = xadd(-xmul(a[k][j], a[k][j]), cur_norms[j])`.
    let mut cur_norms = orig_norms.clone();
    let mut perm: Vec<usize> = (0..k_cols).collect();
    let cols_lim = k_cols.min(n);
    let mut active_k = 0usize;
    let tol_scale = f64::from_bits(0x3d60_0000_0000_0000); // 0x0305d108 = 2^-41

    for k in 0..cols_lim {
        // P59-T01A (`EXCEL.EXE 20468` `LinestQR` `0x01452f60..0x01453118`
        // `ev_6cb7b8ab09a440c894d9cddb5b26974f0f004d762c28a52781e7bddf7f79c4b7`,
        // `0x02d55998` `ev_f2f0efe7db6d6794404ccd21a6887c323af94714dbe0c4f8157dd9869297fd3c`,
        // `0x01451f07..0x014520df` `ev_fbde8cb4fd0510fac0cdfe2c65190ffdd20e5e5b4c7b678158000780af607579`,
        // `0x01453ef8..0x01453f9c` `ev_e8022115e2ec3206ad8f71534dbb2185d659194e454d7cbad31b1e450583fc03`):
        // Initialize pivot search with `best_j = k`, `best_n2 = 0.0`, and scan `j in k..k_cols`:
        // - Update `(best_j, best_n2)` strictly on `cur_norms[j] > best_n2` (so an all-zero
        //   column with `cur_norms == 0.0` never overtakes a negative downdated column at `k`).
        // - Mirror `0x01451f07(&orig_norms[j], 2^-41, &cur_norms[j])`: a column survives iff
        //   `!(xmul(tol_scale, orig_norms[j]) > cur_norms[j])` (all-zero `0.0 == 0.0` survives);
        //   if no remaining column survives, terminate QR (`0x01453114: je 0x1453f96`).
        let piv = if k == 0 && with_const {
            p
        } else {
            let mut best_j = k;
            let mut best_n2 = 0.0_f64;
            let mut any_col_survived = false;
            for j in k..k_cols {
                let n2 = cur_norms[j];
                if n2 > best_n2 {
                    best_n2 = n2;
                    best_j = j;
                }
                if xmul(tol_scale, orig_norms[j]).partial_cmp(&n2)
                    != Some(std::cmp::Ordering::Greater)
                {
                    any_col_survived = true;
                }
            }
            if !any_col_survived {
                break;
            }
            best_j
        };
        if piv != k {
            perm.swap(k, piv);
            orig_norms.swap(k, piv);
            cur_norms.swap(k, piv);
            for row in &mut a {
                row.swap(k, piv);
            }
        }
        let mut s_all = 0.0_f64;
        let mut s_tail = 0.0_f64;
        for (r, row) in a.iter().enumerate().skip(k) {
            let sq = xmul(row[k], row[k]);
            s_all = xadd(sq, s_all);
            if r > k {
                s_tail = xadd(sq, s_tail);
            }
        }
        let norm = s_all.sqrt();
        let sigma = if a[k][k] > 0.0 { -norm } else { norm };
        let v0 = xadd(-sigma, a[k][k]);
        let denom = xadd(xmul(v0, v0), s_tail);
        let thresh = xmul(tol_scale, orig_norms[k]);
        // P58-T02B & P59-T01A (`EXCEL.EXE 20468` `0x01451f07` `ev_1678dd78cf61abfe4f406eeb62ae9c793eb9baf4730a42def2500b26ba2aaa46`,
        // `0x0145374f..0x014537bd` `ev_dd483cc53100e73253384fb7ba6dcddfd1cd7745eb6df38e47b97cd11d51f0c4`):
        // Strict `>` test against Householder denominator `denom = v0^2 + s_tail` (`thresh > denom`,
        // i.e. `denom < thresh`) so an all-zero column (`orig_norms[k] == 0.0`, `denom == 0.0`,
        // `0.0 < 0.0 == false`) advances `active_k` (consuming 1 `df` with `a[k][k] = 0.0`), while
        // near-collinear/constant columns with `orig_norms[k] > 0.0` terminate the QR loop.
        if denom < thresh {
            break;
        }
        active_k = k + 1;
        if denom == 0.0 {
            a[k][k] = 0.0;
            for row in a.iter_mut().skip(k + 1) {
                row[k] = 0.0;
            }
            continue;
        }
        let mut v = vec![0.0_f64; n];
        v[k] = v0;
        for r in (k + 1)..n {
            v[r] = a[r][k];
        }
        a[k][k] = sigma;
        for row in a.iter_mut().skip(k + 1) {
            row[k] = 0.0;
        }
        let mut dots = vec![0.0_f64; tot_cols - (k + 1)];
        for (d, &val) in dots.iter_mut().zip(&a[k][(k + 1)..tot_cols]) {
            *d = xmul(v0, val);
        }
        for (&vr, row) in v[(k + 1)..n].iter().zip(&a[(k + 1)..n]) {
            for (d, &val) in dots.iter_mut().zip(&row[(k + 1)..tot_cols]) {
                *d = xadd(xmul(vr, val), *d);
            }
        }
        let gammas: Vec<f64> = dots
            .iter()
            .map(|&dot| xdiv(xmul(2.0, dot), denom))
            .collect();
        for (&vr, row) in v[k..n].iter().zip(&mut a[k..n]) {
            for (dst, &gamma) in row[(k + 1)..tot_cols].iter_mut().zip(&gammas) {
                *dst = xadd(-xmul(gamma, vr), *dst);
            }
        }
        for (j, cn) in cur_norms.iter_mut().enumerate().take(k_cols).skip(k + 1) {
            let rkj = a[k][j];
            *cn = xadd(-xmul(rkj, rkj), *cn);
        }
    }

    // Back-substitution on active upper-triangular R (`active_k x active_k`, 0x01453725..0x01453810)
    let mut beta_p = vec![0.0_f64; k_cols];
    for i in (0..active_k).rev() {
        if a[i][i] == 0.0 {
            beta_p[i] = 0.0;
            continue;
        }
        let mut acc = 0.0_f64;
        for j in ((i + 1)..active_k).rev() {
            acc = xadd(xmul(beta_p[j], a[i][j]), acc);
        }
        beta_p[i] = xdiv(xadd(a[i][k_cols], -acc), a[i][i]);
    }

    let mut inv_perm = vec![0usize; k_cols];
    for (pos, &orig) in perm.iter().enumerate() {
        inv_perm[orig] = pos;
    }
    let mut sol = vec![0.0_f64; p];
    let mut active_slopes = 0usize;
    for c in 0..p {
        let pos = inv_perm[c];
        if pos < active_k {
            sol[c] = beta_p[pos];
            active_slopes += 1;
        }
    }
    let intercept = if with_const {
        let mut s = mean_y;
        for c in 0..p {
            s = xadd(-xmul(sol[c], mean_x[c]), s);
        }
        s
    } else {
        0.0
    };

    // Exact EXCEL.EXE `0x01453376..0x014536d5`: QR residual tail `sum_{r=active_k..n} (Q^T y)[r]^2`
    // and x87 PC=64 `ss_total`, `ss_reg`, `r2`, `sey`, `f_stat`.
    let mut ss_res = 0.0_f64;
    for row in a.iter().skip(active_k) {
        ss_res = xadd(xmul(row[k_cols], row[k_cols]), ss_res);
    }

    let mut ss_total = 0.0_f64;
    for &y in ys {
        let d = if with_const { xadd(y, -mean_y) } else { y };
        ss_total = xadd(xmul(d, d), ss_total);
    }
    let ss_reg = xadd(ss_total, -ss_res).max(0.0);
    let r2 = if ss_total == 0.0 {
        1.0
    } else {
        xdiv(ss_reg, ss_total).clamp(0.0, 1.0)
    };
    let active_rank = active_k;
    let df_num = active_slopes as f64;
    let df = (n as isize - active_rank as isize).max(0) as f64;
    let exact_fit = ss_res == 0.0;
    let ss_res_clean = if exact_fit { 0.0 } else { ss_res };
    let sey = if df > 0.0 {
        xdiv(ss_res_clean, df).sqrt()
    } else {
        0.0
    };
    let f_stat = if df > 0.0 && df_num > 0.0 && !exact_fit {
        let f_val = xdiv(xdiv(ss_reg, df_num), xdiv(ss_res_clean, df));
        f_val.is_finite().then_some(f_val)
    } else {
        None
    };

    // Standard errors via R^(-1) in permuted active basis (0x014538c3..0x01453fd2)
    let mut se_slopes = vec![0.0_f64; p];
    let mut se_intercept = 0.0_f64;
    if df > 0.0 && active_k > 0 {
        let mut r_inv = vec![vec![0.0_f64; active_k]; active_k];
        for i in (0..active_k).rev() {
            for j in (i..active_k).rev() {
                let mut s = if i == j { 1.0 } else { 0.0 };
                for m in (i + 1)..=j {
                    s = xadd(-xmul(a[i][m], r_inv[m][j]), s);
                }
                r_inv[i][j] = if a[i][i] == 0.0 {
                    0.0
                } else {
                    xdiv(s, a[i][i])
                };
            }
        }
        // Unpermuted scaled covariance matrix C = (R^{-1} R^{-T}) * ss_res / df (`0x01453a50..0x01453be5`)
        let mut cov = vec![vec![0.0_f64; k_cols]; k_cols];
        for i in 0..active_k {
            let oi = perm[i];
            for j in 0..active_k {
                let oj = perm[j];
                let mut s = 0.0_f64;
                for (&rim, &rjm) in r_inv[i].iter().zip(&r_inv[j]) {
                    s = xadd(xmul(rim, rjm), s);
                }
                cov[oi][oj] = xdiv(xmul(s, ss_res_clean), df);
            }
        }
        // `0x01453c05..0x01453c3b`: `sqrt(cov[c][c])`
        for c in 0..p {
            se_slopes[c] = cov[c][c].max(0.0).sqrt();
        }
        if with_const {
            // `0x01453c69..0x01453fd2`: accumulate directly into scaled `cov[p][p]` in exact
            // 3-loop order (diagonal, 2*upper-triangle, -2*cross-with-const), then `sqrt(cov[p][p])`.
            let mut v = cov[p][p];
            for i in 0..p {
                v = xadd(xmul(xmul(mean_x[i], mean_x[i]), cov[i][i]), v);
            }
            for i in 0..p {
                for j in (i + 1)..p {
                    v = xadd(xmul(xmul(xmul(2.0, mean_x[i]), mean_x[j]), cov[i][j]), v);
                }
            }
            for i in 0..p {
                v = xadd(xmul(xmul(-2.0, mean_x[i]), cov[i][p]), v);
            }
            se_intercept = v.max(0.0).sqrt();
        }
    }

    // Reverse slope order for Excel LINEST output: [b_p, ..., b_1, intercept]
    let mut betas = Vec::with_capacity(p + 1);
    let mut se_betas = Vec::with_capacity(p + 1);
    for c in (0..p).rev() {
        betas.push(sol[c]);
        se_betas.push(se_slopes[c]);
    }
    betas.push(intercept);
    se_betas.push(se_intercept);

    let ss_res = ss_res_clean;
    Ok(OlsSolution {
        betas,
        se_betas,
        r2,
        sey,
        f_stat,
        df,
        ss_reg,
        ss_res,
    })
}

type PreparedRegression = (Vec<f64>, Vec<Vec<f64>>, bool);

fn prepare_regression_inputs(
    known_y: Vec<Vec<f64>>,
    known_x: Option<Vec<Vec<f64>>>,
    is_log: bool,
) -> Result<PreparedRegression, ExcelError> {
    let yr = known_y.len();
    let yc = known_y[0].len();
    if yr > 1 && yc > 1 {
        // 2D known_y implies single simple-linear sequence matching shape
        let ys_raw: Vec<f64> = known_y.into_iter().flatten().collect();
        let ys: Vec<f64> = if is_log {
            let mut out = Vec::with_capacity(ys_raw.len());
            for v in ys_raw {
                if v <= 0.0 {
                    return Err(ExcelError::Num);
                }
                out.push(
                    super::excel_formula_xll_calc::excel_ln_f64(v).map_err(map_calc_err_stat)?,
                );
            }
            out
        } else {
            ys_raw
        };
        let xs: Vec<Vec<f64>> = match known_x {
            Some(gx) => {
                if gx.len() != yr || gx[0].len() != yc {
                    return Err(ExcelError::Ref);
                }
                gx.into_iter().flatten().map(|x| vec![x]).collect()
            }
            None => (1..=ys.len()).map(|i| vec![i as f64]).collect(),
        };
        return Ok((ys, xs, false));
    }

    let is_row_y = yr == 1 && yc >= 1;
    let ys_raw: Vec<f64> = known_y.into_iter().flatten().collect();
    let n = ys_raw.len();
    let ys: Vec<f64> = if is_log {
        let mut out = Vec::with_capacity(ys_raw.len());
        for v in ys_raw {
            if v <= 0.0 {
                return Err(ExcelError::Num);
            }
            out.push(super::excel_formula_xll_calc::excel_ln_f64(v).map_err(map_calc_err_stat)?);
        }
        out
    } else {
        ys_raw
    };

    let xs_rows = match known_x {
        None => (1..=n).map(|i| vec![i as f64]).collect(),
        Some(gx) => {
            let xr = gx.len();
            let xc = gx[0].len();
            if is_row_y {
                if xc != n {
                    return Err(ExcelError::Ref);
                }
                (0..n)
                    .map(|c| (0..xr).map(|r| gx[r][c]).collect())
                    .collect()
            } else {
                if xr != n {
                    return Err(ExcelError::Ref);
                }
                gx
            }
        }
    };
    Ok((ys, xs_rows, is_row_y))
}

fn pre_eval_reg_arg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Option<EvalValue>, ExcelError> {
    let Some(expr) = arg else {
        return Ok(None);
    };
    if ctx.is_arg_omitted(Some(expr)) {
        return Ok(None);
    }
    let ev = eval_expr(expr, ctx);
    match &ev {
        EvalValue::Missing => Ok(None),
        EvalValue::Scalar(CellValue::Error(e)) => Err(*e),
        EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1) => {
            Err(ExcelError::Value)
        }
        _ => Ok(Some(ev)),
    }
}

fn eval_single_linest_logest(
    ys: &[f64],
    xs_rows: &[Vec<f64>],
    with_const: bool,
    stats: bool,
    is_log: bool,
) -> EvalValue {
    let sol = match solve_ols(ys, xs_rows, with_const) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let cols = sol.betas.len();
    let row0: Vec<CellValue> = sol
        .betas
        .iter()
        .map(|&b| {
            if is_log {
                match super::excel_formula_xll_calc::excel_exp_f64(b) {
                    Ok(v) => finite_number_cell(v),
                    Err(e) => CellValue::Error(map_calc_err_stat(e)),
                }
            } else {
                finite_number_cell(b)
            }
        })
        .collect();
    if !stats {
        return EvalValue::Array(vec![row0]);
    }
    let mut row1: Vec<CellValue> = sol
        .se_betas
        .iter()
        .map(|&se| finite_number_cell(se))
        .collect();
    if !with_const && cols > 0 {
        // `0x01454122`: intercept standard error cell emits `#N/A` when `const = FALSE`
        row1[cols - 1] = CellValue::Error(ExcelError::Na);
    }
    let mut row2 = vec![CellValue::Error(ExcelError::Na); cols];
    row2[0] = finite_number_cell(sol.r2);
    if cols > 1 {
        row2[1] = finite_number_cell(sol.sey);
    }
    let mut row3 = vec![CellValue::Error(ExcelError::Na); cols];
    row3[0] = match sol.f_stat {
        Some(f) => finite_number_cell(f),
        None => CellValue::Error(ExcelError::Num),
    };
    if cols > 1 {
        row3[1] = finite_number_cell(sol.df);
    }
    let mut row4 = vec![CellValue::Error(ExcelError::Na); cols];
    row4[0] = finite_number_cell(sol.ss_reg);
    if cols > 1 {
        row4[1] = finite_number_cell(sol.ss_res);
    }
    EvalValue::Array(vec![row0, row1, row2, row3, row4])
}

fn reg_eval_top_left(ev: EvalValue) -> CellValue {
    match ev {
        EvalValue::Scalar(v) => v,
        EvalValue::Array(rows) => rows
            .into_iter()
            .next()
            .and_then(|r| r.into_iter().next())
            .unwrap_or(CellValue::Error(ExcelError::Value)),
        _ => CellValue::Error(ExcelError::Value),
    }
}

fn reg_bool_dims(arg: &RegBoolArg) -> (usize, usize) {
    match arg {
        RegBoolArg::Scalar(_) => (1, 1),
        RegBoolArg::Array(rows) => (rows.len(), rows.first().map_or(0, Vec::len)),
    }
}

fn reg_bool_at(arg: &RegBoolArg, r: usize, c: usize) -> Result<bool, ExcelError> {
    match arg {
        RegBoolArg::Scalar(b) => Ok(*b),
        RegBoolArg::Array(rows) => {
            let rr = if rows.len() == 1 { 0 } else { r };
            let Some(row) = rows.get(rr) else {
                return Err(ExcelError::Na);
            };
            let cc = if row.len() == 1 { 0 } else { c };
            row.get(cc).copied().unwrap_or(Err(ExcelError::Na))
        }
    }
}

fn check_reg_multi_area(ev: &EvalValue) -> Result<(), ExcelError> {
    if let EvalValue::Ref(r) = ev {
        if r.areas.len() > 1 {
            return Err(ExcelError::Ref);
        }
    }
    Ok(())
}

fn fn_linest_logest(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_log: bool) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    // P54-T05, P55-T02, P56-T02 & P57-T02 (`EXCEL.EXE 20468` `0x014520e6`, `rgfn 0x02cc8f5c`,
    // `rgfn_desc 0x02cd1b80`,
    // `ev_fd7533d7600abaf9f906edf5000b4f09a3c147185b31a3fd798f553bd8d21f85`,
    // `ev_2ec9a68ad0fc465b13920fbb9d9100dcec3ea22c8c4456e2fe7ded46c3f2f469`,
    // `ev_d5bbe923435d90e2d3cb4ce50cd9f9134b80ab4b30b0a53c12185938bf7f2d6d`):
    // 1. Pre-evaluate all supplied args left-to-right: 3D `Ref` -> `#VALUE!`, direct scalar errors
    //    propagate first; `const`/`stats` Ref cell errors collapse to `#VALUE!`, multi-cell `Ref`
    //    reads top-left, `Array` lifts.
    // 2. Check multi-area `Ref` (`#REF!`) across `known_y` & `known_x` BEFORE missing-sheet
    //    `#VALUE!`, then validate `check_known_x_shape` (`#REF!`).
    // 3. Read `known_y` & `known_x` cells (any error/non-number cell collapses to `#VALUE!`),
    //    then `prepare_regression_inputs` (`known_y <= 0 -> #NUM!` for `LOGEST`).
    // P60-T01B & P61-T01: Evaluate all supplied arguments WITHOUT early return so an
    // `EvalValue::Array` in `const`/`stats` ALWAYS lifts the output spill shape even when another
    // scalar argument errored (`1/0`, `"bad61"`), preserving strict left-to-right per-cell error
    // precedence (`known_y` -> `known_x` -> `const[r,c]` -> `stats[r,c]` -> `base_res`).
    let ky_res = match pre_eval_reg_arg(args[0].as_ref(), ctx) {
        Ok(Some(ev)) => Ok(ev),
        Ok(None) => Err(ExcelError::Value),
        Err(e) => Err(e),
    };
    let kx_res = pre_eval_reg_arg(args.get(1).and_then(|o| o.as_ref()), ctx);
    let mut const_res = pre_eval_opt_bool_reg(args.get(2).and_then(|o| o.as_ref()), ctx);
    let mut stats_res = pre_eval_opt_bool_reg(args.get(3).and_then(|o| o.as_ref()), ctx);

    let const_arr = if matches!(const_res, Ok(Some(EvalValue::Array(_)))) {
        let Ok(Some(EvalValue::Array(rows))) = std::mem::replace(&mut const_res, Ok(None)) else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        match eval_reg_bool_array(rows) {
            Ok(a) => Some(a),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        None
    };
    let stats_arr = if matches!(stats_res, Ok(Some(EvalValue::Array(_)))) {
        let Ok(Some(EvalValue::Array(rows))) = std::mem::replace(&mut stats_res, Ok(None)) else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        match eval_reg_bool_array(rows) {
            Ok(a) => Some(a),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        None
    };

    let ky_err = ky_res.as_ref().err().copied();
    let kx_err = kx_res.as_ref().err().copied();
    let const_scalar_err = const_res.as_ref().err().copied();
    let stats_scalar_err = stats_res.as_ref().err().copied();

    type LinestBase = (Vec<f64>, Vec<Vec<f64>>, bool, bool);
    let base_res: Result<LinestBase, ExcelError> = (|| {
        let ky_ev = ky_res?;
        let kx_ev = kx_res?;
        let const_ev = const_res?;
        let stats_ev = stats_res?;
        check_reg_multi_area(&ky_ev)?;
        if let Some(ref ev) = kx_ev {
            check_reg_multi_area(ev)?;
        }
        // P59-T01B: `known_x` shape mismatch (`#REF!`) precedes `const`/`stats` worksheet `Ref`
        // cell errors (`#VALUE!`), while direct scalar errors/text on `const`/`stats` were already
        // caught above in `pre_eval_opt_bool_reg`.
        let ky_shape = inspect_reg_shape_with_ctx(&ky_ev, ctx)?;
        if let Some(ref ev) = kx_ev {
            let (xr, xc) = inspect_reg_shape_with_ctx(ev, ctx)?;
            check_known_x_shape(ky_shape.0, ky_shape.1, xr, xc)?;
        }
        let wc_base = match resolve_opt_bool_reg(const_ev, ctx, true)? {
            RegBoolArg::Scalar(b) => b,
            RegBoolArg::Array(_) => true,
        };
        let st_base = match resolve_opt_bool_reg(stats_ev, ctx, false)? {
            RegBoolArg::Scalar(b) => b,
            RegBoolArg::Array(_) => false,
        };
        let ky = parse_num_grid_val(ky_ev, ctx)?;
        let kx = match kx_ev {
            Some(ev) => Some(parse_num_grid_val(ev, ctx)?),
            None => None,
        };
        let (ys, xs_rows, _) = prepare_regression_inputs(ky, kx, is_log)?;
        Ok((ys, xs_rows, wc_base, st_base))
    })();

    if const_arr.is_none() && stats_arr.is_none() {
        return match base_res {
            Ok((ys, xs_rows, wc, st)) => eval_single_linest_logest(&ys, &xs_rows, wc, st, is_log),
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        };
    }

    let c_has_arr = const_arr.is_some();
    let s_has_arr = stats_arr.is_some();
    let c_arg = const_arr.unwrap_or(RegBoolArg::Scalar(true));
    let s_arg = stats_arr.unwrap_or(RegBoolArg::Scalar(false));
    let (cr, cc) = reg_bool_dims(&c_arg);
    let (sr, sc) = reg_bool_dims(&s_arg);
    let out_r = cr.max(sr);
    let out_c = cc.max(sc);
    let mut rows = Vec::with_capacity(out_r);
    for r in 0..out_r {
        let mut row = Vec::with_capacity(out_c);
        for c in 0..out_c {
            let cell = if let Some(e) = ky_err.or(kx_err) {
                CellValue::Error(e)
            } else {
                let c_slot = if c_has_arr {
                    Some(reg_bool_at(&c_arg, r, c))
                } else {
                    const_scalar_err.map(Err)
                };
                let s_slot = if s_has_arr {
                    Some(reg_bool_at(&s_arg, r, c))
                } else {
                    stats_scalar_err.map(Err)
                };
                match (c_slot, s_slot) {
                    (Some(Err(e)), _) => CellValue::Error(e),
                    (_, Some(Err(e))) => CellValue::Error(e),
                    (c_opt, s_opt) => match &base_res {
                        Ok((ys, xs_rows, wc_base, st_base)) => {
                            let wc = match c_opt {
                                Some(Ok(b)) => b,
                                _ => *wc_base,
                            };
                            let st = match s_opt {
                                Some(Ok(b)) => b,
                                _ => *st_base,
                            };
                            reg_eval_top_left(eval_single_linest_logest(
                                ys, xs_rows, wc, st, is_log,
                            ))
                        }
                        Err(e) => CellValue::Error(*e),
                    },
                }
            };
            row.push(cell);
        }
        rows.push(row);
    }
    EvalValue::Array(rows)
}

fn eval_single_trend_growth(
    ys: &[f64],
    xs_rows: &[Vec<f64>],
    ky_shape: (usize, usize),
    new_x: Option<&Vec<Vec<f64>>>,
    is_row_y: bool,
    with_const: bool,
    is_exp: bool,
) -> EvalValue {
    let p = xs_rows[0].len();
    let sol = match solve_ols(ys, xs_rows, with_const) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let intercept = sol.betas[p];
    let slopes: Vec<f64> = sol.betas[..p].iter().copied().rev().collect();

    let eval_point = |coords: &[f64]| -> CellValue {
        use super::excel_formula_xll_calc::{
            excel_exp_f64, excel_x87_add_ovf0 as xadd_lin, excel_x87_mul_ovf0 as xmul_lin,
            excel_x87_mul_pc64 as xmul,
        };
        if is_exp {
            // Exact EXCEL.EXE GROWTH prediction (0x014555c3..0x0145565b):
            // acc = 1.0; for each predictor j: acc = exp(x_j * slope_j) * acc;
            // if with_const: acc = exp(intercept) * acc.
            let mut acc = 1.0_f64;
            for (&c, &s) in coords.iter().zip(&slopes) {
                let e = match excel_exp_f64(xmul(c, s)) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(map_calc_err_stat(e)),
                };
                acc = xmul(e, acc);
            }
            if with_const {
                let e0 = match excel_exp_f64(intercept) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(map_calc_err_stat(e)),
                };
                acc = xmul(e0, acc);
            }
            finite_number_cell(acc)
        } else {
            let mut acc = 0.0_f64;
            for (&c, &s) in coords.iter().zip(&slopes) {
                acc = xadd_lin(xmul_lin(c, s), acc);
            }
            if with_const {
                acc = xadd_lin(intercept, acc);
            }
            finite_number_cell(acc)
        }
    };

    let Some(nx) = new_x else {
        if ky_shape.0 > 1 && ky_shape.1 > 1 {
            let mut out = Vec::with_capacity(ky_shape.0);
            let mut idx = 0usize;
            for _ in 0..ky_shape.0 {
                let mut row = Vec::with_capacity(ky_shape.1);
                for _ in 0..ky_shape.1 {
                    row.push(eval_point(&xs_rows[idx]));
                    idx += 1;
                }
                out.push(row);
            }
            return EvalValue::Array(out);
        }
        let preds: Vec<CellValue> = xs_rows.iter().map(|r| eval_point(r)).collect();
        return if is_row_y {
            EvalValue::Array(vec![preds])
        } else {
            EvalValue::Array(preds.into_iter().map(|v| vec![v]).collect())
        };
    };

    // P28-T05: With a single predictor (`p == 1`), Excel evaluates every element of `new_x`
    // regardless of orientation (`1xM`, `Mx1`, `RxC`), preserving `new_x`'s exact 2D shape.
    if p == 1 || (ky_shape.0 > 1 && ky_shape.1 > 1) {
        return EvalValue::Array(
            nx.iter()
                .map(|r| r.iter().map(|&v| eval_point(&[v])).collect())
                .collect(),
        );
    }

    if is_row_y {
        if nx.len() != p {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
        }
        let m = nx[0].len();
        let row: Vec<CellValue> = (0..m)
            .map(|c| {
                let pt: Vec<f64> = (0..p).map(|r| nx[r][c]).collect();
                eval_point(&pt)
            })
            .collect();
        EvalValue::Array(vec![row])
    } else {
        if nx[0].len() != p {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
        }
        EvalValue::Array(nx.iter().map(|pt| vec![eval_point(pt)]).collect())
    }
}

fn fn_trend_growth(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_exp: bool) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    // P54-T05, P55-T02, P56-T02 & P57-T02 (`EXCEL.EXE 20468` `0x014520e6`, `rgfn 0x02cc8f80/0x02cc8fe8`,
    // `rgfn_desc 0x02cd1b8c`):
    // 1. Pre-evaluate all supplied args left-to-right (3D -> `#VALUE!`, direct scalar errors first,
    //    `const` Ref cell errors -> `#VALUE!`, multi-cell `const` Ref reads top-left, `Array` lifts).
    // 2. Check `known_y` & `known_x` multi-area (`#REF!`) BEFORE missing-sheet (`#VALUE!`), then
    //    `check_known_x_shape` (`#REF!`).
    // 3. Read `known_y` & `known_x` cell values (any error/non-number -> `#VALUE!`).
    // 4. Call `prepare_regression_inputs` (`GROWTH` validates `known_y > 0 -> #NUM!`) BEFORE
    //    inspecting/reading `new_x` (`P57-T02D`).
    // 5. Validate `new_x` ref & predictor dimension against `known_x` (`#REF!`) BEFORE reading
    //    `new_x` cell values (`#VALUE!` on cell error/non-number).
    // P60-T01B & P61-T01: Evaluate all supplied arguments WITHOUT early return so an
    // `EvalValue::Array` in `const` ALWAYS lifts the spill shape even when another scalar
    // argument errored (`1/0`, `"bad61"`), preserving left-to-right per-cell error precedence.
    let ky_res = match pre_eval_reg_arg(args[0].as_ref(), ctx) {
        Ok(Some(ev)) => Ok(ev),
        Ok(None) => Err(ExcelError::Value),
        Err(e) => Err(e),
    };
    let kx_res = pre_eval_reg_arg(args.get(1).and_then(|o| o.as_ref()), ctx);
    let new_x_res = pre_eval_reg_arg(args.get(2).and_then(|o| o.as_ref()), ctx);
    let mut const_res = pre_eval_opt_bool_reg(args.get(3).and_then(|o| o.as_ref()), ctx);

    let const_arr = if matches!(const_res, Ok(Some(EvalValue::Array(_)))) {
        let Ok(Some(EvalValue::Array(rows))) = std::mem::replace(&mut const_res, Ok(None)) else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        match eval_reg_bool_array(rows) {
            Ok(a) => Some(a),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        None
    };

    let ky_err = ky_res.as_ref().err().copied();
    let kx_err = kx_res.as_ref().err().copied();
    let nx_err = new_x_res.as_ref().err().copied();

    type TrendBase = (
        Vec<f64>,
        Vec<Vec<f64>>,
        (usize, usize),
        Option<Vec<Vec<f64>>>,
        bool,
        bool,
    );
    let base_res: Result<TrendBase, ExcelError> = (|| {
        let ky_ev = ky_res?;
        let kx_ev = kx_res?;
        let new_x_ev = new_x_res?;
        let const_ev = const_res?;
        check_reg_multi_area(&ky_ev)?;
        if let Some(ref ev) = kx_ev {
            check_reg_multi_area(ev)?;
        }
        // P59-T01B: `known_x` shape mismatch (`#REF!`) precedes `const` worksheet `Ref` cell
        // errors (`#VALUE!`), while `new_x` shape mismatch stays after `const` &
        // `prepare_regression_inputs`.
        let ky_shape = inspect_reg_shape_with_ctx(&ky_ev, ctx)?;
        let kx_shape = if let Some(ref ev) = kx_ev {
            let (xr, xc) = inspect_reg_shape_with_ctx(ev, ctx)?;
            check_known_x_shape(ky_shape.0, ky_shape.1, xr, xc)?;
            Some((xr, xc))
        } else {
            None
        };
        let wc_base = match resolve_opt_bool_reg(const_ev, ctx, true)? {
            RegBoolArg::Scalar(b) => b,
            RegBoolArg::Array(_) => true,
        };
        let ky = parse_num_grid_val(ky_ev, ctx)?;
        let kx = match kx_ev {
            Some(ev) => Some(parse_num_grid_val(ev, ctx)?),
            None => None,
        };
        let (ys, xs_rows, is_row_y) = prepare_regression_inputs(ky, kx, is_exp)?;
        let (expected_p, expected_row_y) = match kx_shape {
            None => (1usize, ky_shape.0 == 1 && ky_shape.1 > 1),
            Some((xr, xc)) => {
                if ky_shape.0 == 1 && ky_shape.1 > 1 {
                    (xr, true)
                } else if ky_shape.1 == 1 && ky_shape.0 > 1 {
                    (xc, false)
                } else {
                    (1usize, false)
                }
            }
        };
        let new_x = match new_x_ev {
            Some(ev) => {
                let (nr, nc) = inspect_reg_shape_with_ctx(&ev, ctx)?;
                if expected_p > 1 {
                    let matches_p = if expected_row_y {
                        nr == expected_p
                    } else {
                        nc == expected_p
                    };
                    if !matches_p {
                        return Err(ExcelError::Ref);
                    }
                }
                // P62-T01: When `const` is an array (`const_arr.is_some()`), each lifted cell
                // returns only the top-left predicted value (`reg_eval_top_left`), so Excel 16
                // reads ONLY the top-left predictor point of `new_x` after validating its shape
                // (`#REF!`) instead of failing on errors in row 2+ / col 2+.
                let parsed = if const_arr.is_some() {
                    let raw = eval_to_array_grid(ev, ctx)?;
                    if raw.is_empty() || raw[0].is_empty() {
                        return Err(ExcelError::Value);
                    }
                    let to_num = |cell: &CellValue| -> Result<f64, ExcelError> {
                        match cell {
                            CellValue::Number(n) if n.is_finite() => Ok(*n),
                            _ => Err(ExcelError::Value),
                        }
                    };
                    if expected_p > 1 {
                        if expected_row_y {
                            let mut col0 = Vec::with_capacity(raw.len());
                            for row in &raw {
                                col0.push(vec![to_num(row.first().ok_or(ExcelError::Value)?)?]);
                            }
                            col0
                        } else {
                            let mut row0 = Vec::with_capacity(raw[0].len());
                            for cell in &raw[0] {
                                row0.push(to_num(cell)?);
                            }
                            vec![row0]
                        }
                    } else {
                        vec![vec![to_num(&raw[0][0])?]]
                    }
                } else {
                    parse_num_grid_val(ev, ctx)?
                };
                Some(parsed)
            }
            None => None,
        };
        Ok((ys, xs_rows, ky_shape, new_x, is_row_y, wc_base))
    })();

    let Some(RegBoolArg::Array(grid)) = const_arr else {
        return match base_res {
            Ok((ys, xs_rows, ky_shape, new_x, is_row_y, wc)) => eval_single_trend_growth(
                &ys,
                &xs_rows,
                ky_shape,
                new_x.as_ref(),
                is_row_y,
                wc,
                is_exp,
            ),
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        };
    };

    let mut rows = Vec::with_capacity(grid.len());
    for row_spec in grid {
        let mut row = Vec::with_capacity(row_spec.len());
        for wc_res in row_spec {
            let cell = if let Some(e) = ky_err.or(kx_err).or(nx_err) {
                CellValue::Error(e)
            } else {
                match wc_res {
                    Err(e) => CellValue::Error(e),
                    Ok(wc) => match &base_res {
                        Ok((ys, xs_rows, ky_shape, new_x, is_row_y, _)) => {
                            reg_eval_top_left(eval_single_trend_growth(
                                ys,
                                xs_rows,
                                *ky_shape,
                                new_x.as_ref(),
                                *is_row_y,
                                wc,
                                is_exp,
                            ))
                        }
                        Err(e) => CellValue::Error(*e),
                    },
                }
            };
            row.push(cell);
        }
        rows.push(row);
    }
    EvalValue::Array(rows)
}

// --- Holt-Winters ETS Engine (`EXCEL.EXE` AAA `0x0173b507..0x0174923d`) ---

struct EtsModel {
    last_t: f64,
    dt: f64,
    reported_step: f64,
    months_per_step: i32,
    date_1904: bool,
    season_len: usize,
    core: super::excel_formula_xll_calc::ExcelEtsModel,
}

fn collect_ets_pairs(
    values_arg: Option<&Expr>,
    timeline_arg: Option<&Expr>,
    data_comp: i64,
    ctx: &EvalContext<'_>,
) -> Result<Vec<(f64, f64)>, ExcelError> {
    let gy = eval_to_array_grid(eval_expr(values_arg.ok_or(ExcelError::Value)?, ctx), ctx)?;
    let gx = eval_to_array_grid(eval_expr(timeline_arg.ok_or(ExcelError::Value)?, ctx), ctx)?;
    let fy: Vec<CellValue> = gy.into_iter().flatten().collect();
    let fx: Vec<CellValue> = gx.into_iter().flatten().collect();
    if fy.len() != fx.len() {
        return Err(ExcelError::Na);
    }
    let mut pairs = Vec::with_capacity(fy.len());
    for (vy, vx) in fy.into_iter().zip(fx) {
        if let CellValue::Error(e) = vy {
            return Err(e);
        }
        if let CellValue::Error(e) = vx {
            return Err(e);
        }
        let CellValue::Number(t) = vx else {
            continue;
        };
        if !t.is_finite() {
            return Err(ExcelError::Num);
        }
        match vy {
            CellValue::Number(y) => {
                if !y.is_finite() {
                    return Err(ExcelError::Num);
                }
                pairs.push((t, y));
            }
            // Exact `EXCEL.EXE` `0x0173da21` / `0x0173db59`:
            // `data_comp == 0` replaces blank value cells with observed `0.0`;
            // `data_comp == 1` skips blank value cells so they become missing grid slots.
            CellValue::Empty if data_comp == 0 => {
                pairs.push((t, 0.0));
            }
            _ => {}
        }
    }
    if pairs.len() < 2 {
        return Err(ExcelError::Num);
    }
    Ok(pairs)
}

fn fit_ets(
    values_arg: Option<&Expr>,
    timeline_arg: Option<&Expr>,
    seasonality_arg: Option<&Expr>,
    completion_arg: Option<&Expr>,
    agg_arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<EtsModel, ExcelError> {
    // P54-T04: Treat dynamic `EvalValue::Missing` (`IF(TRUE,,)`) identically to omitted optional
    // arguments (`seasonality`, `data_completion`, `aggregation` default to `1`).
    let parse_ets_opt_int = |arg: Option<&Expr>, default: i64| -> Result<i64, ExcelError> {
        let Some(e) = arg else {
            return Ok(default);
        };
        if ctx.is_arg_omitted(Some(e)) {
            return Ok(default);
        }
        let ev = eval_expr(e, ctx);
        if matches!(ev, EvalValue::Missing) {
            return Ok(default);
        }
        let sc = super::eval::eval_value_to_scalar(ev, ctx);
        let raw = coerce_to_number_in_epoch(&sc, ctx.date_1904())?;
        if !raw.is_finite() || raw.fract() != 0.0 {
            return Err(ExcelError::Num);
        }
        f64_to_i64_finite(raw)
    };
    let season_req = parse_ets_opt_int(seasonality_arg, 1)?;
    if !(0..=8760).contains(&season_req) {
        return Err(ExcelError::Num);
    }
    let data_comp = parse_ets_opt_int(completion_arg, 1)?;
    if !(0..=1).contains(&data_comp) {
        return Err(ExcelError::Num);
    }
    let agg_mode = parse_ets_opt_int(agg_arg, 1)?;
    if !(1..=7).contains(&agg_mode) {
        return Err(ExcelError::Num);
    }

    let date_1904 = ctx.date_1904();
    let pairs = collect_ets_pairs(values_arg, timeline_arg, data_comp, ctx)?;
    let prep = super::excel_formula_xll_calc::excel_ets_complete_series(
        &pairs, data_comp, agg_mode, date_1904,
    )
    .map_err(map_calc_err_stat)?;

    let season_len = if season_req == 1 {
        super::excel_formula_xll_calc::excel_ets_detect_seasonality(&prep.values)
    } else if season_req == 0 {
        0
    } else {
        season_req as usize
    };

    let core =
        super::excel_formula_xll_calc::excel_ets_fit(&prep.values, &prep.is_real, season_len)
            .map_err(map_calc_err_stat)?;

    Ok(EtsModel {
        last_t: prep.last_t,
        dt: prep.step,
        reported_step: prep.reported_step,
        months_per_step: prep.months_per_step,
        date_1904: prep.date_1904,
        season_len,
        core,
    })
}

fn fn_forecast_ets(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 6 {
        return CellValue::Error(ExcelError::Value);
    }
    let target_t =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !target_t.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let model = match fit_ets(
        args[1].as_ref(),
        args[2].as_ref(),
        args.get(3).and_then(|o| o.as_ref()),
        args.get(4).and_then(|o| o.as_ref()),
        args.get(5).and_then(|o| o.as_ref()),
        ctx,
    ) {
        Ok(m) => m,
        Err(e) => return CellValue::Error(e),
    };
    let (k, h, has_frac) = match super::excel_formula_xll_calc::excel_ets_horizon(
        target_t,
        model.last_t,
        model.dt,
        model.months_per_step,
        model.date_1904,
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    if !h.is_finite() || h.abs() > 1e8 {
        return CellValue::Error(ExcelError::Num);
    }
    match model.core.forecast_horizon(k, h, has_frac) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_forecast_ets_confint(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 7 {
        return CellValue::Error(ExcelError::Value);
    }
    let target_t =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !target_t.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let conf = match opt_num_arg_missing(args, 3, ctx, 0.95) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if !(0.0..1.0).contains(&conf) {
        return CellValue::Error(ExcelError::Num);
    }
    let model = match fit_ets(
        args[1].as_ref(),
        args[2].as_ref(),
        args.get(4).and_then(|o| o.as_ref()),
        args.get(5).and_then(|o| o.as_ref()),
        args.get(6).and_then(|o| o.as_ref()),
        ctx,
    ) {
        Ok(m) => m,
        Err(e) => return CellValue::Error(e),
    };
    let (k, h, has_frac) = match super::excel_formula_xll_calc::excel_ets_horizon(
        target_t,
        model.last_t,
        model.dt,
        model.months_per_step,
        model.date_1904,
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(map_calc_err_stat(e)),
    };
    if !h.is_finite() || h.abs() > 1e8 {
        return CellValue::Error(ExcelError::Num);
    }
    match model.core.confint_horizon(k, h, has_frac, conf) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_stat(e)),
    }
}

fn fn_forecast_ets_seasonality(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 4 {
        return CellValue::Error(ExcelError::Value);
    }
    match fit_ets(
        args[0].as_ref(),
        args[1].as_ref(),
        None,
        args.get(2).and_then(|o| o.as_ref()),
        args.get(3).and_then(|o| o.as_ref()),
        ctx,
    ) {
        Ok(m) => CellValue::Number(m.season_len as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_forecast_ets_stat(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 6 {
        return CellValue::Error(ExcelError::Value);
    }
    let stat_type_raw =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !stat_type_raw.is_finite() || stat_type_raw.fract() != 0.0 {
        return CellValue::Error(ExcelError::Num);
    }
    let stat_type = match f64_to_i64_finite(stat_type_raw) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let model = match fit_ets(
        args[0].as_ref(),
        args[1].as_ref(),
        args.get(3).and_then(|o| o.as_ref()),
        args.get(4).and_then(|o| o.as_ref()),
        args.get(5).and_then(|o| o.as_ref()),
        ctx,
    ) {
        Ok(m) => m,
        Err(e) => return CellValue::Error(e),
    };
    let out = match stat_type {
        1 => model.core.alpha,
        2 => model.core.beta,
        3 => model.core.gamma,
        4 => model.core.mase,
        5 => model.core.smape,
        6 => model.core.mae,
        7 => model.core.rmse,
        8 => model.reported_step,
        _ => return CellValue::Error(ExcelError::Num),
    };
    finite_number_cell(out)
}

// ============================================================================
// Continuous Distributions & Hypothesis Tests
// ============================================================================

fn num_arg(args: &[Option<Expr>], idx: usize, ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    coerce_to_number_in_epoch(
        &eval_arg_scalar(args.get(idx).and_then(|o| o.as_ref()), ctx),
        ctx.date_1904(),
    )
}

fn bool_arg(args: &[Option<Expr>], idx: usize, ctx: &EvalContext<'_>) -> Result<bool, ExcelError> {
    coerce_to_bool(&eval_arg_scalar(
        args.get(idx).and_then(|o| o.as_ref()),
        ctx,
    ))
}

fn wrap_f64(res: Result<f64, ExcelError>) -> CellValue {
    match res {
        Ok(v) if v.is_finite() => CellValue::Number(normalize_zero(v)),
        Ok(_) => CellValue::Error(ExcelError::Num),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_confidence_norm(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let alpha = num_arg(args, 0, ctx)?;
        let sd = num_arg(args, 1, ctx)?;
        let n = num_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_confidence_norm_f64(alpha, sd, n)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_confidence_t(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let alpha = num_arg(args, 0, ctx)?;
        let sd = num_arg(args, 1, ctx)?;
        let n = num_arg(args, 2, ctx)?;
        let size = n.trunc();
        // P40-T03: `0x011a0c82..=0x011a0ef1`
        // (`ev_69e3bee3be63f6c10c10668c16462b403b9a5471c384aba12cf3c61986142ca5`) rejects
        // `alpha`/`sd` with high-16-bit magnitude zero (`|arg| < 2^-1026 -> #NUM!`).
        if alpha <= 0.0
            || super::excel_formula_xll_calc::excel_is_hi16_zero(alpha)
            || alpha >= 1.0
            || sd <= 0.0
            || super::excel_formula_xll_calc::excel_is_hi16_zero(sd)
            || size < 1.0
        {
            return Err(ExcelError::Num);
        }
        if size == 1.0 {
            return Err(ExcelError::Div0);
        }
        if size - 1.0 > 1e10 {
            return Err(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_confidence_t_f64(alpha, sd, n)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_norm_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 4 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let mean = num_arg(args, 1, ctx)?;
        let sd = num_arg(args, 2, ctx)?;
        let cum = bool_arg(args, 3, ctx)?;
        super::excel_formula_xll_calc::excel_norm_dist_f64(x, mean, sd, cum)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_norm_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let mean = num_arg(args, 1, ctx)?;
        let sd = num_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_norm_inv_f64(p, mean, sd).map_err(map_calc_err_stat)
    })())
}

fn fn_norm_s_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>, legacy: bool) -> CellValue {
    wrap_f64((|| {
        if legacy {
            if args.len() != 1 {
                return Err(ExcelError::Value);
            }
            return super::excel_formula_xll_calc::excel_norm_s_cdf_f64(num_arg(args, 0, ctx)?)
                .map_err(map_calc_err_stat);
        }
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let z = num_arg(args, 0, ctx)?;
        let cum = bool_arg(args, 1, ctx)?;
        if cum {
            super::excel_formula_xll_calc::excel_norm_s_cdf_f64(z).map_err(map_calc_err_stat)
        } else {
            super::excel_formula_xll_calc::excel_norm_s_pdf_f64(z).map_err(map_calc_err_stat)
        }
    })())
}

fn fn_norm_s_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 1 {
            return Err(ExcelError::Value);
        }
        norm_inv(num_arg(args, 0, ctx)?)
    })())
}

fn fn_lognorm_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>, legacy: bool) -> CellValue {
    wrap_f64((|| {
        let expected = if legacy { 3 } else { 4 };
        if args.len() != expected {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let mean = num_arg(args, 1, ctx)?;
        let sd = num_arg(args, 2, ctx)?;
        let cum = if legacy {
            true
        } else {
            bool_arg(args, 3, ctx)?
        };
        super::excel_formula_xll_calc::excel_lognorm_dist_f64(x, mean, sd, cum)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_lognorm_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let mean = num_arg(args, 1, ctx)?;
        let sd = num_arg(args, 2, ctx)?;
        // P40-T03: `LOGNORM.INV` (`0x01469af1..=0x01469bf0`,
        // `ev_3496a9c013ddd2acd2468530149cec411f715e6612bb7fb007612c629e3c8f1a`) enforces high-16-bit
        // zero-mask on `sd` (`< 2^-1026 -> #NUM!`) and routes `sd * z` through `excel_mul_f64`.
        if sd <= 0.0 || super::excel_formula_xll_calc::excel_is_hi16_zero(sd) {
            return Err(ExcelError::Num);
        }
        let z = norm_inv(p)?;
        let prod =
            super::excel_formula_xll_calc::excel_mul_f64(sd, z).map_err(map_calc_err_stat)?;
        super::excel_formula_xll_calc::excel_exp_f64(mean + prod).map_err(map_calc_err_stat)
    })())
}

fn fn_expon_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let lambda = num_arg(args, 1, ctx)?;
        let cum = bool_arg(args, 2, ctx)?;
        // P40-T03: `EXPON.DIST` (`0x01466640..=0x0146673f`,
        // `ev_0006c91267a376071b0b7ce2eb7c37461cef6dde63fce3424a4dd100af2148c1`) rejects
        // `lambda < 2^-1026` (`#NUM!`).
        if x < 0.0 || lambda <= 0.0 || super::excel_formula_xll_calc::excel_is_hi16_zero(lambda) {
            return Err(ExcelError::Num);
        }
        if cum {
            // P39-T05: Route `-lambda * x` through subnormal-flushing `excel_mul_f64` before `expm1`.
            let arg = super::excel_formula_xll_calc::excel_mul_f64(-lambda, x)
                .map_err(map_calc_err_stat)?;
            let e =
                super::excel_formula_xll_calc::excel_expm1_f64(arg).map_err(map_calc_err_stat)?;
            Ok(normalize_zero(-e))
        } else {
            let e = super::excel_formula_xll_calc::excel_exp_f64(-lambda * x)
                .map_err(map_calc_err_stat)?;
            super::excel_formula_xll_calc::excel_mul_f64(lambda, e).map_err(map_calc_err_stat)
        }
    })())
}

fn fn_weibull_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 4 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let alpha = num_arg(args, 1, ctx)?;
        let beta = num_arg(args, 2, ctx)?;
        let cum = bool_arg(args, 3, ctx)?;
        super::excel_formula_xll_calc::excel_weibull_dist_f64(x, alpha, beta, cum)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_gamma(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 1 {
            return Err(ExcelError::Value);
        }
        super::excel_formula_xll_calc::excel_gamma_f64(num_arg(args, 0, ctx)?)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_gammaln(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 1 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        super::excel_formula_xll_calc::excel_gammaln_f64(x).map_err(map_calc_err_stat)
    })())
}

fn fn_gamma_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 4 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let alpha = num_arg(args, 1, ctx)?;
        let beta = num_arg(args, 2, ctx)?;
        let cum = bool_arg(args, 3, ctx)?;
        super::excel_formula_xll_calc::excel_gamma_dist_f64(x, alpha, beta, cum)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_gamma_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let alpha = num_arg(args, 1, ctx)?;
        let beta = num_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_gamma_inv_f64(p, alpha, beta)
            .map_err(map_calc_err_stat)
    })())
}

fn opt_num_arg_missing(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
    default: f64,
) -> Result<f64, ExcelError> {
    let Some(expr) = args.get(idx).and_then(|o| o.as_ref()) else {
        return Ok(default);
    };
    if ctx.is_arg_omitted(Some(expr)) {
        return Ok(default);
    }
    let ev = eval_expr(expr, ctx);
    if matches!(ev, EvalValue::Missing) {
        return Ok(default);
    }
    let sc = super::eval::eval_value_to_scalar(ev, ctx);
    coerce_to_number_in_epoch(&sc, ctx.date_1904())
}

fn fn_beta_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>, legacy: bool) -> CellValue {
    wrap_f64((|| {
        let min_a = if legacy { 3 } else { 4 };
        let max_a = if legacy { 5 } else { 6 };
        if args.len() < min_a || args.len() > max_a {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let alpha = num_arg(args, 1, ctx)?;
        let beta = num_arg(args, 2, ctx)?;
        let (cum, ab_start) = if legacy {
            (true, 3usize)
        } else {
            (bool_arg(args, 3, ctx)?, 4usize)
        };
        // P53-T06: Treat both literal omitted `,` and dynamic `EvalValue::Missing`
        // (`IF(TRUE,,)` / `IFERROR(1/0,)`, direct or lifted) as default bounds `(0.0, 1.0)`.
        let a_bound = opt_num_arg_missing(args, ab_start, ctx, 0.0)?;
        let b_bound = opt_num_arg_missing(args, ab_start + 1, ctx, 1.0)?;
        super::excel_formula_xll_calc::excel_beta_dist_f64(x, alpha, beta, cum, a_bound, b_bound)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_beta_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() < 3 || args.len() > 5 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let alpha = num_arg(args, 1, ctx)?;
        let beta = num_arg(args, 2, ctx)?;
        let a_bound = opt_num_arg_missing(args, 3, ctx, 0.0)?;
        let b_bound = opt_num_arg_missing(args, 4, ctx, 1.0)?;
        super::excel_formula_xll_calc::excel_beta_inv_f64(p, alpha, beta, a_bound, b_bound)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_chisq_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        let cum = bool_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_chisq_dist_f64(x, df, cum, false)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_chisq_dist_rt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        super::excel_formula_xll_calc::excel_chisq_dist_f64(x, df, false, true)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_chisq_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>, right_tail: bool) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        super::excel_formula_xll_calc::excel_chisq_inv_f64(p, df, right_tail)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_chisq_test(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let v0 = eval_expr(args[0].as_ref().ok_or(ExcelError::Value)?, ctx);
        let v1 = eval_expr(args[1].as_ref().ok_or(ExcelError::Value)?, ctx);
        // P36-T07 & P62-T07: Check outer total cell count FIRST (`#N/A` on mismatch or 1x1),
        // then `#NUM!` when equal cell counts (`total > 1`) and either argument is a `RefArray`.
        if matches!(v0, EvalValue::RefArray { .. }) || matches!(v1, EvalValue::RefArray { .. }) {
            let (r0, c0) = eval_val_outer_dims(&v0)?;
            let (r1, c1) = eval_val_outer_dims(&v1)?;
            let tot0 = r0.saturating_mul(c0);
            let tot1 = r1.saturating_mul(c1);
            if tot0 != tot1 || tot0 <= 1 {
                return Err(ExcelError::Na);
            }
            return Err(ExcelError::Num);
        }
        let actual = eval_to_array_grid(v0, ctx)?;
        let expected = eval_to_array_grid(v1, ctx)?;
        let rows = actual.len();
        let cols = actual.first().map(|r| r.len()).unwrap_or(0);
        let exp_rows = expected.len();
        let exp_cols = expected.first().map(|r| r.len()).unwrap_or(0);
        if rows == 0 || cols == 0 || exp_rows == 0 || exp_cols == 0 {
            return Err(ExcelError::Value);
        }
        let total = rows.saturating_mul(cols);
        let exp_total = exp_rows.saturating_mul(exp_cols);
        // P62-T07 (`EXCEL.EXE 0x0145cf63`): Excel 16 `CHISQ.TEST` accepts ANY equal-count pair
        // of grids (`1x2` vs `2x1`, `2x3` vs `3x2`, `2x2` vs `1x4`, `3x4` vs `2x6`), pairs
        // flattened cells in row-major order, computes `df` from `actual`'s dimensions, and
        // rejects unequal counts or 1x1 (`total <= 1`) with `#N/A` (`0x2a`).
        if total != exp_total || total <= 1 {
            return Err(ExcelError::Na);
        }
        let df = if rows > 1 && cols > 1 {
            ((rows - 1) * (cols - 1)) as f64
        } else {
            (total - 1) as f64
        };
        let mut chi2 = 0.0_f64;
        let mut pair_count = 0usize;
        for (va, ve) in actual.iter().flatten().zip(expected.iter().flatten()) {
            if let CellValue::Error(err) = va {
                return Err(*err);
            }
            if let CellValue::Error(err) = ve {
                return Err(*err);
            }
            // Exact EXCEL.EXE 0x0145d81c: skip pair if either cell is non-numeric
            // BEFORE checking e == 0.0; keep df from full grid dimensions (0x0145c2ca).
            if let (CellValue::Number(a), CellValue::Number(e)) = (va, ve) {
                if *e == 0.0 {
                    return Err(ExcelError::Div0);
                }
                let diff = a - e;
                // P36-T04: Exact subnormal-flushing `FP_mul`/`FP_div`: `0.0 / subnormal`
                // yields `#NUM!` while `nonzero / subnormal` yields `#DIV/0!`.
                let sq = super::excel_formula_xll_calc::excel_mul_subflush(diff, diff);
                let term = if sq == 0.0 && e.abs() < f64::MIN_POSITIVE {
                    return Err(ExcelError::Num);
                } else {
                    super::excel_formula_xll_calc::excel_div_subflush(sq, *e)
                        .map_err(map_calc_err_stat)?
                };
                chi2 += term;
                pair_count += 1;
            }
        }
        if pair_count == 0 {
            return Err(ExcelError::Div0);
        }
        super::excel_formula_xll_calc::excel_gamma_cdf_f64(0.5 * df, 0.5 * chi2, true)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_t_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        let cum = bool_arg(args, 2, ctx)?;
        if cum && df.trunc() > 1e10 {
            return Err(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_t_dist_f64(x, df, cum).map_err(map_calc_err_stat)
    })())
}

fn fn_t_dist_2t(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        if df.trunc() > 1e10 {
            return Err(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_t_dist_2t_f64(x, df).map_err(map_calc_err_stat)
    })())
}

fn fn_t_dist_rt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        if df.trunc() > 1e10 {
            return Err(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_t_dist_rt_f64(x, df).map_err(map_calc_err_stat)
    })())
}

fn fn_tdist_legacy(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        let tails = f64_to_i64_finite(num_arg(args, 2, ctx)?)?;
        if x < 0.0 || df < 1.0 || df.trunc() > 1e10 || (tails != 1 && tails != 2) {
            return Err(ExcelError::Num);
        }
        if tails == 1 {
            super::excel_formula_xll_calc::excel_t_dist_rt_f64(x, df).map_err(map_calc_err_stat)
        } else {
            super::excel_formula_xll_calc::excel_t_dist_2t_f64(x, df).map_err(map_calc_err_stat)
        }
    })())
}

fn fn_t_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>, two_tailed: bool) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let df = num_arg(args, 1, ctx)?;
        if df.trunc() > 1e10 {
            return Err(ExcelError::Num);
        }
        if two_tailed {
            super::excel_formula_xll_calc::excel_t_inv_2t_f64(p, df).map_err(map_calc_err_stat)
        } else {
            super::excel_formula_xll_calc::excel_t_inv_f64(p, df).map_err(map_calc_err_stat)
        }
    })())
}

fn fn_t_test(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 4 {
            return Err(ExcelError::Value);
        }
        let tails = f64_to_i64_finite(num_arg(args, 2, ctx)?)?;
        let kind = f64_to_i64_finite(num_arg(args, 3, ctx)?)?;
        if (tails != 1 && tails != 2) || !(1..=3).contains(&kind) {
            return Err(ExcelError::Num);
        }
        let (x1, x2) = if kind == 1 {
            // Exact EXCEL.EXE 0x0145cf7d -> 0x0145d81c: Type 1 (paired) enforces equal raw length
            // and retains pair (a, b) iff BOTH cells are numeric (propagating errors from either).
            collect_paired_numbers(args[0].as_ref(), args[1].as_ref(), ctx)?
        } else {
            let e0 = args[0].as_ref().ok_or(ExcelError::Value)?;
            let e1 = args[1].as_ref().ok_or(ExcelError::Value)?;
            if matches!(eval_expr(e0, ctx), EvalValue::RefArray { .. })
                || matches!(eval_expr(e1, ctx), EvalValue::RefArray { .. })
            {
                return Err(ExcelError::Num);
            }
            (
                eval_array_numbers(Some(e0), ctx)?,
                eval_array_numbers(Some(e1), ctx)?,
            )
        };
        let (t_stat, df) = match kind {
            1 => super::excel_formula_xll_calc::excel_ttest_paired_stat_f64(&x1, &x2)
                .map_err(map_calc_err_stat)?,
            2 => {
                if x1.len() < 2 || x2.len() < 2 {
                    return Err(ExcelError::Div0);
                }
                // Exact EXCEL.EXE T.TEST Type 2 (0x0145c22e L685-745) with FP_mul/FP_div subnormal flush
                let n1 = x1.len() as f64;
                let n2 = x2.len() as f64;
                let m1 =
                    super::excel_formula_xll_calc::excel_div_subflush(x1.iter().sum::<f64>(), n1)
                        .map_err(map_calc_err_stat)?;
                let m2 =
                    super::excel_formula_xll_calc::excel_div_subflush(x2.iter().sum::<f64>(), n2)
                        .map_err(map_calc_err_stat)?;
                let ssx: f64 = x1
                    .iter()
                    .map(|&x| {
                        let d = x - m1;
                        super::excel_formula_xll_calc::excel_mul_subflush(d, d)
                    })
                    .sum();
                let ssy: f64 = x2
                    .iter()
                    .map(|&y| {
                        let d = y - m2;
                        super::excel_formula_xll_calc::excel_mul_subflush(d, d)
                    })
                    .sum();
                let vx = super::excel_formula_xll_calc::excel_div_subflush(ssx, n1 - 1.0)
                    .map_err(map_calc_err_stat)?;
                let vy = super::excel_formula_xll_calc::excel_div_subflush(ssy, n2 - 1.0)
                    .map_err(map_calc_err_stat)?;
                let df = (n1 - 1.0) + (n2 - 1.0);
                let sp2 = super::excel_formula_xll_calc::excel_div_subflush(
                    super::excel_formula_xll_calc::excel_mul_subflush(n2 - 1.0, vy)
                        + super::excel_formula_xll_calc::excel_mul_subflush(n1 - 1.0, vx),
                    df,
                )
                .map_err(map_calc_err_stat)?;
                if sp2 == 0.0 {
                    return Err(ExcelError::Div0);
                }
                let se =
                    super::excel_formula_xll_calc::excel_mul_subflush((1.0 / n2) + (1.0 / n1), sp2)
                        .sqrt();
                let t_val = super::excel_formula_xll_calc::excel_div_subflush(m1 - m2, se)
                    .map_err(map_calc_err_stat)?;
                (t_val, df)
            }
            3 => {
                if x1.len() < 2 || x2.len() < 2 {
                    return Err(ExcelError::Div0);
                }
                // Exact EXCEL.EXE T.TEST Type 3 (0x0145c22e L746-842) with FP_mul/FP_div subnormal flush
                let n1 = x1.len() as f64;
                let n2 = x2.len() as f64;
                let m1 =
                    super::excel_formula_xll_calc::excel_div_subflush(x1.iter().sum::<f64>(), n1)
                        .map_err(map_calc_err_stat)?;
                let m2 =
                    super::excel_formula_xll_calc::excel_div_subflush(x2.iter().sum::<f64>(), n2)
                        .map_err(map_calc_err_stat)?;
                let ssx: f64 = x1
                    .iter()
                    .map(|&x| {
                        let d = x - m1;
                        super::excel_formula_xll_calc::excel_mul_subflush(d, d)
                    })
                    .sum();
                let ssy: f64 = x2
                    .iter()
                    .map(|&y| {
                        let d = y - m2;
                        super::excel_formula_xll_calc::excel_mul_subflush(d, d)
                    })
                    .sum();
                let vx = super::excel_formula_xll_calc::excel_div_subflush(ssx, n1 - 1.0)
                    .map_err(map_calc_err_stat)?;
                let vy = super::excel_formula_xll_calc::excel_div_subflush(ssy, n2 - 1.0)
                    .map_err(map_calc_err_stat)?;
                let a = super::excel_formula_xll_calc::excel_div_subflush(vx, n1)
                    .map_err(map_calc_err_stat)?;
                let b = super::excel_formula_xll_calc::excel_div_subflush(vy, n2)
                    .map_err(map_calc_err_stat)?;
                let s = b + a;
                if s == 0.0 {
                    return Err(ExcelError::Div0);
                }
                let s2 = super::excel_formula_xll_calc::excel_mul_subflush(s, s);
                let b2 = super::excel_formula_xll_calc::excel_mul_subflush(b, b);
                let a2 = super::excel_formula_xll_calc::excel_mul_subflush(a, a);
                let df_den = super::excel_formula_xll_calc::excel_div_subflush(b2, n2 - 1.0)
                    .map_err(map_calc_err_stat)?
                    + super::excel_formula_xll_calc::excel_div_subflush(a2, n1 - 1.0)
                        .map_err(map_calc_err_stat)?;
                let df = super::excel_formula_xll_calc::excel_div_subflush(s2, df_den)
                    .map_err(map_calc_err_stat)?;
                let t_val = super::excel_formula_xll_calc::excel_div_subflush(m1 - m2, s.sqrt())
                    .map_err(map_calc_err_stat)?;
                (t_val, df)
            }
            _ => return Err(ExcelError::Num),
        };
        let p2 = if t_stat == 0.0 {
            1.0
        } else {
            let t2 = t_stat * t_stat;
            let denom = t2 + df;
            // Exact EXCEL.EXE T.TEST P-value (0x0145c22e L903): passes NULL (None) for y_opt!
            super::excel_formula_xll_calc::excel_bratio_f64(df / 2.0, 0.5, df / denom, None, false)
                .map_err(map_calc_err_stat)?
        };
        Ok(if tails == 1 { 0.5 * p2 } else { p2 })
    })())
}

fn fn_f_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 4 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df1 = num_arg(args, 1, ctx)?;
        let df2 = num_arg(args, 2, ctx)?;
        let cum = bool_arg(args, 3, ctx)?;
        super::excel_formula_xll_calc::excel_f_dist_f64(x, df1, df2, cum, false)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_f_dist_rt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let df1 = num_arg(args, 1, ctx)?;
        let df2 = num_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_f_dist_f64(x, df1, df2, false, true)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_f_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>, right_tail: bool) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let p = num_arg(args, 0, ctx)?;
        let df1 = num_arg(args, 1, ctx)?;
        let df2 = num_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_f_inv_f64(p, df1, df2, right_tail)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_f_test(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 2 {
            return Err(ExcelError::Value);
        }
        let e0 = args[0].as_ref().ok_or(ExcelError::Value)?;
        let e1 = args[1].as_ref().ok_or(ExcelError::Value)?;
        if matches!(eval_expr(e0, ctx), EvalValue::RefArray { .. })
            || matches!(eval_expr(e1, ctx), EvalValue::RefArray { .. })
        {
            return Err(ExcelError::Num);
        }
        let x1 = eval_array_numbers(Some(e0), ctx)?;
        let x2 = eval_array_numbers(Some(e1), ctx)?;
        super::excel_formula_xll_calc::excel_ftest_f64(&x1, &x2).map_err(map_calc_err_stat)
    })())
}

fn fn_z_test(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() < 2 || args.len() > 3 {
            return Err(ExcelError::Value);
        }
        let xs = match eval_expr(args[0].as_ref().ok_or(ExcelError::Value)?, ctx) {
            EvalValue::RefArray { items, .. } => {
                // P35-T07: Excel 16 `Z.TEST(RefArray, ...)` flattens the top-left cell of each
                // `Ref` item into the numeric sample (propagating errors, skipping non-numerics).
                let mut out = Vec::with_capacity(items.len());
                for item in items {
                    let rv = item?;
                    if rv.areas.is_empty() || rv.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                        return Err(ExcelError::Ref);
                    }
                    let a = &rv.areas[0];
                    let cell = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                    match cell {
                        CellValue::Number(n) => out.push(n),
                        CellValue::Error(e) => return Err(e),
                        // P36-T07: Excel 16 never coerces numeric text inside `RefArray` elements.
                        CellValue::Text(_) | CellValue::Bool(_) | CellValue::Empty => {}
                    }
                }
                out
            }
            _ => eval_array_numbers(args[0].as_ref(), ctx)?,
        };
        let x0 = num_arg(args, 1, ctx)?;
        // P35-T09: Explicit trailing comma `Z.TEST(arr, x,)` passes `Empty` -> `sigma = 0` -> `#NUM!`.
        let sigma = if args.len() == 3 {
            Some(num_arg(args, 2, ctx)?)
        } else {
            None
        };
        super::excel_formula_xll_calc::excel_z_test_f64(&xs, x0, sigma).map_err(map_calc_err_stat)
    })())
}

// ============================================================================
// Discrete Distributions
// ============================================================================

fn fn_binom_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 4 {
            return Err(ExcelError::Value);
        }
        let k = num_arg(args, 0, ctx)?;
        let n = num_arg(args, 1, ctx)?;
        let p = num_arg(args, 2, ctx)?;
        let cum = bool_arg(args, 3, ctx)?;
        super::excel_formula_xll_calc::excel_binom_dist_f64(k, n, p, cum).map_err(map_calc_err_stat)
    })())
}

fn fn_binom_dist_range(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() < 3 || args.len() > 4 {
            return Err(ExcelError::Value);
        }
        let n = num_arg(args, 0, ctx)?;
        let p = num_arg(args, 1, ctx)?;
        let k1 = num_arg(args, 2, ctx)?;
        let k2 = opt_num_arg_missing(args, 3, ctx, k1)?;
        super::excel_formula_xll_calc::excel_binom_dist_range_f64(n, p, k1, k2)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_binom_inv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let n_raw = num_arg(args, 0, ctx)?;
        if !n_raw.is_finite() || n_raw < 0.0 || n_raw >= (i32::MAX as f64) {
            return Err(ExcelError::Num);
        }
        let p = num_arg(args, 1, ctx)?;
        let alpha = num_arg(args, 2, ctx)?;
        // P40-T03 + P43-T02: `BINOM.INV` (`0x00cf3a47..=0x00cf3b46`, `0x00cf3d11`,
        // `ev_6a43a67d44efae503b5d4c6db180a9faa0b694c9f78063ce6b533baedf065b35`,
        // `ev_7671976fc2f29bd4894461f56da88a70cfbe3573b7239f9297b0c438255dcca9`) rejects
        // `n_raw >= 2147483647.0`, `p < 2^-1026`, or `alpha < 2^-1026` (`#NUM!`).
        if p <= 0.0
            || super::excel_formula_xll_calc::excel_is_hi16_zero(p)
            || p >= 1.0
            || alpha <= 0.0
            || super::excel_formula_xll_calc::excel_is_hi16_zero(alpha)
            || alpha >= 1.0
        {
            return Err(ExcelError::Num);
        }
        // P42-T02: Route `BINOM.INV` / `CRITBINOM` directly through canonical
        // `excel_binom_inv_f64` (`EXCEL.EXE 20468` `0x00cf3a77..=0x00cf3e76`, `0x0147f173`,
        // `ev_4e0acf6937bbe3dfbef179bae6477a6459780435f6b969fc8ad3b4a11b32c4bb`,
        // `ev_904489b0d2b48627b356aef3f4013984b37c341396c2f9789770d3ef81169cf2`,
        // `ev_c132422de0b54c8b4f09923041d316fe98b24b2f87df0601b9a84c5d8a459f1c`).
        super::excel_formula_xll_calc::excel_binom_inv_f64(n_raw, p, alpha)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_negbinom_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>, legacy: bool) -> CellValue {
    wrap_f64((|| {
        let expected = if legacy { 3 } else { 4 };
        if args.len() != expected {
            return Err(ExcelError::Value);
        }
        let f = num_arg(args, 0, ctx)?;
        let s = num_arg(args, 1, ctx)?;
        let p = num_arg(args, 2, ctx)?;
        let cum = if legacy {
            false
        } else {
            bool_arg(args, 3, ctx)?
        };
        // P44-T01: Modern Excel 16 (`0x0145850b`,
        // `ev_a3d3aff8d1bd91efbc51ad0cac7334a5b48755c445f33e1dfcac0a96b9fde024`) does NOT enforce
        // `< 2147483647.0` on `NEGBINOM.DIST` / `NEGBINOMDIST`.
        if f < 0.0 || s < 1.0 || p <= 0.0 || p >= 1.0 {
            return Err(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_negbinom_dist_f64(f, s, p, cum)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_poisson_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    wrap_f64((|| {
        if args.len() != 3 {
            return Err(ExcelError::Value);
        }
        let x = num_arg(args, 0, ctx)?;
        let mean = num_arg(args, 1, ctx)?;
        let cum = bool_arg(args, 2, ctx)?;
        super::excel_formula_xll_calc::excel_poisson_dist_f64(x, mean, cum)
            .map_err(map_calc_err_stat)
    })())
}

fn fn_hypgeom_dist(args: &[Option<Expr>], ctx: &EvalContext<'_>, legacy: bool) -> CellValue {
    wrap_f64((|| {
        let expected = if legacy { 4 } else { 5 };
        if args.len() != expected {
            return Err(ExcelError::Value);
        }
        let k = num_arg(args, 0, ctx)?;
        let n = num_arg(args, 1, ctx)?;
        let m = num_arg(args, 2, ctx)?;
        let pop = num_arg(args, 3, ctx)?;
        let cum = if legacy {
            false
        } else {
            bool_arg(args, 4, ctx)?
        };
        super::excel_formula_xll_calc::excel_hypgeom_dist_f64(k, n, m, pop, cum)
            .map_err(map_calc_err_stat)
    })())
}
