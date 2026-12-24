use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};
use std::sync::atomic::{AtomicU64, Ordering as AtomicOrdering};
use std::time::{SystemTime, UNIX_EPOCH};

use crate::grid::{CellValue, ExcelError};

use super::ast::Expr;
use super::eval::{
    clipped_area_bounds, coerce_to_bool, coerce_to_number_in_epoch, coerce_to_text, eval_expr,
    eval_spill_range, eval_to_array_grid, invoke_lambda_values, is_open_ended_col_area,
    is_open_ended_row_area, materialize_sheet_area, materialize_sheet_area_bounds, EvalContext,
    EvalValue, LambdaValue, MAX_ARRAY_CELLS,
};
use super::functions::{f64_to_i64_finite, normalize_zero};

static RNG_COUNTER: AtomicU64 = AtomicU64::new(0x9E37_79B9_7F4A_7C15);

pub fn dispatch_array_function(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    Some(match name {
        "ANCHORARRAY" => {
            if args.len() != 1 {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            } else if let Some(inner) = args[0].as_ref() {
                eval_spill_range(inner, ctx)
            } else {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            }
        }
        "SEQUENCE" => fn_sequence(args, ctx),
        "RANDARRAY" => fn_randarray(args, ctx),
        "RANDBETWEEN" => EvalValue::Scalar(fn_randbetween(args, ctx)),
        "FILTER" => fn_filter(args, ctx),
        "SORT" => fn_sort(args, ctx),
        "SORTBY" => fn_sortby(args, ctx),
        "UNIQUE" => fn_unique(args, ctx),
        "TRANSPOSE" => fn_transpose(args, ctx),
        "CHOOSECOLS" => fn_choose_slice(args, ctx, true),
        "CHOOSEROWS" => fn_choose_slice(args, ctx, false),
        "TAKE" => fn_take_drop(args, ctx, true),
        "DROP" => fn_take_drop(args, ctx, false),
        "TOCOL" => fn_tocol_torow(args, ctx, true),
        "TOROW" => fn_tocol_torow(args, ctx, false),
        "WRAPROWS" => fn_wrap(args, ctx, true),
        "WRAPCOLS" => fn_wrap(args, ctx, false),
        "VSTACK" => fn_vstack(args, ctx),
        "HSTACK" => fn_hstack(args, ctx),
        "EXPAND" => fn_expand(args, ctx),
        "LET" => fn_let(args, ctx),
        "LAMBDA" => fn_lambda(args, ctx),
        "ISOMITTED" => EvalValue::Scalar(fn_isomitted(args, ctx)),
        "MAP" => fn_map(args, ctx),
        "REDUCE" => fn_reduce(args, ctx),
        "SCAN" => fn_scan(args, ctx),
        "BYROW" => fn_by_axis(args, ctx, true),
        "BYCOL" => fn_by_axis(args, ctx, false),
        "MAKEARRAY" => fn_makearray(args, ctx),
        "PERCENTOF" => EvalValue::Scalar(fn_percentof(args, ctx)),
        "TRIMRANGE" => fn_trimrange(args, ctx),
        "GROUPBY" => fn_groupby(args, ctx),
        "PIVOTBY" => fn_pivotby(args, ctx),
        _ => return None,
    })
}

fn next_rand_u64() -> u64 {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0u64, |d| d.as_nanos() as u64);
    let seq = RNG_COUNTER.fetch_add(1, AtomicOrdering::Relaxed);
    let mut z = nanos.wrapping_add(seq.wrapping_mul(0x9E37_79B9_7F4A_7C15));
    z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
    z ^ (z >> 31)
}

#[inline]
pub(crate) fn next_rand_unit_f64() -> f64 {
    // 53-bit uniform mantissa in [0.0, 1.0)
    ((next_rand_u64() >> 11) as f64) * (1.0 / ((1u64 << 53) as f64))
}

#[inline]
fn check_grid_bounds(rows: usize, cols: usize) -> Result<(), ExcelError> {
    if rows == 0 || cols == 0 {
        return Err(ExcelError::Calc);
    }
    if (rows as u64).saturating_mul(cols as u64) > MAX_ARRAY_CELLS as u64 {
        return Err(ExcelError::Num);
    }
    Ok(())
}

pub(crate) fn eval_aligned_grids(
    exprs: &[&Expr],
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<Vec<CellValue>>>, ExcelError> {
    let mut vals = Vec::with_capacity(exprs.len());
    for e in exprs {
        vals.push(eval_expr(e, ctx));
    }
    materialize_aligned_evals(&vals, ctx)
}

pub(crate) fn materialize_aligned_evals(
    vals: &[EvalValue],
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<Vec<CellValue>>>, ExcelError> {
    if vals.len() >= 2 {
        let mut all_single_refs = true;
        let mut areas = Vec::with_capacity(vals.len());
        for v in vals {
            if let EvalValue::Ref(r) = v {
                if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 {
                    areas.push(&r.areas[0]);
                    continue;
                }
            }
            all_single_refs = false;
            break;
        }
        if all_single_refs {
            let any_full_col = areas.iter().any(|a| is_open_ended_col_area(a));
            let all_full_col = areas.iter().all(|a| is_open_ended_col_area(a));
            if any_full_col && !all_full_col {
                return Err(ExcelError::Value);
            }
            let any_full_row = areas.iter().any(|a| is_open_ended_row_area(a));
            let all_full_row = areas.iter().all(|a| is_open_ended_row_area(a));
            if any_full_row && !all_full_row {
                return Err(ExcelError::Value);
            }
            if all_full_col || all_full_row {
                if all_full_col && areas.iter().any(|a| a.min_row != areas[0].min_row) {
                    return Err(ExcelError::Value);
                }
                if all_full_row && areas.iter().any(|a| a.min_col != areas[0].min_col) {
                    return Err(ExcelError::Value);
                }
                let mut max_ur1 = 0u32;
                let mut max_uc1 = 0u16;
                for a in &areas {
                    let (_, r1, _, c1) = clipped_area_bounds(a, ctx.wb);
                    max_ur1 = max_ur1.max(r1);
                    max_uc1 = max_uc1.max(c1);
                }
                let mut out = Vec::with_capacity(areas.len());
                for a in areas {
                    let s_idx = a.sheet_indices[0];
                    let r0 = a.min_row;
                    let r1 = if all_full_col { max_ur1 } else { a.max_row };
                    let c0 = a.min_col;
                    let c1 = if all_full_row { max_uc1 } else { a.max_col };
                    out.push(materialize_sheet_area_bounds(s_idx, r0, r1, c0, c1, ctx)?);
                }
                return Ok(out);
            }
        }
    }

    let mut out = Vec::with_capacity(vals.len());
    for v in vals {
        out.push(eval_to_array_grid(v.clone(), ctx)?);
    }
    Ok(out)
}

fn eval_single_grid(
    expr: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<CellValue>>, ExcelError> {
    let e = expr.ok_or(ExcelError::Value)?;
    eval_to_array_grid(eval_expr(e, ctx), ctx)
}

fn opt_int_arg(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<Option<i64>, ExcelError> {
    let Some(v) = super::eval::eval_opt_arg_scalar(args.get(idx).and_then(|o| o.as_ref()), ctx)
    else {
        return Ok(None);
    };
    let n = coerce_to_number_in_epoch(&v, ctx.date_1904())?;
    Ok(Some(f64_to_i64_finite(n)?))
}

fn opt_num_arg(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<Option<f64>, ExcelError> {
    let Some(v) = super::eval::eval_opt_arg_scalar(args.get(idx).and_then(|o| o.as_ref()), ctx)
    else {
        return Ok(None);
    };
    let n = coerce_to_number_in_epoch(&v, ctx.date_1904())?;
    if !n.is_finite() {
        return Err(ExcelError::Num);
    }
    Ok(Some(n))
}

fn opt_bool_arg(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<Option<bool>, ExcelError> {
    let Some(v) = super::eval::eval_opt_arg_scalar(args.get(idx).and_then(|o| o.as_ref()), ctx)
    else {
        return Ok(None);
    };
    Ok(Some(coerce_to_bool(&v)?))
}

fn extract_lambda_arg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Box<LambdaValue>, ExcelError> {
    let expr = arg.ok_or(ExcelError::Value)?;
    match eval_expr(expr, ctx) {
        EvalValue::Lambda(lam) => Ok(lam),
        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
        _ => Err(ExcelError::Value),
    }
}

fn expect_single_cell_result(
    val: EvalValue,
    ctx: &EvalContext<'_>,
) -> Result<CellValue, ExcelError> {
    match val {
        EvalValue::Missing => Ok(CellValue::Empty),
        EvalValue::Scalar(v) => Ok(v),
        EvalValue::Array(rows) => {
            if rows.len() == 1 && rows[0].len() == 1 {
                Ok(rows[0][0].clone())
            } else {
                Err(ExcelError::Calc)
            }
        }
        EvalValue::Ref(r) => {
            if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                return Err(ExcelError::Calc);
            }
            let a = &r.areas[0];
            if a.min_row == a.max_row && a.min_col == a.max_col {
                Ok(ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col))
            } else {
                Err(ExcelError::Calc)
            }
        }
        EvalValue::RefArray { rows, cols, items } => {
            if rows == 1 && cols == 1 {
                match items.into_iter().next() {
                    Some(Ok(_)) => Ok(CellValue::Error(ExcelError::Value)),
                    Some(Err(e)) => Ok(CellValue::Error(e)),
                    None => Ok(CellValue::Error(ExcelError::Value)),
                }
            } else {
                Err(ExcelError::Calc)
            }
        }
        EvalValue::Lambda(_) => Err(ExcelError::Calc),
    }
}

// ============================================================================
// Excel Sort Order Comparison & Hash Key
// ============================================================================

#[inline]
fn sort_type_rank(v: &CellValue) -> u8 {
    match v {
        CellValue::Number(_) => 0,
        CellValue::Text(_) => 1,
        CellValue::Bool(_) => 2,
        CellValue::Error(_) => 3,
        CellValue::Empty => 4,
    }
}

/// Excel sort comparison (`Number < Text (case-insensitive) < Bool (FALSE < TRUE) < Error`).
/// `Empty` always sorts last regardless of ascending or descending order.
pub(crate) fn excel_sort_compare(a: &CellValue, b: &CellValue, descending: bool) -> Ordering {
    match (a, b) {
        (CellValue::Empty, CellValue::Empty) => return Ordering::Equal,
        (CellValue::Empty, _) => return Ordering::Greater,
        (_, CellValue::Empty) => return Ordering::Less,
        _ => {}
    }

    let ord = match (a, b) {
        (CellValue::Number(x), CellValue::Number(y)) => {
            let nx = normalize_zero(*x);
            let ny = normalize_zero(*y);
            nx.total_cmp(&ny)
        }
        (CellValue::Text(x), CellValue::Text(y)) => {
            super::excel_formula_xll_calc::excel_compare_text_ci_excel_order(x, y)
        }
        (CellValue::Bool(x), CellValue::Bool(y)) => x.cmp(y),
        (CellValue::Error(x), CellValue::Error(y)) => (*x as u8).cmp(&(*y as u8)),
        _ => sort_type_rank(a).cmp(&sort_type_rank(b)),
    };

    if descending {
        ord.reverse()
    } else {
        ord
    }
}

#[derive(Clone)]
enum CellKeyVal {
    Empty,
    Number(u64),
    Text(String),
    Bool(bool),
    Error(u8),
}

impl CellKeyVal {
    fn variant_rank(&self) -> u8 {
        match self {
            CellKeyVal::Empty => 0,
            CellKeyVal::Number(_) => 1,
            CellKeyVal::Text(_) => 2,
            CellKeyVal::Bool(_) => 3,
            CellKeyVal::Error(_) => 4,
        }
    }

    fn from_cell(v: &CellValue) -> Self {
        match v {
            CellValue::Empty => CellKeyVal::Empty,
            CellValue::Number(n) => CellKeyVal::Number(normalize_zero(*n).to_bits()),
            CellValue::Text(s) => CellKeyVal::Text(s.clone()),
            CellValue::Bool(b) => CellKeyVal::Bool(*b),
            CellValue::Error(e) => CellKeyVal::Error(*e as u8),
        }
    }
}

impl Ord for CellKeyVal {
    fn cmp(&self, other: &Self) -> Ordering {
        match (self, other) {
            (CellKeyVal::Empty, CellKeyVal::Empty) => Ordering::Equal,
            (CellKeyVal::Number(a), CellKeyVal::Number(b)) => a.cmp(b),
            (CellKeyVal::Text(a), CellKeyVal::Text(b)) => {
                super::excel_formula_xll_calc::excel_compare_text_ci_excel_order(a, b)
            }
            (CellKeyVal::Bool(a), CellKeyVal::Bool(b)) => a.cmp(b),
            (CellKeyVal::Error(a), CellKeyVal::Error(b)) => a.cmp(b),
            _ => self.variant_rank().cmp(&other.variant_rank()),
        }
    }
}

impl PartialOrd for CellKeyVal {
    fn partial_cmp(&self, other: &Self) -> Option<Ordering> {
        Some(self.cmp(other))
    }
}

impl PartialEq for CellKeyVal {
    fn eq(&self, other: &Self) -> bool {
        self.cmp(other) == Ordering::Equal
    }
}

impl Eq for CellKeyVal {}

// ============================================================================
// Dynamic Array Generators: SEQUENCE, RANDARRAY, RANDBETWEEN
// ============================================================================

fn fn_sequence(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let raw_rows = match opt_num_arg(args, 0, ctx) {
        Ok(Some(r)) => r,
        Ok(None) => 1.0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let raw_cols = match opt_num_arg(args, 1, ctx) {
        Ok(Some(c)) => c,
        Ok(None) => 1.0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let start = match opt_num_arg(args, 2, ctx) {
        Ok(Some(s)) => s,
        Ok(None) => 1.0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let step = match opt_num_arg(args, 3, ctx) {
        Ok(Some(s)) => s,
        Ok(None) => 1.0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    if raw_rows < 0.0 || raw_cols < 0.0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let rows = match f64_to_i64_finite(raw_rows) {
        Ok(r) => r,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let cols = match f64_to_i64_finite(raw_cols) {
        Ok(c) => c,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if rows == 0 || cols == 0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }
    let r_cnt = rows as usize;
    let c_cnt = cols as usize;
    if let Err(e) = check_grid_bounds(r_cnt, c_cnt) {
        return EvalValue::Scalar(CellValue::Error(e));
    }

    let mut out = Vec::with_capacity(r_cnt);
    let mut cur = start;
    let mut first = true;
    let mut overflowed = !cur.is_finite();
    for _ in 0..r_cnt {
        let mut row = Vec::with_capacity(c_cnt);
        for _ in 0..c_cnt {
            if !first {
                if !overflowed {
                    match super::excel_formula_xll_calc::excel_add_sub_kb78113(
                        cur, step, false, true,
                    ) {
                        Ok(v) if v.is_finite() => cur = v,
                        _ => overflowed = true,
                    }
                }
            } else {
                first = false;
            }
            if overflowed {
                row.push(CellValue::Error(ExcelError::Num));
            } else {
                row.push(CellValue::Number(normalize_zero(cur)));
            }
        }
        out.push(row);
    }
    EvalValue::Array(out)
}

fn fn_randarray(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() > 5 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let rows = match opt_int_arg(args, 0, ctx) {
        Ok(Some(r)) => r,
        Ok(None) => 1,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let cols = match opt_int_arg(args, 1, ctx) {
        Ok(Some(c)) => c,
        Ok(None) => 1,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let min = match opt_num_arg(args, 2, ctx) {
        Ok(Some(v)) => v,
        Ok(None) => 0.0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let max = match opt_num_arg(args, 3, ctx) {
        Ok(Some(v)) => v,
        Ok(None) => 1.0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let whole = match opt_bool_arg(args, 4, ctx) {
        Ok(Some(b)) => b,
        Ok(None) => false,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    if rows < 0 || cols < 0 || min > max {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if rows == 0 || cols == 0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }
    let r_cnt = rows as usize;
    let c_cnt = cols as usize;
    if let Err(e) = check_grid_bounds(r_cnt, c_cnt) {
        return EvalValue::Scalar(CellValue::Error(e));
    }

    if whole {
        if min.fract() != 0.0 || max.fract() != 0.0 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        let lo = match f64_to_i64_finite(min) {
            Ok(v) => v,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        let hi = match f64_to_i64_finite(max) {
            Ok(v) => v,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        let span = (hi as i128 - lo as i128 + 1) as u128;
        let mut out = Vec::with_capacity(r_cnt);
        for _ in 0..r_cnt {
            let mut row = Vec::with_capacity(c_cnt);
            for _ in 0..c_cnt {
                let r = ((next_rand_u64() as u128) % span) as i128;
                row.push(CellValue::Number(normalize_zero((lo as i128 + r) as f64)));
            }
            out.push(row);
        }
        EvalValue::Array(out)
    } else {
        let span = max - min;
        let mut out = Vec::with_capacity(r_cnt);
        for _ in 0..r_cnt {
            let mut row = Vec::with_capacity(c_cnt);
            for _ in 0..c_cnt {
                let v = if span == 0.0 {
                    min
                } else {
                    min + next_rand_unit_f64() * span
                };
                row.push(CellValue::Number(normalize_zero(v)));
            }
            out.push(row);
        }
        EvalValue::Array(out)
    }
}

fn fn_randbetween(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    // P50-T05 (`EXCEL.EXE 20468` `0x0143c6cd`,
    // `ev_fb18dc9d8cb774099428f64f77e0433f70ad7a5c0cb05070a35243188bfcadec`):
    // `RANDBETWEEN(bottom, top)` validates `top` (`args[1]`) BEFORE `bottom` (`args[0]`),
    // so `RANDBETWEEN(1/0,)` -> `#N/A` and `RANDBETWEEN(,1/0)` -> `#DIV/0!`.
    let hi_v = match super::eval::eval_atp_req_scalar(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if matches!(hi_v, CellValue::Bool(_)) {
        return CellValue::Error(ExcelError::Value);
    }
    let hi_f = match coerce_to_number_in_epoch(&hi_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let lo_v = match super::eval::eval_atp_req_scalar(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if matches!(lo_v, CellValue::Bool(_)) {
        return CellValue::Error(ExcelError::Value);
    }
    let lo_f = match coerce_to_number_in_epoch(&lo_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    // P51-T05 (`EXCEL.EXE 20468` `0x0143c6cd`, `0x00cb09cf`, `0x00903f12`,
    // `ev_18b7f07547477bc1bb5305811d3cc2d1ca39ec32bb0e0d73ff763e2f12b6e722`,
    // `ev_194a9ed6670de493f5b0e43c63f77a845ddee35145e137338166a187ba5b2dae`,
    // `ev_ded2686156720d554cba99bd2fca9bd6890bfcf08bb6a5a8318b6b271fc535aa`):
    // Reject only raw `lo_f > hi_f` (`#NUM!`), then compute `lo = ceil(bottom)`,
    // `hi = floor(top)`, `span = (hi - lo) + 1.0`, `floor(span * u) + lo` (so fractional
    // brackets containing no integer such as `(51.1, 51.9)` -> `span = 0` -> `52.0`,
    // `(-51.9, -51.1)` -> `-51.0`).
    if !lo_f.is_finite() || !hi_f.is_finite() || lo_f > hi_f {
        return CellValue::Error(ExcelError::Num);
    }
    let lo = lo_f.ceil();
    let hi = hi_f.floor();
    let span = (hi - lo) + 1.0;
    if !span.is_finite() || span < 0.0 {
        return CellValue::Error(ExcelError::Num);
    }
    let u = ((next_rand_u64() >> 11) as f64) * (1.0 / ((1u64 << 53) as f64));
    let res = (span * u).floor() + lo;
    if !res.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    CellValue::Number(normalize_zero(res))
}

// ============================================================================
// FILTER, SORT, SORTBY, UNIQUE
// ============================================================================

fn fn_filter(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let (Some(arr_expr), Some(inc_expr)) = (args[0].as_ref(), args[1].as_ref()) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let mut grids = match eval_aligned_grids(&[arr_expr, inc_expr], ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let (Some(inc), Some(arr)) = (grids.pop(), grids.pop()) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };

    let arr_r = arr.len();
    let arr_c = arr[0].len();
    let inc_r = inc.len();
    let inc_c = inc[0].len();

    let by_rows = if inc_c == 1 && inc_r == arr_r {
        true
    } else if inc_r == 1 && inc_c == arr_c {
        false
    } else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };

    let mask_len = if by_rows { inc_r } else { inc_c };
    let mut keep = Vec::with_capacity(mask_len);
    if by_rows {
        for row in inc.iter().take(mask_len) {
            match coerce_to_bool(&row[0]) {
                Ok(b) => keep.push(b),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
    } else {
        for cell in inc[0].iter().take(mask_len) {
            match coerce_to_bool(cell) {
                Ok(b) => keep.push(b),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
    }

    let out: Vec<Vec<CellValue>> = if by_rows {
        arr.into_iter()
            .enumerate()
            .filter_map(|(r, row)| keep[r].then_some(row))
            .collect()
    } else {
        let kept_cols: Vec<usize> = keep
            .iter()
            .enumerate()
            .filter_map(|(c, &k)| k.then_some(c))
            .collect();
        if kept_cols.is_empty() {
            Vec::new()
        } else {
            arr.into_iter()
                .map(|row| kept_cols.iter().map(|&c| row[c].clone()).collect())
                .collect()
        }
    };

    if out.is_empty() || out[0].is_empty() {
        if let Some(fb_ev) = super::eval::eval_opt_arg(args.get(2).and_then(|o| o.as_ref()), ctx) {
            // P39-T01 & P51-T06: `FILTER`'s `if_empty` fallback always materializes to values
            // (never a `Ref`): single-cell blank `Ref` (`A5`) coerces to `0.0` (`ISBLANK=FALSE,
            // ISNUMBER=TRUE, ISREF=FALSE`), multi-cell `Ref` (`A4:A6`) materializes as an
            // `Array` preserving blank cells (`COUNT=1`), while `EvalValue::Missing` falls
            // through to `#CALC!`.
            return match fb_ev {
                EvalValue::Ref(r) => {
                    if r.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
                    } else if r.areas.len() != 1 {
                        EvalValue::Scalar(CellValue::Error(ExcelError::Value))
                    } else {
                        let a = &r.areas[0];
                        if a.min_row == a.max_row && a.min_col == a.max_col {
                            match ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col) {
                                CellValue::Empty => EvalValue::Scalar(CellValue::Number(0.0)),
                                other => EvalValue::Scalar(other),
                            }
                        } else {
                            match materialize_sheet_area(a, ctx) {
                                Ok(grid) => EvalValue::Array(grid),
                                Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                            }
                        }
                    }
                }
                EvalValue::Scalar(CellValue::Empty) => EvalValue::Scalar(CellValue::Number(0.0)),
                other => other,
            };
        }
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }
    EvalValue::Array(out)
}

fn parse_sort_keys_arg(
    expr: Option<&Expr>,
    default_val: i64,
    ctx: &EvalContext<'_>,
) -> Result<Vec<i64>, ExcelError> {
    let Some(ev) = super::eval::eval_opt_arg(expr, ctx) else {
        return Ok(vec![default_val]);
    };
    let grid = eval_to_array_grid(ev, ctx)?;
    let mut out = Vec::new();
    for row in grid {
        for cell in row {
            let n = coerce_to_number_in_epoch(&cell, ctx.date_1904())?;
            out.push(f64_to_i64_finite(n)?);
        }
    }
    if out.is_empty() {
        Err(ExcelError::Value)
    } else {
        Ok(out)
    }
}

fn fn_sort(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let sort_indices = match parse_sort_keys_arg(args.get(1).and_then(|o| o.as_ref()), 1, ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let sort_orders = match parse_sort_keys_arg(args.get(2).and_then(|o| o.as_ref()), 1, ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let by_col = match opt_bool_arg(args, 3, ctx) {
        Ok(Some(b)) => b,
        Ok(None) => false,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    for &ord in &sort_orders {
        if ord != 1 && ord != -1 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
    }
    if sort_orders.len() != 1 && sort_orders.len() != sort_indices.len() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let rows = grid.len();
    let cols = grid[0].len();
    let key_limit = if by_col { rows } else { cols } as i64;
    let mut keys: Vec<(usize, bool)> = Vec::with_capacity(sort_indices.len());
    for (i, &idx) in sort_indices.iter().enumerate() {
        if idx < 1 || idx > key_limit {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        let ord = if sort_orders.len() == 1 {
            sort_orders[0]
        } else {
            sort_orders[i]
        };
        keys.push(((idx - 1) as usize, ord == -1));
    }

    if !by_col {
        let mut order: Vec<usize> = (0..rows).collect();
        order.sort_by(|&ra, &rb| {
            for &(col_idx, desc) in &keys {
                let c = excel_sort_compare(&grid[ra][col_idx], &grid[rb][col_idx], desc);
                if c != Ordering::Equal {
                    return c;
                }
            }
            Ordering::Equal
        });
        let out = order.into_iter().map(|r| grid[r].clone()).collect();
        EvalValue::Array(out)
    } else {
        let mut order: Vec<usize> = (0..cols).collect();
        order.sort_by(|&ca, &cb| {
            for &(row_idx, desc) in &keys {
                let c = excel_sort_compare(&grid[row_idx][ca], &grid[row_idx][cb], desc);
                if c != Ordering::Equal {
                    return c;
                }
            }
            Ordering::Equal
        });
        let mut out = Vec::with_capacity(rows);
        for src_row in &grid {
            let mut row = Vec::with_capacity(cols);
            for &c in &order {
                row.push(src_row[c].clone());
            }
            out.push(row);
        }
        EvalValue::Array(out)
    }
}

fn fn_sortby(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(arr_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };

    let mut exprs_to_align: Vec<&Expr> = vec![arr_expr];
    let mut pair_orders: Vec<i64> = Vec::new();
    let mut i = 1usize;
    while i < args.len() {
        let Some(by_expr) = args[i].as_ref() else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        exprs_to_align.push(by_expr);
        let ord = if i + 1 < args.len() {
            match opt_int_arg(args, i + 1, ctx) {
                Ok(Some(v)) => v,
                Ok(None) => 1,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        } else {
            1
        };
        if ord != 1 && ord != -1 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        pair_orders.push(ord);
        i += 2;
    }

    let mut grids = match eval_aligned_grids(&exprs_to_align, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let arr = grids.remove(0);
    let arr_r = arr.len();
    let arr_c = arr[0].len();

    let mut sort_by_rows: Option<bool> = None;
    let mut key_vecs: Vec<(Vec<CellValue>, bool)> = Vec::with_capacity(grids.len());

    for (g, ord) in grids.into_iter().zip(pair_orders) {
        let gr = g.len();
        let gc = g[0].len();
        if gr > 1 && gc > 1 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        let is_row_dir = if gc == 1 && gr == arr_r {
            true
        } else if gr == 1 && gc == arr_c {
            false
        } else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        match sort_by_rows {
            Some(prev) if prev != is_row_dir => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            None => sort_by_rows = Some(is_row_dir),
            _ => {}
        }
        let flat = if is_row_dir {
            g.into_iter().map(|mut r| r.remove(0)).collect()
        } else {
            g.into_iter().next().unwrap_or_default()
        };
        key_vecs.push((flat, ord == -1));
    }

    let by_rows = sort_by_rows.unwrap_or(true);
    if by_rows {
        let mut order: Vec<usize> = (0..arr_r).collect();
        order.sort_by(|&a, &b| {
            for (vec, desc) in &key_vecs {
                let c = excel_sort_compare(&vec[a], &vec[b], *desc);
                if c != Ordering::Equal {
                    return c;
                }
            }
            Ordering::Equal
        });
        EvalValue::Array(order.into_iter().map(|r| arr[r].clone()).collect())
    } else {
        let mut order: Vec<usize> = (0..arr_c).collect();
        order.sort_by(|&a, &b| {
            for (vec, desc) in &key_vecs {
                let c = excel_sort_compare(&vec[a], &vec[b], *desc);
                if c != Ordering::Equal {
                    return c;
                }
            }
            Ordering::Equal
        });
        let mut out = Vec::with_capacity(arr_r);
        for row in &arr {
            out.push(order.iter().map(|&c| row[c].clone()).collect());
        }
        EvalValue::Array(out)
    }
}

fn fn_unique(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let by_col = match opt_bool_arg(args, 1, ctx) {
        Ok(Some(b)) => b,
        Ok(None) => false,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let exactly_once = match opt_bool_arg(args, 2, ctx) {
        Ok(Some(b)) => b,
        Ok(None) => false,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let rows = grid.len();
    let cols = grid[0].len();

    if !by_col {
        let mut counts: BTreeMap<Vec<CellKeyVal>, usize> = BTreeMap::new();
        let mut keys: Vec<Vec<CellKeyVal>> = Vec::with_capacity(rows);
        for row in &grid {
            let k: Vec<CellKeyVal> = row.iter().map(CellKeyVal::from_cell).collect();
            *counts.entry(k.clone()).or_insert(0) += 1;
            keys.push(k);
        }
        let mut seen = BTreeSet::new();
        let mut out = Vec::new();
        for (r_idx, row) in grid.into_iter().enumerate() {
            let k = &keys[r_idx];
            if exactly_once {
                if counts.get(k) == Some(&1) {
                    out.push(row);
                }
            } else if seen.insert(k.clone()) {
                out.push(row);
            }
        }
        if out.is_empty() {
            EvalValue::Scalar(CellValue::Error(ExcelError::Calc))
        } else {
            EvalValue::Array(out)
        }
    } else {
        let mut counts: BTreeMap<Vec<CellKeyVal>, usize> = BTreeMap::new();
        let mut keys: Vec<Vec<CellKeyVal>> = Vec::with_capacity(cols);
        for c in 0..cols {
            let k: Vec<CellKeyVal> = grid
                .iter()
                .map(|row| CellKeyVal::from_cell(&row[c]))
                .collect();
            *counts.entry(k.clone()).or_insert(0) += 1;
            keys.push(k);
        }
        let mut seen = BTreeSet::new();
        let mut kept_cols = Vec::new();
        for (c, k) in keys.iter().enumerate() {
            if exactly_once {
                if counts.get(k) == Some(&1) {
                    kept_cols.push(c);
                }
            } else if seen.insert(k.clone()) {
                kept_cols.push(c);
            }
        }
        if kept_cols.is_empty() {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
        }
        let mut out = Vec::with_capacity(rows);
        for row in &grid {
            out.push(kept_cols.iter().map(|&c| row[c].clone()).collect());
        }
        EvalValue::Array(out)
    }
}

// ============================================================================
// Shape Combinators: TRANSPOSE, CHOOSECOLS/ROWS, TAKE/DROP, TOCOL/TOROW,
// WRAPROWS/WRAPCOLS, VSTACK/HSTACK, EXPAND
// ============================================================================

fn fn_transpose(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let rows = grid.len();
    let cols = grid[0].len();
    let mut out = vec![vec![CellValue::Empty; rows]; cols];
    for (r, row) in grid.into_iter().enumerate() {
        for (c, val) in row.into_iter().enumerate() {
            out[c][r] = val;
        }
    }
    EvalValue::Array(out)
}

fn fn_choose_slice(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_cols: bool) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let rows = grid.len();
    let cols = grid[0].len();
    let limit = if is_cols { cols } else { rows } as i64;

    let mut chosen = Vec::new();
    for arg in &args[1..] {
        let Some(expr) = arg.as_ref() else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        let idx_grid = match eval_to_array_grid(eval_expr(expr, ctx), ctx) {
            Ok(g) => g,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        for row in idx_grid {
            for cell in row {
                let raw = match coerce_to_number_in_epoch(&cell, ctx.date_1904())
                    .and_then(f64_to_i64_finite)
                {
                    Ok(v) => v,
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                };
                if raw == 0 || raw.abs() > limit {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                let zero_idx = if raw > 0 {
                    (raw - 1) as usize
                } else {
                    (limit + raw) as usize
                };
                chosen.push(zero_idx);
            }
        }
    }
    if chosen.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if is_cols {
        if let Err(e) = check_grid_bounds(rows, chosen.len()) {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        let mut out = Vec::with_capacity(rows);
        for r in &grid {
            out.push(chosen.iter().map(|&c| r[c].clone()).collect());
        }
        EvalValue::Array(out)
    } else {
        if let Err(e) = check_grid_bounds(chosen.len(), cols) {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        EvalValue::Array(chosen.iter().map(|&r| grid[r].clone()).collect())
    }
}

fn fn_take_drop(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_take: bool) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let row_arg = match opt_int_arg(args, 1, ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let col_arg = match opt_int_arg(args, 2, ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if row_arg.is_none() && col_arg.is_none() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if is_take && (row_arg == Some(0) || col_arg == Some(0)) {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let total_r = grid.len();
    let total_c = grid[0].len();

    let (r_start, r_end) = slice_range(total_r, row_arg, is_take);
    let (c_start, c_end) = slice_range(total_c, col_arg, is_take);

    if r_start >= r_end || c_start >= c_end {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }
    let out = grid[r_start..r_end]
        .iter()
        .map(|row| row[c_start..c_end].to_vec())
        .collect();
    EvalValue::Array(out)
}

fn slice_range(total: usize, count: Option<i64>, is_take: bool) -> (usize, usize) {
    let Some(n) = count else {
        return (0, total);
    };
    if is_take {
        if n == 0 {
            (0, 0)
        } else if n > 0 {
            (0, (n as usize).min(total))
        } else {
            let take_cnt = (n.saturating_abs() as usize).min(total);
            (total - take_cnt, total)
        }
    } else if n >= 0 {
        let drop_cnt = (n as usize).min(total);
        (drop_cnt, total)
    } else {
        let drop_cnt = (n.saturating_abs() as usize).min(total);
        (0, total - drop_cnt)
    }
}

fn fn_tocol_torow(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_col: bool) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let ignore = match opt_int_arg(args, 1, ctx) {
        Ok(Some(v)) => v,
        Ok(None) => 0,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if !(0..=3).contains(&ignore) {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let scan_by_col = match opt_bool_arg(args, 2, ctx) {
        Ok(Some(b)) => b,
        Ok(None) => false,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let rows = grid.len();
    let cols = grid[0].len();
    let mut flat = Vec::with_capacity(rows * cols);

    let keep = |v: &CellValue| -> bool {
        let is_blank = matches!(v, CellValue::Empty);
        let is_err = matches!(v, CellValue::Error(_));
        match ignore {
            0 => true,
            1 => !is_blank,
            2 => !is_err,
            3 => !is_blank && !is_err,
            _ => true,
        }
    };

    if !scan_by_col {
        for row in &grid {
            for cell in row {
                if keep(cell) {
                    flat.push(cell.clone());
                }
            }
        }
    } else {
        for c in 0..cols {
            for row in &grid {
                if keep(&row[c]) {
                    flat.push(row[c].clone());
                }
            }
        }
    }

    if flat.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }
    if is_col {
        EvalValue::Array(flat.into_iter().map(|v| vec![v]).collect())
    } else {
        EvalValue::Array(vec![flat])
    }
}

fn fn_wrap(args: &[Option<Expr>], ctx: &EvalContext<'_>, wrap_rows: bool) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let rows = grid.len();
    let cols = grid[0].len();
    if rows > 1 && cols > 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let wrap_count = match opt_int_arg(args, 1, ctx) {
        Ok(Some(n)) if n >= 1 => n as usize,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let pad = super::eval::eval_opt_arg_scalar(args.get(2).and_then(|o| o.as_ref()), ctx)
        .unwrap_or(CellValue::Error(ExcelError::Na));

    let vec_vals: Vec<CellValue> = grid.into_iter().flatten().collect();
    let len = vec_vals.len();
    let chunks = len.div_ceil(wrap_count);

    if wrap_rows {
        if let Err(e) = check_grid_bounds(chunks, wrap_count) {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        let mut out = Vec::with_capacity(chunks);
        for chunk_idx in 0..chunks {
            let mut row = Vec::with_capacity(wrap_count);
            for offset in 0..wrap_count {
                let pos = chunk_idx * wrap_count + offset;
                row.push(vec_vals.get(pos).cloned().unwrap_or_else(|| pad.clone()));
            }
            out.push(row);
        }
        EvalValue::Array(out)
    } else {
        if let Err(e) = check_grid_bounds(wrap_count, chunks) {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        let mut out = vec![vec![pad.clone(); chunks]; wrap_count];
        for (pos, val) in vec_vals.into_iter().enumerate() {
            let c = pos / wrap_count;
            let r = pos % wrap_count;
            out[r][c] = val;
        }
        EvalValue::Array(out)
    }
}

fn fn_vstack(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut grids = Vec::with_capacity(args.len());
    let mut total_rows = 0usize;
    let mut max_cols = 0usize;
    for arg in args {
        let g = match eval_single_grid(arg.as_ref(), ctx) {
            Ok(g) => g,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        total_rows += g.len();
        max_cols = max_cols.max(g[0].len());
        grids.push(g);
    }
    if let Err(e) = check_grid_bounds(total_rows, max_cols) {
        return EvalValue::Scalar(CellValue::Error(e));
    }
    let mut out = Vec::with_capacity(total_rows);
    for g in grids {
        for mut row in g {
            if row.len() < max_cols {
                row.resize(max_cols, CellValue::Error(ExcelError::Na));
            }
            out.push(row);
        }
    }
    EvalValue::Array(out)
}

fn fn_hstack(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut grids = Vec::with_capacity(args.len());
    let mut max_rows = 0usize;
    let mut total_cols = 0usize;
    for arg in args {
        let g = match eval_single_grid(arg.as_ref(), ctx) {
            Ok(g) => g,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        max_rows = max_rows.max(g.len());
        total_cols += g[0].len();
        grids.push(g);
    }
    if let Err(e) = check_grid_bounds(max_rows, total_cols) {
        return EvalValue::Scalar(CellValue::Error(e));
    }
    let mut out = vec![Vec::with_capacity(total_cols); max_rows];
    for g in grids {
        let gc = g[0].len();
        let gr = g.len();
        for (r, row) in g.into_iter().enumerate() {
            out[r].extend(row);
        }
        for r in out.iter_mut().take(max_rows).skip(gr) {
            r.extend(std::iter::repeat_n(CellValue::Error(ExcelError::Na), gc));
        }
    }
    EvalValue::Array(out)
}

fn fn_expand(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let src_r = grid.len();
    let src_c = grid[0].len();
    let target_r = match opt_int_arg(args, 1, ctx) {
        Ok(Some(r)) => r,
        Ok(None) => src_r as i64,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let target_c = match opt_int_arg(args, 2, ctx) {
        Ok(Some(c)) => c,
        Ok(None) => src_c as i64,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if target_r < src_r as i64 || target_c < src_c as i64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let out_r = target_r as usize;
    let out_c = target_c as usize;
    if let Err(e) = check_grid_bounds(out_r, out_c) {
        return EvalValue::Scalar(CellValue::Error(e));
    }
    let pad = super::eval::eval_opt_arg_scalar(args.get(3).and_then(|o| o.as_ref()), ctx)
        .unwrap_or(CellValue::Error(ExcelError::Na));

    let mut out = Vec::with_capacity(out_r);
    for mut row in grid {
        row.resize(out_c, pad.clone());
        out.push(row);
    }
    for _ in src_r..out_r {
        out.push(vec![pad.clone(); out_c]);
    }
    EvalValue::Array(out)
}

// ============================================================================
// Lexical Scope & Higher-Order Functional Engine: LET, LAMBDA, ISOMITTED,
// MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY
// ============================================================================

fn fn_let(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut cur_locals = ctx.locals.clone();
    let mut cur_omitted = ctx.omitted_locals.clone();
    let pair_count = (args.len() - 1) / 2;
    let mut seen_in_call = BTreeSet::new();

    for i in 0..pair_count {
        let Some(Expr::Name(raw_name)) = args[i * 2].as_ref() else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        let key = raw_name.to_lowercase();
        if !seen_in_call.insert(key.clone()) {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        let bind_ctx = EvalContext {
            wb: ctx.wb,
            origin_sheet_idx: ctx.origin_sheet_idx,
            origin_coord: ctx.origin_coord,
            locals: cur_locals.clone(),
            omitted_locals: cur_omitted.clone(),
            active_names: ctx.active_names.clone(),
            current_defined_name_key: ctx.current_defined_name_key.clone(),
            recursion_depth: ctx.recursion_depth,
            override_cell: ctx.override_cell.clone(),
            compiled_vba: ctx.compiled_vba,
            self_cycle_tracker: ctx.self_cycle_tracker.clone(),
            scc_members: ctx.scc_members.clone(),
            active_circular_cells: ctx.active_circular_cells.clone(),
            downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
            scc_peer_reads: ctx.scc_peer_reads.clone(),
        };
        let mut val = if let Some(val_expr) = args[i * 2 + 1].as_ref() {
            eval_expr(val_expr, &bind_ctx)
        } else {
            // P34-T03, P48-T08, P49-T06: Omitted `LET(x,,...)` binds first-class `EvalValue::Missing`
            // (`xltypeMissing` `0x0080`), preserved through `(...)`, `IF`, `CHOOSE`, `LET`, `LAMBDA`.
            EvalValue::Missing
        };
        if let EvalValue::Lambda(ref mut lam) = val {
            if lam.self_name.is_none() {
                lam.self_name = Some(key.clone());
            }
        }
        if matches!(val, EvalValue::Missing) {
            cur_omitted.insert(key.clone());
        } else {
            cur_omitted.remove(&key);
        }
        cur_locals.insert(key, val);
    }

    let Some(body_expr) = args.last().and_then(|o| o.as_ref()) else {
        // P34-T03 & P50-T05: Omitted `LET(x,5,)` body yields first-class `EvalValue::Missing`
        // (top-level displays `0.0`, while `EDATE(LET(z,50,),1)` receives `xltypeMissing` -> `#N/A`).
        return EvalValue::Missing;
    };
    let body_ctx = EvalContext {
        wb: ctx.wb,
        origin_sheet_idx: ctx.origin_sheet_idx,
        origin_coord: ctx.origin_coord,
        locals: cur_locals,
        omitted_locals: cur_omitted,
        active_names: ctx.active_names.clone(),
        current_defined_name_key: ctx.current_defined_name_key.clone(),
        recursion_depth: ctx.recursion_depth,
        override_cell: ctx.override_cell.clone(),
        compiled_vba: ctx.compiled_vba,
        self_cycle_tracker: ctx.self_cycle_tracker.clone(),
        scc_members: ctx.scc_members.clone(),
        active_circular_cells: ctx.active_circular_cells.clone(),
        downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
        scc_peer_reads: ctx.scc_peer_reads.clone(),
    };
    eval_expr(body_expr, &body_ctx)
}

fn fn_lambda(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut params = Vec::with_capacity(args.len() - 1);
    let mut seen = BTreeSet::new();
    for param_opt in &args[..args.len() - 1] {
        let Some(Expr::Name(p)) = param_opt.as_ref() else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        let low = p.to_lowercase();
        if !seen.insert(low) {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        params.push(p.clone());
    }
    let Some(body) = args.last().and_then(|o| o.as_ref()) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    EvalValue::Lambda(Box::new(LambdaValue {
        params,
        body: body.clone(),
        captured_locals: ctx.locals.clone(),
        captured_omitted: ctx.omitted_locals.clone(),
        self_name: None,
    }))
}

fn fn_isomitted(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let matched = match args[0].as_ref() {
        None => true,
        Some(expr) => matches!(eval_expr(expr, ctx), EvalValue::Missing),
    };
    CellValue::Bool(matched)
}

fn fn_map(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let lam = match extract_lambda_arg(args.last().and_then(|o| o.as_ref()), ctx) {
        Ok(l) => l,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let arr_count = args.len() - 1;
    if lam.params.len() != arr_count {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut grids = Vec::with_capacity(arr_count);
    for arg in &args[..arr_count] {
        match eval_single_grid(arg.as_ref(), ctx) {
            Ok(g) => grids.push(g),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    }

    let mut out_r = 1usize;
    let mut out_c = 1usize;
    for g in &grids {
        let gr = g.len();
        let gc = g[0].len();
        if gr != 1 && out_r != 1 && gr != out_r {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        if gc != 1 && out_c != 1 && gc != out_c {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        if gr > 1 {
            out_r = gr;
        }
        if gc > 1 {
            out_c = gc;
        }
    }
    if let Err(e) = check_grid_bounds(out_r, out_c) {
        return EvalValue::Scalar(CellValue::Error(e));
    }

    let mut out = Vec::with_capacity(out_r);
    let mut call_args = Vec::with_capacity(arr_count);
    for r in 0..out_r {
        let mut out_row = Vec::with_capacity(out_c);
        for c in 0..out_c {
            call_args.clear();
            for g in &grids {
                let gr = if g.len() == 1 { 0 } else { r };
                let gc = if g[0].len() == 1 { 0 } else { c };
                call_args.push(EvalValue::Scalar(g[gr][gc].clone()));
            }
            let res = invoke_lambda_values(&lam, &call_args, ctx);
            match expect_single_cell_result(res, ctx) {
                Ok(v) => out_row.push(v),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
        out.push(out_row);
    }
    EvalValue::Array(out)
}

fn fn_reduce(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let (init_opt, arr_opt, lam_opt) = if args.len() == 2 {
        (None, args[0].as_ref(), args[1].as_ref())
    } else {
        (args[0].as_ref(), args[1].as_ref(), args[2].as_ref())
    };
    let lam = match extract_lambda_arg(lam_opt, ctx) {
        Ok(l) => l,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if lam.params.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(arr_opt, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let mut acc =
        super::eval::eval_opt_arg(init_opt, ctx).unwrap_or(EvalValue::Scalar(CellValue::Empty));
    for row in grid {
        for cell in row {
            acc = invoke_lambda_values(&lam, &[acc, EvalValue::Scalar(cell)], ctx);
        }
    }
    acc
}

fn fn_scan(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let (init_opt, arr_opt, lam_opt) = if args.len() == 2 {
        (None, args[0].as_ref(), args[1].as_ref())
    } else {
        (args[0].as_ref(), args[1].as_ref(), args[2].as_ref())
    };
    let lam = match extract_lambda_arg(lam_opt, ctx) {
        Ok(l) => l,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if lam.params.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(arr_opt, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let mut acc =
        super::eval::eval_opt_arg(init_opt, ctx).unwrap_or(EvalValue::Scalar(CellValue::Empty));
    let mut out = Vec::with_capacity(grid.len());
    for row in grid {
        let mut out_row = Vec::with_capacity(row.len());
        for cell in row {
            let next = invoke_lambda_values(&lam, &[acc, EvalValue::Scalar(cell)], ctx);
            let scalar = match expect_single_cell_result(next, ctx) {
                Ok(v) => v,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            };
            acc = EvalValue::Scalar(scalar.clone());
            out_row.push(scalar);
        }
        out.push(out_row);
    }
    EvalValue::Array(out)
}

fn fn_by_axis(args: &[Option<Expr>], ctx: &EvalContext<'_>, by_row: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let lam = match extract_lambda_arg(args[1].as_ref(), ctx) {
        Ok(l) => l,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if lam.params.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let rows = grid.len();
    let cols = grid[0].len();
    if by_row {
        let mut out = Vec::with_capacity(rows);
        for row in grid {
            let slice = EvalValue::Array(vec![row]);
            let res = invoke_lambda_values(&lam, &[slice], ctx);
            match expect_single_cell_result(res, ctx) {
                Ok(v) => out.push(vec![v]),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
        EvalValue::Array(out)
    } else {
        let mut out_row = Vec::with_capacity(cols);
        for c in 0..cols {
            let col_vec: Vec<Vec<CellValue>> = grid.iter().map(|r| vec![r[c].clone()]).collect();
            let slice = EvalValue::Array(col_vec);
            let res = invoke_lambda_values(&lam, &[slice], ctx);
            match expect_single_cell_result(res, ctx) {
                Ok(v) => out_row.push(v),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
        EvalValue::Array(vec![out_row])
    }
}

fn fn_makearray(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let rows = match opt_int_arg(args, 0, ctx) {
        Ok(Some(r)) => r,
        Ok(None) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let cols = match opt_int_arg(args, 1, ctx) {
        Ok(Some(c)) => c,
        Ok(None) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if rows < 1 || cols < 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let r_cnt = rows as usize;
    let c_cnt = cols as usize;
    if let Err(e) = check_grid_bounds(r_cnt, c_cnt) {
        return EvalValue::Scalar(CellValue::Error(e));
    }
    let lam = match extract_lambda_arg(args[2].as_ref(), ctx) {
        Ok(l) => l,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if lam.params.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let mut out = Vec::with_capacity(r_cnt);
    for r in 0..r_cnt {
        let mut out_row = Vec::with_capacity(c_cnt);
        for c in 0..c_cnt {
            let res = invoke_lambda_values(
                &lam,
                &[
                    EvalValue::Scalar(CellValue::Number((r + 1) as f64)),
                    EvalValue::Scalar(CellValue::Number((c + 1) as f64)),
                ],
                ctx,
            );
            match expect_single_cell_result(res, ctx) {
                Ok(v) => out_row.push(v),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
        out.push(out_row);
    }
    EvalValue::Array(out)
}

// ============================================================================
// Phase 12B M365 Functions: PERCENTOF, TRIMRANGE, GROUPBY, PIVOTBY
// ============================================================================

fn sum_numeric_grid_checked(grid: &[Vec<CellValue>]) -> Result<f64, ExcelError> {
    let mut sum = 0.0;
    for row in grid {
        for cell in row {
            match cell {
                CellValue::Error(e) => return Err(*e),
                CellValue::Number(n) => {
                    if n.is_finite() {
                        sum += *n;
                    }
                }
                CellValue::Empty | CellValue::Text(_) | CellValue::Bool(_) => {}
            }
        }
    }
    if !sum.is_finite() {
        return Err(ExcelError::Num);
    }
    Ok(sum)
}

fn fn_percentof(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let subset_grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    let total_grid = match eval_single_grid(args[1].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    let sub = match sum_numeric_grid_checked(&subset_grid) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let tot = match sum_numeric_grid_checked(&total_grid) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if tot == 0.0 {
        CellValue::Error(ExcelError::Div0)
    } else {
        CellValue::Number(normalize_zero(sub / tot))
    }
}

fn is_trimrange_blank(v: &CellValue) -> bool {
    match v {
        CellValue::Empty => true,
        CellValue::Text(s) => s.is_empty(),
        _ => false,
    }
}

fn fn_trimrange(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let trim_rows = match opt_int_arg(args, 1, ctx) {
        Ok(Some(v)) if (0..=3).contains(&v) => v,
        Ok(None) => 3,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let trim_cols = match opt_int_arg(args, 2, ctx) {
        Ok(Some(v)) if (0..=3).contains(&v) => v,
        Ok(None) => 3,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let rows = grid.len();
    let cols = grid.first().map_or(0, Vec::len);
    if rows == 0 || cols == 0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let mut r0 = 0usize;
    let mut r1 = rows;
    if matches!(trim_rows, 1 | 3) {
        while r0 < r1 && grid[r0].iter().all(is_trimrange_blank) {
            r0 += 1;
        }
    }
    if matches!(trim_rows, 2 | 3) {
        while r1 > r0 && grid[r1 - 1].iter().all(is_trimrange_blank) {
            r1 -= 1;
        }
    }
    if r0 >= r1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let mut c0 = 0usize;
    let mut c1 = cols;
    if matches!(trim_cols, 1 | 3) {
        while c0 < c1 && (r0..r1).all(|r| is_trimrange_blank(&grid[r][c0])) {
            c0 += 1;
        }
    }
    if matches!(trim_cols, 2 | 3) {
        while c1 > c0 && (r0..r1).all(|r| is_trimrange_blank(&grid[r][c1 - 1])) {
            c1 -= 1;
        }
    }
    if c0 >= c1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let out: Vec<Vec<CellValue>> = (r0..r1).map(|r| grid[r][c0..c1].to_vec()).collect();
    EvalValue::Array(out)
}

#[derive(Clone)]
enum EtaOrLambda {
    Consol(crate::grid::pivot::ConsolidationFunction),
    PercentOf,
    Concat,
    ArrayToText,
    And,
    Or,
    Lambda(Box<LambdaValue>),
}

fn strip_eta_prefix(raw: &str) -> &str {
    fn up_check<'a>(s: &'a str, pfx: &str) -> Option<&'a str> {
        if s.is_char_boundary(pfx.len()) && s[..pfx.len()].eq_ignore_ascii_case(pfx) {
            Some(&s[pfx.len()..])
        } else {
            None
        }
    }
    let s = up_check(raw, "_xlfn.").unwrap_or(raw);
    up_check(s, "_xleta.").unwrap_or(s)
}

fn resolve_eta_or_lambda(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<EtaOrLambda, ExcelError> {
    let expr = arg.ok_or(ExcelError::Value)?;
    if let Expr::Name(raw) = expr {
        let lower = raw.to_lowercase();
        if !ctx.locals.contains_key(&lower)
            && ctx
                .wb
                .lookup_defined_name(raw, ctx.wb.sheet_by_index(ctx.origin_sheet_idx).name())
                .is_none()
        {
            let norm = strip_eta_prefix(raw).to_ascii_uppercase();
            use crate::grid::pivot::ConsolidationFunction;
            let mapped = match norm.as_str() {
                "SUM" => Some(EtaOrLambda::Consol(ConsolidationFunction::Sum)),
                "AVERAGE" => Some(EtaOrLambda::Consol(ConsolidationFunction::Average)),
                "COUNT" => Some(EtaOrLambda::Consol(ConsolidationFunction::CountNums)),
                "COUNTA" => Some(EtaOrLambda::Consol(ConsolidationFunction::Count)),
                "MIN" => Some(EtaOrLambda::Consol(ConsolidationFunction::Min)),
                "MAX" => Some(EtaOrLambda::Consol(ConsolidationFunction::Max)),
                "MEDIAN" => Some(EtaOrLambda::Consol(ConsolidationFunction::Median)),
                "PRODUCT" => Some(EtaOrLambda::Consol(ConsolidationFunction::Product)),
                "STDEV" | "STDEV.S" => Some(EtaOrLambda::Consol(ConsolidationFunction::StDev)),
                "STDEVP" | "STDEV.P" => Some(EtaOrLambda::Consol(ConsolidationFunction::StDevP)),
                "VAR" | "VAR.S" => Some(EtaOrLambda::Consol(ConsolidationFunction::Var)),
                "VARP" | "VAR.P" => Some(EtaOrLambda::Consol(ConsolidationFunction::VarP)),
                "PERCENTOF" => Some(EtaOrLambda::PercentOf),
                "CONCAT" => Some(EtaOrLambda::Concat),
                "ARRAYTOTEXT" => Some(EtaOrLambda::ArrayToText),
                "AND" => Some(EtaOrLambda::And),
                "OR" => Some(EtaOrLambda::Or),
                _ => None,
            };
            if let Some(m) = mapped {
                return Ok(m);
            }
        }
    }
    let lam = extract_lambda_arg(Some(expr), ctx)?;
    if lam.params.len() != 1 {
        return Err(ExcelError::Value);
    }
    Ok(EtaOrLambda::Lambda(lam))
}

fn eval_eta_or_lambda_slice(
    agg: &EtaOrLambda,
    slice: &[CellValue],
    percent_denom: Option<f64>,
    ctx: &EvalContext<'_>,
) -> Result<CellValue, ExcelError> {
    match agg {
        EtaOrLambda::Consol(cf) => {
            use crate::grid::pivot::{aggregate_consolidation_values, ConsolidationFunction};
            let v = aggregate_consolidation_values(*cf, slice);
            if matches!(v, CellValue::Empty)
                && matches!(
                    cf,
                    ConsolidationFunction::Average
                        | ConsolidationFunction::Median
                        | ConsolidationFunction::StDev
                        | ConsolidationFunction::StDevP
                        | ConsolidationFunction::Var
                        | ConsolidationFunction::VarP
                )
            {
                Ok(CellValue::Error(ExcelError::Div0))
            } else if matches!(v, CellValue::Empty) && *cf == ConsolidationFunction::Sum {
                Ok(CellValue::Number(0.0))
            } else {
                Ok(v)
            }
        }
        EtaOrLambda::PercentOf => {
            let mut sum = 0.0;
            for v in slice {
                match v {
                    CellValue::Error(e) => return Ok(CellValue::Error(*e)),
                    CellValue::Number(n) if n.is_finite() => sum += *n,
                    _ => {}
                }
            }
            let denom = percent_denom.unwrap_or(0.0);
            if denom == 0.0 {
                Ok(CellValue::Error(ExcelError::Div0))
            } else {
                Ok(CellValue::Number(normalize_zero(sum / denom)))
            }
        }
        EtaOrLambda::Concat => {
            let mut s = String::new();
            for v in slice {
                if !matches!(v, CellValue::Empty) {
                    s.push_str(&coerce_to_text(v)?);
                }
            }
            Ok(CellValue::Text(s))
        }
        EtaOrLambda::ArrayToText => {
            let parts: Result<Vec<String>, ExcelError> = slice.iter().map(coerce_to_text).collect();
            Ok(CellValue::Text(parts?.join(", ")))
        }
        EtaOrLambda::And | EtaOrLambda::Or => {
            let is_and = matches!(agg, EtaOrLambda::And);
            let mut acc = is_and;
            let mut any = false;
            for v in slice {
                if let CellValue::Error(e) = v {
                    return Ok(CellValue::Error(*e));
                }
                if matches!(v, CellValue::Bool(_) | CellValue::Number(_)) {
                    any = true;
                    let b = coerce_to_bool(v)?;
                    if is_and {
                        acc &= b;
                    } else {
                        acc |= b;
                    }
                }
            }
            if !any {
                Ok(CellValue::Error(ExcelError::Value))
            } else {
                Ok(CellValue::Bool(acc))
            }
        }
        EtaOrLambda::Lambda(lam) => {
            let col_vec: Vec<Vec<CellValue>> = slice.iter().map(|v| vec![v.clone()]).collect();
            let res = invoke_lambda_values(lam, &[EvalValue::Array(col_vec)], ctx);
            expect_single_cell_result(res, ctx)
        }
    }
}

fn auto_detect_field_headers(grids: &[&Vec<Vec<CellValue>>]) -> bool {
    let nrows = grids.first().map_or(0, |g| g.len());
    if nrows < 2 {
        return false;
    }
    let Some(val_grid) = grids.last() else {
        return false;
    };
    let row0_has_text = val_grid[0].iter().all(|c| matches!(c, CellValue::Text(_)));
    let body_has_num = val_grid[1..]
        .iter()
        .any(|r| r.iter().any(|c| matches!(c, CellValue::Number(_))));
    row0_has_text && body_has_num
}

fn parse_sort_order_arg(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Result<Vec<i64>, ExcelError> {
    let Some(expr) = arg else {
        return Ok(Vec::new());
    };
    let grid = eval_to_array_grid(eval_expr(expr, ctx), ctx)?;
    let mut out = Vec::new();
    for row in grid {
        for cell in row {
            let n = coerce_to_number_in_epoch(&cell, ctx.date_1904())?;
            let idx = f64_to_i64_finite(n)?;
            if idx == 0 {
                return Err(ExcelError::Value);
            }
            out.push(idx);
        }
    }
    Ok(out)
}

fn eval_filter_mask(
    arg: Option<&Expr>,
    expected_rows: usize,
    ctx: &EvalContext<'_>,
) -> Result<Option<Vec<bool>>, ExcelError> {
    let Some(expr) = arg else {
        return Ok(None);
    };
    let grid = eval_to_array_grid(eval_expr(expr, ctx), ctx)?;
    if grid.len() != expected_rows || grid.first().map_or(0, Vec::len) != 1 {
        return Err(ExcelError::Value);
    }
    let mut mask = Vec::with_capacity(expected_rows);
    for row in &grid {
        if let CellValue::Error(e) = row[0] {
            return Err(e);
        }
        mask.push(coerce_to_bool(&row[0])?);
    }
    Ok(Some(mask))
}

fn sort_group_rows(
    rows: &mut [Vec<CellValue>],
    sort_specs: &[i64],
    key_cols: usize,
) -> Result<(), ExcelError> {
    let effective_specs: Vec<i64> = if sort_specs.is_empty() {
        (1..=key_cols as i64).collect()
    } else {
        sort_specs.to_vec()
    };
    let n_cols = rows.first().map_or(0, Vec::len);
    for &sp in &effective_specs {
        let col_idx = sp.unsigned_abs() as usize;
        if col_idx == 0 || col_idx > n_cols {
            return Err(ExcelError::Value);
        }
    }
    rows.sort_by(|a, b| {
        for &sp in &effective_specs {
            let cidx = sp.unsigned_abs() as usize - 1;
            let desc = sp < 0;
            let ord = excel_sort_compare(&a[cidx], &b[cidx], desc);
            if ord != Ordering::Equal {
                return ord;
            }
        }
        Ordering::Equal
    });
    Ok(())
}

fn fn_groupby(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 3 || args.len() > 8 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let row_grid = match eval_single_grid(args[0].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let val_grid = match eval_single_grid(args[1].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let agg = match resolve_eta_or_lambda(args[2].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if row_grid.len() != val_grid.len() || row_grid.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let n_keys = row_grid[0].len();
    let n_vals = val_grid[0].len();

    let header_mode = match opt_int_arg(args, 3, ctx) {
        Ok(Some(v)) if (0..=3).contains(&v) => v,
        Ok(None) => {
            if auto_detect_field_headers(&[&row_grid, &val_grid]) {
                3
            } else {
                0
            }
        }
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let total_depth = match opt_int_arg(args, 4, ctx) {
        Ok(Some(v @ -2..=2)) => v,
        Ok(None) => 1,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let sort_specs = match parse_sort_order_arg(args.get(5).and_then(|o| o.as_ref()), ctx) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let field_rel = match opt_int_arg(args, 7, ctx) {
        Ok(Some(v)) if matches!(v, 0 | 1) => v,
        Ok(None) => 0,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let _ = field_rel;

    let has_input_headers = matches!(header_mode, 1 | 3);
    let show_output_headers = matches!(header_mode, 2 | 3);
    let data_start = if has_input_headers { 1 } else { 0 };
    if data_start >= row_grid.len() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let filter_mask =
        match eval_filter_mask(args.get(6).and_then(|o| o.as_ref()), row_grid.len(), ctx) {
            Ok(m) => m,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };

    let mut filtered_indices: Vec<usize> = Vec::new();
    for r in data_start..row_grid.len() {
        if filter_mask.as_ref().is_none_or(|m| m[r]) {
            filtered_indices.push(r);
        }
    }
    if filtered_indices.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let col_denoms: Vec<Option<f64>> = (0..n_vals)
        .map(|vc| {
            let mut s = 0.0;
            for &r in &filtered_indices {
                if let CellValue::Number(n) = val_grid[r][vc] {
                    if n.is_finite() {
                        s += n;
                    }
                }
            }
            Some(s)
        })
        .collect();

    let mut group_order: Vec<Vec<CellValue>> = Vec::new();
    let mut group_rows: Vec<Vec<usize>> = Vec::new();
    let mut group_map: BTreeMap<Vec<CellKeyVal>, usize> = BTreeMap::new();
    for &r in &filtered_indices {
        let key_vals: Vec<CellValue> = row_grid[r].clone();
        let hash_key: Vec<CellKeyVal> = key_vals.iter().map(CellKeyVal::from_cell).collect();
        if let Some(&gidx) = group_map.get(&hash_key) {
            group_rows[gidx].push(r);
        } else {
            let gidx = group_order.len();
            group_map.insert(hash_key, gidx);
            group_order.push(key_vals);
            group_rows.push(vec![r]);
        }
    }

    let mut data_rows: Vec<Vec<CellValue>> = Vec::with_capacity(group_order.len());
    for (gidx, key_vals) in group_order.into_iter().enumerate() {
        let mut row_out = key_vals;
        let rlist = &group_rows[gidx];
        for vc in 0..n_vals {
            let slice: Vec<CellValue> = rlist.iter().map(|&r| val_grid[r][vc].clone()).collect();
            match eval_eta_or_lambda_slice(&agg, &slice, col_denoms[vc], ctx) {
                Ok(v) => row_out.push(v),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
        data_rows.push(row_out);
    }

    if let Err(e) = sort_group_rows(&mut data_rows, &sort_specs, n_keys) {
        return EvalValue::Scalar(CellValue::Error(e));
    }

    let total_cols = n_keys + n_vals;
    let build_grand_total = || -> Result<Vec<CellValue>, ExcelError> {
        let mut tot = vec![CellValue::Empty; total_cols];
        tot[0] = CellValue::Text("Total".to_string());
        for vc in 0..n_vals {
            let slice: Vec<CellValue> = filtered_indices
                .iter()
                .map(|&r| val_grid[r][vc].clone())
                .collect();
            tot[n_keys + vc] = eval_eta_or_lambda_slice(&agg, &slice, col_denoms[vc], ctx)?;
        }
        Ok(tot)
    };

    let mut out_rows: Vec<Vec<CellValue>> = Vec::new();
    if show_output_headers {
        let mut hdr = Vec::with_capacity(total_cols);
        if has_input_headers {
            hdr.extend(row_grid[0].clone());
            hdr.extend(val_grid[0].clone());
        } else {
            for k in 0..n_keys {
                hdr.push(CellValue::Text(if n_keys == 1 {
                    "Row Field".to_string()
                } else {
                    format!("Row Field {}", k + 1)
                }));
            }
            for v in 0..n_vals {
                hdr.push(CellValue::Text(if n_vals == 1 {
                    "Value".to_string()
                } else {
                    format!("Value {}", v + 1)
                }));
            }
        }
        out_rows.push(hdr);
    }

    let totals_top = total_depth < 0;
    let include_subtotals = total_depth.abs() == 2 && n_keys > 1;
    let grand_row = if total_depth != 0 {
        match build_grand_total() {
            Ok(r) => Some(r),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        None
    };

    if totals_top {
        if let Some(ref gr) = grand_row {
            out_rows.push(gr.clone());
        }
    }

    if include_subtotals {
        let mut idx = 0usize;
        while idx < data_rows.len() {
            let outer_key = CellKeyVal::from_cell(&data_rows[idx][0]);
            let start = idx;
            while idx < data_rows.len() && CellKeyVal::from_cell(&data_rows[idx][0]) == outer_key {
                idx += 1;
            }
            let matching_filtered: Vec<usize> = filtered_indices
                .iter()
                .copied()
                .filter(|&r| CellKeyVal::from_cell(&row_grid[r][0]) == outer_key)
                .collect();
            let mut sub = vec![CellValue::Empty; total_cols];
            sub[0] = data_rows[start][0].clone();
            for vc in 0..n_vals {
                let slice: Vec<CellValue> = matching_filtered
                    .iter()
                    .map(|&r| val_grid[r][vc].clone())
                    .collect();
                match eval_eta_or_lambda_slice(&agg, &slice, col_denoms[vc], ctx) {
                    Ok(v) => sub[n_keys + vc] = v,
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            }
            if totals_top {
                out_rows.push(sub);
                out_rows.extend(data_rows[start..idx].iter().cloned());
            } else {
                out_rows.extend(data_rows[start..idx].iter().cloned());
                out_rows.push(sub);
            }
        }
    } else {
        out_rows.extend(data_rows);
    }

    if !totals_top {
        if let Some(gr) = grand_row {
            out_rows.push(gr);
        }
    }

    EvalValue::Array(out_rows)
}

fn fn_pivotby(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 4 || args.len() > 11 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let val_grid = match eval_single_grid(args[2].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let n_rows_raw = val_grid.len();
    if n_rows_raw == 0 || val_grid[0].is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let row_grid = match args[0].as_ref() {
        Some(e) => match eval_to_array_grid(eval_expr(e, ctx), ctx) {
            Ok(g) if g.len() == n_rows_raw => Some(g),
            Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
            Err(err) => return EvalValue::Scalar(CellValue::Error(err)),
        },
        None => None,
    };
    let col_grid = match args[1].as_ref() {
        Some(e) => match eval_to_array_grid(eval_expr(e, ctx), ctx) {
            Ok(g) if g.len() == n_rows_raw => Some(g),
            Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
            Err(err) => return EvalValue::Scalar(CellValue::Error(err)),
        },
        None => None,
    };
    if row_grid.is_none() && col_grid.is_none() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let agg = match resolve_eta_or_lambda(args[3].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let n_rkeys = row_grid.as_ref().map_or(0, |g| g[0].len());
    let n_ckeys = col_grid.as_ref().map_or(0, |g| g[0].len());
    let n_vals = val_grid[0].len();

    let header_mode = match opt_int_arg(args, 4, ctx) {
        Ok(Some(v)) if (0..=3).contains(&v) => v,
        Ok(None) => {
            let mut probe_grids: Vec<&Vec<Vec<CellValue>>> = Vec::new();
            if let Some(ref rg) = row_grid {
                probe_grids.push(rg);
            }
            if let Some(ref cg) = col_grid {
                probe_grids.push(cg);
            }
            probe_grids.push(&val_grid);
            if auto_detect_field_headers(&probe_grids) {
                3
            } else {
                0
            }
        }
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let row_total_depth = match opt_int_arg(args, 5, ctx) {
        Ok(Some(v @ -2..=2)) => v,
        Ok(None) => 1,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let row_sort = match parse_sort_order_arg(args.get(6).and_then(|o| o.as_ref()), ctx) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let col_total_depth = match opt_int_arg(args, 7, ctx) {
        Ok(Some(v @ -2..=2)) => v,
        Ok(None) => 1,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let col_sort = match parse_sort_order_arg(args.get(8).and_then(|o| o.as_ref()), ctx) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let relative_to = match opt_int_arg(args, 10, ctx) {
        Ok(Some(v)) if (0..=4).contains(&v) => v,
        Ok(None) => 0,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let has_input_headers = matches!(header_mode, 1 | 3);
    let show_headers = matches!(header_mode, 2 | 3);
    let data_start = if has_input_headers { 1 } else { 0 };
    if data_start >= n_rows_raw {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let filter_mask = match eval_filter_mask(args.get(9).and_then(|o| o.as_ref()), n_rows_raw, ctx)
    {
        Ok(m) => m,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let filtered_indices: Vec<usize> = (data_start..n_rows_raw)
        .filter(|&r| filter_mask.as_ref().is_none_or(|m| m[r]))
        .collect();
    if filtered_indices.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let mut row_keys: Vec<Vec<CellValue>> = Vec::new();
    let mut row_key_map: BTreeMap<Vec<CellKeyVal>, usize> = BTreeMap::new();
    let mut col_keys: Vec<Vec<CellValue>> = Vec::new();
    let mut col_key_map: BTreeMap<Vec<CellKeyVal>, usize> = BTreeMap::new();

    for &r in &filtered_indices {
        let rkv = row_grid.as_ref().map_or_else(Vec::new, |rg| rg[r].clone());
        let rhk: Vec<CellKeyVal> = rkv.iter().map(CellKeyVal::from_cell).collect();
        row_key_map.entry(rhk).or_insert_with(|| {
            let idx = row_keys.len();
            row_keys.push(rkv);
            idx
        });

        let ckv = col_grid.as_ref().map_or_else(Vec::new, |cg| cg[r].clone());
        let chk: Vec<CellKeyVal> = ckv.iter().map(CellKeyVal::from_cell).collect();
        col_key_map.entry(chk).or_insert_with(|| {
            let idx = col_keys.len();
            col_keys.push(ckv);
            idx
        });
    }

    let mut row_perm: Vec<usize> = (0..row_keys.len()).collect();
    if n_rkeys > 0 {
        let effective_r_sort: Vec<i64> = if row_sort.is_empty() {
            (1..=n_rkeys as i64).collect()
        } else {
            row_sort.clone()
        };
        if let Some(first_spec) = effective_r_sort.first() {
            if first_spec.unsigned_abs() as usize <= n_rkeys {
                row_perm.sort_by(|&ia, &ib| {
                    for &sp in &effective_r_sort {
                        let ci = sp.unsigned_abs() as usize;
                        if ci >= 1 && ci <= n_rkeys {
                            let ord = excel_sort_compare(
                                &row_keys[ia][ci - 1],
                                &row_keys[ib][ci - 1],
                                sp < 0,
                            );
                            if ord != Ordering::Equal {
                                return ord;
                            }
                        }
                    }
                    ia.cmp(&ib)
                });
            }
        }
    }
    let mut col_perm: Vec<usize> = (0..col_keys.len()).collect();
    if n_ckeys > 0 {
        let effective_c_sort: Vec<i64> = if col_sort.is_empty() {
            (1..=n_ckeys as i64).collect()
        } else {
            col_sort.clone()
        };
        if let Some(first_spec) = effective_c_sort.first() {
            if first_spec.unsigned_abs() as usize <= n_ckeys {
                col_perm.sort_by(|&ia, &ib| {
                    for &sp in &effective_c_sort {
                        let ci = sp.unsigned_abs() as usize;
                        if ci >= 1 && ci <= n_ckeys {
                            let ord = excel_sort_compare(
                                &col_keys[ia][ci - 1],
                                &col_keys[ib][ci - 1],
                                sp < 0,
                            );
                            if ord != Ordering::Equal {
                                return ord;
                            }
                        }
                    }
                    ia.cmp(&ib)
                });
            }
        }
    }

    let nr = row_keys.len();
    let nc = col_keys.len();
    let Some(bucket_cap) = nr.checked_mul(nc) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    };
    if bucket_cap > 200_000 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut buckets: Vec<Vec<usize>> = vec![Vec::new(); bucket_cap];
    for &r in &filtered_indices {
        let rhk: Vec<CellKeyVal> = row_grid.as_ref().map_or_else(Vec::new, |rg| {
            rg[r].iter().map(CellKeyVal::from_cell).collect()
        });
        let chk: Vec<CellKeyVal> = col_grid.as_ref().map_or_else(Vec::new, |cg| {
            cg[r].iter().map(CellKeyVal::from_cell).collect()
        });
        let ri = row_key_map[&rhk];
        let ci = col_key_map[&chk];
        buckets[ri * nc + ci].push(r);
    }

    let sum_num_rows = |rows_idx: &[usize], vc: usize| -> f64 {
        rows_idx
            .iter()
            .filter_map(|&r| match val_grid[r][vc] {
                CellValue::Number(n) if n.is_finite() => Some(n),
                _ => None,
            })
            .sum()
    };
    let grand_denom: Vec<f64> = (0..n_vals)
        .map(|vc| sum_num_rows(&filtered_indices, vc))
        .collect();
    let row_denom: Vec<Vec<f64>> = (0..nr)
        .map(|ri| {
            let rlist: Vec<usize> = (0..nc)
                .flat_map(|ci| buckets[ri * nc + ci].iter().copied())
                .collect();
            (0..n_vals).map(|vc| sum_num_rows(&rlist, vc)).collect()
        })
        .collect();
    let col_denom: Vec<Vec<f64>> = (0..nc)
        .map(|ci| {
            let clist: Vec<usize> = (0..nr)
                .flat_map(|ri| buckets[ri * nc + ci].iter().copied())
                .collect();
            (0..n_vals).map(|vc| sum_num_rows(&clist, vc)).collect()
        })
        .collect();

    let show_col_total = col_total_depth != 0 && nc > 0 && n_ckeys > 0;
    let col_total_left = col_total_depth < 0;
    let show_row_total = row_total_depth != 0 && nr > 0 && n_rkeys > 0;
    let row_total_top = row_total_depth < 0;

    let col_block_order: Vec<Option<usize>> = if !show_col_total {
        col_perm.iter().copied().map(Some).collect()
    } else if col_total_left {
        std::iter::once(None)
            .chain(col_perm.iter().copied().map(Some))
            .collect()
    } else {
        col_perm
            .iter()
            .copied()
            .map(Some)
            .chain(std::iter::once(None))
            .collect()
    };

    let row_block_order: Vec<Option<usize>> = if !show_row_total {
        row_perm.iter().copied().map(Some).collect()
    } else if row_total_top {
        std::iter::once(None)
            .chain(row_perm.iter().copied().map(Some))
            .collect()
    } else {
        row_perm
            .iter()
            .copied()
            .map(Some)
            .chain(std::iter::once(None))
            .collect()
    };

    let mut out_rows: Vec<Vec<CellValue>> = Vec::new();
    let total_val_cols = col_block_order.len() * n_vals;
    let total_width = n_rkeys + total_val_cols;

    if n_ckeys > 0 {
        out_rows.extend((0..n_ckeys).map(|ck_lvl| {
            let mut hrow = vec![CellValue::Empty; total_width];
            if show_headers && ck_lvl == n_ckeys - 1 {
                for (rki, slot) in hrow.iter_mut().enumerate().take(n_rkeys) {
                    *slot = if has_input_headers {
                        row_grid
                            .as_ref()
                            .and_then(|rg| rg.first())
                            .and_then(|r0| r0.get(rki))
                            .cloned()
                            .unwrap_or(CellValue::Empty)
                    } else if n_rkeys == 1 {
                        CellValue::Text("Row Field".to_string())
                    } else {
                        CellValue::Text(format!("Row Field {}", rki + 1))
                    };
                }
            }
            for (blk_i, blk) in col_block_order.iter().enumerate() {
                let c_off = n_rkeys + blk_i * n_vals;
                for vc in 0..n_vals {
                    hrow[c_off + vc] = match blk {
                        None => {
                            if ck_lvl == 0 {
                                CellValue::Text("Total".to_string())
                            } else {
                                CellValue::Empty
                            }
                        }
                        Some(ci) => col_keys[*ci][ck_lvl].clone(),
                    };
                }
            }
            hrow
        }));
    } else if show_headers {
        let mut hrow = Vec::with_capacity(total_width);
        if has_input_headers {
            if let Some(ref rg) = row_grid {
                hrow.extend(rg[0].clone());
            }
            hrow.extend(val_grid[0].clone());
        } else {
            for k in 0..n_rkeys {
                hrow.push(CellValue::Text(format!("Row Field {}", k + 1)));
            }
            for v in 0..n_vals {
                hrow.push(CellValue::Text(format!("Value {}", v + 1)));
            }
        }
        out_rows.push(hrow);
    }

    for r_blk in row_block_order {
        let mut row_out = vec![CellValue::Empty; total_width];
        match r_blk {
            None => {
                if n_rkeys > 0 {
                    row_out[0] = CellValue::Text("Total".to_string());
                }
            }
            Some(ri) => {
                row_out[..n_rkeys].clone_from_slice(&row_keys[ri][..n_rkeys]);
            }
        }
        for (blk_i, c_blk) in col_block_order.iter().enumerate() {
            let c_off = n_rkeys + blk_i * n_vals;
            let cell_rows: Vec<usize> = match (r_blk, *c_blk) {
                (Some(ri), Some(ci)) => buckets[ri * nc + ci].clone(),
                (Some(ri), None) => (0..nc)
                    .flat_map(|ci| buckets[ri * nc + ci].iter().copied())
                    .collect(),
                (None, Some(ci)) => (0..nr)
                    .flat_map(|ri| buckets[ri * nc + ci].iter().copied())
                    .collect(),
                (None, None) => filtered_indices.clone(),
            };
            for vc in 0..n_vals {
                if cell_rows.is_empty() && r_blk.is_some() && c_blk.is_some() {
                    row_out[c_off + vc] = CellValue::Empty;
                    continue;
                }
                let denom = match (r_blk, *c_blk, relative_to) {
                    (Some(_), Some(ci), 0 | 3) => Some(col_denom[ci][vc]),
                    (Some(ri), Some(_), 1 | 4) => Some(row_denom[ri][vc]),
                    _ => Some(grand_denom[vc]),
                };
                let slice: Vec<CellValue> =
                    cell_rows.iter().map(|&r| val_grid[r][vc].clone()).collect();
                match eval_eta_or_lambda_slice(&agg, &slice, denom, ctx) {
                    Ok(v) => row_out[c_off + vc] = v,
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            }
        }
        out_rows.push(row_out);
    }

    EvalValue::Array(out_rows)
}
