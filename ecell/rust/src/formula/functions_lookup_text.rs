use std::cmp::Ordering;
use std::ops::ControlFlow;

use encoding_rs::WINDOWS_1252;

use crate::format::{
    date_to_serial, excel_days_in_month, format_general_number, max_serial_for_epoch,
    serial_to_date, weekday_sun0,
};
use crate::grid::{
    col_to_letters, letters_to_col, resolve_getpivotdata, CellCoord, CellValue, ExcelError,
    Workbook,
};
use crate::{MAX_COLS, MAX_ROWS};

use super::ast::Expr;
use super::eval::{
    clipped_area_bounds, coerce_to_bool, coerce_to_number_in_epoch, coerce_to_text,
    eval_defined_name, eval_expr, eval_to_array_grid, eval_to_scalar, eval_value_to_scalar,
    is_open_ended_col_area, is_open_ended_row_area, materialize_sheet_area, EvalContext, EvalValue,
    RefValue, SheetArea, MAX_ARRAY_CELLS,
};
use super::functions::{
    eq_char_ci, eval_arg_ref, eval_arg_scalar, f64_to_i64_finite, normalize_zero, wildcard_match_ci,
};
use super::functions_arrays::materialize_aligned_evals;
use super::parser::{parse_a1_ref, parse_formula};

pub fn dispatch_lookup_text_function(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    Some(match name {
        // Lookup & Reference
        "XLOOKUP" => fn_xlookup(args, ctx),
        "XMATCH" => EvalValue::Scalar(fn_xmatch(args, ctx)),
        "LOOKUP" => EvalValue::Scalar(fn_lookup(args, ctx)),
        "INDIRECT" => fn_indirect(args, ctx),
        "OFFSET" => fn_offset(args, ctx),
        "ADDRESS" => EvalValue::Scalar(fn_address(args, ctx)),
        "GETPIVOTDATA" => EvalValue::Scalar(fn_getpivotdata(args, ctx)),
        "HYPERLINK" => fn_hyperlink(args, ctx),

        // Modern & Legacy Text
        "TEXTSPLIT" => fn_textsplit(args, ctx),
        "TEXTBEFORE" => fn_text_before_after(args, ctx, true),
        "TEXTAFTER" => fn_text_before_after(args, ctx, false),
        "TEXTJOIN" => EvalValue::Scalar(fn_textjoin(args, ctx)),
        "ARRAYTOTEXT" => EvalValue::Scalar(fn_arraytotext(args, ctx)),
        "VALUETOTEXT" => fn_valuetotext(args, ctx),
        "NUMBERVALUE" => EvalValue::Scalar(fn_numbervalue(args, ctx)),
        "CHAR" => EvalValue::Scalar(fn_char(args, ctx)),
        "CODE" => EvalValue::Scalar(fn_code(args, ctx)),
        "UNICHAR" => EvalValue::Scalar(fn_unichar(args, ctx)),
        "UNICODE" => EvalValue::Scalar(fn_unicode(args, ctx)),
        "REPT" => EvalValue::Scalar(fn_rept(args, ctx)),
        "REPLACE" | "REPLACEB" => EvalValue::Scalar(fn_replace(args, ctx)),
        "DOLLAR" | "USDOLLAR" => EvalValue::Scalar(fn_dollar(args, ctx)),
        "FIXED" => EvalValue::Scalar(fn_fixed(args, ctx)),
        "T" => fn_t(args, ctx),
        "ASC" => EvalValue::Scalar(fn_asc(args, ctx)),
        "DBCS" => EvalValue::Scalar(fn_dbcs(args, ctx)),
        "PHONETIC" => EvalValue::Scalar(fn_phonetic(args, ctx)),
        "BAHTTEXT" => EvalValue::Scalar(fn_bahttext(args, ctx)),
        "THAIDAYOFWEEK" => EvalValue::Scalar(fn_thaidayofweek(args, ctx)),
        "THAIDIGIT" => EvalValue::Scalar(fn_thaidigit(args, ctx)),
        "THAIMONTHOFYEAR" => EvalValue::Scalar(fn_thaimonthofyear(args, ctx)),
        "THAINUMSOUND" => EvalValue::Scalar(fn_thainumsound(args, ctx)),
        "THAINUMSTRING" => EvalValue::Scalar(fn_thainumstring(args, ctx)),
        "THAISTRINGLENGTH" => EvalValue::Scalar(fn_thaistringlength(args, ctx)),
        "THAIYEAR" => EvalValue::Scalar(fn_thaiyear(args, ctx)),
        "AREAS" => EvalValue::Scalar(fn_areas(args, ctx)),
        "REGEXTEST" => fn_regextest(args, ctx),
        "REGEXEXTRACT" => fn_regexextract(args, ctx),
        "REGEXREPLACE" => fn_regexreplace(args, ctx),
        _ => return None,
    })
}

// ============================================================================
// XLOOKUP, XMATCH, LOOKUP
// ============================================================================

fn xlookup_exact_eq(candidate: &CellValue, needle: &CellValue) -> bool {
    match (candidate, needle) {
        (CellValue::Number(a), CellValue::Number(b)) => *a == *b,
        (CellValue::Text(a), CellValue::Text(b)) => {
            super::excel_formula_xll_calc::excel_compare_text_ci(a, b) == Ordering::Equal
        }
        (CellValue::Bool(a), CellValue::Bool(b)) => a == b,
        (CellValue::Empty, CellValue::Empty) => true,
        _ => false,
    }
}

/// Excel 16 total cross-type sort order for `XMATCH`/`XLOOKUP`:
/// `Number < Text < Bool < Error < Empty`.
fn xlookup_total_cmp(a: &CellValue, b: &CellValue) -> Ordering {
    let rank = |v: &CellValue| -> u8 {
        match v {
            CellValue::Number(_) => 0,
            CellValue::Text(_) => 1,
            CellValue::Bool(_) => 2,
            CellValue::Error(_) => 3,
            CellValue::Empty => 4,
        }
    };
    let ra = rank(a);
    let rb = rank(b);
    if ra != rb {
        return ra.cmp(&rb);
    }
    match (a, b) {
        (CellValue::Number(x), CellValue::Number(y)) => x.partial_cmp(y).unwrap_or(Ordering::Equal),
        (CellValue::Text(x), CellValue::Text(y)) => {
            super::excel_formula_xll_calc::excel_compare_text_ci(x, y)
        }
        (CellValue::Bool(x), CellValue::Bool(y)) => x.cmp(y),
        (CellValue::Error(x), CellValue::Error(y)) => x.as_str().cmp(y.as_str()),
        (CellValue::Empty, CellValue::Empty) => Ordering::Equal,
        _ => Ordering::Equal,
    }
}

fn find_xlookup_index(
    needle: &CellValue,
    vec: &[CellValue],
    match_mode: i64,
    search_mode: i64,
) -> Result<Option<usize>, ExcelError> {
    if !(-1..=2).contains(&match_mode) || !matches!(search_mode, -2 | -1 | 1 | 2) {
        return Err(ExcelError::Value);
    }
    if match_mode == 2 && matches!(search_mode, 2 | -2) {
        return Err(ExcelError::Value);
    }
    if vec.is_empty() {
        return Ok(None);
    }

    if search_mode == 1 || search_mode == -1 {
        let iter_indices: Box<dyn Iterator<Item = usize>> = if search_mode == 1 {
            Box::new(0..vec.len())
        } else {
            Box::new((0..vec.len()).rev())
        };

        if match_mode == 2 {
            if let CellValue::Text(pat) = needle {
                for i in iter_indices {
                    if let CellValue::Text(cand) = &vec[i] {
                        if wildcard_match_ci(pat, cand) {
                            return Ok(Some(i));
                        }
                    }
                }
            } else {
                for i in iter_indices {
                    if xlookup_exact_eq(&vec[i], needle) {
                        return Ok(Some(i));
                    }
                }
            }
            return Ok(None);
        }

        let mut best_approx: Option<(usize, &CellValue)> = None;
        for i in iter_indices {
            let cand = &vec[i];
            if xlookup_exact_eq(cand, needle) {
                return Ok(Some(i));
            }
            if matches!(cand, CellValue::Empty)
                || (match_mode != 1 && matches!(cand, CellValue::Error(_)))
            {
                continue;
            }
            if match_mode == -1 {
                if xlookup_total_cmp(cand, needle) == Ordering::Less {
                    let take = match best_approx {
                        None => true,
                        Some((_, prev)) => xlookup_total_cmp(cand, prev) == Ordering::Greater,
                    };
                    if take {
                        best_approx = Some((i, cand));
                    }
                }
            } else if match_mode == 1 && xlookup_total_cmp(cand, needle) == Ordering::Greater {
                let take = match best_approx {
                    None => true,
                    Some((_, prev)) => xlookup_total_cmp(cand, prev) == Ordering::Less,
                };
                if take {
                    best_approx = Some((i, cand));
                }
            }
        }
        return Ok(best_approx.map(|(i, _)| i));
    }

    // Direct binary lower/upper-bound narrowing (`search_mode == 2` ascending, `-2` descending)
    // over `vec` using Excel 16's total cross-type order (`Number < Text < Bool < Error < Empty`).
    let descending = search_mode == -2;
    let n = vec.len() as isize;
    let mut lo: isize = 0;
    let mut hi: isize = n - 1;
    let mut best_eq: Option<usize> = None;
    while lo <= hi {
        let mid = lo + (hi - lo) / 2;
        let ord = xlookup_total_cmp(&vec[mid as usize], needle);
        match ord {
            Ordering::Equal => {
                best_eq = Some(mid as usize);
                if !descending {
                    hi = mid - 1;
                } else {
                    lo = mid + 1;
                }
            }
            Ordering::Less => {
                if !descending {
                    lo = mid + 1;
                } else {
                    hi = mid - 1;
                }
            }
            Ordering::Greater => {
                if !descending {
                    hi = mid - 1;
                } else {
                    lo = mid + 1;
                }
            }
        }
    }
    if best_eq.is_some() {
        return Ok(best_eq);
    }
    if !descending {
        match match_mode {
            0 => Ok(None),
            -1 => Ok(if hi >= 0 { Some(hi as usize) } else { None }),
            1 => Ok(if lo < n { Some(lo as usize) } else { None }),
            _ => Err(ExcelError::Value),
        }
    } else {
        match match_mode {
            0 => Ok(None),
            -1 => Ok(if lo < n { Some(lo as usize) } else { None }),
            1 => Ok(if hi >= 0 { Some(hi as usize) } else { None }),
            _ => Err(ExcelError::Value),
        }
    }
}

fn eval_opt_i64_floor(
    args: &[Option<Expr>],
    idx: usize,
    default: i64,
    ctx: &EvalContext<'_>,
) -> Result<i64, ExcelError> {
    let Some(v) = super::eval::eval_opt_arg_scalar(args.get(idx).and_then(|o| o.as_ref()), ctx)
    else {
        return Ok(default);
    };
    let n = coerce_to_number_in_epoch(&v, ctx.date_1904())?;
    if !n.is_finite() {
        return Err(ExcelError::Num);
    }
    let f = n.floor();
    if f < (i64::MIN as f64) || f >= (i64::MAX as f64) {
        return Err(ExcelError::Value);
    }
    Ok(f as i64)
}

fn eval_opt_i64_empty_zero(
    args: &[Option<Expr>],
    idx: usize,
    default: i64,
    ctx: &EvalContext<'_>,
) -> Result<i64, ExcelError> {
    if idx >= args.len() {
        return Ok(default);
    }
    let Some(expr) = args[idx].as_ref() else {
        return Ok(0);
    };
    let n = coerce_to_number_in_epoch(&eval_to_scalar(expr, ctx), ctx.date_1904())?;
    f64_to_i64_finite(n)
}

fn eval_opt_i64(
    args: &[Option<Expr>],
    idx: usize,
    default: i64,
    ctx: &EvalContext<'_>,
) -> Result<i64, ExcelError> {
    let Some(v) = super::eval::eval_opt_arg_scalar(args.get(idx).and_then(|o| o.as_ref()), ctx)
    else {
        return Ok(default);
    };
    let n = coerce_to_number_in_epoch(&v, ctx.date_1904())?;
    f64_to_i64_finite(n)
}

fn fn_xlookup(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 3 || args.len() > 6 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let lookup_val = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = lookup_val {
        return EvalValue::Scalar(CellValue::Error(e));
    }
    let (Some(lookup_expr), Some(return_expr)) = (args[1].as_ref(), args[2].as_ref()) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };

    let match_mode = match eval_opt_i64_floor(args, 4, 0, ctx) {
        Ok(m) => m,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let search_mode = match eval_opt_i64_floor(args, 5, 1, ctx) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let lookup_eval = eval_expr(lookup_expr, ctx);
    let return_eval = eval_expr(return_expr, ctx);

    if matches!(&lookup_eval, EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1))
        || matches!(&return_eval, EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1))
    {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if match_mode == 1
        && matches!(&lookup_eval, EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty())
    {
        // P101-T08 & P102-T02: When `match_mode == 1` and `lookup_array` is a missing-sheet ref,
        // Excel behaves as if `XMATCH(..., 1)` returned 1 and returns the first element of
        // `return_array` (or `#REF!` if `return_array` itself is also on a missing sheet).
        if matches!(&return_eval, EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty())
        {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
        }
        let ret_grids = match materialize_aligned_evals(&[return_eval], ctx) {
            Ok(g) => g,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        if let Some(val) = if search_mode < 0 {
            ret_grids
                .first()
                .and_then(|g| g.last())
                .and_then(|r| r.last())
        } else {
            ret_grids
                .first()
                .and_then(|g| g.first())
                .and_then(|r| r.first())
        } {
            return EvalValue::Scalar(val.clone());
        }
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    }

    let return_single_area = match &return_eval {
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            Some(r.areas[0].clone())
        }
        _ => None,
    };

    let mut grids = match materialize_aligned_evals(&[lookup_eval, return_eval], ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let (Some(ret_grid), Some(lkp_grid)) = (grids.pop(), grids.pop()) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };

    let l_rows = lkp_grid.len();
    let l_cols = lkp_grid[0].len();
    let r_rows = ret_grid.len();
    let r_cols = ret_grid[0].len();

    let (is_vertical, lkp_vec) = if l_rows == 1 && l_cols == 1 {
        if r_rows == 1 {
            (true, vec![lkp_grid[0][0].clone()])
        } else if r_cols == 1 {
            (false, vec![lkp_grid[0][0].clone()])
        } else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
    } else if l_cols == 1 {
        if r_rows != l_rows {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        (
            true,
            lkp_grid.into_iter().map(|mut r| r.remove(0)).collect(),
        )
    } else if l_rows == 1 {
        if r_cols != l_cols {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        (false, lkp_grid.into_iter().next().unwrap_or_default())
    } else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };

    let matched = match find_xlookup_index(&lookup_val, &lkp_vec, match_mode, search_mode) {
        Ok(m) => m,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let Some(idx) = matched else {
        if args.len() >= 4 && args[3].is_some() {
            return match args[3].as_ref() {
                Some(fb) => {
                    let v = eval_expr(fb, ctx);
                    if matches!(v, EvalValue::Missing) {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Na));
                    }
                    // P39-T01 + P40-T01: `EXCEL.EXE` `XLOOKUP` (`0x00b3b961..=0x00b3bd60`,
                    // `0x00b3c1c7..=0x00b3c2c6`, `0x0064662c..=0x006466eb`, `rgfn 0x02cd3018`,
                    // `ev_ba88688cb0af61c3b8afc9dd7887175d65be8415eb14a2f9233c0a4d13c78f74`,
                    // `ev_de84a2b14f4972782adafd53304ced32ff17f664fe8a0860d10349d43070149e`,
                    // `ev_b56075f52771d097b894e23775f0a4a792096bd5d8f4e430080a0566733abeec`,
                    // `ev_4920cbb27fe439074c507609e5cede5ae7370ecdba3c21426403e0946258a613`,
                    // `ev_bf13639ea5d1687b73397cf9bd8c1273474b1ef0fe17caf0874b140c0b588cdf`):
                    // in lifted `XLOOKUP`, any `Ref` / `RefArray` returned as `if_not_found`
                    // evaluates to `#VALUE!` inside the lifted array (`TYPE=64`, `ISREF=FALSE`,
                    // `ISBLANK=FALSE`), while scalar/array fallbacks materialize normally.
                    if ctx.locals.contains_key("__xlookup_lifted") {
                        match v {
                            EvalValue::Ref(_) | EvalValue::RefArray { .. } => {
                                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
                            }
                            EvalValue::Scalar(CellValue::Empty) => {
                                EvalValue::Scalar(CellValue::Number(0.0))
                            }
                            other => other,
                        }
                    } else {
                        v
                    }
                }
                None => EvalValue::Scalar(CellValue::Error(ExcelError::Na)),
            };
        }
        return EvalValue::Scalar(CellValue::Error(ExcelError::Na));
    };

    if let Some(area) = return_single_area {
        let (_, _, c0, c1) = if is_open_ended_row_area(&area) {
            clipped_area_bounds(&area, ctx.wb)
        } else {
            (area.min_row, area.max_row, area.min_col, area.max_col)
        };
        let (r0, r1, _, _) = if is_open_ended_col_area(&area) {
            clipped_area_bounds(&area, ctx.wb)
        } else {
            (area.min_row, area.max_row, area.min_col, area.max_col)
        };
        if is_vertical {
            let target_r = r0 + idx as u32;
            return EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: area.sheet_indices,
                    missing_sheet_key: area.missing_sheet_key,
                    min_row: target_r,
                    max_row: target_r,
                    min_col: c0,
                    max_col: c1,
                }],
            });
        } else {
            let target_c = c0 + idx as u16;
            return EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: area.sheet_indices,
                    missing_sheet_key: area.missing_sheet_key,
                    min_row: r0,
                    max_row: r1,
                    min_col: target_c,
                    max_col: target_c,
                }],
            });
        }
    }

    if is_vertical {
        if r_cols == 1 {
            EvalValue::Scalar(ret_grid[idx][0].clone())
        } else {
            EvalValue::Array(vec![ret_grid[idx].clone()])
        }
    } else if r_rows == 1 {
        EvalValue::Scalar(ret_grid[0][idx].clone())
    } else {
        EvalValue::Array(ret_grid.into_iter().map(|r| vec![r[idx].clone()]).collect())
    }
}

fn fn_xmatch(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let lookup_val = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = lookup_val {
        return CellValue::Error(e);
    }
    let Some(lookup_expr) = args[1].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    let match_mode = match eval_opt_i64_floor(args, 2, 0, ctx) {
        Ok(m) => m,
        Err(e) => return CellValue::Error(e),
    };
    let search_mode = match eval_opt_i64_floor(args, 3, 1, ctx) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let lookup_val_eval = eval_expr(lookup_expr, ctx);
    if matches!(&lookup_val_eval, EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1))
    {
        return CellValue::Error(ExcelError::Value);
    }
    if match_mode == 1
        && matches!(&lookup_val_eval, EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty())
    {
        if let EvalValue::Ref(r) = &lookup_val_eval {
            let a = &r.areas[0];
            let rows = (a.max_row.saturating_sub(a.min_row) + 1) as usize;
            let cols = (a.max_col.saturating_sub(a.min_col) + 1) as usize;
            let len = rows.max(cols);
            return CellValue::Number(if search_mode < 0 { len as f64 } else { 1.0 });
        }
    }
    let grid = match eval_to_array_grid(lookup_val_eval, ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    let vec = if grid[0].len() == 1 {
        grid.into_iter().map(|mut r| r.remove(0)).collect()
    } else if grid.len() == 1 {
        grid.into_iter().next().unwrap_or_default()
    } else {
        return CellValue::Error(ExcelError::Value);
    };
    match find_xlookup_index(&lookup_val, &vec, match_mode, search_mode) {
        Ok(Some(idx)) => CellValue::Number((idx + 1) as f64),
        Ok(None) => CellValue::Error(ExcelError::Na),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_lookup(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let needle = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = needle {
        return CellValue::Error(e);
    }
    let Some(vec_expr) = args[1].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };

    let (lkp_vec, res_vec) = if args.len() == 3 {
        let Some(res_expr) = args[2].as_ref() else {
            return CellValue::Error(ExcelError::Value);
        };
        let ve = eval_expr(vec_expr, ctx);
        let re = eval_expr(res_expr, ctx);
        if matches!(&ve, EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1))
            || matches!(&re, EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1))
        {
            return CellValue::Error(ExcelError::Value);
        }
        let lg = match eval_to_array_grid(ve, ctx) {
            Ok(g) => g,
            Err(e) => return CellValue::Error(e),
        };
        let rg = match eval_to_array_grid(re, ctx) {
            Ok(g) => g,
            Err(e) => return CellValue::Error(e),
        };
        if (lg.len() > 1 && lg[0].len() > 1) || (rg.len() > 1 && rg[0].len() > 1) {
            return CellValue::Error(ExcelError::Value);
        }
        let lv: Vec<CellValue> = lg.into_iter().flatten().collect();
        let rv: Vec<CellValue> = rg.into_iter().flatten().collect();
        (lv, rv)
    } else {
        let ve = eval_expr(vec_expr, ctx);
        if matches!(&ve, EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1)) {
            return CellValue::Error(ExcelError::Value);
        }
        let grid = match eval_to_array_grid(ve, ctx) {
            Ok(g) => g,
            Err(e) => return CellValue::Error(e),
        };
        let rows = grid.len();
        let cols = grid[0].len();
        if rows >= cols {
            let lv: Vec<CellValue> = grid.iter().map(|r| r[0].clone()).collect();
            let rv: Vec<CellValue> = grid.iter().map(|r| r[cols - 1].clone()).collect();
            (lv, rv)
        } else {
            let lv = grid[0].clone();
            let rv = grid[rows - 1].clone();
            (lv, rv)
        }
    };

    let best_idx = super::functions::excel_approx_binary_search_with(
        lkp_vec.len(),
        |i| lkp_vec[i].clone(),
        &needle,
        false,
    );
    match best_idx {
        Some(i) => res_vec
            .get(i)
            .cloned()
            .unwrap_or(CellValue::Error(ExcelError::Na)),
        None => CellValue::Error(ExcelError::Na),
    }
}

// ============================================================================
// INDIRECT, OFFSET, ADDRESS
// ============================================================================

fn split_indirect_sheet_prefix(raw: &str) -> Result<(Option<String>, &str), ExcelError> {
    if let Some(rest) = raw.strip_prefix('\'') {
        let mut sheet_name = String::new();
        let mut chars = rest.char_indices().peekable();
        let mut bang_pos: Option<usize> = None;
        while let Some((idx, ch)) = chars.next() {
            if ch == '\'' {
                if let Some(&(_, '\'')) = chars.peek() {
                    chars.next();
                    sheet_name.push('\'');
                } else if let Some(&(b_idx, '!')) = chars.peek() {
                    bang_pos = Some(b_idx);
                    let _ = idx;
                    break;
                } else {
                    return Err(ExcelError::Ref);
                }
            } else {
                sheet_name.push(ch);
            }
        }
        let Some(bp) = bang_pos else {
            return Err(ExcelError::Ref);
        };
        if sheet_name.is_empty() || sheet_name.contains(':') {
            return Err(ExcelError::Ref);
        }
        return Ok((Some(sheet_name), &rest[bp + 1..]));
    }

    if let Some((sheet_part, body)) = raw.split_once('!') {
        // P36-T08 & P76-T05: Excel 16 strictly requires single quotes around sheet names containing
        // whitespace or formula/delimiter characters (rejecting unquoted `"Data Sheet!B2"` and
        // `"X-Y76!A3"` -> `#REF!`, while allowing `.`).
        if sheet_part.is_empty()
            || sheet_part.contains(':')
            || sheet_part.chars().any(|c| {
                c.is_whitespace()
                    || matches!(
                        c,
                        '\'' | '"'
                            | '['
                            | ']'
                            | '/'
                            | '\\'
                            | '?'
                            | '*'
                            | '-'
                            | '+'
                            | '('
                            | ')'
                            | '&'
                            | ','
                            | ';'
                            | '='
                            | '^'
                            | '<'
                            | '>'
                            | '%'
                            | '#'
                            | '@'
                            | '!'
                            | '~'
                            | '`'
                            | '{'
                            | '}'
                            | '$'
                    )
            })
        {
            return Err(ExcelError::Ref);
        }
        return Ok((Some(sheet_part.to_string()), body));
    }

    Ok((None, raw))
}

fn parse_a1_col_str(s: &str) -> Option<u16> {
    let clean = s.strip_prefix('$').unwrap_or(s);
    if clean.is_empty() || clean.len() > 3 || !clean.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    letters_to_col(clean).ok()
}

fn parse_a1_row_str(s: &str) -> Option<u32> {
    let clean = s.strip_prefix('$').unwrap_or(s);
    if clean.is_empty() || clean.starts_with('0') || !clean.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let r1: u32 = clean.parse().ok()?;
    if r1 == 0 || r1 > MAX_ROWS {
        return None;
    }
    Some(r1 - 1)
}

#[derive(Clone, Copy)]
enum R1C1Part {
    Cell(u32, u16, bool),
    RowOnly(u32, bool),
    ColOnly(u16, bool),
}

fn parse_r1c1_axis(s: &str, origin_val: i64, limit: i64) -> Result<(i64, bool, &str), ExcelError> {
    if let Some(after_bracket) = s.strip_prefix('[') {
        let end = after_bracket.find(']').ok_or(ExcelError::Ref)?;
        let inner = &after_bracket[..end];
        // P36-T08 & P52-T03: Excel 16 rejects whitespace inside R1C1 `[...]` brackets (`#REF!`),
        // while treating empty / sign-only brackets (`[]`, `[+]`, `[-]`) as offset `0` (matching
        // `parser.rs` P48-T02).
        if inner.bytes().any(|b| b.is_ascii_whitespace()) {
            return Err(ExcelError::Ref);
        }
        // P51-T03: Relative R1C1 offsets in `-(limit - 1)..=(limit - 1)` wrap modulo `limit`
        // (`(origin + delta).rem_euclid(limit)`), while `|delta| >= limit` returns `#REF!`.
        let delta: i64 = if matches!(inner, "" | "+" | "-") {
            0
        } else {
            inner.parse().map_err(|_| ExcelError::Ref)?
        };
        if delta <= -limit || delta >= limit {
            return Err(ExcelError::Ref);
        }
        let v = (origin_val + delta).rem_euclid(limit);
        Ok((v, false, &after_bracket[end + 1..]))
    } else {
        let digit_len = s.bytes().take_while(|b| b.is_ascii_digit()).count();
        if digit_len == 0 {
            if origin_val < 0 || origin_val >= limit {
                return Err(ExcelError::Ref);
            }
            Ok((origin_val, false, s))
        } else {
            let num: i64 = s[..digit_len].parse().map_err(|_| ExcelError::Ref)?;
            if num <= 0 || num > limit {
                return Err(ExcelError::Ref);
            }
            Ok((num - 1, true, &s[digit_len..]))
        }
    }
}

fn parse_r1c1_part(s: &str, origin: CellCoord) -> Result<R1C1Part, ExcelError> {
    let bytes = s.as_bytes();
    if bytes.is_empty() {
        return Err(ExcelError::Ref);
    }
    if bytes[0] == b'R' || bytes[0] == b'r' {
        let (r, r_abs, rest) = parse_r1c1_axis(&s[1..], origin.row as i64, MAX_ROWS as i64)?;
        if rest.is_empty() {
            return Ok(R1C1Part::RowOnly(r as u32, r_abs));
        }
        let rbytes = rest.as_bytes();
        if rbytes[0] != b'C' && rbytes[0] != b'c' {
            return Err(ExcelError::Ref);
        }
        let (c, c_abs, tail) = parse_r1c1_axis(&rest[1..], origin.col as i64, MAX_COLS as i64)?;
        if !tail.is_empty() {
            return Err(ExcelError::Ref);
        }
        Ok(R1C1Part::Cell(r as u32, c as u16, r_abs && c_abs))
    } else if bytes[0] == b'C' || bytes[0] == b'c' {
        let (c, c_abs, tail) = parse_r1c1_axis(&s[1..], origin.col as i64, MAX_COLS as i64)?;
        if !tail.is_empty() {
            return Err(ExcelError::Ref);
        }
        Ok(R1C1Part::ColOnly(c as u16, c_abs))
    } else {
        Err(ExcelError::Ref)
    }
}

/// P51-T02: Resolve Excel Table structured references (`Ledger51[Price]`, `Ledger51`,
/// `Sheet2!Ledger51[Price]`, `Ledger51[[Price]:[Qty]]`) inside `INDIRECT` in both A1 and R1C1
/// modes. English `#Headers`/`#Totals`/`#All`/`#Data`/`#This Row` keywords are only accepted
/// when the host Excel UI locale is English (`GetUserDefaultUILanguage()` primary lang `0x09`).
fn try_resolve_indirect_structured_ref(
    ref_text: &str,
    sheet_opt: &Option<String>,
    body_raw: &str,
    ctx: &EvalContext<'_>,
) -> Option<Result<RefValue, ExcelError>> {
    // 1. Bare table name (`Ledger51` or `Sheet2!Ledger51`) -> `#Data` range.
    if !body_raw.contains('[') && !body_raw.contains(':') {
        if let Some((t_sheet_idx, tbl)) = ctx.wb.find_table_by_name(body_raw) {
            if let Some(sname) = sheet_opt {
                if ctx.wb.sheet_index(sname).is_none() {
                    return Some(Err(ExcelError::Ref));
                }
            }
            let Some((r0, r1)) = tbl.data_row_range() else {
                return Some(Err(ExcelError::Ref));
            };
            return Some(Ok(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: vec![t_sheet_idx],
                    missing_sheet_key: None,
                    min_row: r0,
                    max_row: r1,
                    min_col: tbl.range.0.col,
                    max_col: tbl.range.1.col,
                }],
            }));
        }
        return None;
    }

    // 2. Bracketed structured ref (`Table[Col]`, `Table[[Col1]:[Col2]]`, `Sheet!Table[Col]`).
    if !body_raw.ends_with(']') {
        return None;
    }
    let normalized_ref: std::borrow::Cow<'_, str> =
        if !crate::win_locale::is_english_ui_language() && body_raw.contains("[#") {
            let is_vi =
                crate::win_locale::office_ui_language_tag().is_some_and(|t| t.starts_with("vi"));
            let mut out = String::with_capacity(ref_text.len());
            let mut rest = ref_text;
            let mut translated_any = false;
            while let Some(pos) = rest.find("[#") {
                out.push_str(&rest[..pos]);
                let after_open = &rest[pos + 2..];
                let Some(close_rel) = after_open.find(']') else {
                    return Some(Err(ExcelError::Ref));
                };
                let kw = &after_open[..close_rel];
                let kw_low = kw.to_lowercase();
                if matches!(
                    kw_low.as_str(),
                    "headers" | "totals" | "all" | "data" | "this row"
                ) {
                    return Some(Err(ExcelError::Ref));
                }
                if !is_vi {
                    return Some(Err(ExcelError::Ref));
                }
                // P52-T02: Exact vi-VN Excel 16 localized table specifier strings (case-insensitive
                // Unicode match preserving Excel's NFD combining marks from `FormulaLocal`).
                let mapped = match kw_low.as_str() {
                    "thông tin thư" => "[#Headers]",
                    "t\u{00f4}\u{0309}ng" => "[#Totals]",
                    "t\u{00e2}\u{0301}t ca\u{0309}" => "[#All]",
                    "d\u{01b0}\u{0303} li\u{00ea}\u{0323}u" => "[#Data]",
                    "ha\u{0300}ng na\u{0300}y" => "[#This Row]",
                    _ => return Some(Err(ExcelError::Ref)),
                };
                out.push_str(mapped);
                translated_any = true;
                rest = &after_open[close_rel + 1..];
            }
            if !translated_any {
                return Some(Err(ExcelError::Ref));
            }
            out.push_str(rest);
            std::borrow::Cow::Owned(out)
        } else {
            std::borrow::Cow::Borrowed(ref_text)
        };
    let expr = super::parser::parse_formula(&format!("={normalized_ref}")).ok()?;
    let Expr::StructuredRef { sheet, table, spec } = expr else {
        return None;
    };
    if matches!(sheet, super::ast::SheetRefTarget::SheetRange(_, _)) {
        return Some(Err(ExcelError::Ref));
    }
    match super::eval::resolve_structured_ref_area(
        &sheet,
        table.as_deref(),
        &spec,
        ctx.origin_sheet_idx,
        Some(ctx.origin_coord),
        ctx.wb,
    ) {
        Ok(area) => Some(Ok(RefValue { areas: vec![area] })),
        Err(_) => Some(Err(ExcelError::Ref)),
    }
}

fn resolve_indirect_spill_origin(
    sheet_idx: usize,
    origin: CellCoord,
    ctx: &EvalContext<'_>,
) -> Result<RefValue, ExcelError> {
    let ws = ctx.wb.sheet_by_index(sheet_idx);
    if let Some((r0, c0, r1, c1)) = ws.spill_bounds(origin) {
        return Ok(RefValue {
            areas: vec![SheetArea {
                sheet_indices: vec![sheet_idx],
                missing_sheet_key: None,
                min_row: r0,
                max_row: r1,
                min_col: c0,
                max_col: c1,
            }],
        });
    }
    // Excel 16 `INDIRECT("...#")` accepts live dynamic-array origins (`spill_bounds`) and blocked
    // `#SPILL!` origins (`StoredValue::Error(ExcelError::Spill)`), but rejects plain non-spilling
    // scalar formulas (`=19`, `=1/0`, `=SUM(...)`) with `#REF!`.
    if ws.get_record(origin).is_some_and(|rec| {
        rec.formula.is_some()
            && matches!(
                rec.value,
                crate::grid::StoredValue::Error(ExcelError::Spill)
            )
    }) {
        return Ok(RefValue {
            areas: vec![SheetArea {
                sheet_indices: vec![sheet_idx],
                missing_sheet_key: None,
                min_row: origin.row,
                max_row: origin.row,
                min_col: origin.col,
                max_col: origin.col,
            }],
        });
    }
    Err(ExcelError::Ref)
}

fn eval_indirect_single(
    ref_cell: &CellValue,
    a1_cell: Option<&CellValue>,
    ctx: &EvalContext<'_>,
) -> Result<RefValue, ExcelError> {
    let ref_text_raw = coerce_to_text(ref_cell)?;
    // Excel 16 `INDIRECT` strips trailing ASCII space `' '` (`0x20`) and LF `'\n'` (`0x0A`)
    // while rejecting leading whitespace and trailing `\r`/`\t`/NBSP with `#REF!`.
    let ref_text = ref_text_raw.trim_end_matches([' ', '\n']);
    let a1 = match a1_cell {
        Some(v) => coerce_to_bool(v)?,
        None => true,
    };

    if ref_text.is_empty() {
        return Err(ExcelError::Ref);
    }

    let (sheet_opt, body_after_bang) = split_indirect_sheet_prefix(ref_text)?;
    // Excel 16 accepts ASCII space `' '` (`0x20`) and LF `'\n'` (`0x0A`) immediately after `!`,
    // around `:`, and immediately before `#` (while rejecting `\r`/`\t` and whitespace before `!`).
    let body_raw = if sheet_opt.is_some() {
        body_after_bang.trim_start_matches([' ', '\n'])
    } else {
        body_after_bang
    };
    let sheet_idx = match &sheet_opt {
        Some(name) => ctx.wb.sheet_index(name).ok_or(ExcelError::Ref)?,
        None => ctx.origin_sheet_idx,
    };

    if a1 {
        let (body, wants_spill) = match body_raw.strip_suffix('#') {
            Some(inner) => (inner.trim_end_matches([' ', '\n']), true),
            None => (body_raw, false),
        };
        if wants_spill {
            let coord = parse_a1_ref(body).ok_or(ExcelError::Ref)?;
            return resolve_indirect_spill_origin(
                sheet_idx,
                CellCoord {
                    row: coord.row,
                    col: coord.col,
                },
                ctx,
            );
        }

        if let Some(c) = parse_a1_ref(body) {
            return Ok(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: vec![sheet_idx],
                    missing_sheet_key: None,
                    min_row: c.row,
                    max_row: c.row,
                    min_col: c.col,
                    max_col: c.col,
                }],
            });
        }

        if let Some((lhs_raw, rhs_raw)) = body.split_once(':') {
            let lhs = lhs_raw.trim_end_matches([' ', '\n']);
            let rhs = rhs_raw.trim_start_matches([' ', '\n']);
            if let (Some(c1), Some(c2)) = (parse_a1_ref(lhs), parse_a1_ref(rhs)) {
                return Ok(RefValue {
                    areas: vec![SheetArea {
                        sheet_indices: vec![sheet_idx],
                        missing_sheet_key: None,
                        min_row: c1.row.min(c2.row),
                        max_row: c1.row.max(c2.row),
                        min_col: c1.col.min(c2.col),
                        max_col: c1.col.max(c2.col),
                    }],
                });
            }
            // P35-T08: Excel 16 rejects whitespace/LF on either side of `:` for A1 `Col:Col` & `Row:Row`.
            if let (Some(col1), Some(col2)) = (parse_a1_col_str(lhs_raw), parse_a1_col_str(rhs_raw))
            {
                return Ok(RefValue {
                    areas: vec![SheetArea {
                        sheet_indices: vec![sheet_idx],
                        missing_sheet_key: None,
                        min_row: 0,
                        max_row: MAX_ROWS - 1,
                        min_col: col1.min(col2),
                        max_col: col1.max(col2),
                    }],
                });
            }
            if let (Some(row1), Some(row2)) = (parse_a1_row_str(lhs_raw), parse_a1_row_str(rhs_raw))
            {
                return Ok(RefValue {
                    areas: vec![SheetArea {
                        sheet_indices: vec![sheet_idx],
                        missing_sheet_key: None,
                        min_row: row1.min(row2),
                        max_row: row1.max(row2),
                        min_col: 0,
                        max_col: MAX_COLS - 1,
                    }],
                });
            }
            if let Some(res) =
                try_resolve_indirect_structured_ref(ref_text, &sheet_opt, body_raw, ctx)
            {
                return res;
            }
            return Err(ExcelError::Ref);
        }

        if sheet_opt.is_none() {
            let active_name = ctx.wb.sheet_by_index(ctx.origin_sheet_idx).name();
            if ctx.wb.lookup_defined_name(body, active_name).is_some() {
                return match eval_defined_name(body, None, ctx) {
                    EvalValue::Ref(rv) => Ok(rv),
                    EvalValue::Scalar(CellValue::Error(e)) => Err(e),
                    _ => Err(ExcelError::Ref),
                };
            }
        }
        if let Some(res) = try_resolve_indirect_structured_ref(ref_text, &sheet_opt, body_raw, ctx)
        {
            return res;
        }
        Err(ExcelError::Ref)
    } else {
        if let Some(inner) = body_raw.strip_suffix('#') {
            let inner = inner.trim_end_matches([' ', '\n']);
            return match parse_r1c1_part(inner, ctx.origin_coord)? {
                R1C1Part::Cell(r, c, _) => {
                    resolve_indirect_spill_origin(sheet_idx, CellCoord { row: r, col: c }, ctx)
                }
                _ => Err(ExcelError::Ref),
            };
        }
        let r1c1_res: Result<(u32, u32, u16, u16), ExcelError> =
            if let Some((lhs_raw, rhs_raw)) = body_raw.split_once(':') {
                let lhs = lhs_raw.trim_end_matches([' ', '\n']);
                let rhs = rhs_raw.trim_start_matches([' ', '\n']);
                match (
                    parse_r1c1_part(lhs, ctx.origin_coord),
                    parse_r1c1_part(rhs, ctx.origin_coord),
                ) {
                    (Ok(p1), Ok(p2)) => {
                        // P35-T08, P51-T03 & P52-T03: R1C1 `RowOnly:RowOnly` & `ColOnly:ColOnly`
                        // accept space before `:` (`"C2 :C4"`) but reject space/LF after `:`;
                        // absolute mixed `RowOnly:Cell` (`R2:R5C2`) and `Cell:ColOnly` (`R5C2:C1`)
                        // reject whitespace on EITHER side of `:`.
                        let lhs_has_ws = lhs.len() != lhs_raw.len();
                        let rhs_has_ws = rhs.len() != rhs_raw.len();
                        match (p1, p2) {
                            (R1C1Part::Cell(r1, c1, _), R1C1Part::Cell(r2, c2, _)) => {
                                Ok((r1.min(r2), r1.max(r2), c1.min(c2), c1.max(c2)))
                            }
                            (R1C1Part::RowOnly(r1, _), R1C1Part::RowOnly(r2, _)) if !rhs_has_ws => {
                                Ok((r1.min(r2), r1.max(r2), 0, MAX_COLS - 1))
                            }
                            (R1C1Part::ColOnly(c1, _), R1C1Part::ColOnly(c2, _)) if !rhs_has_ws => {
                                Ok((0, MAX_ROWS - 1, c1.min(c2), c1.max(c2)))
                            }
                            (R1C1Part::RowOnly(r1, true), R1C1Part::Cell(r2, c2, true))
                                if !lhs_has_ws && !rhs_has_ws =>
                            {
                                Ok((r1.min(r2), r1.max(r2), c2, c2))
                            }
                            (R1C1Part::Cell(r1, c1, true), R1C1Part::ColOnly(c2, true))
                                if !lhs_has_ws && !rhs_has_ws =>
                            {
                                Ok((r1, r1, c1.min(c2), c1.max(c2)))
                            }
                            _ => Err(ExcelError::Ref),
                        }
                    }
                    _ => Err(ExcelError::Ref),
                }
            } else {
                parse_r1c1_part(body_raw, ctx.origin_coord).map(|part| match part {
                    R1C1Part::Cell(r, c, _) => (r, r, c, c),
                    R1C1Part::RowOnly(r, _) => (r, r, 0, MAX_COLS - 1),
                    R1C1Part::ColOnly(c, _) => (0, MAX_ROWS - 1, c, c),
                })
            };
        let (min_r, max_r, min_c, max_c) = match r1c1_res {
            Ok(bounds) => bounds,
            Err(_) => {
                if let Some(res) =
                    try_resolve_indirect_structured_ref(ref_text, &sheet_opt, body_raw, ctx)
                {
                    return res;
                }
                return Err(ExcelError::Ref);
            }
        };

        Ok(RefValue {
            areas: vec![SheetArea {
                sheet_indices: vec![sheet_idx],
                missing_sheet_key: None,
                min_row: min_r,
                max_row: max_r,
                min_col: min_c,
                max_col: max_c,
            }],
        })
    }
}

fn eval_arg_is_multi_cell(val: &EvalValue) -> bool {
    match val {
        EvalValue::Array(g) => g.len() > 1 || g.first().map_or(0, Vec::len) > 1,
        EvalValue::Ref(r) => {
            r.areas.len() == 1
                && r.areas[0].sheet_indices.len() == 1
                && (r.areas[0].min_row != r.areas[0].max_row
                    || r.areas[0].min_col != r.areas[0].max_col)
        }
        EvalValue::RefArray { rows, cols, .. } => *rows > 1 || *cols > 1,
        _ => false,
    }
}

fn fn_indirect(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(ref_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    };
    let v0 = eval_expr(ref_expr, ctx);
    // P35-T09: Explicit trailing comma `INDIRECT(ref,)` passes `Empty` -> `a1 = FALSE` (R1C1 mode).
    let v1_opt = if args.len() == 2 {
        Some(
            args[1]
                .as_ref()
                .map_or(EvalValue::Scalar(CellValue::Empty), |e| eval_expr(e, ctx)),
        )
    } else {
        None
    };
    // P40-T01: Lift `INDIRECT` on ANY `EvalValue::Array` (including 1x1 `{"A6"}` / `{TRUE}`),
    // returning a 1x1 `EvalValue::RefArray` (`ISREF=FALSE`, `ISBLANK=FALSE`, `TYPE=64`).
    let any_multi = matches!(v0, EvalValue::Array(_))
        || eval_arg_is_multi_cell(&v0)
        || v1_opt
            .as_ref()
            .is_some_and(|v| matches!(v, EvalValue::Array(_)) || eval_arg_is_multi_cell(v));
    if !any_multi {
        let c0 = eval_value_to_scalar(v0, ctx);
        let c1 = v1_opt.map(|v| eval_value_to_scalar(v, ctx));
        return match eval_indirect_single(&c0, c1.as_ref(), ctx) {
            Ok(rv) => EvalValue::Ref(rv),
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        };
    }
    let g0 = match eval_to_array_grid(v0, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let g1_opt = match v1_opt {
        Some(v) => match eval_to_array_grid(v, ctx) {
            Ok(g) => Some(g),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        },
        None => None,
    };
    let out_r = g0.len().max(g1_opt.as_ref().map_or(1, Vec::len));
    let out_c = g0
        .first()
        .map_or(0, Vec::len)
        .max(g1_opt.as_ref().map_or(1, |g| g.first().map_or(0, Vec::len)));
    if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut items = Vec::with_capacity(out_r * out_c);
    for r in 0..out_r {
        for c in 0..out_c {
            let c0 = super::eval::broadcast_grid_cell(&g0, r, c);
            let c1 = g1_opt
                .as_ref()
                .map(|g| super::eval::broadcast_grid_cell(g, r, c));
            items.push(eval_indirect_single(c0, c1, ctx));
        }
    }
    EvalValue::RefArray {
        rows: out_r,
        cols: out_c,
        items,
    }
}

fn eval_offset_single(
    area: &SheetArea,
    rows_cell: &CellValue,
    cols_cell: &CellValue,
    h_cell: Option<&CellValue>,
    w_cell: Option<&CellValue>,
    date_1904: bool,
) -> Result<RefValue, ExcelError> {
    let rows = coerce_to_number_in_epoch(rows_cell, date_1904).and_then(f64_to_i64_finite)?;
    let cols = coerce_to_number_in_epoch(cols_cell, date_1904).and_then(f64_to_i64_finite)?;
    // Exact EXCEL.EXE `0x00b9a850..0x00b9aa2b` (`OFFSET`):
    // checks raw `f64` `== 0.0` (`#REF!`) and extracts raw `f64` sign (`+1` if `> 0.0`, `-1` if `< 0.0`)
    // BEFORE truncating `height`/`width` to `i32` (`end = start - sign + trunc`), so fractional
    // values in `(0, 1)` or `(-1, 0)` produce a 2-row/2-col range (`[start-1, start]` or `[start, start+1]`).
    let (height, sign_h) = if let Some(hc) = h_cell {
        let raw_h = coerce_to_number_in_epoch(hc, date_1904)?;
        if !raw_h.is_finite() {
            return Err(ExcelError::Num);
        }
        if raw_h == 0.0 {
            return Err(ExcelError::Ref);
        }
        let s_h = if raw_h > 0.0 { 1i64 } else { -1i64 };
        let t_h = f64_to_i64_finite(raw_h)?;
        (t_h, s_h)
    } else {
        ((area.max_row - area.min_row + 1) as i64, 1i64)
    };
    let (width, sign_w) = if let Some(wc) = w_cell {
        let raw_w = coerce_to_number_in_epoch(wc, date_1904)?;
        if !raw_w.is_finite() {
            return Err(ExcelError::Num);
        }
        if raw_w == 0.0 {
            return Err(ExcelError::Ref);
        }
        let s_w = if raw_w > 0.0 { 1i64 } else { -1i64 };
        let t_w = f64_to_i64_finite(raw_w)?;
        (t_w, s_w)
    } else {
        ((area.max_col - area.min_col + 1) as i64, 1i64)
    };

    let start_r = (area.min_row as i64)
        .checked_add(rows)
        .ok_or(ExcelError::Ref)?;
    let start_c = (area.min_col as i64)
        .checked_add(cols)
        .ok_or(ExcelError::Ref)?;
    let end_r_raw = start_r
        .checked_sub(sign_h)
        .and_then(|v| v.checked_add(height))
        .ok_or(ExcelError::Ref)?;
    let end_c_raw = start_c
        .checked_sub(sign_w)
        .and_then(|v| v.checked_add(width))
        .ok_or(ExcelError::Ref)?;
    let (min_r, max_r) = if start_r <= end_r_raw {
        (start_r, end_r_raw)
    } else {
        (end_r_raw, start_r)
    };
    let (min_c, max_c) = if start_c <= end_c_raw {
        (start_c, end_c_raw)
    } else {
        (end_c_raw, start_c)
    };

    if min_r < 0 || max_r >= MAX_ROWS as i64 || min_c < 0 || max_c >= MAX_COLS as i64 {
        return Err(ExcelError::Ref);
    }

    Ok(RefValue {
        areas: vec![SheetArea {
            sheet_indices: area.sheet_indices.clone(),
            missing_sheet_key: area.missing_sheet_key.clone(),
            min_row: min_r as u32,
            max_row: max_r as u32,
            min_col: min_c as u16,
            max_col: max_c as u16,
        }],
    })
}

fn ref_value_to_single_sheet_area(rv: &RefValue) -> Result<SheetArea, ExcelError> {
    if rv.areas.len() != 1 {
        return Err(ExcelError::Value);
    }
    let Some(area) = rv.areas.first() else {
        return Err(ExcelError::Value);
    };
    if area.sheet_indices.len() != 1 {
        return Err(ExcelError::Value);
    }
    Ok(area.clone())
}

fn fn_offset(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(base_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let v_base = eval_expr(base_expr, ctx);
    let (base_single, base_ra) = match v_base {
        EvalValue::Ref(rv) => match ref_value_to_single_sheet_area(&rv) {
            Ok(a) => (Some(a), None),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        },
        EvalValue::RefArray { rows, cols, items } => {
            if rows == 0 || cols == 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            (None, Some((rows, cols, items)))
        }
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
            if super::eval::missing_single_sheet_ref_bounds(base_expr, ctx).is_some() =>
        {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        EvalValue::Scalar(CellValue::Error(e)) => return EvalValue::Scalar(CellValue::Error(e)),
        _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    };
    let v_r = args[1]
        .as_ref()
        .map_or(EvalValue::Scalar(CellValue::Empty), |e| eval_expr(e, ctx));
    let v_c = args[2]
        .as_ref()
        .map_or(EvalValue::Scalar(CellValue::Empty), |e| eval_expr(e, ctx));
    let v_h = super::eval::eval_opt_arg(args.get(3).and_then(|o| o.as_ref()), ctx);
    let v_w = super::eval::eval_opt_arg(args.get(4).and_then(|o| o.as_ref()), ctx);

    // P36-T07: In Excel 16, passing ANY array literal / dynamic array (even 1x1 `{0}`) or
    // `RefArray` (even 1x1) or multi-cell `Ref` to `OFFSET` produces a `RefArray` rather than
    // collapsing a 1x1 array-arg result into a plain `EvalValue::Ref`.
    let forces_ref_array = |v: &EvalValue| -> bool {
        matches!(v, EvalValue::Array(_) | EvalValue::RefArray { .. }) || eval_arg_is_multi_cell(v)
    };
    let any_multi = base_ra.is_some()
        || forces_ref_array(&v_r)
        || forces_ref_array(&v_c)
        || v_h.as_ref().is_some_and(forces_ref_array)
        || v_w.as_ref().is_some_and(forces_ref_array);
    let date_1904 = ctx.date_1904();
    if !any_multi {
        let Some(area) = base_single else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        let cr = eval_value_to_scalar(v_r, ctx);
        let cc = eval_value_to_scalar(v_c, ctx);
        let ch = v_h.map(|v| eval_value_to_scalar(v, ctx));
        let cw = v_w.map(|v| eval_value_to_scalar(v, ctx));
        return match eval_offset_single(&area, &cr, &cc, ch.as_ref(), cw.as_ref(), date_1904) {
            Ok(rv) => EvalValue::Ref(rv),
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        };
    }

    let gr = match eval_to_array_grid(v_r, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let gc = match eval_to_array_grid(v_c, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let gh = match v_h {
        Some(v) => match eval_to_array_grid(v, ctx) {
            Ok(g) => Some(g),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        },
        None => None,
    };
    let gw = match v_w {
        Some(v) => match eval_to_array_grid(v, ctx) {
            Ok(g) => Some(g),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        },
        None => None,
    };
    let (b_r, b_c) = base_ra.as_ref().map_or((1, 1), |(r, c, _)| (*r, *c));
    let out_r = b_r
        .max(gr.len())
        .max(gc.len())
        .max(gh.as_ref().map_or(1, Vec::len))
        .max(gw.as_ref().map_or(1, Vec::len));
    let out_c = b_c
        .max(gr.first().map_or(0, Vec::len))
        .max(gc.first().map_or(0, Vec::len))
        .max(gh.as_ref().map_or(1, |g| g.first().map_or(0, Vec::len)))
        .max(gw.as_ref().map_or(1, |g| g.first().map_or(0, Vec::len)));
    if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut items = Vec::with_capacity(out_r * out_c);
    for r in 0..out_r {
        for c in 0..out_c {
            let cr = super::eval::broadcast_grid_cell(&gr, r, c);
            let cc = super::eval::broadcast_grid_cell(&gc, r, c);
            let ch = gh
                .as_ref()
                .map(|g| super::eval::broadcast_grid_cell(g, r, c));
            let cw = gw
                .as_ref()
                .map(|g| super::eval::broadcast_grid_cell(g, r, c));
            let res = if let Some((rows0, cols0, items0)) = base_ra.as_ref() {
                let rr0 = if *rows0 == 1 { 0 } else { r };
                let cc0 = if *cols0 == 1 { 0 } else { c };
                if rr0 < *rows0 && cc0 < *cols0 {
                    match items0.get(rr0 * *cols0 + cc0) {
                        Some(Ok(rv)) => match ref_value_to_single_sheet_area(rv) {
                            Ok(area) => eval_offset_single(&area, cr, cc, ch, cw, date_1904),
                            Err(e) => Err(e),
                        },
                        Some(Err(e)) => Err(*e),
                        None => Err(ExcelError::Na),
                    }
                } else {
                    Err(ExcelError::Na)
                }
            } else if let Some(area) = base_single.as_ref() {
                eval_offset_single(area, cr, cc, ch, cw, date_1904)
            } else {
                Err(ExcelError::Value)
            };
            items.push(res);
        }
    }
    EvalValue::RefArray {
        rows: out_r,
        cols: out_c,
        items,
    }
}

/// Exact `EXCEL.EXE` BMP rejection ranges for `ADDRESS` identifier start (`0x0082666f..=0x00826a35`,
/// `0x00822c79`, `0x0082ab51`, `Mso30Win32Client!ord_43556`, `Mso20Win32Client!ord_52434`/`ord_20734`;
/// `ev_3428f6d48de6979a30551d0363f6e8a271b543dc7022bfcf15848629e692c919`,
/// `ev_3e37dee4fc1c6cd6f0510d97356f6c336a71dda71e9e1531063c7a3671bacda7`,
/// `ev_9b91a6596aa69f24a873dd8e3b57e3c431b84db07819a1c155d9c50c12ec14ef`,
/// `ev_070566f3550d9914aec1cfab273600b1fc7d99c2bb2051d37d8a0cb53ce3eea2`).
const ADDRESS_BMP_REJ_START: &[(u16, u16)] = &[
    (0x0080, 0x00a0),
    (0x00a2, 0x00a3),
    (0x00a5, 0x00a6),
    (0x00a9, 0x00a9),
    (0x00ab, 0x00ac),
    (0x00ae, 0x00ae),
    (0x00bb, 0x00bb),
    (0x02b9, 0x02ba),
    (0x02c2, 0x02c6),
    (0x02c8, 0x02c8),
    (0x02cc, 0x02cc),
    (0x02ce, 0x02cf),
    (0x02d2, 0x02d7),
    (0x02dc, 0x02dc),
    (0x02de, 0x02df),
    (0x02e5, 0x02ed),
    (0x02ef, 0x036f),
    (0x0374, 0x0375),
    (0x0378, 0x0379),
    (0x037e, 0x0385),
    (0x0387, 0x0387),
    (0x038b, 0x038b),
    (0x038d, 0x038d),
    (0x03a2, 0x03a2),
    (0x03f6, 0x03f6),
    (0x0482, 0x0489),
    (0x0524, 0x0530),
    (0x0557, 0x0558),
    (0x055a, 0x0560),
    (0x0588, 0x05cf),
    (0x05eb, 0x05ef),
    (0x05f3, 0x0620),
    (0x064b, 0x066d),
    (0x0670, 0x0670),
    (0x06d4, 0x06d4),
    (0x06d6, 0x06e4),
    (0x06e7, 0x06ed),
    (0x06f0, 0x06f9),
    (0x06fd, 0x06fe),
    (0x0700, 0x070f),
    (0x0711, 0x0711),
    (0x0730, 0x074c),
    (0x07a6, 0x07b0),
    (0x07b2, 0x07c9),
    (0x07eb, 0x07f3),
    (0x07f6, 0x07f9),
    (0x07fb, 0x0903),
    (0x093a, 0x093c),
    (0x093e, 0x094f),
    (0x0951, 0x0957),
    (0x0962, 0x0970),
    (0x0973, 0x097a),
    (0x0980, 0x0984),
    (0x098d, 0x098e),
    (0x0991, 0x0992),
    (0x09a9, 0x09a9),
    (0x09b1, 0x09b1),
    (0x09b3, 0x09b5),
    (0x09ba, 0x09bc),
    (0x09be, 0x09cd),
    (0x09cf, 0x09db),
    (0x09de, 0x09de),
    (0x09e2, 0x09ef),
    (0x09f2, 0x0a04),
    (0x0a0b, 0x0a0e),
    (0x0a11, 0x0a12),
    (0x0a29, 0x0a29),
    (0x0a31, 0x0a31),
    (0x0a34, 0x0a34),
    (0x0a37, 0x0a37),
    (0x0a3a, 0x0a58),
    (0x0a5d, 0x0a5d),
    (0x0a5f, 0x0a71),
    (0x0a75, 0x0a84),
    (0x0a8e, 0x0a8e),
    (0x0a92, 0x0a92),
    (0x0aa9, 0x0aa9),
    (0x0ab1, 0x0ab1),
    (0x0ab4, 0x0ab4),
    (0x0aba, 0x0abc),
    (0x0abe, 0x0acf),
    (0x0ad1, 0x0adf),
    (0x0ae2, 0x0b04),
    (0x0b0d, 0x0b0e),
    (0x0b11, 0x0b12),
    (0x0b29, 0x0b29),
    (0x0b31, 0x0b31),
    (0x0b34, 0x0b34),
    (0x0b3a, 0x0b3c),
    (0x0b3e, 0x0b5b),
    (0x0b5e, 0x0b5e),
    (0x0b62, 0x0b70),
    (0x0b72, 0x0b82),
    (0x0b84, 0x0b84),
    (0x0b8b, 0x0b8d),
    (0x0b91, 0x0b91),
    (0x0b96, 0x0b98),
    (0x0b9b, 0x0b9b),
    (0x0b9d, 0x0b9d),
    (0x0ba0, 0x0ba2),
    (0x0ba5, 0x0ba7),
    (0x0bab, 0x0bad),
    (0x0bba, 0x0bcf),
    (0x0bd1, 0x0c04),
    (0x0c0d, 0x0c0d),
    (0x0c11, 0x0c11),
    (0x0c29, 0x0c29),
    (0x0c34, 0x0c34),
    (0x0c3a, 0x0c3c),
    (0x0c3e, 0x0c57),
    (0x0c5a, 0x0c5f),
    (0x0c62, 0x0c84),
    (0x0c8d, 0x0c8d),
    (0x0c91, 0x0c91),
    (0x0ca9, 0x0ca9),
    (0x0cb4, 0x0cb4),
    (0x0cba, 0x0cbc),
    (0x0cbe, 0x0cdd),
    (0x0cdf, 0x0cdf),
    (0x0ce2, 0x0d04),
    (0x0d0d, 0x0d0d),
    (0x0d11, 0x0d11),
    (0x0d29, 0x0d29),
    (0x0d3a, 0x0d3c),
    (0x0d3e, 0x0d5f),
    (0x0d62, 0x0d79),
    (0x0d80, 0x0d84),
    (0x0d97, 0x0d99),
    (0x0db2, 0x0db2),
    (0x0dbc, 0x0dbc),
    (0x0dbe, 0x0dbf),
    (0x0dc7, 0x0e00),
    (0x0e3b, 0x0e3f),
    (0x0e4f, 0x0e80),
    (0x0e83, 0x0e83),
    (0x0e85, 0x0e86),
    (0x0e89, 0x0e89),
    (0x0e8b, 0x0e8c),
    (0x0e8e, 0x0e93),
    (0x0e98, 0x0e98),
    (0x0ea0, 0x0ea0),
    (0x0ea4, 0x0ea4),
    (0x0ea6, 0x0ea6),
    (0x0ea8, 0x0ea9),
    (0x0eac, 0x0eac),
    (0x0eb1, 0x0eb1),
    (0x0eb4, 0x0ebc),
    (0x0ebe, 0x0ebf),
    (0x0ec5, 0x0ec5),
    (0x0ec7, 0x0edb),
    (0x0ede, 0x0eff),
    (0x0f01, 0x0f3f),
    (0x0f48, 0x0f48),
    (0x0f6d, 0x0f87),
    (0x0f8c, 0x0fff),
    (0x102b, 0x103e),
    (0x1040, 0x104f),
    (0x1056, 0x1059),
    (0x105e, 0x1060),
    (0x1062, 0x1064),
    (0x1067, 0x106d),
    (0x1071, 0x1074),
    (0x1082, 0x108d),
    (0x108f, 0x109f),
    (0x10c6, 0x10cf),
    (0x10fb, 0x10fb),
    (0x10fd, 0x10ff),
    (0x115a, 0x115e),
    (0x11a3, 0x11a7),
    (0x11fa, 0x11ff),
    (0x1249, 0x1249),
    (0x124e, 0x124f),
    (0x1257, 0x1257),
    (0x1259, 0x1259),
    (0x125e, 0x125f),
    (0x1289, 0x1289),
    (0x128e, 0x128f),
    (0x12b1, 0x12b1),
    (0x12b6, 0x12b7),
    (0x12bf, 0x12bf),
    (0x12c1, 0x12c1),
    (0x12c6, 0x12c7),
    (0x12d7, 0x12d7),
    (0x1311, 0x1311),
    (0x1316, 0x1317),
    (0x135b, 0x137f),
    (0x1390, 0x139f),
    (0x13f5, 0x1400),
    (0x166d, 0x166e),
    (0x1677, 0x1680),
    (0x169b, 0x169f),
    (0x16eb, 0x16ed),
    (0x16f1, 0x16ff),
    (0x170d, 0x170d),
    (0x1712, 0x171f),
    (0x1732, 0x173f),
    (0x1752, 0x175f),
    (0x176d, 0x176d),
    (0x1771, 0x177f),
    (0x17b4, 0x17d6),
    (0x17d8, 0x17db),
    (0x17dd, 0x181f),
    (0x1878, 0x187f),
    (0x18a9, 0x18a9),
    (0x18ab, 0x18ff),
    (0x191d, 0x194f),
    (0x196e, 0x196f),
    (0x1975, 0x197f),
    (0x19aa, 0x19c0),
    (0x19c8, 0x19ff),
    (0x1a17, 0x1b04),
    (0x1b34, 0x1b44),
    (0x1b4c, 0x1b82),
    (0x1ba1, 0x1bad),
    (0x1bb0, 0x1bff),
    (0x1c24, 0x1c4c),
    (0x1c50, 0x1c59),
    (0x1c7e, 0x1cff),
    (0x1dc0, 0x1dff),
    (0x1f16, 0x1f17),
    (0x1f1e, 0x1f1f),
    (0x1f46, 0x1f47),
    (0x1f4e, 0x1f4f),
    (0x1f58, 0x1f58),
    (0x1f5a, 0x1f5a),
    (0x1f5c, 0x1f5c),
    (0x1f5e, 0x1f5e),
    (0x1f7e, 0x1f7f),
    (0x1fb5, 0x1fb5),
    (0x1fbd, 0x1fbd),
    (0x1fbf, 0x1fc1),
    (0x1fc5, 0x1fc5),
    (0x1fcd, 0x1fcf),
    (0x1fd4, 0x1fd5),
    (0x1fdc, 0x1fdf),
    (0x1fed, 0x1ff1),
    (0x1ff5, 0x1ff5),
    (0x1ffd, 0x200f),
    (0x2011, 0x2012),
    (0x2017, 0x2017),
    (0x201a, 0x201b),
    (0x201e, 0x201f),
    (0x2022, 0x2024),
    (0x2028, 0x202f),
    (0x2031, 0x2031),
    (0x2034, 0x2034),
    (0x2036, 0x203a),
    (0x203c, 0x2070),
    (0x2072, 0x2073),
    (0x2075, 0x207e),
    (0x2080, 0x2080),
    (0x2085, 0x208f),
    (0x2095, 0x2101),
    (0x2104, 0x2104),
    (0x2106, 0x2106),
    (0x2108, 0x2108),
    (0x2114, 0x2114),
    (0x2117, 0x2118),
    (0x211e, 0x2120),
    (0x2123, 0x2123),
    (0x2125, 0x2125),
    (0x2127, 0x2127),
    (0x2129, 0x2129),
    (0x212e, 0x212e),
    (0x213a, 0x213b),
    (0x2140, 0x2144),
    (0x214a, 0x214d),
    (0x214f, 0x2152),
    (0x2155, 0x215a),
    (0x215f, 0x215f),
    (0x2189, 0x218f),
    (0x219a, 0x21d1),
    (0x21d3, 0x21d3),
    (0x21d5, 0x21ff),
    (0x2201, 0x2201),
    (0x2204, 0x2206),
    (0x2209, 0x220a),
    (0x220c, 0x220e),
    (0x2210, 0x2210),
    (0x2212, 0x2214),
    (0x2216, 0x2219),
    (0x221b, 0x221c),
    (0x2221, 0x2222),
    (0x2224, 0x2224),
    (0x2226, 0x2226),
    (0x222d, 0x222d),
    (0x222f, 0x2233),
    (0x2238, 0x223b),
    (0x223e, 0x2247),
    (0x2249, 0x224b),
    (0x224d, 0x2251),
    (0x2253, 0x225f),
    (0x2262, 0x2263),
    (0x2268, 0x2269),
    (0x226c, 0x226d),
    (0x2270, 0x2281),
    (0x2284, 0x2285),
    (0x2288, 0x2294),
    (0x2296, 0x2298),
    (0x229a, 0x22a4),
    (0x22a6, 0x22be),
    (0x22c0, 0x2311),
    (0x2313, 0x245f),
    (0x24b6, 0x24cf),
    (0x24ea, 0x24ff),
    (0x254c, 0x254f),
    (0x2575, 0x2580),
    (0x2590, 0x2591),
    (0x2596, 0x259f),
    (0x25a2, 0x25a2),
    (0x25aa, 0x25b1),
    (0x25b4, 0x25b5),
    (0x25b8, 0x25bb),
    (0x25be, 0x25bf),
    (0x25c2, 0x25c5),
    (0x25c9, 0x25ca),
    (0x25cc, 0x25cd),
    (0x25d2, 0x25e1),
    (0x25e6, 0x25ee),
    (0x25f0, 0x2604),
    (0x2607, 0x2608),
    (0x260a, 0x260d),
    (0x2610, 0x261b),
    (0x261d, 0x261d),
    (0x261f, 0x263f),
    (0x2641, 0x2641),
    (0x2643, 0x265f),
    (0x2662, 0x2662),
    (0x2666, 0x2666),
    (0x266b, 0x266b),
    (0x266e, 0x266e),
    (0x2670, 0x2bff),
    (0x2c2f, 0x2c2f),
    (0x2c5f, 0x2c5f),
    (0x2c70, 0x2c70),
    (0x2c7e, 0x2c7f),
    (0x2ce5, 0x2cff),
    (0x2d26, 0x2d2f),
    (0x2d66, 0x2d6e),
    (0x2d70, 0x2d7f),
    (0x2d97, 0x2d9f),
    (0x2da7, 0x2da7),
    (0x2daf, 0x2daf),
    (0x2db7, 0x2db7),
    (0x2dbf, 0x2dbf),
    (0x2dc7, 0x2dc7),
    (0x2dcf, 0x2dcf),
    (0x2dd7, 0x2dd7),
    (0x2ddf, 0x2eff),
    (0x2fe0, 0x2fef),
    (0x3004, 0x3004),
    (0x3018, 0x301c),
    (0x3020, 0x3020),
    (0x302a, 0x3030),
    (0x3036, 0x3037),
    (0x303d, 0x3040),
    (0x3097, 0x309a),
    (0x30a0, 0x30a0),
    (0x3100, 0x3104),
    (0x312e, 0x3130),
    (0x318f, 0x319f),
    (0x31b8, 0x31ef),
    (0x321d, 0x321f),
    (0x322a, 0x3230),
    (0x3233, 0x3238),
    (0x323a, 0x325f),
    (0x327c, 0x327e),
    (0x3280, 0x32a2),
    (0x32a9, 0x3302),
    (0x3304, 0x330c),
    (0x330e, 0x3313),
    (0x3315, 0x3317),
    (0x3319, 0x3321),
    (0x3324, 0x3325),
    (0x3328, 0x332a),
    (0x332c, 0x3335),
    (0x3337, 0x333a),
    (0x333c, 0x3348),
    (0x334b, 0x334c),
    (0x334e, 0x3350),
    (0x3352, 0x3356),
    (0x3358, 0x337a),
    (0x337f, 0x337f),
    (0x3385, 0x3387),
    (0x33cb, 0x33cc),
    (0x33d4, 0x33d4),
    (0x33d7, 0x33d7),
    (0x33d9, 0x33da),
    (0x33de, 0x33ff),
    (0x4dc0, 0x4dff),
    (0xa48d, 0xa4ff),
    (0xa60d, 0xa60f),
    (0xa620, 0xa629),
    (0xa62c, 0xa63f),
    (0xa660, 0xa661),
    (0xa66f, 0xa67f),
    (0xa698, 0xa721),
    (0xa788, 0xa78a),
    (0xa78d, 0xa7fa),
    (0xa802, 0xa802),
    (0xa806, 0xa806),
    (0xa80b, 0xa80b),
    (0xa823, 0xa83f),
    (0xa874, 0xa881),
    (0xa8b4, 0xa909),
    (0xa926, 0xa92f),
    (0xa947, 0xa9ff),
    (0xaa29, 0xaa3f),
    (0xaa43, 0xaa43),
    (0xaa4c, 0xabff),
    (0xd7a4, 0xd7ff),
    (0xdc00, 0xdfff),
    (0xf849, 0xf8ff),
    (0xfa2e, 0xfa2f),
    (0xfa6b, 0xfa6f),
    (0xfada, 0xfaff),
    (0xfb07, 0xfb12),
    (0xfb18, 0xfb1c),
    (0xfb1e, 0xfb1e),
    (0xfb29, 0xfb29),
    (0xfb37, 0xfb37),
    (0xfb3d, 0xfb3d),
    (0xfb3f, 0xfb3f),
    (0xfb42, 0xfb42),
    (0xfb45, 0xfb45),
    (0xfbb2, 0xfbd2),
    (0xfd3e, 0xfd4f),
    (0xfd90, 0xfd91),
    (0xfdc8, 0xfdef),
    (0xfdfc, 0xfe2f),
    (0xfe32, 0xfe32),
    (0xfe45, 0xfe48),
    (0xfe53, 0xfe53),
    (0xfe58, 0xfe58),
    (0xfe67, 0xfe67),
    (0xfe6c, 0xfe6f),
    (0xfe75, 0xfe75),
    (0xfefd, 0xff00),
    (0xff5f, 0xff60),
    (0xffbf, 0xffc1),
    (0xffc8, 0xffc9),
    (0xffd0, 0xffd1),
    (0xffd8, 0xffd9),
    (0xffdd, 0xffdf),
    (0xffe7, 0xffff),
];

/// Exact `EXCEL.EXE` BMP rejection ranges for `ADDRESS` identifier continuation
/// (`0x00826a36..=0x00826dd5`, `0x00826c3a`, `0x00826c74`;
/// `ev_d3bf1ba81540fa77b2fd27c8a7216197fb6b5f34e1aa870bfe5f0a7236ebe269`,
/// `ev_136a5e4647d068002235f7578a668ba3fadf31dfebacacf4ad5ac5a1fe40b934`).
const ADDRESS_BMP_REJ_MID: &[(u16, u16)] = &[
    (0x0080, 0x00a0),
    (0x00a2, 0x00a3),
    (0x00a5, 0x00a6),
    (0x00a9, 0x00a9),
    (0x00ab, 0x00ac),
    (0x00ae, 0x00ae),
    (0x00bb, 0x00bb),
    (0x0378, 0x0379),
    (0x037e, 0x0383),
    (0x0387, 0x0387),
    (0x038b, 0x038b),
    (0x038d, 0x038d),
    (0x03a2, 0x03a2),
    (0x0524, 0x0530),
    (0x0557, 0x0558),
    (0x055a, 0x0560),
    (0x0588, 0x0590),
    (0x05be, 0x05be),
    (0x05c0, 0x05c0),
    (0x05c3, 0x05c3),
    (0x05c6, 0x05c6),
    (0x05c8, 0x05cf),
    (0x05eb, 0x05ef),
    (0x05f3, 0x05ff),
    (0x0604, 0x0605),
    (0x0609, 0x060a),
    (0x060c, 0x060d),
    (0x061b, 0x061e),
    (0x0620, 0x0620),
    (0x065f, 0x065f),
    (0x066a, 0x066d),
    (0x06d4, 0x06d4),
    (0x0700, 0x070e),
    (0x074b, 0x074c),
    (0x07b2, 0x07bf),
    (0x07f7, 0x07f9),
    (0x07fb, 0x0900),
    (0x093a, 0x093b),
    (0x094e, 0x094f),
    (0x0955, 0x0957),
    (0x0964, 0x0965),
    (0x0970, 0x0970),
    (0x0973, 0x097a),
    (0x0980, 0x0980),
    (0x0984, 0x0984),
    (0x098d, 0x098e),
    (0x0991, 0x0992),
    (0x09a9, 0x09a9),
    (0x09b1, 0x09b1),
    (0x09b3, 0x09b5),
    (0x09ba, 0x09bb),
    (0x09c5, 0x09c6),
    (0x09c9, 0x09ca),
    (0x09cf, 0x09d6),
    (0x09d8, 0x09db),
    (0x09de, 0x09de),
    (0x09e4, 0x09e5),
    (0x09fb, 0x0a00),
    (0x0a04, 0x0a04),
    (0x0a0b, 0x0a0e),
    (0x0a11, 0x0a12),
    (0x0a29, 0x0a29),
    (0x0a31, 0x0a31),
    (0x0a34, 0x0a34),
    (0x0a37, 0x0a37),
    (0x0a3a, 0x0a3b),
    (0x0a3d, 0x0a3d),
    (0x0a43, 0x0a46),
    (0x0a49, 0x0a4a),
    (0x0a4e, 0x0a50),
    (0x0a52, 0x0a58),
    (0x0a5d, 0x0a5d),
    (0x0a5f, 0x0a65),
    (0x0a76, 0x0a80),
    (0x0a84, 0x0a84),
    (0x0a8e, 0x0a8e),
    (0x0a92, 0x0a92),
    (0x0aa9, 0x0aa9),
    (0x0ab1, 0x0ab1),
    (0x0ab4, 0x0ab4),
    (0x0aba, 0x0abb),
    (0x0ac6, 0x0ac6),
    (0x0aca, 0x0aca),
    (0x0ace, 0x0acf),
    (0x0ad1, 0x0adf),
    (0x0ae4, 0x0ae5),
    (0x0af0, 0x0af0),
    (0x0af2, 0x0b00),
    (0x0b04, 0x0b04),
    (0x0b0d, 0x0b0e),
    (0x0b11, 0x0b12),
    (0x0b29, 0x0b29),
    (0x0b31, 0x0b31),
    (0x0b34, 0x0b34),
    (0x0b3a, 0x0b3b),
    (0x0b45, 0x0b46),
    (0x0b49, 0x0b4a),
    (0x0b4e, 0x0b55),
    (0x0b58, 0x0b5b),
    (0x0b5e, 0x0b5e),
    (0x0b64, 0x0b65),
    (0x0b72, 0x0b81),
    (0x0b84, 0x0b84),
    (0x0b8b, 0x0b8d),
    (0x0b91, 0x0b91),
    (0x0b96, 0x0b98),
    (0x0b9b, 0x0b9b),
    (0x0b9d, 0x0b9d),
    (0x0ba0, 0x0ba2),
    (0x0ba5, 0x0ba7),
    (0x0bab, 0x0bad),
    (0x0bba, 0x0bbd),
    (0x0bc3, 0x0bc5),
    (0x0bc9, 0x0bc9),
    (0x0bce, 0x0bcf),
    (0x0bd1, 0x0bd6),
    (0x0bd8, 0x0be5),
    (0x0bfb, 0x0c00),
    (0x0c04, 0x0c04),
    (0x0c0d, 0x0c0d),
    (0x0c11, 0x0c11),
    (0x0c29, 0x0c29),
    (0x0c34, 0x0c34),
    (0x0c3a, 0x0c3c),
    (0x0c45, 0x0c45),
    (0x0c49, 0x0c49),
    (0x0c4e, 0x0c54),
    (0x0c57, 0x0c57),
    (0x0c5a, 0x0c5f),
    (0x0c64, 0x0c65),
    (0x0c70, 0x0c77),
    (0x0c80, 0x0c81),
    (0x0c84, 0x0c84),
    (0x0c8d, 0x0c8d),
    (0x0c91, 0x0c91),
    (0x0ca9, 0x0ca9),
    (0x0cb4, 0x0cb4),
    (0x0cba, 0x0cbb),
    (0x0cc5, 0x0cc5),
    (0x0cc9, 0x0cc9),
    (0x0cce, 0x0cd4),
    (0x0cd7, 0x0cdd),
    (0x0cdf, 0x0cdf),
    (0x0ce4, 0x0ce5),
    (0x0cf0, 0x0cf0),
    (0x0cf3, 0x0d01),
    (0x0d04, 0x0d04),
    (0x0d0d, 0x0d0d),
    (0x0d11, 0x0d11),
    (0x0d29, 0x0d29),
    (0x0d3a, 0x0d3c),
    (0x0d45, 0x0d45),
    (0x0d49, 0x0d49),
    (0x0d4e, 0x0d56),
    (0x0d58, 0x0d5f),
    (0x0d64, 0x0d65),
    (0x0d76, 0x0d78),
    (0x0d80, 0x0d81),
    (0x0d84, 0x0d84),
    (0x0d97, 0x0d99),
    (0x0db2, 0x0db2),
    (0x0dbc, 0x0dbc),
    (0x0dbe, 0x0dbf),
    (0x0dc7, 0x0dc9),
    (0x0dcb, 0x0dce),
    (0x0dd5, 0x0dd5),
    (0x0dd7, 0x0dd7),
    (0x0de0, 0x0df1),
    (0x0df4, 0x0e00),
    (0x0e3b, 0x0e3e),
    (0x0e4f, 0x0e4f),
    (0x0e5a, 0x0e80),
    (0x0e83, 0x0e83),
    (0x0e85, 0x0e86),
    (0x0e89, 0x0e89),
    (0x0e8b, 0x0e8c),
    (0x0e8e, 0x0e93),
    (0x0e98, 0x0e98),
    (0x0ea0, 0x0ea0),
    (0x0ea4, 0x0ea4),
    (0x0ea6, 0x0ea6),
    (0x0ea8, 0x0ea9),
    (0x0eac, 0x0eac),
    (0x0eba, 0x0eba),
    (0x0ebe, 0x0ebf),
    (0x0ec5, 0x0ec5),
    (0x0ec7, 0x0ec7),
    (0x0ece, 0x0ecf),
    (0x0eda, 0x0edb),
    (0x0ede, 0x0eff),
    (0x0f04, 0x0f12),
    (0x0f3a, 0x0f3d),
    (0x0f48, 0x0f48),
    (0x0f6d, 0x0f70),
    (0x0f85, 0x0f85),
    (0x0f8c, 0x0f8f),
    (0x0f98, 0x0f98),
    (0x0fbd, 0x0fbd),
    (0x0fcd, 0x0fcd),
    (0x0fd0, 0x0fff),
    (0x104a, 0x104f),
    (0x109a, 0x109d),
    (0x10c6, 0x10cf),
    (0x10fb, 0x10fb),
    (0x10fd, 0x10ff),
    (0x115a, 0x115e),
    (0x11a3, 0x11a7),
    (0x11fa, 0x11ff),
    (0x1249, 0x1249),
    (0x124e, 0x124f),
    (0x1257, 0x1257),
    (0x1259, 0x1259),
    (0x125e, 0x125f),
    (0x1289, 0x1289),
    (0x128e, 0x128f),
    (0x12b1, 0x12b1),
    (0x12b6, 0x12b7),
    (0x12bf, 0x12bf),
    (0x12c1, 0x12c1),
    (0x12c6, 0x12c7),
    (0x12d7, 0x12d7),
    (0x1311, 0x1311),
    (0x1316, 0x1317),
    (0x135b, 0x135e),
    (0x1361, 0x1368),
    (0x137d, 0x137f),
    (0x139a, 0x139f),
    (0x13f5, 0x1400),
    (0x166d, 0x166e),
    (0x1677, 0x167f),
    (0x169b, 0x169f),
    (0x16eb, 0x16ed),
    (0x16f1, 0x16ff),
    (0x170d, 0x170d),
    (0x1715, 0x171f),
    (0x1735, 0x173f),
    (0x1754, 0x175f),
    (0x176d, 0x176d),
    (0x1771, 0x1771),
    (0x1774, 0x177f),
    (0x17d4, 0x17d6),
    (0x17d8, 0x17da),
    (0x17de, 0x17df),
    (0x17ea, 0x17ef),
    (0x17fa, 0x180a),
    (0x180f, 0x180f),
    (0x181a, 0x181f),
    (0x1878, 0x187f),
    (0x18ab, 0x18ff),
    (0x191d, 0x191f),
    (0x192c, 0x192f),
    (0x193c, 0x193f),
    (0x1941, 0x1945),
    (0x196e, 0x196f),
    (0x1975, 0x197f),
    (0x19aa, 0x19af),
    (0x19ca, 0x19cf),
    (0x19da, 0x19df),
    (0x1a1c, 0x1aff),
    (0x1b4c, 0x1b4f),
    (0x1b5a, 0x1b60),
    (0x1b7d, 0x1b7f),
    (0x1bab, 0x1bad),
    (0x1bba, 0x1bff),
    (0x1c38, 0x1c3f),
    (0x1c4a, 0x1c4c),
    (0x1c7e, 0x1cff),
    (0x1de7, 0x1dfd),
    (0x1f16, 0x1f17),
    (0x1f1e, 0x1f1f),
    (0x1f46, 0x1f47),
    (0x1f4e, 0x1f4f),
    (0x1f58, 0x1f58),
    (0x1f5a, 0x1f5a),
    (0x1f5c, 0x1f5c),
    (0x1f5e, 0x1f5e),
    (0x1f7e, 0x1f7f),
    (0x1fb5, 0x1fb5),
    (0x1fc5, 0x1fc5),
    (0x1fd4, 0x1fd5),
    (0x1fdc, 0x1fdc),
    (0x1ff0, 0x1ff1),
    (0x1ff5, 0x1ff5),
    (0x1fff, 0x1fff),
    (0x2011, 0x2012),
    (0x2017, 0x2017),
    (0x201a, 0x201b),
    (0x201e, 0x201f),
    (0x2022, 0x2024),
    (0x2031, 0x2031),
    (0x2034, 0x2034),
    (0x2036, 0x203a),
    (0x203c, 0x2043),
    (0x2045, 0x2051),
    (0x2053, 0x205e),
    (0x2065, 0x2069),
    (0x2072, 0x2073),
    (0x207d, 0x207e),
    (0x208d, 0x208f),
    (0x2095, 0x209f),
    (0x20b6, 0x20cf),
    (0x20f1, 0x20ff),
    (0x2150, 0x2152),
    (0x2189, 0x218f),
    (0x2329, 0x232a),
    (0x23e8, 0x23ff),
    (0x2427, 0x243f),
    (0x244b, 0x245f),
    (0x269e, 0x269f),
    (0x26bd, 0x26bf),
    (0x26c4, 0x2700),
    (0x2705, 0x2705),
    (0x270a, 0x270b),
    (0x2728, 0x2728),
    (0x274c, 0x274c),
    (0x274e, 0x274e),
    (0x2753, 0x2755),
    (0x2757, 0x2757),
    (0x275f, 0x2760),
    (0x2768, 0x2775),
    (0x2795, 0x2797),
    (0x27b0, 0x27b0),
    (0x27bf, 0x27bf),
    (0x27c5, 0x27c6),
    (0x27cb, 0x27cb),
    (0x27cd, 0x27cf),
    (0x27e6, 0x27ef),
    (0x2983, 0x2998),
    (0x29d8, 0x29db),
    (0x29fc, 0x29fd),
    (0x2b4d, 0x2b4f),
    (0x2b55, 0x2bff),
    (0x2c2f, 0x2c2f),
    (0x2c5f, 0x2c5f),
    (0x2c70, 0x2c70),
    (0x2c7e, 0x2c7f),
    (0x2ceb, 0x2cfc),
    (0x2cfe, 0x2cff),
    (0x2d26, 0x2d2f),
    (0x2d66, 0x2d6e),
    (0x2d70, 0x2d7f),
    (0x2d97, 0x2d9f),
    (0x2da7, 0x2da7),
    (0x2daf, 0x2daf),
    (0x2db7, 0x2db7),
    (0x2dbf, 0x2dbf),
    (0x2dc7, 0x2dc7),
    (0x2dcf, 0x2dcf),
    (0x2dd7, 0x2dd7),
    (0x2ddf, 0x2ddf),
    (0x2e00, 0x2e2e),
    (0x2e30, 0x2e7f),
    (0x2e9a, 0x2e9a),
    (0x2ef4, 0x2eff),
    (0x2fe0, 0x2fef),
    (0x3018, 0x301c),
    (0x3030, 0x3030),
    (0x303d, 0x303d),
    (0x3040, 0x3040),
    (0x3097, 0x3098),
    (0x30a0, 0x30a0),
    (0x3100, 0x3104),
    (0x312e, 0x3130),
    (0x318f, 0x318f),
    (0x31b8, 0x31bf),
    (0x31e4, 0x31ef),
    (0x321f, 0x321f),
    (0x3244, 0x324f),
    (0x32ff, 0x32ff),
    (0xa48d, 0xa48f),
    (0xa4c7, 0xa4ff),
    (0xa60d, 0xa60f),
    (0xa62c, 0xa63f),
    (0xa660, 0xa661),
    (0xa673, 0xa67b),
    (0xa67e, 0xa67e),
    (0xa698, 0xa6ff),
    (0xa78d, 0xa7fa),
    (0xa82c, 0xa83f),
    (0xa874, 0xa87f),
    (0xa8c5, 0xa8cf),
    (0xa8da, 0xa8ff),
    (0xa92f, 0xa92f),
    (0xa954, 0xa9ff),
    (0xaa37, 0xaa3f),
    (0xaa4e, 0xaa4f),
    (0xaa5a, 0xabff),
    (0xd7a4, 0xd7ff),
    (0xfa2e, 0xfa2f),
    (0xfa6b, 0xfa6f),
    (0xfada, 0xfaff),
    (0xfb07, 0xfb12),
    (0xfb18, 0xfb1c),
    (0xfb37, 0xfb37),
    (0xfb3d, 0xfb3d),
    (0xfb3f, 0xfb3f),
    (0xfb42, 0xfb42),
    (0xfb45, 0xfb45),
    (0xfbb2, 0xfbd2),
    (0xfd3e, 0xfd4f),
    (0xfd90, 0xfd91),
    (0xfdc8, 0xfdef),
    (0xfdfe, 0xfdff),
    (0xfe10, 0xfe1f),
    (0xfe27, 0xfe2f),
    (0xfe32, 0xfe32),
    (0xfe45, 0xfe48),
    (0xfe53, 0xfe53),
    (0xfe58, 0xfe58),
    (0xfe67, 0xfe67),
    (0xfe6c, 0xfe6f),
    (0xfe75, 0xfe75),
    (0xfefd, 0xfefe),
    (0xff00, 0xff00),
    (0xff5f, 0xff60),
    (0xffbf, 0xffc1),
    (0xffc8, 0xffc9),
    (0xffd0, 0xffd1),
    (0xffd8, 0xffd9),
    (0xffdd, 0xffdf),
    (0xffe7, 0xffe7),
    (0xffef, 0xfff8),
    (0xfffe, 0xffff),
];

#[inline]
fn in_u16_ranges(ranges: &[(u16, u16)], cp: u16) -> bool {
    let idx = ranges.partition_point(|&(_, hi)| hi < cp);
    ranges
        .get(idx)
        .is_some_and(|&(lo, hi)| cp >= lo && cp <= hi)
}

/// P46-T06 & P46-T07 (`EXCEL.EXE 20468` `0x007f93d2`, `0x007f95d2`, `0x007fa240`, `0x018b4f40`,
/// `0x019d7cda`, `0x0082275b`, `0x00823b2d`, `0x00823d2d`, `0x0148039b`,
/// `ev_1d2839f4268f8e77dc1c7bb968461bdc41eed2a9514fdaa24dd437e2fd60d8c9`,
/// `ev_b17ec4b515829d259c9eb9f75fa3b978a6bacee0eadd0f0f94d19f7a30bc0817`,
/// `ev_fe72e77756f74a83b7ad34eb71a65c2e3fc44a00e55832be524431b1928180b0`,
/// `ev_5d10c5524aaa3b5f42689396189d6c11f71f8f6fc16f1b66ad3ecbb8397f1a41`,
/// `ev_a7d89333f6c22d3a4f734beb7ea2fb34a6f45069aed8b6fec261cf4af573a26e`,
/// `ev_8b52acedb5a3f735f6effbaa79d78c013be5fdb68bc49ae773aa5e42c068f052`,
/// `ev_4d4c98924fb421220777bbfe208832bdc86fe062a55f95a4115943efe3bb0b6c`,
/// `ev_85ea9d599266a757d8232cbc324da4aa94351b71fe213c79628e910b7e115946`,
/// `ev_c049900a98478351e1c11250b5ab0fba9aafc657296284ebf8db05cadbf46557`):
/// `'\\'` (`0x5c`) is accepted at both start (`dl=1`) and continuation (`dl=0`) by `ADDRESS(..., sheet_text)`
/// (`0x018b4f40 -> 0x019d7cda -> 0x007f93d2`) and `CELL("address")`, and `[book]` inside
/// `FQuoteSheetBookName` (`0x007f93d2`) starts after `'['` (`cch > 0`), so every character of `book`
/// uses continuation rules (`is_address_ident_cont`, allowing leading digits like `[46plain_book.xlsx]Sheet2!$A$1`).
#[inline]
fn is_address_ident_start(c: char) -> bool {
    let cp = c as u32;
    if cp <= 0x7f {
        c.is_ascii_alphabetic() || c == '_' || c == '\\'
    } else if cp <= 0xffff {
        !in_u16_ranges(ADDRESS_BMP_REJ_START, cp as u16)
    } else {
        true
    }
}

#[inline]
fn is_address_ident_cont(c: char) -> bool {
    let cp = c as u32;
    if cp <= 0x7f {
        c.is_ascii_alphanumeric() || c == '_' || c == '.' || c == '\\'
    } else if cp <= 0xffff {
        !in_u16_ranges(ADDRESS_BMP_REJ_MID, cp as u16)
    } else {
        true
    }
}

fn is_valid_address_ident(s: &str) -> bool {
    let mut chars = s.chars();
    chars.next().is_some_and(is_address_ident_start) && chars.all(is_address_ident_cont)
}

/// P45-T08: Exact `FQuoteSheetBookName` (`0x007f93d2`) -> `IsValidUnquotedIdent` (`0x0082275b(0, 0, 1, 0)`
/// -> `0x00823b2d`, `0x00823d0d`, `0x0082666f`, `0x00826a36`, `0x00b5822a`,
/// `ev_effecf83bcc6f44dc07cbd70e4ea63ba0dc09944f2bef074fef2c60cd944a4dc`,
/// `ev_3fb5e2f79efa506454a6ca43f5c8264b18be077e26014e4c735ac95851bb4f01`,
/// `ev_3428f6d48de6979a30551d0363f6e8a271b543dc7022bfcf15848629e692c919`):
/// uses the exact BMP start/continuation rejection tables (`ADDRESS_BMP_REJ_START` / `ADDRESS_BMP_REJ_MID`)
/// while accepting `'\\'` and UTF-16 surrogates (`> 0xFFFF`) under `flags = 0 | 0x8000`.
pub(super) fn is_valid_cell_unquoted_ident(s: &str) -> bool {
    is_valid_address_ident(s)
}

pub(super) fn is_valid_cell_unquoted_book(book: &str) -> bool {
    !book.is_empty() && book.chars().all(is_address_ident_cont)
}

/// P39-T09: Checks A1 cell-reference collisions including leading-zero row numbers (`A01`,
/// `A0001`, `A01048576`, `XFD01`, `XFD01048576` -> quoted; `A0`, `A00`, `XFD00`, `A01048577`,
/// `XFE01` -> unquoted).
fn is_a1_cell_ref_with_leading_zeros(sheet: &str) -> bool {
    let b = sheet.as_bytes();
    let mut i = 0usize;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        i += 1;
    }
    if i == 0 || i > 3 || i == b.len() {
        return false;
    }
    let mut col: u32 = 0;
    for &ch in &b[..i] {
        col = col * 26 + u32::from(ch.to_ascii_uppercase() - b'A') + 1;
    }
    if col == 0 || col > MAX_COLS as u32 {
        return false;
    }
    if !b[i..].iter().all(u8::is_ascii_digit) {
        return false;
    }
    let trimmed = sheet[i..].trim_start_matches('0');
    if trimmed.is_empty() {
        return false;
    }
    trimmed
        .parse::<u64>()
        .is_ok_and(|row| (1..=MAX_ROWS as u64).contains(&row))
}

/// Exact `EXCEL.EXE` `ADDRESS` sheet-name quoting (`0x008119b1` / `0x00823c45` / `0x009b3c0c`,
/// `ev_6c83fce562046a8d71ad8300ae4ed747d0f4c33199d23d5dd4df491114461a02`,
/// `ev_1c563c2c088f5198a6c31069b8ce78bfd600f4d6400a77b3dd73552698ff29e6`,
/// `ev_b59fbfe00db85cab3e705df6f0c75cb21eff0adab70ac6a543f9c9ce9db95cce`):
/// - Explicit 5th arg `""` (or blank cell) emits literal `"!"` (unlike omitted 5th arg).
/// - Leading `[book]rest` external references remain unquoted when `book` is non-empty and uses
///   `is_address_ident_cont` characters and `rest` is either empty (`[Book1]`) or 1..=2 `:`-separated
///   `is_valid_address_ident` tokens (without A1/R1C1/TRUE/FALSE quoting on external sheet names).
/// - Local sheet names use exact BMP start/continuation tables (`ADDRESS_BMP_REJ_START` /
///   `ADDRESS_BMP_REJ_MID`) and are quoted on A1 (including leading-zero rows), `TRUE`/`FALSE`,
///   or R1C1 collisions.
fn format_sheet_prefix_for_address(sheet: &str) -> String {
    if sheet.is_empty() {
        return "!".to_string();
    }
    if let Some(after_open) = sheet.strip_prefix('[') {
        if let Some((book, rest)) = after_open.split_once(']') {
            let book_ok = !book.is_empty() && book.chars().all(is_address_ident_cont);
            let rest_ok = if rest.is_empty() {
                true
            } else if let Some((s1, s2)) = rest.split_once(':') {
                !s2.contains(':') && is_valid_address_ident(s1) && is_valid_address_ident(s2)
            } else {
                is_valid_address_ident(rest)
            };
            if book_ok && rest_ok {
                return format!("{sheet}!");
            }
        }
        return format!("'{}'!", sheet.replace('\'', "''"));
    }
    let plain_ident = is_valid_address_ident(sheet)
        && !is_a1_cell_ref_with_leading_zeros(sheet)
        && parse_a1_ref(sheet).is_none()
        && !is_r1c1_or_bool_sheet_name(sheet);
    if plain_ident {
        format!("{sheet}!")
    } else {
        format!("'{}'!", sheet.replace('\'', "''"))
    }
}

/// Matches `EXCEL.EXE` `ADDRESS` R1C1/boolean quoting bounds (`0x008119b1` / `0x009b3c0c`,
/// `ev_6c83fce562046a8d71ad8300ae4ed747d0f4c33199d23d5dd4df491114461a02`,
/// `ev_b59fbfe00db85cab3e705df6f0c75cb21eff0adab70ac6a543f9c9ce9db95cce`):
/// - Quotes `TRUE`/`FALSE`, bare `R`/`C`/`RC`/`R<n>C`.
/// - Standalone `C<m>` and `RC<m>`: quoted iff `1 <= m <= 1_048_576` (`C0`, `C1048577`,
///   `C01048577`, `RC0`, `RC00`, `RC1048577` unquoted; `C16384`, `C16385`, `C65536`, `RC1` quoted).
/// - `R<n>` or `R<n>C<m>` (`n` non-empty): quoted iff `1 <= n <= 1_048_576` (`R0`, `R0C1`,
///   `R1048577` unquoted; `R1C0`, `R1C16385`, `R1048576` quoted).
fn is_r1c1_or_bool_sheet_name(sheet: &str) -> bool {
    if sheet.eq_ignore_ascii_case("TRUE") || sheet.eq_ignore_ascii_case("FALSE") {
        return true;
    }
    let b = sheet.as_bytes();
    if b.is_empty() {
        return false;
    }
    let parse_row_bound = |digits: &str| -> bool {
        let t = digits.trim_start_matches('0');
        !t.is_empty()
            && t.parse::<u64>()
                .is_ok_and(|v| (1..=MAX_ROWS as u64).contains(&v))
    };
    let first = b[0].to_ascii_uppercase();
    if first == b'C' {
        if b.len() == 1 {
            return true;
        }
        if !b[1..].iter().all(u8::is_ascii_digit) {
            return false;
        }
        return parse_row_bound(&sheet[1..]);
    }
    if first == b'R' {
        let mut i = 1usize;
        while i < b.len() && b[i].is_ascii_digit() {
            i += 1;
        }
        let row_ok = if i == 1 {
            true
        } else {
            parse_row_bound(&sheet[1..i])
        };
        if !row_ok {
            return false;
        }
        if i == b.len() {
            return true;
        }
        if b[i].eq_ignore_ascii_case(&b'C') {
            if !b[(i + 1)..].iter().all(u8::is_ascii_digit) {
                return false;
            }
            if i == 1 && i + 1 < b.len() {
                return parse_row_bound(&sheet[(i + 1)..]);
            }
            return true;
        }
    }
    false
}

fn fn_address(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 5 {
        return CellValue::Error(ExcelError::Value);
    }
    let row =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(r) if r >= 1 && r <= MAX_ROWS as i64 => r as u32,
            Ok(_) => return CellValue::Error(ExcelError::Value),
            Err(e) => return CellValue::Error(e),
        };
    let col =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(c) if c >= 1 && c <= MAX_COLS as i64 => c as u16,
            Ok(_) => return CellValue::Error(ExcelError::Value),
            Err(e) => return CellValue::Error(e),
        };
    let abs_num = if let Some(av) =
        super::eval::eval_opt_arg_scalar(args.get(2).and_then(|o| o.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&av, ctx.date_1904()).and_then(f64_to_i64_finite) {
            Ok(a) if (1..=4).contains(&a) => a,
            Ok(_) => return CellValue::Error(ExcelError::Value),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1
    };
    let a1 = if let Some(bv) =
        super::eval::eval_opt_arg_scalar(args.get(3).and_then(|o| o.as_ref()), ctx)
    {
        match coerce_to_bool(&bv) {
            Ok(b) => b,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        true
    };
    let sheet_prefix = if let Some(sv) =
        super::eval::eval_opt_arg_scalar(args.get(4).and_then(|o| o.as_ref()), ctx)
    {
        match coerce_to_text(&sv) {
            Ok(s) => format_sheet_prefix_for_address(&s),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        String::new()
    };

    let coord_str = if a1 {
        let col_str = col_to_letters(col - 1);
        match abs_num {
            1 => format!("${col_str}${row}"),
            2 => format!("{col_str}${row}"),
            3 => format!("${col_str}{row}"),
            4 => format!("{col_str}{row}"),
            _ => return CellValue::Error(ExcelError::Value),
        }
    } else {
        // P37-T14: Excel 16 relative R1C1 offsets cannot reach the full sheet grid dimension
        // (`R[1048576]` / `C[16384]` -> `#VALUE!`, while `R[1048575]` / `C[16383]` are valid).
        if matches!(abs_num, 3 | 4) && row >= MAX_ROWS {
            return CellValue::Error(ExcelError::Value);
        }
        if matches!(abs_num, 2 | 4) && col >= MAX_COLS {
            return CellValue::Error(ExcelError::Value);
        }
        match abs_num {
            1 => format!("R{row}C{col}"),
            2 => format!("R{row}C[{col}]"),
            3 => format!("R[{row}]C{col}"),
            4 => format!("R[{row}]C[{col}]"),
            _ => return CellValue::Error(ExcelError::Value),
        }
    };
    CellValue::Text(format!("{sheet_prefix}{coord_str}"))
}

// ============================================================================
// Modern Text Functions: TEXTSPLIT, TEXTBEFORE, TEXTAFTER, TEXTJOIN,
// ARRAYTOTEXT, VALUETOTEXT, NUMBERVALUE
// ============================================================================

fn collect_delimiter_list(
    expr: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<char>>, ExcelError> {
    let Some(e) = expr else {
        return Ok(Vec::new());
    };
    let grid = eval_to_array_grid(eval_expr(e, ctx), ctx)?;
    let mut delims = Vec::new();
    for row in grid {
        for cell in row {
            let s = coerce_to_text(&cell)?;
            if !s.is_empty() {
                delims.push(s.chars().collect());
            }
        }
    }
    if delims.is_empty() {
        Err(ExcelError::Value)
    } else {
        Ok(delims)
    }
}

fn match_delim_at(hay: &[char], pos: usize, delims: &[Vec<char>], ci: bool) -> Option<usize> {
    let mut best_len: Option<usize> = None;
    for d in delims {
        let dlen = d.len();
        if pos + dlen <= hay.len() {
            let ok = if ci {
                hay[pos..pos + dlen]
                    .iter()
                    .zip(d.iter())
                    .all(|(&a, &b)| eq_char_ci(a, b))
            } else {
                hay[pos..pos + dlen] == d[..]
            };
            if ok && best_len.is_none_or(|b| dlen > b) {
                best_len = Some(dlen);
            }
        }
    }
    best_len
}

fn split_chars_by_delims(
    chars: &[char],
    delims: &[Vec<char>],
    ignore_empty: bool,
    ci: bool,
) -> Vec<Vec<char>> {
    let mut parts = Vec::new();
    let mut start = 0usize;
    let mut i = 0usize;
    while i < chars.len() {
        if let Some(dlen) = match_delim_at(chars, i, delims, ci) {
            let slice = &chars[start..i];
            if !ignore_empty || !slice.is_empty() {
                parts.push(slice.to_vec());
            }
            i += dlen;
            start = i;
        } else {
            i += 1;
        }
    }
    let tail = &chars[start..];
    if !ignore_empty || !tail.is_empty() {
        parts.push(tail.to_vec());
    }
    parts
}

fn fn_textsplit(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 6 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let col_delims = match collect_delimiter_list(args[1].as_ref(), ctx) {
        Ok(d) => d,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let row_delims = if args.len() >= 3 && args[2].is_some() {
        match collect_delimiter_list(args[2].as_ref(), ctx) {
            Ok(d) => d,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        Vec::new()
    };
    if col_delims.is_empty() && row_delims.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let ignore_empty = if args.len() >= 4 && args[3].is_some() {
        match coerce_to_bool(&eval_arg_scalar(args[3].as_ref(), ctx)) {
            Ok(b) => b,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        false
    };
    let match_mode = match eval_opt_i64(args, 4, 0, ctx) {
        Ok(m) if m == 0 || m == 1 => m,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let ci = match_mode == 1;
    let pad = if args.len() == 6 && args[5].is_some() {
        eval_arg_scalar(args[5].as_ref(), ctx)
    } else {
        CellValue::Error(ExcelError::Na)
    };

    let text_chars: Vec<char> = text.chars().collect();
    let raw_rows: Vec<Vec<char>> = if row_delims.is_empty() {
        vec![text_chars]
    } else {
        split_chars_by_delims(&text_chars, &row_delims, ignore_empty, ci)
    };
    if raw_rows.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }

    let mut out_rows: Vec<Vec<CellValue>> = Vec::with_capacity(raw_rows.len());
    let mut max_cols = 0usize;
    for r_chars in raw_rows {
        let cols: Vec<CellValue> = if col_delims.is_empty() {
            let s: String = r_chars.into_iter().collect();
            if ignore_empty && s.is_empty() {
                Vec::new()
            } else {
                vec![CellValue::Text(s)]
            }
        } else {
            split_chars_by_delims(&r_chars, &col_delims, ignore_empty, ci)
                .into_iter()
                .map(|c| CellValue::Text(c.into_iter().collect()))
                .collect()
        };
        if !cols.is_empty() {
            max_cols = max_cols.max(cols.len());
            out_rows.push(cols);
        }
    }
    if out_rows.is_empty() || max_cols == 0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Calc));
    }
    if (out_rows.len() as u64) * (max_cols as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    for row in &mut out_rows {
        if row.len() < max_cols {
            row.resize(max_cols, pad.clone());
        }
    }
    EvalValue::Array(out_rows)
}

fn fn_text_before_after(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    is_before: bool,
) -> EvalValue {
    if args.len() < 2 || args.len() > 6 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let Some(delim_expr) = args[1].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let delim_grid = match eval_to_array_grid(eval_expr(delim_expr, ctx), ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let mut delims: Vec<Vec<char>> = Vec::new();
    let mut has_empty_delim = false;
    for row in delim_grid {
        for cell in row {
            let s = match coerce_to_text(&cell) {
                Ok(t) => t,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            };
            if s.is_empty() {
                has_empty_delim = true;
            } else {
                delims.push(s.chars().collect());
            }
        }
    }

    let instance_num = match eval_opt_i64(args, 2, 1, ctx) {
        Ok(0) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Ok(n) => n,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let match_mode = match eval_opt_i64(args, 3, 0, ctx) {
        Ok(m) if m == 0 || m == 1 => m,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let match_end = match eval_opt_i64(args, 4, 0, ctx) {
        Ok(m) if m == 0 || m == 1 => m,
        Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let not_found = || -> EvalValue {
        if args.len() == 6 && args[5].is_some() {
            match args[5].as_ref() {
                Some(fb) => eval_expr(fb, ctx),
                None => EvalValue::Scalar(CellValue::Error(ExcelError::Na)),
            }
        } else {
            EvalValue::Scalar(CellValue::Error(ExcelError::Na))
        }
    };

    if has_empty_delim && delims.is_empty() {
        if instance_num == 1 {
            return EvalValue::Scalar(CellValue::Text(if is_before {
                String::new()
            } else {
                text
            }));
        }
        if instance_num == -1 {
            return EvalValue::Scalar(CellValue::Text(if is_before {
                text
            } else {
                String::new()
            }));
        }
        return not_found();
    }

    let hay: Vec<char> = text.chars().collect();
    let ci = match_mode == 1;
    let mut hits: Vec<(usize, usize)> = Vec::new();
    let mut i = 0usize;
    while i < hay.len() {
        if let Some(dlen) = match_delim_at(&hay, i, &delims, ci) {
            hits.push((i, i + dlen));
            i += dlen;
        } else {
            i += 1;
        }
    }

    let k = instance_num.unsigned_abs() as usize;
    if instance_num > 0 {
        if k <= hits.len() {
            let (s, e) = hits[k - 1];
            let slice = if is_before { &hay[..s] } else { &hay[e..] };
            return EvalValue::Scalar(CellValue::Text(slice.iter().collect()));
        }
        if match_end == 1 && k == hits.len() + 1 {
            return EvalValue::Scalar(CellValue::Text(if is_before {
                text
            } else {
                String::new()
            }));
        }
        not_found()
    } else {
        if k <= hits.len() {
            let (s, e) = hits[hits.len() - k];
            let slice = if is_before { &hay[..s] } else { &hay[e..] };
            return EvalValue::Scalar(CellValue::Text(slice.iter().collect()));
        }
        if match_end == 1 && k == hits.len() + 1 {
            return EvalValue::Scalar(CellValue::Text(if is_before {
                String::new()
            } else {
                text
            }));
        }
        not_found()
    }
}

fn fn_textjoin(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let delims_u16: Vec<Vec<u16>> = match args[0].as_ref() {
        None => vec![Vec::new()],
        Some(expr) => {
            let grid = match eval_to_array_grid(eval_expr(expr, ctx), ctx) {
                Ok(g) => g,
                Err(e) => return CellValue::Error(e),
            };
            let mut out = Vec::new();
            for row in grid {
                for cell in row {
                    match coerce_to_text(&cell) {
                        Ok(s) => out.push(super::excel_formula_xll_calc::excel_str_to_utf16(&s)),
                        Err(e) => return CellValue::Error(e),
                    }
                }
            }
            if out.is_empty() {
                out.push(Vec::new());
            }
            out
        }
    };
    let ignore_empty = match args[1].as_ref() {
        None => true,
        Some(expr) => match coerce_to_bool(&eval_to_scalar(expr, ctx)) {
            Ok(b) => b,
            Err(e) => return CellValue::Error(e),
        },
    };

    let mut items = Vec::new();
    for arg in &args[2..] {
        let Some(expr) = arg else {
            items.push(String::new());
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing => items.push(String::new()),
            EvalValue::Scalar(v) => match coerce_to_text(&v) {
                Ok(s) => items.push(s),
                Err(e) => return CellValue::Error(e),
            },
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        match coerce_to_text(&cell) {
                            Ok(s) => items.push(s),
                            Err(e) => return CellValue::Error(e),
                        }
                    }
                }
            }
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        return CellValue::Error(ExcelError::Ref);
                    }
                    for &s_idx in &area.sheet_indices {
                        if ignore_empty {
                            let ws = ctx.wb.sheet_by_index(s_idx);
                            let flow = ws.visit_range_non_empty(
                                area.min_row,
                                area.max_row,
                                area.min_col,
                                area.max_col,
                                |_, rec| {
                                    let val = ctx.wb.resolve_value(&rec.value);
                                    match coerce_to_text(&val) {
                                        Ok(s) => {
                                            items.push(s);
                                            ControlFlow::Continue(())
                                        }
                                        Err(e) => ControlFlow::Break(e),
                                    }
                                },
                            );
                            if let ControlFlow::Break(e) = flow {
                                return CellValue::Error(e);
                            }
                        } else {
                            let single_sheet = SheetArea {
                                sheet_indices: vec![s_idx],
                                missing_sheet_key: None,
                                min_row: area.min_row,
                                max_row: area.max_row,
                                min_col: area.min_col,
                                max_col: area.max_col,
                            };
                            let grid = match materialize_sheet_area(&single_sheet, ctx) {
                                Ok(g) => g,
                                Err(e) => return CellValue::Error(e),
                            };
                            for row in grid {
                                for cell in row {
                                    match coerce_to_text(&cell) {
                                        Ok(s) => items.push(s),
                                        Err(e) => return CellValue::Error(e),
                                    }
                                }
                            }
                        }
                    }
                }
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
                return CellValue::Error(ExcelError::Value)
            }
        }
    }
    // Exact `Excel_TEXTJOIN` (`0x00ca1e18..0x00ca1fb6`, `ev_3fc9c7fef626e`): provisionally emits the delimiter before
    // checking whether the next item is empty (`!is_first && !(ignore_empty && prev_empty)`),
    // enforcing the 32,767 UTF-16 cap (`#CALC!`) on the delimiter write before trimming any
    // trailing provisional delimiter if `ignore_empty && prev_empty` at end of input.
    let mut out_u16: Vec<u16> = Vec::new();
    let delim_count = delims_u16.len();
    let mut is_first = true;
    let mut prev_empty = true;
    let mut delim_idx = 0usize;
    let mut pending_delim_len = 0usize;
    for item in &items {
        if !is_first && delim_count > 0 && !(ignore_empty && prev_empty) {
            let delim_u16 = &delims_u16[delim_idx % delim_count];
            delim_idx += 1;
            if !delim_u16.is_empty() {
                if out_u16.len().saturating_add(delim_u16.len()) > 32_767 {
                    return CellValue::Error(ExcelError::Calc);
                }
                out_u16.extend_from_slice(delim_u16);
                pending_delim_len = delim_u16.len();
            } else {
                pending_delim_len = 0;
            }
        }
        let item_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(item);
        is_first = false;
        prev_empty = item_u16.is_empty();
        if !item_u16.is_empty() {
            if out_u16.len().saturating_add(item_u16.len()) > 32_767 {
                return CellValue::Error(ExcelError::Calc);
            }
            out_u16.extend_from_slice(&item_u16);
            pending_delim_len = 0;
        }
    }
    if ignore_empty && prev_empty && pending_delim_len > 0 {
        out_u16.truncate(out_u16.len().saturating_sub(pending_delim_len));
    }
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16))
}

fn format_value_to_text(v: &CellValue, strict: bool) -> String {
    match v {
        CellValue::Empty => String::new(),
        CellValue::Number(n) => {
            super::excel_formula_xll_calc::excel_format_number_to_text_15_width(*n, 20)
        }
        CellValue::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        CellValue::Error(e) => e.as_str().to_string(),
        CellValue::Text(s) => {
            if strict {
                format!("\"{}\"", s.replace('"', "\"\""))
            } else {
                s.clone()
            }
        }
    }
}

fn fn_arraytotext(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    let raw = eval_expr(expr, ctx);
    let is_computed_array = matches!(raw, EvalValue::Array(_));
    let grid = match eval_to_array_grid(raw, ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    if !is_computed_array
        && grid.len() == 1
        && grid[0].len() == 1
        && matches!(grid[0][0], CellValue::Empty)
    {
        return CellValue::Error(ExcelError::Value);
    }
    let fmt = if args.len() > 1 && args[1].is_some() {
        let Some(fmt_expr) = args[1].as_ref() else {
            return CellValue::Error(ExcelError::Value);
        };
        match coerce_to_number_in_epoch(&eval_to_scalar(fmt_expr, ctx), ctx.date_1904()) {
            Ok(f) if f.is_finite() => {
                let code = super::excel_formula_xll_calc::excel_coerce_i32_2p31(f);
                if code == 0 || code == 1 {
                    code
                } else {
                    return CellValue::Error(ExcelError::Value);
                }
            }
            Ok(_) => return CellValue::Error(ExcelError::Value),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        0
    };
    if fmt == 0 {
        let mut parts = Vec::new();
        for row in grid {
            for cell in row {
                parts.push(format_value_to_text(&cell, false));
            }
        }
        CellValue::Text(parts.join(", "))
    } else {
        let rows_str: Vec<String> = grid
            .into_iter()
            .map(|row| {
                row.iter()
                    .map(|c| format_value_to_text(c, true))
                    .collect::<Vec<_>>()
                    .join(",")
            })
            .collect();
        CellValue::Text(format!("{{{}}}", rows_str.join(";")))
    }
}

fn fn_valuetotext(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let fmt = if args.len() > 1 && args[1].is_some() {
        let Some(fmt_expr) = args[1].as_ref() else {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        };
        match coerce_to_number_in_epoch(&eval_to_scalar(fmt_expr, ctx), ctx.date_1904()) {
            Ok(f) if f.is_finite() => {
                let code = super::excel_formula_xll_calc::excel_coerce_i32_2p31(f);
                if code == 0 || code == 1 {
                    code
                } else {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
            }
            Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        0
    };
    let strict = fmt == 1;
    let Some(expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Text(format_value_to_text(
            &CellValue::Empty,
            strict,
        )));
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => EvalValue::Scalar(CellValue::Text(format_value_to_text(
            &CellValue::Empty,
            strict,
        ))),
        EvalValue::Scalar(v) => {
            EvalValue::Scalar(CellValue::Text(format_value_to_text(&v, strict)))
        }
        EvalValue::Array(rows) => EvalValue::Array(
            rows.into_iter()
                .map(|r| {
                    r.iter()
                        .map(|c| CellValue::Text(format_value_to_text(c, strict)))
                        .collect()
                })
                .collect(),
        ),
        EvalValue::Ref(r) => match eval_to_array_grid(EvalValue::Ref(r), ctx) {
            Ok(grid) => {
                if grid.len() == 1 && grid[0].len() == 1 {
                    EvalValue::Scalar(CellValue::Text(format_value_to_text(&grid[0][0], strict)))
                } else {
                    EvalValue::Array(
                        grid.into_iter()
                            .map(|row| {
                                row.iter()
                                    .map(|c| CellValue::Text(format_value_to_text(c, strict)))
                                    .collect()
                            })
                            .collect(),
                    )
                }
            }
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        },
        EvalValue::RefArray { rows, cols, items } => {
            let grid = super::eval::ref_array_to_error_grid(rows, cols, &items);
            EvalValue::Array(
                grid.into_iter()
                    .map(|row| {
                        row.iter()
                            .map(|c| CellValue::Text(format_value_to_text(c, strict)))
                            .collect()
                    })
                    .collect(),
            )
        }
        EvalValue::Lambda(_) => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}

fn parse_numbervalue_datetime(s: &str, date_1904: bool) -> Option<f64> {
    if s.is_empty() {
        return None;
    }
    // P39-T10 + P40-T10 + P42-T07: Reuse unified Excel date parser (`0x00b2d3d6..=0x00b2dbd5`,
    // `ev_77ce5acd0dbc4f76d1bc5e3e674b8e6bb08ad0323fd0339edfd3de2b80df0afa`,
    // `ev_369056af9376d7cf485f37d6ef1fabcc59389d3fbdeeb1d410221dec24de5f6a`). Because
    // `fn_numbervalue` strips spaces and group separators (`','`) before calling here (e.g.
    // `"Jan 2025"` -> `"Jan2025"`, `"15 Jan, 2025"` -> `"15Jan2025"`, `"19-Aug, 2033"` ->
    // `"19-Aug2033"`), also try inserting spaces at ASCII digit<->alpha boundaries when `s`
    // has no `:` or whitespace separators (comma stays unspaced so `"19-Aug,2033"` still fails).
    let parsed_ymd = super::functions_db_info::parse_date_only_ymd(s, date_1904).or_else(|| {
        if !s.contains(':')
            && !s.bytes().any(|b| b.is_ascii_whitespace())
            && s.bytes().any(|b| b.is_ascii_digit())
            && s.bytes().any(|b| b.is_ascii_alphabetic())
        {
            let mut spaced = String::with_capacity(s.len() + 4);
            let mut prev_kind: u8 = 0; // 1 = digit, 2 = alpha, 0 = other
            for ch in s.chars() {
                let kind = if ch.is_ascii_digit() {
                    1
                } else if ch.is_ascii_alphabetic() {
                    2
                } else {
                    0
                };
                if prev_kind != 0 && kind != 0 && prev_kind != kind {
                    spaced.push(' ');
                }
                spaced.push(ch);
                prev_kind = kind;
            }
            super::functions_db_info::parse_date_only_ymd(&spaced, date_1904)
        } else {
            None
        }
    });
    if let Some((y, m, d)) = parsed_ymd {
        let max_d = excel_days_in_month(y as i32, m as u32, date_1904) as i64;
        if (1..=max_d).contains(&d) {
            if let Ok(serial) = date_to_serial(y, m, d, date_1904) {
                if serial >= 0 && serial <= max_serial_for_epoch(date_1904) {
                    return Some(serial as f64);
                }
            }
        }
        return None;
    }

    // 3. Time: HH:MM or HH:MM:SS(.fff)
    if s.contains(':') {
        let mut parts = s.split(':');
        let h_str = parts.next()?;
        let m_str = parts.next()?;
        let s_opt = parts.next();
        if parts.next().is_some() {
            return None;
        }
        if h_str.is_empty()
            || m_str.is_empty()
            || !h_str.bytes().all(|b| b.is_ascii_digit())
            || !m_str.bytes().all(|b| b.is_ascii_digit())
        {
            return None;
        }
        let h: i64 = h_str.parse().ok()?;
        let m: i64 = m_str.parse().ok()?;
        let (sec_int, sec_f64) = if let Some(s_str) = s_opt {
            let (int_str, frac_str) = match s_str.split_once('.') {
                Some((a, b)) => (a, Some(b)),
                None => (s_str, None),
            };
            if int_str.is_empty() || !int_str.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            if let Some(frac) = frac_str {
                if frac.is_empty() || !frac.bytes().all(|b| b.is_ascii_digit()) {
                    return None;
                }
            }
            (int_str.parse::<i64>().ok()?, s_str.parse::<f64>().ok()?)
        } else {
            (0_i64, 0.0_f64)
        };
        if h > 9999 || m > 9999 || sec_int > 9999 {
            return None;
        }
        let overflow_count = u8::from(h >= 24) + u8::from(m >= 60) + u8::from(sec_int >= 60);
        if overflow_count > 1 {
            return None;
        }
        let total_sec = super::excel_formula_xll_calc::excel_add_f64_x87(
            ((h * 3600) + (m * 60)) as f64,
            sec_f64,
        );
        return super::excel_formula_xll_calc::excel_div_f64(total_sec, 86_400.0).ok();
    }

    None
}

fn fn_numbervalue(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = val {
        return CellValue::Error(e);
    }
    // P36-T10: Explicit empty comma in `NUMBERVALUE(s,)` / `NUMBERVALUE(s,".",)` coerces
    // `Empty` to `""` -> `#VALUE!`.
    let dec_sep = if args.len() >= 2 {
        match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
            Ok(s) => match s.chars().next() {
                Some(c) => c,
                None => return CellValue::Error(ExcelError::Value),
            },
            Err(e) => return CellValue::Error(e),
        }
    } else {
        '.'
    };
    let grp_sep = if args.len() == 3 {
        match coerce_to_text(&eval_arg_scalar(args[2].as_ref(), ctx)) {
            Ok(s) => match s.chars().next() {
                Some(c) => c,
                None => return CellValue::Error(ExcelError::Value),
            },
            Err(e) => return CellValue::Error(e),
        }
    } else if dec_sep == ',' {
        '.'
    } else {
        ','
    };
    if dec_sep == grp_sep {
        return CellValue::Error(ExcelError::Value);
    }
    if let CellValue::Bool(_) = val {
        return CellValue::Error(ExcelError::Value);
    }
    let raw = match coerce_to_text(&val) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    if super::excel_formula_xll_calc::excel_str_to_utf16(&raw).len() > 255 {
        return CellValue::Error(ExcelError::Value);
    }

    let mut no_ws: String = raw
        .chars()
        .filter(|&c| !matches!(c, ' ' | '\t' | '\n' | '\r'))
        .collect();
    if no_ws.is_empty() {
        return CellValue::Number(0.0);
    }
    let mut pct_count = 0i32;
    while no_ws.ends_with('%') {
        no_ws.pop();
        pct_count += 1;
    }
    if no_ws.is_empty() {
        return CellValue::Number(0.0);
    }

    let mut dec_parts = no_ws.split(dec_sep);
    let int_part = dec_parts.next().unwrap_or("");
    let frac_part = dec_parts.next();
    if dec_parts.next().is_some() {
        return CellValue::Error(ExcelError::Value);
    }
    if let Some(fp) = frac_part {
        if fp.contains(grp_sep) {
            return CellValue::Error(ExcelError::Value);
        }
    }
    let clean_int: String = int_part.chars().filter(|&c| c != grp_sep).collect();
    // P28-T08: Excel `NUMBERVALUE` returns `0.0` when stripping group separators/percent signs
    // leaves no decimal point and an empty integer part (e.g. `",,,"` or `",%"`).
    if frac_part.is_none() && clean_int.is_empty() {
        return CellValue::Number(0.0);
    }
    let canonical = match frac_part {
        Some(fp) => format!("{clean_int}.{fp}"),
        None => clean_int,
    };
    let mut num = match super::excel_formula_xll_calc::excel_coerce_text_to_number(&canonical)
        .or_else(|| parse_numbervalue_datetime(&canonical, ctx.date_1904()))
    {
        Some(v) => v,
        None => return CellValue::Error(ExcelError::Value),
    };
    for _ in 0..pct_count {
        match super::excel_formula_xll_calc::excel_div_f64(num, 100.0) {
            Ok(v) => num = v,
            Err(_) => return CellValue::Error(ExcelError::Value),
        }
    }
    if !num.is_finite() {
        CellValue::Error(ExcelError::Value)
    } else {
        CellValue::Number(normalize_zero(num))
    }
}

// ============================================================================
// CHAR / CODE / UNICHAR / UNICODE / REPT / REPLACE / *B DBCS Functions
// ============================================================================

fn fn_char(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let v =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !v.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let n = super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(v);
    if !(1..=255).contains(&n) {
        return CellValue::Error(ExcelError::Value);
    }
    // P62-T08: Excel 16 `CHAR` decodes single-byte `1..=255` through Windows' active `CP_ACP`
    // (`MultiByteToWideChar(CP_ACP, 0, ...)`); non-Windows targets fall back to `WINDOWS_1252`.
    #[cfg(windows)]
    if let Some(s) = crate::win_locale::win_ansi_char_from_byte(n as u8) {
        return CellValue::Text(s);
    }
    let bytes = [n as u8];
    let (decoded, _, _) = WINDOWS_1252.decode(&bytes);
    CellValue::Text(decoded.into_owned())
}

fn fn_code(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    let Some(&u0) = units.first() else {
        return CellValue::Error(ExcelError::Value);
    };
    // P62-T08: Excel 16 `CODE` encodes the first UTF-16 code unit through Windows' active `CP_ACP`
    // (`WideCharToMultiByte(CP_ACP, WC_NO_BEST_FIT_CHARS, ..., cbMultiByte=1)`): 1-byte ANSI
    // returns `byte`, unmappable returns `63` (`'?'`), and 2-byte DBCS returns `0.0`.
    #[cfg(windows)]
    {
        CellValue::Number(f64::from(crate::win_locale::win_ansi_code_from_utf16(u0)))
    }
    #[cfg(not(windows))]
    {
        if (0xD800..=0xDFFF).contains(&u0) {
            return CellValue::Number(63.0);
        }
        let Some(first) = char::from_u32(u32::from(u0)) else {
            return CellValue::Number(63.0);
        };
        let mut buf = [0u8; 4];
        let s = first.encode_utf8(&mut buf);
        let (encoded, _, had_unmapped) = WINDOWS_1252.encode(s);
        if !had_unmapped && !encoded.is_empty() {
            CellValue::Number(encoded[0] as f64)
        } else {
            CellValue::Number(63.0)
        }
    }
}

fn fn_unichar(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let v =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !v.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let t = v.trunc();
    if !(1.0..=1_114_111.0).contains(&t) {
        return CellValue::Error(ExcelError::Value);
    }
    let n = t as u32;
    if (0xFDD0..=0xFDEF).contains(&n) || (n & 0xFFFF) >= 0xFFFE {
        return CellValue::Error(ExcelError::Na);
    }
    match char::from_u32(n) {
        Some(c) => CellValue::Text(c.to_string()),
        None => CellValue::Error(ExcelError::Na),
    }
}

fn fn_unicode(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    let Some(&u0) = units.first() else {
        return CellValue::Error(ExcelError::Value);
    };
    if (0xD800..=0xDBFF).contains(&u0) {
        if let Some(&u1) = units.get(1) {
            if (0xDC00..=0xDFFF).contains(&u1) {
                let cp = 0x1_0000 + ((u32::from(u0 - 0xD800) << 10) | u32::from(u1 - 0xDC00));
                return CellValue::Number(cp as f64);
            }
        }
        return CellValue::Error(ExcelError::Value);
    }
    CellValue::Number(f64::from(u0))
}

fn fn_rept(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let count_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !count_f.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    if count_f < 0.0 {
        return CellValue::Error(ExcelError::Value);
    }
    let count_t = count_f.trunc();
    if !(0.0..=2_147_483_647.0).contains(&count_t) {
        return CellValue::Error(ExcelError::Value);
    }
    let count = count_t as usize;
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    if units.is_empty() || count == 0 {
        return CellValue::Text(String::new());
    }
    if units.len().saturating_mul(count) > 32_767 {
        return CellValue::Error(ExcelError::Value);
    }
    let mut out_u16 = Vec::with_capacity(units.len() * count);
    for _ in 0..count {
        out_u16.extend_from_slice(&units);
    }
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16))
}

fn fn_replace(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let old_text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let start_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !start_f.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let start_i = super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(start_f);
    if !(1..=32_767).contains(&start_i) {
        return CellValue::Error(ExcelError::Value);
    }
    let start_num = (start_i - 1) as usize;
    let num_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if !num_f.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let num_i = super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(num_f);
    if !(0..=32_767).contains(&num_i) {
        return CellValue::Error(ExcelError::Value);
    }
    let num_chars = num_i as usize;
    let new_text = match coerce_to_text(&eval_arg_scalar(args[3].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };

    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&old_text);
    let new_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&new_text);
    let left_end = start_num.min(units.len());
    let right_start = start_num.saturating_add(num_chars).min(units.len());
    let mut out_u16: Vec<u16> = Vec::with_capacity(units.len() + new_u16.len());
    out_u16.extend_from_slice(&units[..left_end]);
    out_u16.extend_from_slice(&new_u16);
    out_u16.extend_from_slice(&units[right_start..]);
    if out_u16.len() > 32_767 {
        return CellValue::Error(ExcelError::Value);
    }
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16))
}

// ============================================================================
// DOLLAR, USDOLLAR, FIXED, T, ASC, DBCS, PHONETIC
// ============================================================================

fn map_calc_err_txt(e: super::excel_formula_xll_calc::CalcError) -> ExcelError {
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

fn fn_dollar(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    let decimals = match eval_opt_i64_empty_zero(args, 1, 2, ctx) {
        Ok(d) if d <= 127 => d.max(-310) as i32,
        Ok(_) => return CellValue::Error(ExcelError::Value),
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_format_fixed_dollar_15(num, decimals, false, true) {
        Ok(s) => CellValue::Text(s),
        Err(e) => CellValue::Error(map_calc_err_txt(e)),
    }
}

fn fn_fixed(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    let decimals = match eval_opt_i64(args, 1, 2, ctx) {
        Ok(d) if d <= 127 => d.max(-310) as i32,
        Ok(_) => return CellValue::Error(ExcelError::Value),
        Err(e) => return CellValue::Error(e),
    };
    let no_commas = if let Some(nv) =
        super::eval::eval_opt_arg_scalar(args.get(2).and_then(|o| o.as_ref()), ctx)
    {
        match coerce_to_bool(&nv) {
            Ok(b) => b,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        false
    };
    match super::excel_formula_xll_calc::excel_format_fixed_dollar_15(
        num, decimals, no_commas, false,
    ) {
        Ok(s) => CellValue::Text(s),
        Err(e) => CellValue::Error(map_calc_err_txt(e)),
    }
}

fn t_cell(v: CellValue) -> CellValue {
    match v {
        CellValue::Text(s) => CellValue::Text(s),
        CellValue::Error(e) => CellValue::Error(e),
        _ => CellValue::Text(String::new()),
    }
}

fn fn_t(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Text(String::new()));
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => EvalValue::Scalar(CellValue::Text(String::new())),
        EvalValue::Scalar(v) => EvalValue::Scalar(t_cell(v)),
        EvalValue::Ref(r) => {
            // Excel `T(ref)` reads the top-left cell of `areas[0]` (including multi-area unions)
            // directly without implicit intersection.
            if r.areas.is_empty() || r.areas[0].sheet_indices.is_empty() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if r.areas[0].sheet_indices.len() > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let a = &r.areas[0];
            let v = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
            EvalValue::Scalar(t_cell(v))
        }
        EvalValue::Array(rows) => EvalValue::Array(
            rows.into_iter()
                .map(|r| r.into_iter().map(t_cell).collect())
                .collect(),
        ),
        EvalValue::RefArray { rows, cols, items } => {
            let mut grid = Vec::with_capacity(rows);
            for r in 0..rows {
                let mut row = Vec::with_capacity(cols);
                for c in 0..cols {
                    let cell = match items.get(r * cols + c) {
                        Some(Ok(rv)) => {
                            if rv.areas.is_empty() || rv.areas[0].sheet_indices.is_empty() {
                                CellValue::Error(ExcelError::Ref)
                            } else if rv.areas[0].sheet_indices.len() > 1 {
                                CellValue::Error(ExcelError::Value)
                            } else {
                                let a = &rv.areas[0];
                                t_cell(ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col))
                            }
                        }
                        Some(Err(e)) => CellValue::Error(*e),
                        None => CellValue::Error(ExcelError::Value),
                    };
                    row.push(cell);
                }
                grid.push(row);
            }
            EvalValue::Array(grid)
        }
        EvalValue::Lambda(_) => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}

const KATAKANA_FULL_TO_HALF: &[(char, &str)] = &[
    ('。', "｡"),
    ('「', "｢"),
    ('」', "｣"),
    ('、', "､"),
    ('・', "･"),
    ('ヲ', "ｦ"),
    ('ァ', "ｧ"),
    ('ィ', "ｨ"),
    ('ゥ', "ｩ"),
    ('ェ', "ｪ"),
    ('ォ', "ｫ"),
    ('ャ', "ｬ"),
    ('ュ', "ｭ"),
    ('ョ', "ｮ"),
    ('ッ', "ｯ"),
    ('ー', "ｰ"),
    ('ア', "ｱ"),
    ('イ', "ｲ"),
    ('ウ', "ｳ"),
    ('エ', "ｴ"),
    ('オ', "ｵ"),
    ('カ', "ｶ"),
    ('キ', "ｷ"),
    ('ク', "ｸ"),
    ('ケ', "ｹ"),
    ('コ', "ｺ"),
    ('サ', "ｻ"),
    ('シ', "ｼ"),
    ('ス', "ｽ"),
    ('セ', "ｾ"),
    ('ソ', "ｿ"),
    ('タ', "ﾀ"),
    ('チ', "ﾁ"),
    ('ツ', "ﾂ"),
    ('テ', "ﾃ"),
    ('ト', "ﾄ"),
    ('ナ', "ﾅ"),
    ('ニ', "ﾆ"),
    ('ヌ', "ﾇ"),
    ('ネ', "ﾈ"),
    ('ノ', "ﾉ"),
    ('ハ', "ﾊ"),
    ('ヒ', "ﾋ"),
    ('フ', "ﾌ"),
    ('ヘ', "ﾍ"),
    ('ホ', "ﾎ"),
    ('マ', "ﾏ"),
    ('ミ', "ﾐ"),
    ('ム', "ﾑ"),
    ('メ', "ﾒ"),
    ('モ', "ﾓ"),
    ('ヤ', "ﾔ"),
    ('ユ', "ﾕ"),
    ('ヨ', "ﾖ"),
    ('ラ', "ﾗ"),
    ('リ', "ﾘ"),
    ('ル', "ﾙ"),
    ('レ', "ﾚ"),
    ('ロ', "ﾛ"),
    ('ワ', "ﾜ"),
    ('ン', "ﾝ"),
    ('ヴ', "ｳﾞ"),
    ('ガ', "ｶﾞ"),
    ('ギ', "ｷﾞ"),
    ('グ', "ｸﾞ"),
    ('ゲ', "ｹﾞ"),
    ('ゴ', "ｺﾞ"),
    ('ザ', "ｻﾞ"),
    ('ジ', "ｼﾞ"),
    ('ズ', "ｽﾞ"),
    ('ゼ', "ｾﾞ"),
    ('ゾ', "ｿﾞ"),
    ('ダ', "ﾀﾞ"),
    ('ヂ', "ﾁﾞ"),
    ('ヅ', "ﾂﾞ"),
    ('デ', "ﾃﾞ"),
    ('ド', "ﾄﾞ"),
    ('バ', "ﾊﾞ"),
    ('ビ', "ﾋﾞ"),
    ('ブ', "ﾌﾞ"),
    ('ベ', "ﾍﾞ"),
    ('ボ', "ﾎﾞ"),
    ('パ', "ﾊﾟ"),
    ('ピ', "ﾋﾟ"),
    ('プ', "ﾌﾟ"),
    ('ペ', "ﾍﾟ"),
    ('ポ', "ﾎﾟ"),
];

#[inline]
fn is_dbcs_locale_active(_ctx: &EvalContext<'_>) -> bool {
    // P42-T11: `EXCEL.EXE 20468` `TextDispatch` (`0x00bab92d`, `0x00bab998..=0x00bab9a8`) loads
    // `is_dbcs = [locale + 0x548] & 1`, and `ASC` / `DBCS` (`0x00badc09..=0x00bae06a`,
    // `ev_3ea8bcfb7600b3fb28bb455818550b76cde73df4fefddebebb1b5d128bfc5e21`,
    // `ev_7dbe538a5557055f5cfea8b6172dc8ac2b4978354a781c6962fd94a230277e80`,
    // `ev_1738f4fb37a906601ab84d4d1db974d46553cc3b717d5e7aa4ac558a940412bc`) jump directly to
    // identity pass-through (`0x00bae06a`) on non-DBCS locales (including US-English `en-US`).
    false
}

fn fn_asc(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    if !is_dbcs_locale_active(ctx) {
        return CellValue::Text(text);
    }
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        let cp = ch as u32;
        if cp == 0x3000 {
            out.push(' ');
        } else if (0xFF01..=0xFF5E).contains(&cp) {
            out.push(char::from_u32(cp - 0xFEE0).unwrap_or(ch));
        } else if let Some((_, half)) = KATAKANA_FULL_TO_HALF.iter().find(|&&(f, _)| f == ch) {
            out.push_str(half);
        } else {
            out.push(ch);
        }
    }
    CellValue::Text(out)
}

fn fn_dbcs(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    // P42-T11: Same `is_dbcs = [locale + 0x548] & 1` gate (`0x00badc09` -> `0x00bae06a`):
    // identity pass-through on non-DBCS locales.
    if !is_dbcs_locale_active(ctx) {
        return CellValue::Text(text);
    }
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::with_capacity(text.len() * 2);
    let mut i = 0usize;
    while i < chars.len() {
        let ch = chars[i];
        let cp = ch as u32;
        if ch == ' ' {
            out.push('\u{3000}');
            i += 1;
            continue;
        }
        if (0x0021..=0x007E).contains(&cp) {
            out.push(char::from_u32(cp + 0xFEE0).unwrap_or(ch));
            i += 1;
            continue;
        }
        if i + 1 < chars.len() && (chars[i + 1] == 'ﾞ' || chars[i + 1] == 'ﾟ') {
            let pair: String = [ch, chars[i + 1]].iter().collect();
            if let Some((full, _)) = KATAKANA_FULL_TO_HALF.iter().find(|&&(_, h)| h == pair) {
                out.push(*full);
                i += 2;
                continue;
            }
        }
        let single = ch.to_string();
        if let Some((full, _)) = KATAKANA_FULL_TO_HALF.iter().find(|&&(_, h)| h == single) {
            out.push(*full);
        } else {
            out.push(ch);
        }
        i += 1;
    }
    CellValue::Text(out)
}

fn fn_phonetic(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    // P40-T14 + P41-T06: `EXCEL.EXE` `PHONETIC` (`0x0148284a..=0x01482949`,
    // `ev_d5fb35a414e5b0403ad0f2ef6defd15169477abcc623a91b863f700e5d97e003`,
    // `ev_4e9dd2dea54d644c17bb5ccf030b7070087b6570a606205cdfcc3bacd2e16a1c`) accepts single-sheet
    // union refs `(A1,B2)` and lifted `RefArray` (`INDIRECT({"D2"})`) -> `#N/A`, while rejecting
    // 3D cross-sheet refs, cross-sheet union refs `(A1,Other!A1)`, and non-Ref `Array`s -> `#VALUE!`.
    let areas = match eval_arg_ref(args[0].as_ref(), ctx) {
        Ok(areas) => areas,
        Err(e) => return CellValue::Error(e),
    };
    if areas.is_empty() || areas.iter().any(|a| a.sheet_indices.len() != 1) {
        return CellValue::Error(ExcelError::Value);
    }
    let first_sheet = areas[0].sheet_indices[0];
    if areas.iter().any(|a| a.sheet_indices[0] != first_sheet) {
        return CellValue::Error(ExcelError::Value);
    }
    CellValue::Error(ExcelError::Na)
}

// ============================================================================
// Thai Functions: BAHTTEXT, THAIDAYOFWEEK, THAIDIGIT, THAIMONTHOFYEAR,
// THAINUMSOUND, THAINUMSTRING, THAISTRINGLENGTH, THAIYEAR
// ============================================================================

const THAI_DIGITS_WORDS: [&str; 10] = [
    "ศูนย์",
    "หนึ่ง",
    "สอง",
    "สาม",
    "สี่",
    "ห้า",
    "หก",
    "เจ็ด",
    "แปด",
    "เก้า",
];
const THAI_POS_WORDS: [&str; 6] = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

fn thai_int_to_words(mut n: u128) -> String {
    if n == 0 {
        return THAI_DIGITS_WORDS[0].to_string();
    }
    let mut groups: Vec<u32> = Vec::new();
    while n > 0 {
        groups.push((n % 1_000_000) as u32);
        n /= 1_000_000;
    }
    let mut out = String::new();
    for g_idx in (0..groups.len()).rev() {
        let val = groups[g_idx];
        let has_higher_overall = g_idx + 1 < groups.len();
        if val > 0 {
            let mut digits = [0u8; 6];
            let mut tmp = val;
            for d in &mut digits {
                *d = (tmp % 10) as u8;
                tmp /= 10;
            }
            for pos in (0..6).rev() {
                let d = digits[pos];
                if d == 0 {
                    continue;
                }
                if pos == 0 {
                    let has_higher = has_higher_overall || val >= 10;
                    if d == 1 && has_higher {
                        out.push_str("เอ็ด");
                    } else {
                        out.push_str(THAI_DIGITS_WORDS[d as usize]);
                    }
                } else if pos == 1 {
                    if d == 1 {
                        out.push_str("สิบ");
                    } else if d == 2 {
                        out.push_str("ยี่สิบ");
                    } else {
                        out.push_str(THAI_DIGITS_WORDS[d as usize]);
                        out.push_str("สิบ");
                    }
                } else {
                    out.push_str(THAI_DIGITS_WORDS[d as usize]);
                    out.push_str(THAI_POS_WORDS[pos]);
                }
            }
        }
        if g_idx > 0 {
            out.push_str("ล้าน");
        }
    }
    out
}

fn thai_digits_to_words(int_digits: &[u8]) -> String {
    let first_nz = int_digits.iter().position(|&d| d != 0);
    let Some(start) = first_nz else {
        return THAI_DIGITS_WORDS[0].to_string();
    };
    let slice = &int_digits[start..];
    let mut groups: Vec<u32> = Vec::with_capacity(slice.len().div_ceil(6));
    let mut end = slice.len();
    while end > 0 {
        let g_start = end.saturating_sub(6);
        let mut val = 0u32;
        for &d in &slice[g_start..end] {
            val = val * 10 + u32::from(d);
        }
        groups.push(val);
        end = g_start;
    }
    let mut out = String::new();
    for g_idx in (0..groups.len()).rev() {
        let val = groups[g_idx];
        let has_higher_overall = g_idx + 1 < groups.len();
        if val > 0 {
            let mut digits = [0u8; 6];
            let mut tmp = val;
            for d in &mut digits {
                *d = (tmp % 10) as u8;
                tmp /= 10;
            }
            for pos in (0..6).rev() {
                let d = digits[pos];
                if d == 0 {
                    continue;
                }
                if pos == 0 {
                    let has_higher = has_higher_overall || val >= 10;
                    if d == 1 && has_higher {
                        out.push_str("เอ็ด");
                    } else {
                        out.push_str(THAI_DIGITS_WORDS[d as usize]);
                    }
                } else if pos == 1 {
                    if d == 1 {
                        out.push_str("สิบ");
                    } else if d == 2 {
                        out.push_str("ยี่สิบ");
                    } else {
                        out.push_str(THAI_DIGITS_WORDS[d as usize]);
                        out.push_str("สิบ");
                    }
                } else {
                    out.push_str(THAI_DIGITS_WORDS[d as usize]);
                    out.push_str(THAI_POS_WORDS[pos]);
                }
            }
        }
        if g_idx > 0 {
            out.push_str("ล้าน");
        }
    }
    out
}

fn fn_bahttext(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) if n.is_finite() => n,
            Ok(_) => return CellValue::Error(ExcelError::Num),
            Err(e) => return CellValue::Error(e),
        };
    let is_neg = num < 0.0;
    let abs_n = num.abs();
    let Some((digits, mut dec_exp)) = super::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return CellValue::Text(if is_neg {
            "ลบศูนย์บาทถ้วน".to_string()
        } else {
            "ศูนย์บาทถ้วน".to_string()
        });
    };

    // Round exact 15-sig-fig decimal stream to 2 decimal places (satang) half-away-from-zero.
    let keep = dec_exp + 2;
    if keep < 0 {
        return CellValue::Text(if is_neg {
            "ลบศูนย์บาทถ้วน".to_string()
        } else {
            "ศูนย์บาทถ้วน".to_string()
        });
    }
    let all_digits: Vec<u8> = if keep == 0 {
        if digits[0] >= 5 {
            dec_exp += 1;
            vec![1u8]
        } else {
            return CellValue::Text(if is_neg {
                "ลบศูนย์บาทถ้วน".to_string()
            } else {
                "ศูนย์บาทถ้วน".to_string()
            });
        }
    } else if (keep as usize) < 15 {
        let k = keep as usize;
        let mut buf = digits[..k].to_vec();
        if digits[k] >= 5 {
            let mut carry = 1u8;
            for d in buf.iter_mut().rev() {
                let s = *d + carry;
                if s >= 10 {
                    *d = s - 10;
                    carry = 1;
                } else {
                    *d = s;
                    carry = 0;
                    break;
                }
            }
            if carry != 0 {
                buf.insert(0, 1);
                dec_exp += 1;
            }
        }
        buf
    } else {
        let k = keep as usize;
        let mut buf = Vec::with_capacity(k);
        buf.extend_from_slice(&digits);
        buf.resize(k, 0);
        buf
    };

    let baht_len = dec_exp.max(0) as usize;
    let baht_digits: &[u8] = if baht_len <= all_digits.len() {
        &all_digits[..baht_len]
    } else {
        &all_digits
    };
    let satang: u32 = if dec_exp >= 0 {
        let tail = &all_digits[baht_len..];
        let d0 = u32::from(tail.first().copied().unwrap_or(0));
        let d1 = u32::from(tail.get(1).copied().unwrap_or(0));
        d0 * 10 + d1
    } else if dec_exp == -1 {
        u32::from(all_digits.first().copied().unwrap_or(0))
    } else {
        0
    };
    let baht_nonzero = baht_digits.iter().any(|&d| d != 0);
    if !baht_nonzero && satang == 0 {
        return CellValue::Text(if is_neg {
            "ลบศูนย์บาทถ้วน".to_string()
        } else {
            "ศูนย์บาทถ้วน".to_string()
        });
    }

    let mut out = String::new();
    if is_neg {
        out.push_str("ลบ");
    }
    if baht_nonzero {
        out.push_str(&thai_digits_to_words(baht_digits));
        out.push_str("บาท");
    }
    if satang == 0 {
        out.push_str("ถ้วน");
    } else {
        out.push_str(&thai_int_to_words(u128::from(satang)));
        out.push_str("สตางค์");
    }
    CellValue::Text(out)
}

fn to_thai_digits(s: &str) -> String {
    s.chars()
        .map(|c| match c {
            '0'..='9' => char::from_u32(0x0E50 + (c as u32 - '0' as u32)).unwrap_or(c),
            other => other,
        })
        .collect()
}

fn fn_thaidigit(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => CellValue::Text(to_thai_digits(&s)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_thainumstring(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) if n.is_finite() => normalize_zero(n),
            Ok(_) => return CellValue::Error(ExcelError::Num),
            Err(e) => return CellValue::Error(e),
        };
    CellValue::Text(to_thai_digits(&format_general_number(num)))
}

fn fn_thainumsound(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) if n.is_finite() => normalize_zero(n),
            Ok(_) => return CellValue::Error(ExcelError::Num),
            Err(e) => return CellValue::Error(e),
        };
    let s = format_general_number(num.abs());
    let mut out = String::new();
    if num < 0.0 {
        out.push_str("ลบ");
    }
    let (int_str, frac_str) = match s.split_once('.') {
        Some((i, f)) => (i, Some(f)),
        None => (s.as_str(), None),
    };
    let Ok(int_val) = int_str.parse::<u128>() else {
        return CellValue::Error(ExcelError::Value);
    };
    out.push_str(&thai_int_to_words(int_val));
    if let Some(fp) = frac_str {
        out.push_str("จุด");
        for ch in fp.chars() {
            if let Some(d) = ch.to_digit(10) {
                out.push_str(THAI_DIGITS_WORDS[d as usize]);
            }
        }
    }
    CellValue::Text(out)
}

fn eval_thai_date_serial(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<i64, ExcelError> {
    if args.len() != 1 {
        return Err(ExcelError::Value);
    }
    let n = coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904())?;
    let max_serial = max_serial_for_epoch(ctx.date_1904());
    if !n.is_finite() || n < 0.0 || n >= (max_serial + 1) as f64 {
        return Err(ExcelError::Num);
    }
    Ok(n.floor() as i64)
}

fn fn_thaidayofweek(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    const DAYS: [&str; 7] = [
        "วันอาทิตย์",
        "วันจันทร์",
        "วันอังคาร",
        "วันพุธ",
        "วันพฤหัสบดี",
        "วันศุกร์",
        "วันเสาร์",
    ];
    match eval_thai_date_serial(args, ctx).and_then(|s| weekday_sun0(s, ctx.date_1904())) {
        Ok(w) => CellValue::Text(DAYS[(w as usize) % 7].to_string()),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_thaimonthofyear(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    const MONTHS: [&str; 12] = [
        "มกราคม",
        "กุมภาพันธ์",
        "มีนาคม",
        "เมษายน",
        "พฤษภาคม",
        "มิถุนายน",
        "กรกฎาคม",
        "สิงหาคม",
        "กันยายน",
        "ตุลาคม",
        "พฤศจิกายน",
        "ธันวาคม",
    ];
    match eval_thai_date_serial(args, ctx).and_then(|s| serial_to_date(s, ctx.date_1904())) {
        Ok((_, m, _)) => CellValue::Text(MONTHS[(m as usize - 1).min(11)].to_string()),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_thaiyear(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    match eval_thai_date_serial(args, ctx).and_then(|s| serial_to_date(s, ctx.date_1904())) {
        Ok((y, _, _)) => CellValue::Number((y + 543) as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_thaistringlength(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let count = text
        .chars()
        .filter(|&c| {
            let cp = c as u32;
            !(cp == 0x0E31 || (0x0E34..=0x0E3A).contains(&cp) || (0x0E47..=0x0E4E).contains(&cp))
        })
        .count();
    CellValue::Number(count as f64)
}

/// P48-T12 (`EXCEL.EXE 20468` `0x014811d4..0x014813e6`, `0x005ec17b`, `0x02ccce1c`,
/// `ev_45b21e08ee38d2ef581a50657792e3848902fedf5c55d579afea431c4ab44b6a`,
/// `ev_931ea40908014cfd3979edb1130723f1bbb36175338a5920e423a9174b88ca6c`,
/// `ev_db760e56ce6122c77aab78dd623fc6728736f98b5c1bad690a3cb0221cedade7`,
/// `ev_4f625bb53ac573a4a42d064d25222882e91680e088cc75bef482b1d028f3bfb1`):
/// `rgfn` accepts 2, 3, and even `4..=254` arguments (`r17 = 0x22`). At runtime, `GETPIVOTDATA`
/// evaluates `data_field` (`args[0]`) and all even-indexed `field` names (`args[2], args[4], ...`),
/// propagating any error on `args[1]`, and returns `#REF!` when `args[1]` does not resolve to a
/// PivotTable cell (or on 3-arg unpaired field name) without evaluating odd-indexed `item` args.
fn fn_getpivotdata(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    // P49-T10 (`EXCEL.EXE 20468` `0x014811d4..0x014813ee`,
    // `ev_45b21e08ee38d2ef581a50657792e3848902fedf5c55d579afea431c4ab44b6a`,
    // `ev_931ea40908014cfd3979edb1130723f1bbb36175338a5920e423a9174b88ca6c`):
    // Omitted `data_field` (`args[0]`), `pivot_table` (`args[1]`), or `field_i` (`args[2,4,...]`)
    // evaluate cleanly and fall through to `#REF!` (not `#VALUE!`), while scalar errors propagate.
    if args.len() < 2 {
        return CellValue::Error(ExcelError::Value);
    }
    // P52-T07 (`EXCEL.EXE 20468` `0x014811d4..0x0148129c`,
    // `ev_45b21e08ee38d2ef581a50657792e3848902fedf5c55d579afea431c4ab44b6a`):
    // `args[0]` (`data_field`) propagates scalar errors immediately, but when `args[0]` is a
    // `Ref` (`A11`, `A11:B12`, `(D2,D3)`), `0x014811fb` tests PivotTable membership without
    // dereferencing cell values; cell dereference is deferred until `pivot_table` (`args[1]`)
    // resolves to an actual PivotTable.
    let mut deferred_data_field_ref: Option<RefValue> = None;
    let mut data_field = match args[0].as_ref().map(|e| eval_expr(e, ctx)) {
        None | Some(EvalValue::Missing) => String::new(),
        Some(EvalValue::Ref(r)) => {
            if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                return CellValue::Error(ExcelError::Ref);
            }
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return CellValue::Error(ExcelError::Value);
            }
            deferred_data_field_ref = Some(r);
            String::new()
        }
        Some(ev) => match super::eval::eval_value_to_scalar(ev, ctx) {
            CellValue::Error(e) => return CellValue::Error(e),
            v => match coerce_to_text(&v) {
                Ok(s) => s,
                Err(e) => return CellValue::Error(e),
            },
        },
    };
    let pivot_loc = match args[1].as_ref().map(|e| eval_expr(e, ctx)) {
        None | Some(EvalValue::Missing) => None,
        Some(EvalValue::Scalar(CellValue::Error(e))) => return CellValue::Error(e),
        // P50-T08: 3D `pivot_table` reference (`Sheet1:Sigma_50!A2`) returns `#VALUE!`.
        Some(EvalValue::Ref(r)) if r.areas.iter().any(|a| a.sheet_indices.len() > 1) => {
            return CellValue::Error(ExcelError::Value);
        }
        Some(EvalValue::Ref(r)) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            Some((
                r.areas[0].sheet_indices[0],
                CellCoord {
                    row: r.areas[0].min_row,
                    col: r.areas[0].min_col,
                },
            ))
        }
        _ => None,
    };
    let mut field_names = Vec::with_capacity(args.len().saturating_sub(2).div_ceil(2));
    for field_opt in args[2..].iter().step_by(2) {
        let field_name = match field_opt.as_ref().map(|e| eval_expr(e, ctx)) {
            None | Some(EvalValue::Missing) => String::new(),
            Some(ev) => match super::eval::eval_value_to_scalar(ev, ctx) {
                CellValue::Error(e) => return CellValue::Error(e),
                v => match coerce_to_text(&v) {
                    Ok(s) => s,
                    Err(e) => return CellValue::Error(e),
                },
            },
        };
        field_names.push(field_name);
    }
    let Some((sheet_idx, coord)) = pivot_loc else {
        return CellValue::Error(ExcelError::Ref);
    };
    if !args.len().is_multiple_of(2) {
        return CellValue::Error(ExcelError::Ref);
    }
    let has_pivot = ctx.wb.sheets().get(sheet_idx).is_some_and(|ws| {
        let sname = ws.name();
        ctx.wb
            .pivot_tables()
            .iter()
            .any(|p| p.sheet.eq_ignore_ascii_case(sname) && p.contains_coord(coord))
    });
    if !has_pivot {
        return CellValue::Error(ExcelError::Ref);
    }
    if let Some(r) = deferred_data_field_ref {
        if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
            return CellValue::Error(ExcelError::Value);
        }
        let a = &r.areas[0];
        data_field = match ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col) {
            CellValue::Error(e) => return CellValue::Error(e),
            v => match coerce_to_text(&v) {
                Ok(s) => s,
                Err(e) => return CellValue::Error(e),
            },
        };
    }
    let mut constraints = Vec::with_capacity(field_names.len());
    for (idx, field_name) in field_names.into_iter().enumerate() {
        let Some(item_expr) = args[2 + idx * 2 + 1].as_ref() else {
            return CellValue::Error(ExcelError::Value);
        };
        let item_val = eval_arg_scalar(Some(item_expr), ctx);
        if let CellValue::Error(e) = item_val {
            return CellValue::Error(e);
        }
        constraints.push((field_name, item_val));
    }
    resolve_getpivotdata(ctx.wb, sheet_idx, coord, &data_field, &constraints)
}

fn hyperlink_grid_from_eval(
    val: EvalValue,
    ctx: &EvalContext<'_>,
) -> Result<(Vec<Vec<CellValue>>, bool), ExcelError> {
    match val {
        EvalValue::Missing => Ok((vec![vec![CellValue::Empty]], false)),
        EvalValue::Scalar(v) => Ok((vec![vec![v]], false)),
        EvalValue::Ref(ref r) => {
            if r.areas.len() == 1
                && r.areas[0].sheet_indices.len() == 1
                && r.areas[0].min_row == r.areas[0].max_row
                && r.areas[0].min_col == r.areas[0].max_col
            {
                let v = ctx.get_cell_value(
                    r.areas[0].sheet_indices[0],
                    r.areas[0].min_row,
                    r.areas[0].min_col,
                );
                return Ok((vec![vec![v]], true));
            }
            let grid = eval_to_array_grid(val, ctx)?;
            Ok((grid, true))
        }
        EvalValue::Array(grid) => {
            if grid.is_empty() || grid[0].is_empty() {
                return Err(ExcelError::Value);
            }
            let expected_cols = grid[0].len();
            if grid.iter().any(|row| row.len() != expected_cols) {
                return Err(ExcelError::Value);
            }
            if (grid.len() as u64) * (expected_cols as u64) > MAX_ARRAY_CELLS as u64 {
                return Err(ExcelError::Value);
            }
            Ok((grid, false))
        }
        EvalValue::RefArray { rows, cols, items } => Ok((
            super::eval::ref_array_to_error_grid(rows, cols, &items),
            false,
        )),
        EvalValue::Lambda(_) => Err(ExcelError::Value),
    }
}

fn eval_hyperlink_cell_pair(
    link_val: &CellValue,
    friendly_opt: Option<(&CellValue, bool)>,
) -> CellValue {
    if let CellValue::Error(e) = link_val {
        return CellValue::Error(*e);
    }
    let link_text = match coerce_to_text(link_val) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let Some((friendly_val, from_blank_ref)) = friendly_opt else {
        return CellValue::Text(link_text);
    };
    match friendly_val {
        CellValue::Error(e) => CellValue::Error(*e),
        CellValue::Empty if from_blank_ref => CellValue::Number(0.0),
        CellValue::Empty => CellValue::Text(String::new()),
        other => other.clone(),
    }
}

fn fn_hyperlink(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(link_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let ev0 = eval_expr(link_expr, ctx);

    if args.len() == 1 {
        let (grid, _from_ref) = match hyperlink_grid_from_eval(ev0, ctx) {
            Ok(g) => g,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        if grid.len() == 1 && grid[0].len() == 1 {
            return EvalValue::Scalar(eval_hyperlink_cell_pair(&grid[0][0], None));
        }
        let out: Vec<Vec<CellValue>> = grid
            .into_iter()
            .map(|row| {
                row.into_iter()
                    .map(|c| eval_hyperlink_cell_pair(&c, None))
                    .collect()
            })
            .collect();
        return EvalValue::Array(out);
    }

    let omitted_arg1 = args[1].is_none();
    let ev1 = match args[1].as_ref() {
        Some(expr1) => eval_expr(expr1, ctx),
        None => EvalValue::Scalar(CellValue::Empty),
    };

    let (g0, g1, from_ref1) =
        if matches!(ev0, EvalValue::Ref(_)) && matches!(ev1, EvalValue::Ref(_)) {
            match materialize_aligned_evals(&[ev0, ev1], ctx) {
                Ok(mut grids) => {
                    let (Some(b), Some(a)) = (grids.pop(), grids.pop()) else {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    };
                    if a.is_empty() || a[0].is_empty() || b.is_empty() || b[0].is_empty() {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    (a, b, true)
                }
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        } else {
            let (a, _) = match hyperlink_grid_from_eval(ev0, ctx) {
                Ok(g) => g,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            };
            let (b, fr1) = match hyperlink_grid_from_eval(ev1, ctx) {
                Ok(g) => g,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            };
            (a, b, fr1)
        };

    let r0 = g0.len();
    let c0 = g0[0].len();
    let r1 = g1.len();
    let c1 = g1[0].len();
    // When both `link_location` and `friendly_name` are multi-cell arrays/ranges, Excel locks
    // `friendly_name` to `[0][0]` and uses `link_location`'s `(r0, c0)` shape for the output.
    let lock_friendly_scalar = (r0 > 1 || c0 > 1) && (r1 > 1 || c1 > 1);
    let (max_r, max_c) = if lock_friendly_scalar {
        (r0, c0)
    } else {
        (r0.max(r1), c0.max(c1))
    };
    if (max_r as u64) * (max_c as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let f_ref = from_ref1 || omitted_arg1;
    if max_r == 1 && max_c == 1 {
        return EvalValue::Scalar(eval_hyperlink_cell_pair(
            &g0[0][0],
            Some((&g1[0][0], f_ref)),
        ));
    }

    let mut out = Vec::with_capacity(max_r);
    for r in 0..max_r {
        let mut out_row = Vec::with_capacity(max_c);
        for c in 0..max_c {
            let v0 = if r0 == 1 && c0 == 1 {
                Some(&g0[0][0])
            } else if r0 == 1 && c < c0 {
                Some(&g0[0][c])
            } else if c0 == 1 && r < r0 {
                Some(&g0[r][0])
            } else if r < r0 && c < c0 {
                Some(&g0[r][c])
            } else {
                None
            };
            let v1 = if lock_friendly_scalar || (r1 == 1 && c1 == 1) {
                Some(&g1[0][0])
            } else if r1 == 1 && c < c1 {
                Some(&g1[0][c])
            } else if c1 == 1 && r < r1 {
                Some(&g1[r][0])
            } else if r < r1 && c < c1 {
                Some(&g1[r][c])
            } else {
                None
            };
            match (v0, v1) {
                (Some(lv), Some(fv)) => {
                    out_row.push(eval_hyperlink_cell_pair(lv, Some((fv, f_ref))));
                }
                _ => out_row.push(CellValue::Error(ExcelError::Na)),
            }
        }
        out.push(out_row);
    }
    EvalValue::Array(out)
}

fn find_active_hyperlink_location_expr<'a>(
    expr: &'a Expr,
    ctx: &EvalContext<'_>,
    depth: usize,
) -> Option<&'a Expr> {
    if depth > 32 {
        return None;
    }
    if let Expr::Call { name, args } = expr {
        let upper = name.to_ascii_uppercase();
        if upper == "HYPERLINK" {
            if args.is_empty() || args.len() > 2 {
                return None;
            }
            return args[0].as_ref();
        }
        if upper == "IF" {
            if args.len() < 2 || args.len() > 3 {
                return None;
            }
            let cond = eval_arg_scalar(args[0].as_ref(), ctx);
            let branch_idx = if coerce_to_bool(&cond).ok()? { 1 } else { 2 };
            return args
                .get(branch_idx)
                .and_then(|o| o.as_ref())
                .and_then(|b| find_active_hyperlink_location_expr(b, ctx, depth + 1));
        }
        if upper == "IFERROR" || upper == "IFNA" {
            if args.len() != 2 {
                return None;
            }
            let primary = args[0].as_ref()?;
            let val = eval_to_scalar(primary, ctx);
            let is_err = if upper == "IFERROR" {
                matches!(val, CellValue::Error(_))
            } else {
                matches!(val, CellValue::Error(ExcelError::Na))
            };
            let chosen = if is_err { args[1].as_ref()? } else { primary };
            return find_active_hyperlink_location_expr(chosen, ctx, depth + 1);
        }
    }
    None
}

/// Evaluates effective target URL/location for `=HYPERLINK(...)` (including arrays/spills/IF wrappers).
pub(crate) fn eval_hyperlink_formula_target(
    wb: &Workbook,
    sheet_idx: usize,
    origin_coord: CellCoord,
    cell_coord: CellCoord,
    formula_str: &str,
) -> Option<String> {
    let parsed = parse_formula(formula_str).ok()?;
    let ctx = EvalContext::new(wb, sheet_idx, origin_coord);
    let loc_expr = find_active_hyperlink_location_expr(&parsed, &ctx, 0)?;
    let (grid, _) = hyperlink_grid_from_eval(eval_expr(loc_expr, &ctx), &ctx).ok()?;
    let rows = grid.len();
    let cols = grid.first().map_or(0, Vec::len);
    if rows == 0 || cols == 0 {
        return None;
    }
    let dr = (cell_coord.row.saturating_sub(origin_coord.row)) as usize;
    let dc = (cell_coord.col.saturating_sub(origin_coord.col)) as usize;
    let r = if rows == 1 {
        0
    } else if dr < rows {
        dr
    } else {
        return None;
    };
    let c = if cols == 1 {
        0
    } else if dc < cols {
        dc
    } else {
        return None;
    };
    let val = &grid[r][c];
    let target = coerce_to_text(val).ok()?;
    if target.is_empty() {
        None
    } else {
        Some(target)
    }
}

fn fn_areas(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Error(ExcelError::Value),
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                CellValue::Error(ExcelError::Value)
            } else {
                CellValue::Number(r.areas.len() as f64)
            }
        }
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
            if super::eval::missing_single_sheet_ref_bounds(expr, ctx).is_some() =>
        {
            CellValue::Number(1.0)
        }
        EvalValue::Scalar(CellValue::Error(e)) => CellValue::Error(e),
        EvalValue::Scalar(_)
        | EvalValue::Array(_)
        | EvalValue::RefArray { .. }
        | EvalValue::Lambda(_) => CellValue::Error(ExcelError::Value),
    }
}

fn parse_regex_case_sensitivity(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<bool, ExcelError> {
    let Some(expr) = args.get(idx).and_then(|o| o.as_ref()) else {
        return Ok(false);
    };
    let v = f64_to_i64_finite(coerce_to_number_in_epoch(
        &eval_to_scalar(expr, ctx),
        ctx.date_1904(),
    )?)?;
    match v {
        0 => Ok(false),
        1 => Ok(true),
        _ => Err(ExcelError::Value),
    }
}

fn eval_text_grid_or_scalar(
    expr: &Expr,
    ctx: &EvalContext<'_>,
) -> Result<(bool, Vec<Vec<CellValue>>), ExcelError> {
    match eval_expr(expr, ctx) {
        EvalValue::Missing => Ok((true, vec![vec![CellValue::Empty]])),
        EvalValue::Scalar(v) => Ok((true, vec![vec![v]])),
        EvalValue::Array(grid) => {
            let is_1x1 = grid.len() == 1 && grid[0].len() == 1;
            Ok((is_1x1, grid))
        }
        EvalValue::Ref(r) => {
            let grid = eval_to_array_grid(EvalValue::Ref(r), ctx)?;
            let is_1x1 = grid.len() == 1 && grid[0].len() == 1;
            Ok((is_1x1, grid))
        }
        EvalValue::RefArray { rows, cols, items } => {
            let grid = super::eval::ref_array_to_error_grid(rows, cols, &items);
            let is_1x1 = grid.len() == 1 && grid[0].len() == 1;
            Ok((is_1x1, grid))
        }
        EvalValue::Lambda(_) => Err(ExcelError::Value),
    }
}

fn fn_regextest(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(text_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let Some(pat_expr) = args[1].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let ci = match parse_regex_case_sensitivity(args, 2, ctx) {
        Ok(b) => b,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let pat = match coerce_to_text(&eval_to_scalar(pat_expr, ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let compiled = match super::regex_engine::compile_regex(&pat, ci) {
        Ok(c) => c,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let (is_scalar, grid) = match eval_text_grid_or_scalar(text_expr, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let eval_cell = |v: &CellValue| -> CellValue {
        match coerce_to_text(v) {
            Ok(txt) => match compiled.is_match(&txt) {
                Ok(b) => CellValue::Bool(b),
                Err(e) => CellValue::Error(e),
            },
            Err(e) => CellValue::Error(e),
        }
    };
    if is_scalar {
        return EvalValue::Scalar(eval_cell(&grid[0][0]));
    }
    EvalValue::Array(
        grid.iter()
            .map(|row| row.iter().map(eval_cell).collect())
            .collect(),
    )
}

fn fn_regexextract(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(text_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let Some(pat_expr) = args[1].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let return_mode = match args.get(2).and_then(|o| o.as_ref()) {
        None => 0i64,
        Some(expr) => {
            match coerce_to_number_in_epoch(&eval_to_scalar(expr, ctx), ctx.date_1904()) {
                Ok(n) => match f64_to_i64_finite(n) {
                    Ok(m) if matches!(m, 0..=2) => m,
                    Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                },
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
    };
    let ci = match parse_regex_case_sensitivity(args, 3, ctx) {
        Ok(b) => b,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let pat = match coerce_to_text(&eval_to_scalar(pat_expr, ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let compiled = match super::regex_engine::compile_regex(&pat, ci) {
        Ok(c) => c,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let (is_scalar, grid) = match eval_text_grid_or_scalar(text_expr, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if !is_scalar && return_mode == 0 {
        return EvalValue::Array(
            grid.iter()
                .map(|row| {
                    row.iter()
                        .map(|v| match coerce_to_text(v) {
                            Ok(txt) => match compiled.find_first(&txt) {
                                Ok(Some(m)) => {
                                    CellValue::Text(txt[m.start_byte..m.end_byte].to_string())
                                }
                                Ok(None) => CellValue::Error(ExcelError::Na),
                                Err(e) => CellValue::Error(e),
                            },
                            Err(e) => CellValue::Error(e),
                        })
                        .collect()
                })
                .collect(),
        );
    }

    let text = match coerce_to_text(&grid[0][0]) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    match return_mode {
        0 => match compiled.find_first(&text) {
            Ok(Some(m)) => {
                EvalValue::Scalar(CellValue::Text(text[m.start_byte..m.end_byte].to_string()))
            }
            Ok(None) => EvalValue::Scalar(CellValue::Error(ExcelError::Na)),
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        },
        1 => match compiled.find_all(&text) {
            Ok(matches) => {
                if matches.is_empty() {
                    EvalValue::Scalar(CellValue::Error(ExcelError::Na))
                } else {
                    let row: Vec<CellValue> = matches
                        .into_iter()
                        .map(|m| CellValue::Text(text[m.start_byte..m.end_byte].to_string()))
                        .collect();
                    EvalValue::Array(vec![row])
                }
            }
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        },
        2 => match compiled.find_first(&text) {
            Ok(Some(m)) => {
                if m.groups.is_empty() {
                    EvalValue::Array(vec![vec![CellValue::Text(
                        text[m.start_byte..m.end_byte].to_string(),
                    )]])
                } else {
                    let row: Vec<CellValue> = m
                        .groups
                        .into_iter()
                        .map(|opt| match opt {
                            Some((gs, ge)) => CellValue::Text(text[gs..ge].to_string()),
                            None => CellValue::Text(String::new()),
                        })
                        .collect();
                    EvalValue::Array(vec![row])
                }
            }
            Ok(None) => EvalValue::Scalar(CellValue::Error(ExcelError::Na)),
            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
        },
        _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}

fn fn_regexreplace(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(text_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let Some(pat_expr) = args[1].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let Some(rep_expr) = args[2].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let occurrence = match args.get(3).and_then(|o| o.as_ref()) {
        None => 0i64,
        Some(expr) => {
            match coerce_to_number_in_epoch(&eval_to_scalar(expr, ctx), ctx.date_1904()) {
                Ok(n) => match f64_to_i64_finite(n) {
                    Ok(v) => v,
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                },
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
    };
    let ci = match parse_regex_case_sensitivity(args, 4, ctx) {
        Ok(b) => b,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let pat = match coerce_to_text(&eval_to_scalar(pat_expr, ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let replacement = match coerce_to_text(&eval_to_scalar(rep_expr, ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let compiled = match super::regex_engine::compile_regex(&pat, ci) {
        Ok(c) => c,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let (is_scalar, grid) = match eval_text_grid_or_scalar(text_expr, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let eval_cell = |v: &CellValue| -> CellValue {
        let text = match coerce_to_text(v) {
            Ok(s) => s,
            Err(e) => return CellValue::Error(e),
        };
        let matches = match compiled.find_all(&text) {
            Ok(m) => m,
            Err(e) => return CellValue::Error(e),
        };
        if matches.is_empty() {
            return CellValue::Text(text);
        }
        let target_idx: Option<usize> = if occurrence == 0 {
            None
        } else if occurrence > 0 {
            let k = (occurrence - 1) as usize;
            if k < matches.len() {
                Some(k)
            } else {
                return CellValue::Text(text);
            }
        } else {
            let back = occurrence.unsigned_abs() as usize;
            if back <= matches.len() {
                Some(matches.len() - back)
            } else {
                return CellValue::Text(text);
            }
        };

        let mut out = String::with_capacity(text.len() + replacement.len());
        let mut cursor = 0usize;
        for (i, m) in matches.iter().enumerate() {
            if target_idx.is_none() || target_idx == Some(i) {
                out.push_str(&text[cursor..m.start_byte]);
                out.push_str(&super::regex_engine::expand_replacement(
                    &text,
                    m,
                    &replacement,
                ));
                cursor = m.end_byte;
            }
        }
        out.push_str(&text[cursor..]);
        CellValue::Text(out)
    };

    if is_scalar {
        return EvalValue::Scalar(eval_cell(&grid[0][0]));
    }
    EvalValue::Array(
        grid.iter()
            .map(|row| row.iter().map(eval_cell).collect())
            .collect(),
    )
}
