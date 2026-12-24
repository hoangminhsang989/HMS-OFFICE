use std::collections::{BTreeMap, BTreeSet};

use quick_xml::escape::resolve_predefined_entity;
use quick_xml::events::Event;
use quick_xml::Reader;

use crate::format::{
    date_to_serial, excel_days_in_month, max_serial_for_epoch, serial_to_date, today_serial,
    weekday_sun0,
};
use crate::grid::{col_to_letters, CalcMode, CellCoord, CellValue, ExcelError, HorizontalAlign};
use crate::MAX_ROWS;

use super::ast::{Expr, RefCoord};
use super::eval::{
    coerce_to_bool, coerce_to_number_in_epoch, coerce_to_text, eval_expr, eval_to_array_grid,
    eval_to_scalar, EvalContext, EvalValue,
};
use super::functions::{
    eval_arg_ref, eval_arg_scalar, f64_to_i64_finite, normalize_zero, Criteria,
};

pub fn is_db_info_function(name: &str) -> bool {
    matches!(
        name,
        // Database (12)
        "DAVERAGE"
            | "DCOUNT"
            | "DCOUNTA"
            | "DGET"
            | "DMAX"
            | "DMIN"
            | "DPRODUCT"
            | "DSTDEV"
            | "DSTDEVP"
            | "DSUM"
            | "DVAR"
            | "DVARP"
            // Date & Time (9)
            | "DAYS"
            | "DAYS360"
            | "ISOWEEKNUM"
            | "NETWORKDAYS"
            | "NETWORKDAYS.INTL"
            | "WEEKNUM"
            | "WORKDAY"
            | "WORKDAY.INTL"
            | "YEARFRAC"
            // Information (16)
            | "CELL"
            | "ERROR.TYPE"
            | "FIELDVALUE"
            | "FORMULATEXT"
            | "INFO"
            | "ISERR"
            | "ISEVEN"
            | "ISFORMULA"
            | "ISNONTEXT"
            | "ISODD"
            | "ISTHAIDIGIT"
            | "N"
            | "NA"
            | "SHEET"
            | "SHEETS"
            | "TYPE"
            // Web (4)
            | "ENCODEURL"
            | "FILTERXML"
            | "WEBSERVICE"
            | "IMAGE"
    )
}

pub fn dispatch_db_info_function(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    Some(match name {
        // --- Database ---
        "DAVERAGE" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Average)),
        "DCOUNT" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Count)),
        "DCOUNTA" => EvalValue::Scalar(fn_db(args, ctx, DbOp::CountA)),
        "DGET" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Get)),
        "DMAX" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Max)),
        "DMIN" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Min)),
        "DPRODUCT" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Product)),
        "DSTDEV" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Stdev)),
        "DSTDEVP" => EvalValue::Scalar(fn_db(args, ctx, DbOp::StdevP)),
        "DSUM" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Sum)),
        "DVAR" => EvalValue::Scalar(fn_db(args, ctx, DbOp::Var)),
        "DVARP" => EvalValue::Scalar(fn_db(args, ctx, DbOp::VarP)),

        // --- Date & Time ---
        "DAYS" => EvalValue::Scalar(fn_days(args, ctx)),
        "DAYS360" => EvalValue::Scalar(fn_days360(args, ctx)),
        "WEEKNUM" => EvalValue::Scalar(fn_weeknum(args, ctx)),
        "ISOWEEKNUM" => EvalValue::Scalar(fn_isoweeknum(args, ctx)),
        "NETWORKDAYS" => EvalValue::Scalar(fn_networkdays(args, ctx, false)),
        "NETWORKDAYS.INTL" => EvalValue::Scalar(fn_networkdays(args, ctx, true)),
        "WORKDAY" => EvalValue::Scalar(fn_workday(args, ctx, false)),
        "WORKDAY.INTL" => EvalValue::Scalar(fn_workday(args, ctx, true)),
        "YEARFRAC" => EvalValue::Scalar(fn_yearfrac(args, ctx)),

        // --- Information ---
        "CELL" => fn_cell(args, ctx),
        "ERROR.TYPE" => EvalValue::Scalar(fn_error_type(args, ctx)),
        "FIELDVALUE" => EvalValue::Scalar(fn_fieldvalue(args, ctx)),
        "FORMULATEXT" => fn_formulatext(args, ctx),
        "INFO" => EvalValue::Scalar(fn_info(args, ctx)),
        "ISERR" => EvalValue::Scalar(fn_iserr(args, ctx)),
        "ISEVEN" => EvalValue::Scalar(fn_iseven_odd(args, ctx, true)),
        "ISODD" => EvalValue::Scalar(fn_iseven_odd(args, ctx, false)),
        "ISFORMULA" => fn_isformula(args, ctx),
        "ISNONTEXT" => EvalValue::Scalar(fn_isnontext(args, ctx)),
        "ISTHAIDIGIT" => EvalValue::Scalar(fn_isthaidigit(args, ctx)),
        "N" => fn_n(args, ctx),
        "NA" => EvalValue::Scalar(if args.is_empty() {
            CellValue::Error(ExcelError::Na)
        } else {
            CellValue::Error(ExcelError::Value)
        }),
        "SHEET" => EvalValue::Scalar(fn_sheet(args, ctx)),
        "SHEETS" => EvalValue::Scalar(fn_sheets(args, ctx)),
        "TYPE" => EvalValue::Scalar(fn_type(args, ctx)),

        // --- Web ---
        "ENCODEURL" => EvalValue::Scalar(fn_encodeurl(args, ctx)),
        "FILTERXML" => fn_filterxml(args, ctx),
        "WEBSERVICE" => EvalValue::Scalar(fn_webservice(args, ctx)),
        "IMAGE" => EvalValue::Scalar(fn_image(args, ctx)),

        _ => return None,
    })
}

// ============================================================================
// Database Functions (12)
// ============================================================================

#[derive(Clone, Copy)]
enum DbOp {
    Average,
    Count,
    CountA,
    Get,
    Max,
    Min,
    Product,
    Stdev,
    StdevP,
    Sum,
    Var,
    VarP,
}

#[derive(Clone)]
enum CritColTarget {
    Column(usize),
    Computed,
}

fn shift_ref_coord_rows(c: RefCoord, row_delta: u32) -> Option<RefCoord> {
    if c.abs_row {
        return Some(c);
    }
    let nr = c.row.checked_add(row_delta)?;
    if nr >= MAX_ROWS {
        return None;
    }
    Some(RefCoord { row: nr, ..c })
}

fn shift_r1c1_row_axis(axis: super::ast::R1C1Axis, row_delta: u32) -> Option<super::ast::R1C1Axis> {
    match axis {
        super::ast::R1C1Axis::Abs(r) => Some(super::ast::R1C1Axis::Abs(r)),
        super::ast::R1C1Axis::Rel(dr) => i32::try_from(row_delta)
            .ok()
            .and_then(|d| dr.checked_add(d))
            .map(super::ast::R1C1Axis::Rel),
    }
}

fn shift_expr_rows(expr: &Expr, row_delta: u32) -> Option<Expr> {
    if row_delta == 0 {
        return Some(expr.clone());
    }
    Some(match expr {
        Expr::Number(n) => Expr::Number(*n),
        Expr::Text(s) => Expr::Text(s.clone()),
        Expr::Bool(b) => Expr::Bool(*b),
        Expr::Error(e) => Expr::Error(*e),
        Expr::Name(s) => Expr::Name(s.clone()),
        Expr::ScopedName { sheet, name } => Expr::ScopedName {
            sheet: sheet.clone(),
            name: name.clone(),
        },
        Expr::ArrayLit(rows) => {
            let mut out = Vec::with_capacity(rows.len());
            for row in rows {
                let mut r_out = Vec::with_capacity(row.len());
                for item in row {
                    r_out.push(shift_expr_rows(item, row_delta)?);
                }
                out.push(r_out);
            }
            Expr::ArrayLit(out)
        }
        Expr::CellRef { sheet, coord } => Expr::CellRef {
            sheet: sheet.clone(),
            coord: shift_ref_coord_rows(*coord, row_delta)?,
        },
        Expr::RangeRef { sheet, start, end } => Expr::RangeRef {
            sheet: sheet.clone(),
            start: shift_ref_coord_rows(*start, row_delta)?,
            end: shift_ref_coord_rows(*end, row_delta)?,
        },
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => Expr::ColRange {
            sheet: sheet.clone(),
            start_col: *start_col,
            end_col: *end_col,
            abs_start: *abs_start,
            abs_end: *abs_end,
        },
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            abs_start,
            abs_end,
        } => {
            let sr = if *abs_start {
                *start_row
            } else {
                let r = start_row.checked_add(row_delta)?;
                if r >= MAX_ROWS {
                    return None;
                }
                r
            };
            let er = if *abs_end {
                *end_row
            } else {
                let r = end_row.checked_add(row_delta)?;
                if r >= MAX_ROWS {
                    return None;
                }
                r
            };
            Expr::RowRange {
                sheet: sheet.clone(),
                start_row: sr,
                end_row: er,
                abs_start: *abs_start,
                abs_end: *abs_end,
            }
        }
        Expr::R1C1Ref { sheet, coord } => Expr::R1C1Ref {
            sheet: sheet.clone(),
            coord: super::ast::R1C1Coord {
                row: shift_r1c1_row_axis(coord.row, row_delta)?,
                col: coord.col,
            },
        },
        Expr::R1C1Range { sheet, start, end } => Expr::R1C1Range {
            sheet: sheet.clone(),
            start: super::ast::R1C1Coord {
                row: shift_r1c1_row_axis(start.row, row_delta)?,
                col: start.col,
            },
            end: super::ast::R1C1Coord {
                row: shift_r1c1_row_axis(end.row, row_delta)?,
                col: end.col,
            },
        },
        Expr::R1C1ColRange { sheet, start, end } => Expr::R1C1ColRange {
            sheet: sheet.clone(),
            start: *start,
            end: *end,
        },
        Expr::R1C1RowRange { sheet, start, end } => Expr::R1C1RowRange {
            sheet: sheet.clone(),
            start: shift_r1c1_row_axis(*start, row_delta)?,
            end: shift_r1c1_row_axis(*end, row_delta)?,
        },
        Expr::StructuredRef { sheet, table, spec } => Expr::StructuredRef {
            sheet: sheet.clone(),
            table: table.clone(),
            spec: spec.clone(),
        },
        Expr::Unary { op, expr } => Expr::Unary {
            op: *op,
            expr: Box::new(shift_expr_rows(expr, row_delta)?),
        },
        Expr::Paren(inner) => Expr::Paren(Box::new(shift_expr_rows(inner, row_delta)?)),
        Expr::Postfix { op, expr } => Expr::Postfix {
            op: *op,
            expr: Box::new(shift_expr_rows(expr, row_delta)?),
        },
        Expr::Binary { op, left, right } => Expr::Binary {
            op: *op,
            left: Box::new(shift_expr_rows(left, row_delta)?),
            right: Box::new(shift_expr_rows(right, row_delta)?),
        },
        Expr::Intersect(a, b) => Expr::Intersect(
            Box::new(shift_expr_rows(a, row_delta)?),
            Box::new(shift_expr_rows(b, row_delta)?),
        ),
        Expr::Range(a, b) => Expr::Range(
            Box::new(shift_expr_rows(a, row_delta)?),
            Box::new(shift_expr_rows(b, row_delta)?),
        ),
        Expr::Union(items) => {
            let mut out = Vec::with_capacity(items.len());
            for item in items {
                out.push(shift_expr_rows(item, row_delta)?);
            }
            Expr::Union(out)
        }
        Expr::Call { name, args } => {
            let mut out = Vec::with_capacity(args.len());
            for a in args {
                out.push(match a {
                    Some(e) => Some(shift_expr_rows(e, row_delta)?),
                    None => None,
                });
            }
            Expr::Call {
                name: name.clone(),
                args: out,
            }
        }
        Expr::DynamicCall { callee, args } => {
            let mut out = Vec::with_capacity(args.len());
            for a in args {
                out.push(match a {
                    Some(e) => Some(shift_expr_rows(e, row_delta)?),
                    None => None,
                });
            }
            Expr::DynamicCall {
                callee: Box::new(shift_expr_rows(callee, row_delta)?),
                args: out,
            }
        }
    })
}

/// P43-T08: Strict `0x08` single-area `>= 2`-row `Ref` validator matching `EXCEL.EXE 20468`
/// `0x00dc8bc1` -> `0x0102c174` + `0x00dc8d46`/`0x00dc8d7b` (`iftab` `ptypes = [8, 11/139, 8]`):
/// - Scalar error propagates as-is (`#N/A`, `#DIV/0!`, `#REF!`, ...).
/// - Non-`Ref` values (numbers, text, booleans, arrays) return `#VALUE!`.
/// - Multi-area unions, 3D multi-sheet references (`Sheet1:Sheet2!...`), and 1-row references
///   (`min_row == max_row`) all return `#VALUE!` before reading cells or evaluating `field`.
type DbRefGrid = (Vec<Vec<CellValue>>, (usize, u32, u16));

fn strict_db_ref_from_val(val: EvalValue, ctx: &EvalContext<'_>) -> Result<DbRefGrid, ExcelError> {
    match val {
        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
        EvalValue::Ref(r) => {
            if r.areas.len() != 1 {
                return Err(ExcelError::Value);
            }
            let a = &r.areas[0];
            if a.sheet_indices.len() != 1 || a.min_row == a.max_row {
                return Err(ExcelError::Value);
            }
            let s_idx = a.sheet_indices[0];
            let rows = (a.max_row - a.min_row + 1) as usize;
            let cols = (a.max_col - a.min_col + 1) as usize;
            if (rows as u64) * (cols as u64) > super::eval::MAX_ARRAY_CELLS as u64 {
                return Err(ExcelError::Num);
            }
            let mut grid = Vec::with_capacity(rows);
            for r_idx in a.min_row..=a.max_row {
                let mut row = Vec::with_capacity(cols);
                for c_idx in a.min_col..=a.max_col {
                    row.push(ctx.get_cell_value(s_idx, r_idx, c_idx));
                }
                grid.push(row);
            }
            Ok((grid, (s_idx, a.min_row, a.min_col)))
        }
        _ => Err(ExcelError::Value),
    }
}

fn fn_db(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: DbOp) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(db_expr) = args[0].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    let Some(crit_expr) = args[2].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };

    // P55-T03 (`EXCEL.EXE 20468` `0x00dc8bc1`, `rgfn_desc 0x02cd1b60`/`0x02cd1b6c`,
    // `ev_c1bfc77e1f8941ff41a0bdab4de77eeac2b290188c61976de370a9f1be36dfb0`,
    // `ev_d0943a5694d723094a146857e60d17dfee96f0a3210e7b1f5126f2d9f112051c`):
    // Excel's generic `rgfn` dispatcher evaluates `args[0]`, `args[1]`, `args[2]` left-to-right
    // for direct scalar errors (and rejects 3D `args[0]` with `#VALUE!`) BEFORE `0x00dc8bc1`
    // rejects 1-row or missing-sheet `database`/`criteria` refs with `#VALUE!`.
    let db_ev = eval_expr(db_expr, ctx);
    match &db_ev {
        EvalValue::Scalar(CellValue::Error(e)) => return CellValue::Error(*e),
        EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1) => {
            return CellValue::Error(ExcelError::Value);
        }
        _ => {}
    }
    let field_ev: Option<EvalValue> = match args[1].as_ref() {
        None => None,
        Some(f_expr) => {
            if ctx.is_arg_omitted(Some(f_expr)) {
                Some(EvalValue::Missing)
            } else {
                let ev = eval_expr(f_expr, ctx);
                if let EvalValue::Scalar(CellValue::Error(e)) = ev {
                    return CellValue::Error(e);
                }
                Some(ev)
            }
        }
    };
    let crit_ev = eval_expr(crit_expr, ctx);
    if let EvalValue::Scalar(CellValue::Error(e)) = crit_ev {
        return CellValue::Error(e);
    }

    let (db, _) = match strict_db_ref_from_val(db_ev, ctx) {
        Ok(res) => res,
        Err(e) => return CellValue::Error(e),
    };
    let (criteria, crit_origin) = match strict_db_ref_from_val(crit_ev, ctx) {
        Ok(res) => res,
        Err(e) => return CellValue::Error(e),
    };
    let crit_area_origin = Some(crit_origin);

    if db.len() < 2 || db[0].is_empty() || criteria.len() < 2 || criteria[0].is_empty() {
        return CellValue::Error(ExcelError::Value);
    }

    let ncols = db[0].len();
    let field_col: Option<usize> = match field_ev {
        None | Some(EvalValue::Missing) => match op {
            DbOp::Count | DbOp::CountA => None,
            _ => return CellValue::Error(ExcelError::Value),
        },
        Some(f_ev) => {
            // P44-T05, P54-T10 & P56-T03 (`EXCEL.EXE 20468` `0x00dc8bc1`, `0x00dc8d00`,
            // `rgfn 0x02cc8d88/0x02cc8dbc/0x02ccadd4`, `0x02cd1b60`/`0x02cd1b6c`,
            // `ev_fd536decad9270bc07ae91d7c26e36041caf5698cf4863cd1a3709e465270d54`,
            // `ev_4ccf0c9892395fc62b2226a25ade26edabbfbc19ddbd9ab54c9601032846ea90`):
            // Multi-cell / 3D / multi-area `Ref` on `field` (`0x0b`/`0x8b`) yields `#VALUE!`
            // without implicit intersection or dynamic-array lifting; error cells read out of a
            // `1x1` `Ref` (`F14`) also yield `#VALUE!`.
            if let EvalValue::Ref(ref r) = f_ev {
                if r.areas.len() != 1
                    || r.areas[0].sheet_indices.len() != 1
                    || r.areas[0].min_row != r.areas[0].max_row
                    || r.areas[0].min_col != r.areas[0].max_col
                {
                    return CellValue::Error(ExcelError::Value);
                }
            }
            let fv = super::eval::eval_value_to_scalar(f_ev, ctx);
            match fv {
                CellValue::Error(_) => return CellValue::Error(ExcelError::Value),
                CellValue::Number(n) => {
                    let idx = match f64_to_i64_finite(n) {
                        Ok(i) => i,
                        Err(e) => return CellValue::Error(e),
                    };
                    if idx < 1 || (idx as usize) > ncols {
                        return CellValue::Error(ExcelError::Value);
                    }
                    Some((idx - 1) as usize)
                }
                CellValue::Bool(b) => {
                    if b {
                        Some(0)
                    } else {
                        return CellValue::Error(ExcelError::Value);
                    }
                }
                CellValue::Text(name) => {
                    let needle = name.to_lowercase();
                    let found = db[0].iter().position(|h| db_header_matches(h, &needle));
                    match found {
                        Some(idx) => Some(idx),
                        None => return CellValue::Error(ExcelError::Value),
                    }
                }
                _ => return CellValue::Error(ExcelError::Value),
            }
        }
    };

    // Map each criteria header cell to DB column index or computed criteria (`CritColTarget::Computed`).
    // P44-T05, P57-T03 & P58-T03: `EXCEL.EXE 20468` `0x00ef9947`, `0x014799f9`, `0x01479e78..=0x01479f05`
    // (`ev_9f8b522d155fcb93a60f56dbd5be56879b11210badf465fbfcc343f6b72ab304`,
    // `ev_022713a671eaffa44a82bfabe1e1ebeffd7467ea164a42994abd1f780954f9cc`,
    // `ev_b4b5e16b5140c271405ba68dfaa5de89e1209186dc4bcba5f3ee0a353a132539`):
    // ANY criteria header that fails to match a database column header (including unmatched text,
    // numeric/boolean literals, empty, or error cells) activates the computed-criteria column flag
    // (`CritColTarget::Computed`), so non-formula boolean/numeric criteria cells beneath it
    // (e.g. `TRUE`/`1`) evaluate via `coerce_to_bool(cval)`.
    let mut col_targets = Vec::with_capacity(criteria[0].len());
    for h in &criteria[0] {
        match h {
            CellValue::Error(_) | CellValue::Empty => col_targets.push(CritColTarget::Computed),
            CellValue::Text(t) if t.is_empty() => col_targets.push(CritColTarget::Computed),
            CellValue::Text(t) => {
                let needle = t.to_lowercase();
                if let Some(idx) = db[0].iter().position(|dh| db_header_matches(dh, &needle)) {
                    col_targets.push(CritColTarget::Column(idx));
                } else {
                    col_targets.push(CritColTarget::Computed);
                }
            }
            other => {
                let needle = match coerce_to_text(other) {
                    Ok(s) => s.to_lowercase(),
                    Err(e) => return CellValue::Error(e),
                };
                if let Some(idx) = db[0].iter().position(|dh| db_header_matches(dh, &needle)) {
                    col_targets.push(CritColTarget::Column(idx));
                } else {
                    col_targets.push(CritColTarget::Computed);
                }
            }
        }
    }

    // Build OR-clauses across criteria rows 1..
    enum ClauseTerm {
        Field(usize, Criteria),
        Computed(bool),
        Formula {
            expr: Expr,
            sheet_idx: usize,
            origin: CellCoord,
        },
        NeverMatch,
    }

    let mut or_clauses: Vec<Vec<ClauseTerm>> = Vec::with_capacity(criteria.len() - 1);
    for (r_off, crow) in criteria[1..].iter().enumerate() {
        let mut terms = Vec::new();
        for (cidx, cval) in crow.iter().enumerate() {
            let crit_cell_formula: Option<(usize, CellCoord, &str)> =
                crit_area_origin.and_then(|(s_idx, min_r, min_c)| {
                    let row = min_r.checked_add(1 + r_off as u32)?;
                    let col = min_c.checked_add(cidx as u16)?;
                    let coord = CellCoord { row, col };
                    let f = ctx
                        .wb
                        .sheet_by_index(s_idx)
                        .get_record(coord)
                        .and_then(|rec| rec.formula.as_deref())?;
                    Some((s_idx, coord, f))
                });
            match &col_targets[cidx] {
                CritColTarget::Column(db_col) => {
                    if matches!(cval, CellValue::Empty) {
                        continue;
                    }
                    if let CellValue::Text(s) = cval {
                        if s.is_empty() {
                            continue;
                        }
                    }
                    match Criteria::from_db_value(cval, ctx.date_1904()) {
                        Ok(crit) => terms.push(ClauseTerm::Field(*db_col, crit)),
                        Err(e) => return CellValue::Error(e),
                    }
                }
                CritColTarget::Computed => {
                    if let Some((s_idx, origin, f_str)) = crit_cell_formula {
                        match super::parser::parse_formula(f_str) {
                            Ok(expr) => terms.push(ClauseTerm::Formula {
                                expr,
                                sheet_idx: s_idx,
                                origin,
                            }),
                            Err(_) => terms.push(ClauseTerm::NeverMatch),
                        }
                        continue;
                    }
                    match cval {
                        CellValue::Empty => continue,
                        CellValue::Text(s) => {
                            if s.is_empty() {
                                continue;
                            }
                            // P59-T02: Under an unmatched/computed criteria header, Excel 16
                            // coerces case-insensitive text `"TRUE"` (both plain and formula) to
                            // boolean `true`, while `"FALSE"`, `"1"`, `"0"`, and arbitrary text
                            // evaluate to `false` (`NeverMatch`).
                            if s.eq_ignore_ascii_case("TRUE") {
                                terms.push(ClauseTerm::Computed(true));
                            } else {
                                terms.push(ClauseTerm::NeverMatch);
                            }
                        }
                        other => match coerce_to_bool(other) {
                            Ok(b) => terms.push(ClauseTerm::Computed(b)),
                            Err(_) => terms.push(ClauseTerm::NeverMatch),
                        },
                    }
                }
            }
        }
        or_clauses.push(terms);
    }

    let mut matched_values: Vec<CellValue> = Vec::new();
    for (rec_idx, row) in db[1..].iter().enumerate() {
        let row_matches = or_clauses.iter().any(|terms| {
            // An empty criteria row matches every record.
            if terms.is_empty() {
                return true;
            }
            terms.iter().all(|term| match term {
                ClauseTerm::Field(db_col, crit) => crit.matches(&row[*db_col]),
                ClauseTerm::Computed(b) => *b,
                ClauseTerm::Formula {
                    expr,
                    sheet_idx,
                    origin,
                } => {
                    if ctx.recursion_depth >= super::eval::MAX_EVAL_RECURSION {
                        return false;
                    }
                    let Some(shifted) = shift_expr_rows(expr, rec_idx as u32) else {
                        return false;
                    };
                    let mut fctx = EvalContext::with_compiled_vba(
                        ctx.wb,
                        *sheet_idx,
                        *origin,
                        ctx.compiled_vba,
                    );
                    fctx.recursion_depth = ctx.recursion_depth + 1;
                    fctx.override_cell = ctx.override_cell.clone();
                    match eval_to_scalar(&shifted, &fctx) {
                        CellValue::Bool(b) => b,
                        CellValue::Number(n) => n != 0.0,
                        CellValue::Text(s) => s.eq_ignore_ascii_case("TRUE"),
                        _ => false,
                    }
                }
                ClauseTerm::NeverMatch => false,
            })
        });
        if row_matches {
            match field_col {
                Some(col) => matched_values.push(row[col].clone()),
                None => matched_values.push(CellValue::Number(1.0)),
            }
        }
    }

    if let DbOp::Get = op {
        // Exact EXCEL.EXE `0x00dcce96` (`DGET`) & P61-T02: ignore matched rows whose target field
        // cell is `Empty` BEFORE counting matches (`0 -> #VALUE!`, `1 -> val`, `>= 2 -> #NUM!`).
        let mut non_empty = matched_values
            .into_iter()
            .filter(|v| !matches!(v, CellValue::Empty));
        return match (non_empty.next(), non_empty.next()) {
            (None, _) => CellValue::Error(ExcelError::Value),
            (Some(v), None) => v,
            (Some(_), Some(_)) => CellValue::Error(ExcelError::Num),
        };
    }

    if let DbOp::CountA = op {
        let count = matched_values
            .iter()
            .filter(|v| !matches!(v, CellValue::Empty))
            .count();
        return CellValue::Number(count as f64);
    }

    let mut nums = Vec::new();
    for v in &matched_values {
        match v {
            CellValue::Number(n) => nums.push(*n),
            CellValue::Error(e) if !matches!(op, DbOp::Count) => return CellValue::Error(*e),
            _ => {}
        }
    }

    match op {
        DbOp::Count => CellValue::Number(nums.len() as f64),
        DbOp::Sum => {
            let sum: f64 = nums.iter().sum();
            if sum.is_finite() {
                CellValue::Number(normalize_zero(sum))
            } else {
                CellValue::Error(ExcelError::Num)
            }
        }
        DbOp::Average => {
            if nums.is_empty() {
                CellValue::Error(ExcelError::Div0)
            } else {
                // P44-T04: `EXCEL.EXE 20468` `DAVERAGE` (`0x00c0bf9f`, `0x00c0bfda`,
                // `ev_8dd4dcc127e78a74d3f9058782897a4cbcf4f998ba1509b01068bf16d0330316`):
                // divides accumulated sum by count via subnormal-flushing `excel_div_f64`.
                let sum: f64 = nums.iter().sum();
                if !sum.is_finite() {
                    CellValue::Error(ExcelError::Num)
                } else {
                    match super::excel_formula_xll_calc::excel_div_f64(sum, nums.len() as f64) {
                        Ok(avg) => CellValue::Number(avg),
                        Err(super::excel_formula_xll_calc::CalcError::Div0) => {
                            CellValue::Error(ExcelError::Div0)
                        }
                        Err(_) => CellValue::Error(ExcelError::Num),
                    }
                }
            }
        }
        DbOp::Max => {
            let max = nums.iter().copied().reduce(f64::max).unwrap_or(0.0);
            CellValue::Number(normalize_zero(max))
        }
        DbOp::Min => {
            let min = nums.iter().copied().reduce(f64::min).unwrap_or(0.0);
            CellValue::Number(normalize_zero(min))
        }
        DbOp::Product => {
            if nums.is_empty() {
                CellValue::Number(0.0)
            } else {
                // P44-T04: `EXCEL.EXE 20468` `DPRODUCT` (`0x00a1f395`, `0x00a1f3be`, `0x00a1f404`,
                // `0x00a1f8f9`, `ev_322e8614dba284e203abd06e94550ba7a3ade806be2106cb29d5a9e409f8a332`,
                // `ev_8617e6b29c5527550dc5ca4faf2c0c54b1e51489ebf9f457aada14ee74d6ca04`):
                // copies the 1st matched number verbatim (preserving single subnormals) and folds
                // `nums[1..]` via subnormal-flushing `excel_mul_f64`.
                let mut prod = normalize_zero(nums[0]);
                for &x in &nums[1..] {
                    match super::excel_formula_xll_calc::excel_mul_f64(prod, x) {
                        Ok(p) => prod = p,
                        Err(_) => return CellValue::Error(ExcelError::Num),
                    }
                }
                CellValue::Number(prod)
            }
        }
        DbOp::Var | DbOp::VarP | DbOp::Stdev | DbOp::StdevP => {
            let is_sample = matches!(op, DbOp::Var | DbOp::Stdev);
            let is_stdev = matches!(op, DbOp::Stdev | DbOp::StdevP);
            match super::excel_formula_xll_calc::excel_var_f64(&nums, is_sample, is_stdev) {
                Ok(v) => CellValue::Number(v),
                Err(super::excel_formula_xll_calc::CalcError::Div0) => {
                    CellValue::Error(ExcelError::Div0)
                }
                Err(_) => CellValue::Error(ExcelError::Num),
            }
        }
        DbOp::Get | DbOp::CountA => CellValue::Error(ExcelError::Value),
    }
}

// ============================================================================
// Date & Time Functions (9 remaining)
// ============================================================================

/// Coerces numeric serials, Excel numeric text (`"$45,322"`, `" 45322 "`, `"1e2"`), or calendar
/// date/time text into integer serials matching Excel 16 (`0x00d1bba8`).
pub(crate) fn coerce_to_date_serial(v: &CellValue, date_1904: bool) -> Result<i64, ExcelError> {
    let max_serial = max_serial_for_epoch(date_1904);
    let serial = match v {
        CellValue::Empty => 0.0,
        CellValue::Number(n) => *n,
        CellValue::Bool(_) => return Err(ExcelError::Value),
        CellValue::Error(e) => return Err(*e),
        CellValue::Text(s) => {
            if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(s) {
                n
            } else if let Some((full, _, _)) = parse_datetime_text_f64(s, date_1904)? {
                full
            } else {
                return Err(ExcelError::Value);
            }
        }
    };
    if !serial.is_finite() || serial < 0.0 || serial >= (max_serial + 1) as f64 {
        return Err(ExcelError::Num);
    }
    Ok(serial.floor() as i64)
}

/// Exact Safe Rust port of `EXCEL.EXE` `ParseDateArg` (`0x00d1bba8`):
/// parses a date argument in the workbook's calendar (`date_1904`), truncates to integer serial,
/// and in 1904 mode adds `+1462` (`0x5b6`) ONLY when the argument is NOT `CellValue::Text`,
/// yielding a 1900-epoch serial for ATP date routines (`WEEKNUM`, `ISOWEEKNUM`, `WORKDAY*`,
/// `NETWORKDAYS*`, `AMOR*`, `XIRR`).
pub(crate) fn coerce_to_atp_date_serial(v: &CellValue, date_1904: bool) -> Result<i64, ExcelError> {
    let is_text = matches!(v, CellValue::Text(_));
    let s = coerce_to_date_serial(v, date_1904)?;
    if date_1904 && !is_text {
        Ok(s + 1462)
    } else {
        Ok(s)
    }
}

/// Evaluates an ATP date argument preserving whether it originated from a cell `Ref` vs a direct
/// `Scalar(Text)` / `Array` element (`EXCEL.EXE` `ParseDateArg` `0x00d1bba8`):
/// returns `(cell_val, is_raw_text)` where `is_raw_text` is `true` ONLY for direct non-ref text
/// (`ebx & 0x1002 != 0`), so single-cell `Ref`s holding text dates DO receive `+1462` in 1904 mode.
pub(crate) fn eval_atp_date_arg(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> (CellValue, bool) {
    let Some(expr) = arg else {
        return (CellValue::Error(ExcelError::Na), false);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => (CellValue::Error(ExcelError::Na), false),
        EvalValue::Scalar(v) => {
            let is_raw_text = matches!(v, CellValue::Text(_));
            (v, is_raw_text)
        }
        EvalValue::Ref(r) => {
            if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                return (CellValue::Error(ExcelError::Ref), false);
            }
            if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                return (CellValue::Error(ExcelError::Value), false);
            }
            let a = &r.areas[0];
            if a.min_row == a.max_row && a.min_col == a.max_col {
                (
                    ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col),
                    false,
                )
            } else {
                (CellValue::Error(ExcelError::Value), false)
            }
        }
        EvalValue::Array(rows) => {
            let v = rows
                .into_iter()
                .next()
                .and_then(|r| r.into_iter().next())
                .unwrap_or(CellValue::Error(ExcelError::Value));
            let is_raw_text = matches!(v, CellValue::Text(_));
            (v, is_raw_text)
        }
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            (CellValue::Error(ExcelError::Value), false)
        }
    }
}

/// Evaluates an ATP date argument to a 1900-calendar integer serial (`0x00d1bba8`).
pub(crate) fn eval_atp_date_serial_arg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<i64, ExcelError> {
    let (v, is_raw_text) = eval_atp_date_arg(arg, ctx);
    let date_1904 = ctx.date_1904();
    let s = coerce_to_date_serial(&v, date_1904)?;
    if date_1904 && !is_raw_text {
        Ok(s + 1462)
    } else {
        Ok(s)
    }
}

/// Coerces numeric serials, booleans (standard scalar numeric coercion), numeric text, or
/// date/time text strings into a full floating-point Excel serial (`0x00add1bf`, `0x00af089e`).
pub(crate) fn coerce_to_datetime_serial_f64(
    v: &CellValue,
    date_1904: bool,
) -> Result<f64, ExcelError> {
    match v {
        CellValue::Empty => Ok(0.0),
        CellValue::Number(n) => Ok(*n),
        CellValue::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
        CellValue::Error(e) => Err(*e),
        CellValue::Text(s) => {
            if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(s) {
                Ok(n)
            } else if let Some((full, _, _)) = parse_datetime_text_f64(s, date_1904)? {
                Ok(full)
            } else {
                Err(ExcelError::Value)
            }
        }
    }
}

fn parse_time_carry_and_frac(time_raw: &str) -> Option<(i64, f64)> {
    let s = time_raw.trim_matches(' ');
    if s.is_empty() {
        return None;
    }
    let (hms_part, meridiem) = if let Some((left, right)) = s.rsplit_once(' ') {
        let rt = right.trim_matches(' ');
        if rt.eq_ignore_ascii_case("AM") || rt.eq_ignore_ascii_case("A") {
            (left.trim_matches(' '), Some(false))
        } else if rt.eq_ignore_ascii_case("PM") || rt.eq_ignore_ascii_case("P") {
            (left.trim_matches(' '), Some(true))
        } else {
            return None;
        }
    } else {
        (s, None)
    };
    let mut parts = hms_part.split(':');
    let h_str = parts.next()?;
    let m_opt = parts.next();
    let s_opt = parts.next();
    if parts.next().is_some() {
        return None;
    }
    if h_str.is_empty() || !h_str.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let h: i64 = h_str.parse().ok()?;
    let m: i64 = match m_opt {
        Some(m_str) => {
            if m_str.is_empty() || !m_str.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            m_str.parse().ok()?
        }
        None => {
            if meridiem.is_some() {
                0
            } else {
                return None;
            }
        }
    };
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
        let si: i64 = int_str.parse().ok()?;
        let sf: f64 = s_str.parse().ok()?;
        (si, sf)
    } else {
        (0_i64, 0.0_f64)
    };

    let sec_ms = (sec_f64 * 1000.0).round() as i64;
    let total_ms = if let Some(is_pm) = meridiem {
        if h > 12 || m > 59 || sec_int > 59 {
            return None;
        }
        let h24 = (h % 12) + if is_pm { 12 } else { 0 };
        (h24 * 3600 + m * 60) * 1000 + sec_ms
    } else {
        if h > 9999 || m > 9999 || sec_int > 9999 {
            return None;
        }
        let overflow_count = u8::from(h >= 24) + u8::from(m >= 60) + u8::from(sec_int >= 60);
        if overflow_count > 1 {
            return None;
        }
        (h * 3600 + m * 60) * 1000 + sec_ms
    };
    let carry_days = total_ms / 86_400_000;
    let rem_ms = total_ms % 86_400_000;
    let rem_sec_int = (rem_ms / 1000) as f64;
    let rem_sec_frac = (rem_ms % 1000) as f64 / 1000.0;
    let rem_sec = super::excel_formula_xll_calc::excel_add_f64_x87(rem_sec_int, rem_sec_frac);
    let rem_frac = super::excel_formula_xll_calc::excel_div_f64(rem_sec, 86_400.0).ok()?;
    Some((carry_days, rem_frac))
}

fn parse_month_name(s: &str) -> Option<i64> {
    match s.to_ascii_lowercase().as_str() {
        "jan" | "january" => Some(1),
        "feb" | "february" => Some(2),
        "mar" | "march" => Some(3),
        "apr" | "april" => Some(4),
        "may" => Some(5),
        "jun" | "june" => Some(6),
        "jul" | "july" => Some(7),
        "aug" | "august" => Some(8),
        "sep" | "sept" | "september" => Some(9),
        "oct" | "october" => Some(10),
        "nov" | "november" => Some(11),
        "dec" | "december" => Some(12),
        _ => None,
    }
}

fn expand_excel_year(y: i64, digits: usize) -> Option<i64> {
    // P42-T07: `EXCEL.EXE 20468` `ParseDateTime` (`0x02301bfd`, `0x00b2d3d6..=0x00b2dbd5`,
    // `ev_dc8012732079dfbe77081564f5dc4c4c8401ffbf98ee765fb2d9f49b9b933e8a`,
    // `ev_77ce5acd0dbc4f76d1bc5e3e674b8e6bb08ad0323fd0339edfd3de2b80df0afa`,
    // `ev_1e2830090039e0cd035b3a8f084aeb7485aa951e4f1c2bd36ca47e50e0db5f68`,
    // `ev_1aed7e3e9af1b34dc80140c691c5bba945d3381941e2d58ef24247c57615bc4d`,
    // `ev_369056af9376d7cf485f37d6ef1fabcc59389d3fbdeeb1d410221dec24de5f6a`) accepts 1-digit
    // years `0..=9` (`2000 + y`), 2-digit years `00..=99` (`0..=29 -> 2000+y`, `30..=99 -> 1900+y`),
    // and 4-digit years `1900..=9999`, while rejecting 3-digit years (`100..=999`).
    if digits == 4 && (1900..=9999).contains(&y) {
        Some(y)
    } else if (1..=2).contains(&digits) && (0..=99).contains(&y) {
        Some(if y <= 29 { 2000 + y } else { 1900 + y })
    } else {
        None
    }
}

pub(super) fn parse_date_only_ymd(date_part: &str, date_1904: bool) -> Option<(i64, i64, i64)> {
    // P38-T10 + P39-T10: Unified Excel date parser for `VALUE` / `DATEVALUE` / `NUMBERVALUE`:
    // - Splits on `-` and/or `/` (rejecting empty segments like `"3 1/-4"`, trimming ASCII
    //   spaces adjacent to separators like `"7 - 2 / 5"`, `"25 / 4"`, `"2025 - 02 - 28"`).
    // - 3-part numeric `Y-M-D`: 4-digit year (`1900..=9999`) or 1..=2-digit year (`0..=29 -> 2000+y`,
    //   `30..=99 -> 1900+y`), month `1..=12`, day `1..=2` digits.
    // - 3-part month-name `D-Mon-Y`: same separator, 1..=2-digit day, 2/4-digit year.
    // - 2-part numeric `A/B` or `A-B` priority:
    //   (a) `1 <= A <= 12` & `1 <= B <= days_in_month(cur_y, A)` -> `(cur_y, A, B)`
    //   (b) `1 <= B <= 12` & `13 <= A <= days_in_month(cur_y, B)` -> `(cur_y, B, A)`
    //   (c) `1 <= B <= 12` & `0 <= A <= 99` (1..=2 digits) -> `(2000+A if A<=29 else 1900+A, B, 1)`
    //   (d) `1 <= B <= 12` & `1900 <= A <= 9999` (4 digits) -> `(A, B, 1)`
    // - 2-part month-name: `D-Mon` (`1..=2`-digit day -> `(cur_y, m, d)`), `Mon-D` (`1..=2`-digit day),
    //   `Mon-YYYY` (`1900..=9999` -> `(y, m, 1)`), while rejecting `YYYY-Mon` (`"2025-Jan"`).
    if date_part.contains('-') || date_part.contains('/') {
        let mut raw_parts: Vec<&str> = Vec::with_capacity(4);
        let mut seps: Vec<u8> = Vec::with_capacity(3);
        let mut seg_start = 0usize;
        for (idx, &b) in date_part.as_bytes().iter().enumerate() {
            if b == b'-' || b == b'/' {
                raw_parts.push(&date_part[seg_start..idx]);
                seps.push(b);
                seg_start = idx + 1;
            }
        }
        raw_parts.push(&date_part[seg_start..]);
        let parts: Vec<&str> = raw_parts.iter().map(|p| p.trim_matches(' ')).collect();
        if parts.iter().any(|p| p.is_empty()) {
            return None;
        }
        if parts.len() == 3 {
            let (p0, p1, p2) = (parts[0], parts[1], parts[2]);
            if p0.bytes().all(|b| b.is_ascii_digit())
                && p1.bytes().all(|b| b.is_ascii_digit())
                && p2.bytes().all(|b| b.is_ascii_digit())
                && (1..=2).contains(&p1.len())
                && (1..=2).contains(&p2.len())
            {
                let y_opt = if p0.len() == 4 {
                    p0.parse::<i64>().ok().filter(|y| (1900..=9999).contains(y))
                } else if (1..=2).contains(&p0.len()) {
                    p0.parse::<i64>()
                        .ok()
                        .map(|y| if y <= 29 { 2000 + y } else { 1900 + y })
                } else {
                    None
                };
                if let Some(y) = y_opt {
                    let m: i64 = p1.parse().ok()?;
                    let d: i64 = p2.parse().ok()?;
                    if (1..=12).contains(&m) {
                        return Some((y, m, d));
                    }
                }
            } else {
                if let Some(m) = parse_month_name(p1) {
                    // DD-Mon-YYYY or mixed D/Mon-YYYY / D-Mon/YYYY (`0x00b2d9eb` / 20468 `0x00b2d9d6`)
                    if (1..=2).contains(&p0.len())
                        && p0.bytes().all(|b| b.is_ascii_digit())
                        && (p2.len() == 4 || (1..=2).contains(&p2.len()))
                        && p2.bytes().all(|b| b.is_ascii_digit())
                    {
                        let d: i64 = p0.parse().ok()?;
                        let y = expand_excel_year(p2.parse().ok()?, p2.len())?;
                        return Some((y, m, d));
                    }
                }
            }
        } else if parts.len() == 2 {
            let (p0, p1) = (parts[0], parts[1]);
            // P41-T05 + P42-T07: `ParseDateTime` (`0x02301a1d` -> `0x00b2d366..=0x00b2da10`, 20468
            // `0x02301bfd` -> `0x00b2d3d6..=0x00b2dbd5`,
            // `ev_d018ec55d78c9d565fa58604a77a88466bdc2e722e1a717184d0413271052eac`,
            // `ev_68b6cf518fb1554270b684e25d913f3d1375e0a545c7066e7eaba1987d7e4cee`,
            // `ev_dc8012732079dfbe77081564f5dc4c4c8401ffbf98ee765fb2d9f49b9b933e8a`,
            // `ev_369056af9376d7cf485f37d6ef1fabcc59389d3fbdeeb1d410221dec24de5f6a`) accepts
            // `D-Mon, Y` / `D/Mon, Y` / `D-Mon , Y` (when `,` is followed by space), mixed
            // `D-Mon Y` / `D/Mon Y` (`"19-Aug 2033"`, `"19/Aug 2033"`), and `D Mon-Y` / `D Mon/Y`
            // (`"19 Aug-2033"`, `"19 Aug/2033"`) with 1/2/4-digit years, while rejecting
            // `"17-May,2031"`, `"May-17, 2031"`, `"2031-May, 17"`, and 3-digit years.
            if let Some((mon_raw, rest_raw)) = raw_parts[1].split_once(',') {
                if (1..=2).contains(&p0.len())
                    && p0.bytes().all(|b| b.is_ascii_digit())
                    && rest_raw.starts_with(' ')
                {
                    let mon_tok = mon_raw.trim_matches(' ');
                    let year_tok = rest_raw.trim_matches(' ');
                    if let Some(m) = parse_month_name(mon_tok) {
                        if (year_tok.len() == 4 || (1..=2).contains(&year_tok.len()))
                            && year_tok.bytes().all(|b| b.is_ascii_digit())
                        {
                            let d: i64 = p0.parse().ok()?;
                            let y = expand_excel_year(year_tok.parse().ok()?, year_tok.len())?;
                            return Some((y, m, d));
                        }
                    }
                }
                return None;
            }
            if p1.contains(' ') {
                let sub: Vec<&str> = p1.split(' ').filter(|s| !s.is_empty()).collect();
                if sub.len() == 2
                    && (1..=2).contains(&p0.len())
                    && p0.bytes().all(|b| b.is_ascii_digit())
                {
                    if let Some(m) = parse_month_name(sub[0]) {
                        let year_tok = sub[1];
                        if (year_tok.len() == 4 || (1..=2).contains(&year_tok.len()))
                            && year_tok.bytes().all(|b| b.is_ascii_digit())
                        {
                            let d: i64 = p0.parse().ok()?;
                            let y = expand_excel_year(year_tok.parse().ok()?, year_tok.len())?;
                            return Some((y, m, d));
                        }
                    }
                }
            }
            if p0.contains(' ') {
                let sub: Vec<&str> = p0.split(' ').filter(|s| !s.is_empty()).collect();
                if sub.len() == 2
                    && (1..=2).contains(&sub[0].len())
                    && sub[0].bytes().all(|b| b.is_ascii_digit())
                {
                    if let Some(m) = parse_month_name(sub[1]) {
                        if (p1.len() == 4 || (1..=2).contains(&p1.len()))
                            && p1.bytes().all(|b| b.is_ascii_digit())
                        {
                            let d: i64 = sub[0].parse().ok()?;
                            let y = expand_excel_year(p1.parse().ok()?, p1.len())?;
                            return Some((y, m, d));
                        }
                    }
                }
            }
            let (cur_y, _, _) = serial_to_date(today_serial(false), false).ok()?;
            if p0.bytes().all(|b| b.is_ascii_digit()) && p1.bytes().all(|b| b.is_ascii_digit()) {
                let a: i64 = p0.parse().ok()?;
                let b: i64 = p1.parse().ok()?;
                if (1..=2).contains(&p0.len())
                    && (1..=2).contains(&p1.len())
                    && (1..=12).contains(&a)
                {
                    let max_d = excel_days_in_month(cur_y, a as u32, date_1904) as i64;
                    if (1..=max_d).contains(&b) {
                        return Some((cur_y as i64, a, b));
                    }
                    return None;
                }
                if (1..=2).contains(&p1.len()) && (1..=12).contains(&b) {
                    if (1..=2).contains(&p0.len()) {
                        let max_d = excel_days_in_month(cur_y, b as u32, date_1904) as i64;
                        if (13..=max_d).contains(&a) {
                            return Some((cur_y as i64, b, a));
                        }
                        if (13..=99).contains(&a) {
                            let y = if a <= 29 { 2000 + a } else { 1900 + a };
                            return Some((y, b, 1));
                        }
                    } else if p0.len() == 4 && (1900..=9999).contains(&a) {
                        return Some((a, b, 1));
                    }
                }
            } else if let Some(m) = parse_month_name(p1) {
                if (1..=2).contains(&p0.len()) && p0.bytes().all(|b| b.is_ascii_digit()) {
                    let d: i64 = p0.parse().ok()?;
                    return Some((cur_y as i64, m, d));
                }
            } else if let Some(m) = parse_month_name(p0) {
                if p1.bytes().all(|b| b.is_ascii_digit()) {
                    if (1..=2).contains(&p1.len()) {
                        // P43-T06 (`EXCEL.EXE 20468` `0x0231a73b..=0x0231ac33`): 2-part `Mon-N` /
                        // `Mon/N` interprets `1..=max_d` as day in current year, else `0..=99` as
                        // 2-digit year (`<= 29 -> 2000+n`, `>= 30 -> 1900+n`) with `day = 1`.
                        let n: i64 = p1.parse().ok()?;
                        let max_d = excel_days_in_month(cur_y, m as u32, date_1904) as i64;
                        if (1..=max_d).contains(&n) {
                            return Some((cur_y as i64, m, n));
                        }
                        if (0..=99).contains(&n) {
                            let y = if n <= 29 { 2000 + n } else { 1900 + n };
                            return Some((y, m, 1));
                        }
                    } else if p1.len() == 4 {
                        let y: i64 = p1.parse().ok()?;
                        if (1900..=9999).contains(&y) {
                            return Some((y, m, 1));
                        }
                    }
                }
            }
        }
        return None;
    }

    // 2. Space-delimited English month dates (`EXCEL.EXE 0x0231a73b..=0x0231a79a`,
    // `0x0231ab34..=0x0231ac33`,
    // `ev_f9fef53de76efe9a8c1455b7e3342c3fd5b4e735e39f86ca9b82c8ad1009b3e6`,
    // `ev_01ed051d16cecf35eebb444ac359f496bcd30945d9d9490e13b46d4aee706680`):
    // Accepts 3-token `D Mon[,] YYYY/YY` (including `"15 Jan , 2025"`), 2-token `D Mon`, and
    // 2-token `Mon N` (4-digit year `1900..=9999`, 1..2-digit day `1..=max_d`, else 2-digit year
    // `0..=99`); only ASCII `' '` (`0x20`) is accepted as a separator (`\t`/`\n`/`\r`/`\u{00a0}` fail).
    if date_part
        .bytes()
        .any(|b| matches!(b, b'\t' | b'\n' | b'\r'))
        || date_part.contains('\u{00a0}')
    {
        return None;
    }
    let raw_toks: Vec<&str> = date_part.split(' ').filter(|s| !s.is_empty()).collect();
    let toks: Vec<&str> =
        if raw_toks.len() == 4 && raw_toks[2] == "," && !raw_toks[1].ends_with(',') {
            vec![raw_toks[0], raw_toks[1], raw_toks[3]]
        } else {
            raw_toks
        };
    if toks.len() == 3 {
        let d_s = toks[0];
        let mon_s = toks[1].strip_suffix(',').unwrap_or(toks[1]);
        let y_s = toks[2];
        if !d_s.ends_with(',')
            && (1..=2).contains(&d_s.len())
            && d_s.bytes().all(|b| b.is_ascii_digit())
        {
            if let Some(m) = parse_month_name(mon_s) {
                if (y_s.len() == 4 || (1..=2).contains(&y_s.len()))
                    && y_s.bytes().all(|b| b.is_ascii_digit())
                {
                    let d: i64 = d_s.parse().ok()?;
                    let y = expand_excel_year(y_s.parse().ok()?, y_s.len())?;
                    return Some((y, m, d));
                }
            }
        }
    } else if toks.len() == 2 {
        let (t0, t1) = (toks[0], toks[1]);
        let (cur_y, _, _) = serial_to_date(today_serial(false), false).ok()?;
        if let Some(m) = parse_month_name(t1) {
            if (1..=2).contains(&t0.len()) && t0.bytes().all(|b| b.is_ascii_digit()) {
                let d: i64 = t0.parse().ok()?;
                let max_d = excel_days_in_month(cur_y, m as u32, date_1904) as i64;
                if (1..=max_d).contains(&d) {
                    return Some((cur_y as i64, m, d));
                }
            }
        } else if let Some(m) = parse_month_name(t0) {
            if t1.bytes().all(|b| b.is_ascii_digit()) {
                if t1.len() == 4 {
                    let y: i64 = t1.parse().ok()?;
                    if (1900..=9999).contains(&y) {
                        return Some((y, m, 1));
                    }
                } else if (1..=2).contains(&t1.len()) {
                    let n: i64 = t1.parse().ok()?;
                    let max_d = excel_days_in_month(cur_y, m as u32, date_1904) as i64;
                    if (1..=max_d).contains(&n) {
                        return Some((cur_y as i64, m, n));
                    }
                    if (0..=99).contains(&n) {
                        let y = if n <= 29 { 2000 + n } else { 1900 + n };
                        return Some((y, m, 1));
                    }
                }
            }
        }
    }
    None
}

/// Parses an Excel date, time, or combined date-time string into `(full_serial, has_date, has_time)`
/// matching `EXCEL.EXE` `0x00babf00` (`DATEVALUE`/`TIMEVALUE`) and `0x00add1bf` (`DAY`/`MONTH`/`YEAR`/
/// `HOUR`/`MINUTE`/`SECOND`). Out-of-epoch dates (e.g. `"1903-12-31"` in 1904 mode) return `#VALUE!`.
pub(crate) fn parse_datetime_text_f64(
    s: &str,
    date_1904: bool,
) -> Result<Option<(f64, bool, bool)>, ExcelError> {
    // P42-T07: `EXCEL.EXE 20468` `ParseDateTime` (`0x02301bfd`, `0x00b2d3d6..=0x00b2dbd5`)
    // trims trailing ASCII spaces `' '` while rejecting leading spaces/tabs on implicit numeric
    // coercion (`EDATE`, `YEARFRAC`, `DATEDIF`, `DAYS360`, `TEXT`, `+0`); explicit callers
    // (`DATEVALUE`, `TIMEVALUE`, `VALUE`, `DAYS`) strip leading `' '` via `0x00bac5e6..=0x00bac5f4`.
    let trimmed = s.trim_end_matches(' ');
    if trimmed.is_empty()
        || trimmed.starts_with(' ')
        || trimmed.bytes().any(|b| matches!(b, b'\t' | b'\n' | b'\r'))
        || trimmed.contains('\u{00a0}')
    {
        return Ok(None);
    }

    // Try pure time first
    if let Some((carry_days, rem_frac)) = parse_time_carry_and_frac(trimmed) {
        let full = super::excel_formula_xll_calc::excel_add_f64_x87(carry_days as f64, rem_frac);
        if full >= 0.0 && full.is_finite() {
            return Ok(Some((full, false, true)));
        }
    }

    // Try pure date
    if let Some((y, m, d)) = parse_date_only_ymd(trimmed, date_1904) {
        let max_d = excel_days_in_month(y as i32, m as u32, date_1904) as i64;
        if !(1..=max_d).contains(&d) {
            return Ok(None);
        }
        return match date_to_serial(y, m, d, date_1904) {
            Ok(serial) if serial >= 0 && serial <= max_serial_for_epoch(date_1904) => {
                Ok(Some((serial as f64, true, false)))
            }
            _ => Err(ExcelError::Value),
        };
    }

    // Try date + space + time (preserving leading/trailing whitespace strictness on date_part)
    for (idx, ch) in trimmed.char_indices() {
        if ch == ' ' {
            let date_part = &trimmed[..idx];
            let time_part = trimmed[idx + 1..].trim_start_matches(' ');
            if date_part.is_empty() || time_part.is_empty() {
                continue;
            }
            if let Some((carry_days, rem_frac)) = parse_time_carry_and_frac(time_part) {
                if let Some((y, m, d)) = parse_date_only_ymd(date_part, date_1904) {
                    let max_d = excel_days_in_month(y as i32, m as u32, date_1904) as i64;
                    if !(1..=max_d).contains(&d) {
                        return Ok(None);
                    }
                    return match date_to_serial(y, m, d, date_1904) {
                        Ok(serial) => {
                            let total_day =
                                serial.checked_add(carry_days).ok_or(ExcelError::Num)?;
                            if total_day < 0 || total_day > max_serial_for_epoch(date_1904) {
                                Err(ExcelError::Num)
                            } else {
                                let full = super::excel_formula_xll_calc::excel_add_f64_x87(
                                    total_day as f64,
                                    rem_frac,
                                );
                                Ok(Some((full, true, true)))
                            }
                        }
                        // Out-of-epoch base date text (e.g. "1903-12-31" in 1904 mode) yields #VALUE!
                        Err(_) => Err(ExcelError::Value),
                    };
                }
            }
        }
    }

    Ok(None)
}

#[inline]
pub(crate) fn excel_is_leap_year(year: i32, date_1904: bool) -> bool {
    excel_days_in_month(year, 2, date_1904) == 29
}

/// Coerces numeric serials, native booleans (`TRUE=1`, `FALSE=0`), numeric text, or date/time
/// text into integer serials for native (non-ATP) date functions (`DAYS`, `ISOWEEKNUM`).
pub(crate) fn coerce_to_native_date_serial(
    v: &CellValue,
    date_1904: bool,
) -> Result<i64, ExcelError> {
    let max_serial = max_serial_for_epoch(date_1904);
    let serial = match v {
        CellValue::Empty => 0.0,
        CellValue::Number(n) => *n,
        CellValue::Bool(b) => {
            if *b {
                1.0
            } else {
                0.0
            }
        }
        CellValue::Error(e) => return Err(*e),
        CellValue::Text(s) => {
            if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(s) {
                n
            } else if let Some((full, _, _)) = parse_datetime_text_f64(s, date_1904)? {
                full
            } else {
                return Err(ExcelError::Value);
            }
        }
    };
    if !serial.is_finite() || serial < 0.0 || serial >= (max_serial + 1) as f64 {
        return Err(ExcelError::Num);
    }
    Ok(serial.floor() as i64)
}

fn coerce_to_days_date_serial(v: &CellValue, date_1904: bool) -> Result<i64, ExcelError> {
    let max_serial = max_serial_for_epoch(date_1904);
    let serial = match v {
        CellValue::Empty => 0.0,
        CellValue::Number(n) => *n,
        CellValue::Bool(b) => {
            if *b {
                1.0
            } else {
                0.0
            }
        }
        CellValue::Error(e) => return Err(*e),
        CellValue::Text(s) => {
            if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(s) {
                n
            } else if let Some((full, _, _)) =
                parse_datetime_text_f64(s.trim_start_matches(' '), date_1904)?
            {
                full
            } else {
                return Err(ExcelError::Value);
            }
        }
    };
    if !serial.is_finite() || serial < 0.0 || serial >= (max_serial + 1) as f64 {
        return Err(ExcelError::Num);
    }
    Ok(serial.floor() as i64)
}

fn fn_days(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let date_1904 = ctx.date_1904();
    let end_s = match coerce_to_days_date_serial(&eval_arg_scalar(args[0].as_ref(), ctx), date_1904)
    {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let start_s =
        match coerce_to_days_date_serial(&eval_arg_scalar(args[1].as_ref(), ctx), date_1904) {
            Ok(s) => s,
            Err(e) => return CellValue::Error(e),
        };
    CellValue::Number((end_s - start_s) as f64)
}

fn fn_days360(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let date_1904 = ctx.date_1904();
    let s1 = match coerce_to_native_date_serial(&eval_arg_scalar(args[0].as_ref(), ctx), date_1904)
    {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let s2 = match coerce_to_native_date_serial(&eval_arg_scalar(args[1].as_ref(), ctx), date_1904)
    {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let eu_method = if args.len() == 3 && args[2].is_some() {
        match coerce_to_bool(&eval_arg_scalar(args[2].as_ref(), ctx)) {
            Ok(b) => b,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        false
    };
    let (y1, m1, mut d1) = match serial_to_date(s1, date_1904) {
        Ok(t) => t,
        Err(e) => return CellValue::Error(e),
    };
    let (y2, m2, mut d2) = match serial_to_date(s2, date_1904) {
        Ok(t) => t,
        Err(e) => return CellValue::Error(e),
    };

    if eu_method {
        if d1 == 31 {
            d1 = 30;
        }
        if d2 == 31 {
            d2 = 30;
        }
    } else {
        let last_feb1 = m1 == 2 && d1 == excel_days_in_month(y1, 2, date_1904);
        if d1 == 31 || last_feb1 {
            d1 = 30;
        }
        if d2 == 31 && d1 == 30 {
            d2 = 30;
        }
    }
    let diff = (y2 - y1) * 360 + (m2 as i32 - m1 as i32) * 30 + (d2 as i32 - d1 as i32);
    CellValue::Number(normalize_zero(diff as f64))
}

fn iso_week_number(serial: i64, date_1904: bool) -> Result<i64, ExcelError> {
    // Exact EXCEL.EXE `0x00c29bf3`: map 1904 workbook serial into 1900 calendar (`+1462`) so
    // `1904-01-01` (`serial = 0`, Fri) maps to Thursday `1903-12-31` -> ISO week 53 without underflow.
    // In 1900 calendar, `serial <= 1` (`1900-01-00` Sat / `1900-01-01` Sun) belongs to 1899 ISO week 52.
    let s1900 = if date_1904 { serial + 1462 } else { serial };
    if s1900 <= 1 {
        return Ok(52);
    }
    let sun0 = weekday_sun0(s1900, false)?;
    let mon0 = (sun0 + 6) % 7;
    let thu_serial = s1900 + (3 - mon0);
    let (iso_year, _, _) = serial_to_date(thu_serial, false)?;
    let jan4 = date_to_serial(iso_year as i64, 1, 4, false)?;
    let jan4_mon0 = (weekday_sun0(jan4, false)? + 6) % 7;
    let week1_mon = jan4 - jan4_mon0;
    Ok((s1900 - week1_mon) / 7 + 1)
}

fn fn_isoweeknum(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    // Exact EXCEL.EXE rgfn slot 584 (`dws[11] = 0x1`, native): accepts Bool -> 0/1 directly.
    let date_1904 = ctx.date_1904();
    let serial =
        match coerce_to_native_date_serial(&eval_arg_scalar(args[0].as_ref(), ctx), date_1904) {
            Ok(s) => s,
            Err(e) => return CellValue::Error(e),
        };
    match iso_week_number(serial, date_1904) {
        Ok(w) => CellValue::Number(w as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_weeknum(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    // P46-T03 (`EXCEL.EXE 20468` `ATP_ArgCoerce` `0x00eb19c4`, `0x00eb1a94`,
    // `ev_2104b94c74328299f34d3e0f4aa30fdbfe5caa13031399a1b08350c761ba8809`,
    // `ev_2f3dbaef704830a0854dfe0eba7763c35d2306ee1dcf969cce55ab93036bc0e2`):
    // omitted-comma required arguments (`xltypeMissing`) return `#N/A`.
    if args[0].is_none() {
        return CellValue::Error(ExcelError::Na);
    }
    // Exact EXCEL.EXE 0x00c29bf3 (subop 1) -> ParseDateArg 0x00d1bba8 -> 1900 internal calendar
    let serial_1900 = match eval_atp_date_serial_arg(args[0].as_ref(), ctx) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let ret_type = if let Some(rv) =
        super::eval::eval_opt_arg_scalar(args.get(1).and_then(|a| a.as_ref()), ctx)
    {
        if matches!(rv, CellValue::Bool(_)) {
            return CellValue::Error(ExcelError::Value);
        }
        match coerce_to_number_in_epoch(&rv, ctx.date_1904()).and_then(f64_to_i64_finite) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1
    };

    if ret_type == 21 {
        return match iso_week_number(serial_1900, false) {
            Ok(w) => CellValue::Number(w as f64),
            Err(e) => CellValue::Error(e),
        };
    }

    let start_sun0 = match ret_type {
        1 | 17 => 0i64,
        2 | 11 => 1,
        12 => 2,
        13 => 3,
        14 => 4,
        15 => 5,
        16 => 6,
        _ => return CellValue::Error(ExcelError::Num),
    };
    let (year, _, _) = match serial_to_date(serial_1900, false) {
        Ok(d) => d,
        Err(e) => return CellValue::Error(e),
    };
    let jan1 = match date_to_serial(year as i64, 1, 1, false) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let jan1_sun0 = match weekday_sun0(jan1, false) {
        Ok(w) => w,
        Err(e) => return CellValue::Error(e),
    };
    let offset = (jan1_sun0 - start_sun0).rem_euclid(7);
    let week = (serial_1900 - jan1 + offset).div_euclid(7) + 1;
    CellValue::Number(week as f64)
}

fn parse_weekend_mask(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
    is_workday: bool,
) -> Result<[bool; 7], ExcelError> {
    // Indexed Mon=0..Sun=6
    if ctx.is_arg_omitted(arg) {
        return Ok([false, false, false, false, false, true, true]);
    }
    let Some(expr) = arg else {
        return Ok([false, false, false, false, false, true, true]);
    };
    let ev = eval_expr(expr, ctx);
    if matches!(ev, EvalValue::Missing) {
        return Ok([false, false, false, false, false, true, true]);
    }
    let val = super::eval::eval_value_to_scalar(ev, ctx);
    match val {
        // P47-T05 & P49-T08 (`EXCEL.EXE 20468` `WORKDAY.INTL` `0x00c86b56..0x00c86ce2`,
        // `ev_90ec19afb2d3aee98456aa7f633c19275c78133b1229ee5a7f38c47d833113da`,
        // `NETWORKDAYS.INTL` `0x00c067b0..0x00c06a13`,
        // `ev_781145b2b89a4ca02cd5495ae644ca1819691a97e2339ef568375f2a6c7c7ec4`,
        // `ev_62f8825bd18fe23b5ed5a709c035b902cf59cca112e68e748ce62f4017da882f`):
        // - `xltypeMissing` defaults to Sat/Sun (`1`), while 1x1 blank cell (`Empty`) coerces to `0` (`#NUM!`).
        // - `Bool`: `TRUE -> 1` (Sat/Sun), `FALSE -> 0` (`#NUM!`).
        // - `Error`: `WORKDAY.INTL` maps non-num/non-str (`xltypeErr`) to `#NUM!` (`0x00c86cce`);
        //   `NETWORKDAYS.INTL` maps `xltypeErr` to `#VALUE!` (`0x00c069f4`).
        // - 7-char `"1111111"` yields `#VALUE!` in `WORKDAY.INTL` (`0x00c86ce2`), valid all-weekend in `NETWORKDAYS.INTL`.
        CellValue::Empty => Err(ExcelError::Num),
        CellValue::Number(n) => {
            let code = f64_to_i64_finite(n)?;
            let mask = match code {
                1 => [false, false, false, false, false, true, true],
                2 => [true, false, false, false, false, false, true],
                3 => [true, true, false, false, false, false, false],
                4 => [false, true, true, false, false, false, false],
                5 => [false, false, true, true, false, false, false],
                6 => [false, false, false, true, true, false, false],
                7 => [false, false, false, false, true, true, false],
                11 => [false, false, false, false, false, false, true],
                12 => [true, false, false, false, false, false, false],
                13 => [false, true, false, false, false, false, false],
                14 => [false, false, true, false, false, false, false],
                15 => [false, false, false, true, false, false, false],
                16 => [false, false, false, false, true, false, false],
                17 => [false, false, false, false, false, true, false],
                _ => return Err(ExcelError::Num),
            };
            Ok(mask)
        }
        CellValue::Text(s) => {
            // Exact EXCEL.EXE: weekend string mask must be 7 ASCII `'0'`/`'1'` chars with NO trim.
            let bytes = s.as_bytes();
            if bytes.len() != 7 || !bytes.iter().all(|&b| b == b'0' || b == b'1') {
                return Err(ExcelError::Value);
            }
            let mut mask = [false; 7];
            for (i, &b) in bytes.iter().enumerate() {
                mask[i] = b == b'1';
            }
            if is_workday && mask.iter().all(|&w| w) {
                return Err(ExcelError::Value);
            }
            Ok(mask)
        }
        CellValue::Bool(b) => {
            if b {
                Ok([false, false, false, false, false, true, true])
            } else {
                Err(ExcelError::Num)
            }
        }
        CellValue::Error(_) => {
            if is_workday {
                Err(ExcelError::Num)
            } else {
                Err(ExcelError::Value)
            }
        }
    }
}

fn collect_holiday_serials(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
    is_workday: bool,
    wknd_err: Option<ExcelError>,
) -> Result<BTreeSet<i64>, ExcelError> {
    let mut set = BTreeSet::new();
    if ctx.is_arg_omitted(arg) {
        if let Some(e) = wknd_err {
            return Err(e);
        }
        return Ok(set);
    }
    let Some(expr) = arg else {
        if let Some(e) = wknd_err {
            return Err(e);
        }
        return Ok(set);
    };
    let date_1904 = ctx.date_1904();
    let eval_val = eval_expr(expr, ctx);
    if matches!(eval_val, EvalValue::Missing) {
        if let Some(e) = wknd_err {
            return Err(e);
        }
        return Ok(set);
    }
    if let EvalValue::Ref(ref r) = eval_val {
        if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
            return Err(ExcelError::Ref);
        }
        if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
            return Err(ExcelError::Value);
        }
    }
    // Exact EXCEL.EXE `0x00c07a80` / `0x00ba9ce9` (`NETWORKDAYS*`) vs `0x00c86d1e..0x00c86e0c`
    // (`ev_4926cde24a13845ea075e3ec9b281da896451b46785ec263ee6d220fee64e18b`) -> `0x01435ac5`
    // (`CoerceMulti`) -> `0x00eb61eb` (`CoerceMultiRef`, `WORKDAY*`):
    // - In `WORKDAY.INTL`, `CoerceMulti` fails immediately ONLY for scalar / 1x1 `Ref` error or
    //   non-date text (overwriting `wknd_err`). For multi-cell `Ref` / `Array`, `CoerceMulti` succeeds
    //   and `0x00c86d41` checks `if wknd_err.is_some()` BEFORE iterating holiday elements (`0x00c86e0c`)!
    if is_workday {
        let is_array_literal = matches!(&eval_val, EvalValue::Array(_));
        let grid = eval_to_array_grid(eval_val, ctx)?;
        let total_cells: usize = grid.iter().map(Vec::len).sum();
        let pre_coerce_str = !is_array_literal && total_cells == 1;
        if !pre_coerce_str {
            if let Some(e) = wknd_err {
                return Err(e);
            }
        }
        for row in grid {
            for cell in row {
                match cell {
                    CellValue::Empty => {}
                    CellValue::Error(e) => return Err(e),
                    other => {
                        let s = if pre_coerce_str {
                            let raw = coerce_to_date_serial(&other, date_1904)?;
                            if date_1904 {
                                raw + 1462
                            } else {
                                raw
                            }
                        } else {
                            coerce_to_atp_date_serial(&other, date_1904)?
                        };
                        set.insert(s);
                    }
                }
            }
        }
        if let Some(e) = wknd_err {
            return Err(e);
        }
        return Ok(set);
    }
    if let EvalValue::Scalar(v) = eval_val {
        match v {
            CellValue::Empty => {}
            CellValue::Error(e) => return Err(e),
            other => {
                set.insert(coerce_to_atp_date_serial(&other, date_1904)?);
            }
        }
        return Ok(set);
    }
    let grid = eval_to_array_grid(eval_val, ctx)?;
    for row in grid {
        for cell in row {
            match cell {
                CellValue::Empty => {}
                CellValue::Error(e) => return Err(e),
                other => {
                    let s = coerce_to_date_serial(&other, date_1904)?;
                    set.insert(if date_1904 { s + 1462 } else { s });
                }
            }
        }
    }
    Ok(set)
}

#[inline]
fn is_weekend_serial(
    serial: i64,
    mask_mon0: &[bool; 7],
    date_1904: bool,
) -> Result<bool, ExcelError> {
    let sun0 = weekday_sun0(serial, date_1904)?;
    let mon0 = ((sun0 + 6) % 7) as usize;
    Ok(mask_mon0[mon0])
}

fn count_workdays_inclusive(
    lo: i64,
    hi: i64,
    mask: &[bool; 7],
    holidays: &BTreeSet<i64>,
    date_1904: bool,
) -> Result<i64, ExcelError> {
    if lo > hi {
        return Ok(0);
    }
    let workdays_per_week = mask.iter().filter(|&&w| !w).count() as i64;
    let span = hi - lo + 1;
    let full_weeks = span / 7;
    let rem = span % 7;
    let mut total = full_weeks * workdays_per_week;
    for d in (hi - rem + 1)..=hi {
        if !is_weekend_serial(d, mask, date_1904)? {
            total += 1;
        }
    }
    for &h in holidays {
        if h >= lo && h <= hi && !is_weekend_serial(h, mask, date_1904)? {
            total -= 1;
        }
    }
    Ok(total)
}

fn fn_networkdays(args: &[Option<Expr>], ctx: &EvalContext<'_>, intl: bool) -> CellValue {
    let max_args = if intl { 4 } else { 3 };
    if args.len() < 2 || args.len() > max_args {
        return CellValue::Error(ExcelError::Value);
    }
    // P49-T07 & P49-T08 (`EXCEL.EXE 20468` `0x00c0675e..0x00c06c94`,
    // `ev_781145b2b89a4ca02cd5495ae644ca1819691a97e2339ef568375f2a6c7c7ec4`,
    // `ev_62f8825bd18fe23b5ed5a709c035b902cf59cca112e68e748ce62f4017da882f`,
    // `ev_a0c1196d755919a6b61d36a360b00a2ae66f3ec0f8930b3d43c38475a72860d7`):
    // `NETWORKDAYS.INTL` parses `weekend` (`args[2]`) FIRST before `start_date`, `end_date`, and
    // `holidays`; `start_date` and `end_date` check omission left-to-right so `NETWORKDAYS(1/0,)` -> `#DIV/0!`.
    let mask = if intl {
        match parse_weekend_mask(args.get(2).and_then(|o| o.as_ref()), ctx, false) {
            Ok(m) => m,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        [false, false, false, false, false, true, true]
    };
    let s1 = match eval_atp_date_serial_arg(args[0].as_ref(), ctx) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let s2 = match eval_atp_date_serial_arg(args[1].as_ref(), ctx) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let hol_idx = if intl { 3 } else { 2 };
    let holidays =
        match collect_holiday_serials(args.get(hol_idx).and_then(|o| o.as_ref()), ctx, false, None)
        {
            Ok(h) => h,
            Err(e) => return CellValue::Error(e),
        };

    let (lo, hi, sign) = if s1 <= s2 { (s1, s2, 1) } else { (s2, s1, -1) };
    match count_workdays_inclusive(lo, hi, &mask, &holidays, false) {
        Ok(cnt) => CellValue::Number(normalize_zero((cnt * sign) as f64)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_workday(args: &[Option<Expr>], ctx: &EvalContext<'_>, intl: bool) -> CellValue {
    let max_args = if intl { 4 } else { 3 };
    if args.len() < 2 || args.len() > max_args {
        return CellValue::Error(ExcelError::Value);
    }
    let date_1904 = ctx.date_1904();
    let max_serial_1900 = max_serial_for_epoch(false);
    // P49-T07 & P49-T08 (`EXCEL.EXE 20468` `0x00c86914..0x00c86ea4`,
    // `ev_5409d3ac8a72f35e724a84c6d0d2247d98507318115782702f2e766481a6a80f`,
    // `ev_90ec19afb2d3aee98456aa7f633c19275c78133b1229ee5a7f38c47d833113da`,
    // `ev_4926cde24a13845ea075e3ec9b281da896451b46785ec263ee6d220fee64e18b`):
    // 1. Evaluate `start` then `days` strictly left-to-right (`WORKDAY(1/0,)` -> `#DIV/0!`).
    // 2. Validate `days` range (`0x00c86a87`), then if `days == 0` return `start` IMMEDIATELY
    //    (`0x00c86abf..0x00c86b15`) BEFORE checking `weekend` or `holidays`!
    // 3. Parse `weekend` (`0x00c86b56..0x00c86ce2`), stashing `wknd_err` without returning yet.
    // 4. Coerce `holidays` (`CoerceMulti` `0x00c86d1e`): scalar / 1x1 ref errors override `wknd_err`;
    //    multi-cell `Ref` / `Array` succeeds `CoerceMulti`, then `0x00c86d41` returns `wknd_err`
    //    before iterating elements (`0x00c86e0c`).
    let start = match eval_atp_date_serial_arg(args[0].as_ref(), ctx) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let days_val = match super::eval::eval_atp_req_scalar(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if matches!(days_val, CellValue::Bool(_)) {
        return CellValue::Error(ExcelError::Value);
    }
    // P50-T06: `WORKDAY`/`WORKDAY.INTL` floors fractional `days` toward -infinity
    // (`-0.9 -> -1`, `-0.1 -> -1`, `0.9 -> 0`, `-0.0 -> 0`).
    let days = match coerce_to_number_in_epoch(&days_val, ctx.date_1904())
        .and_then(|d| f64_to_i64_finite(d.floor()))
    {
        Ok(d) => d,
        Err(e) => return CellValue::Error(e),
    };
    // P50-T06 & P51-T07 (`EXCEL.EXE 20468` `0x00c86a53..0x00c86a8e` -> `0x00c43dca`,
    // `ev_5409d3ac8a72f35e724a84c6d0d2247d98507318115782702f2e766481a6a80f`,
    // `ev_6aa75edca35a5d0d5fb58b709be10915a0c6e7ab2d703f4921bca4c6f76e1789`):
    // `0x00c43dca` checks `0 <= start_1900 + days <= (2_957_003 if date_1904 else 2_958_465)`
    // BEFORE the `days == 0` fast path (`0x00c86abf`), so in 1904 mode `start_raw + days` is
    // double-shifted-capped at `2_955_541`, while valid weekend-adjusted outputs may reach
    // `max_serial_for_epoch(date_1904)` (`2_957_003`).
    let est_cap = if date_1904 {
        2_957_003
    } else {
        max_serial_1900
    };
    let est_ok = start
        .checked_add(days)
        .is_some_and(|est| (0..=est_cap).contains(&est));
    if !est_ok {
        return CellValue::Error(ExcelError::Num);
    }
    let finish_workday = |cur_1900: i64| -> CellValue {
        let out = if date_1904 { cur_1900 - 1462 } else { cur_1900 };
        let max_out = max_serial_for_epoch(date_1904);
        if out < 0 || out > max_out {
            CellValue::Error(ExcelError::Num)
        } else {
            CellValue::Number(out as f64)
        }
    };
    if days == 0 {
        return finish_workday(start);
    }
    let (mask, wknd_err) = if intl {
        match parse_weekend_mask(args.get(2).and_then(|o| o.as_ref()), ctx, true) {
            Ok(m) => (m, None),
            Err(e) => ([false, false, false, false, false, true, true], Some(e)),
        }
    } else {
        ([false, false, false, false, false, true, true], None)
    };
    let hol_idx = if intl { 3 } else { 2 };
    let holidays = match collect_holiday_serials(
        args.get(hol_idx).and_then(|o| o.as_ref()),
        ctx,
        true,
        wknd_err,
    ) {
        Ok(h) => h,
        Err(e) => return CellValue::Error(e),
    };

    let step = if days > 0 { 1i64 } else { -1i64 };
    let mut rem = match days.checked_abs() {
        Some(v) => v,
        None => return CellValue::Error(ExcelError::Num),
    };
    let mut cur = start;
    let work_per_week = mask.iter().filter(|&&w| !w).count() as i64;
    if work_per_week == 0 {
        return CellValue::Error(ExcelError::Value);
    }

    // Fast-forward full weeks where no holidays sit in the jump interval.
    let mut sorted_hols: Vec<i64> = holidays
        .iter()
        .copied()
        .filter(|&h| !is_weekend_serial(h, &mask, false).unwrap_or(true))
        .collect();
    sorted_hols.sort_unstable();

    while rem > work_per_week * 2 {
        let weeks = (rem - work_per_week) / work_per_week;
        let next_opt = weeks
            .checked_mul(7)
            .and_then(|d| d.checked_mul(step))
            .and_then(|j| cur.checked_add(j));
        let Some(next) = next_opt else {
            return CellValue::Error(ExcelError::Num);
        };
        if next < 0 || next > max_serial_1900 {
            return CellValue::Error(ExcelError::Num);
        }
        let (lo, hi) = if step > 0 {
            (cur + 1, next)
        } else {
            (next, cur - 1)
        };
        let hol_in_span = sorted_hols
            .partition_point(|&h| h <= hi)
            .saturating_sub(sorted_hols.partition_point(|&h| h < lo))
            as i64;
        let consumed = weeks
            .checked_mul(work_per_week)
            .and_then(|w| w.checked_sub(hol_in_span))
            .unwrap_or(0);
        rem -= consumed;
        cur = next;
    }

    while rem > 0 {
        cur = match cur.checked_add(step) {
            Some(c) if c >= 0 && c <= max_serial_1900 => c,
            _ => return CellValue::Error(ExcelError::Num),
        };
        let is_wknd = match is_weekend_serial(cur, &mask, false) {
            Ok(w) => w,
            Err(e) => return CellValue::Error(e),
        };
        if !is_wknd && !holidays.contains(&cur) {
            rem -= 1;
        }
    }
    finish_workday(cur)
}

fn fn_yearfrac(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let date_1904 = ctx.date_1904();
    let (v1, s1_is_text) = eval_atp_date_arg(args[0].as_ref(), ctx);
    let s1 = match coerce_to_date_serial(&v1, date_1904) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let (v2, s2_is_text) = eval_atp_date_arg(args[1].as_ref(), ctx);
    let s2 = match coerce_to_date_serial(&v2, date_1904) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let basis = if args.len() == 3 && !ctx.is_arg_omitted(args[2].as_ref()) {
        let ev_b = match args[2].as_ref() {
            Some(e) => eval_expr(e, ctx),
            None => EvalValue::Missing,
        };
        if matches!(ev_b, EvalValue::Missing) {
            0
        } else {
            let b_val = super::eval::eval_value_to_scalar(ev_b, ctx);
            if matches!(b_val, CellValue::Bool(_)) {
                return CellValue::Error(ExcelError::Value);
            }
            let raw_b = match coerce_to_number_in_epoch(&b_val, ctx.date_1904()) {
                Ok(v) => v,
                Err(e) => return CellValue::Error(e),
            };
            if !raw_b.is_finite() || raw_b < 0.0 || raw_b >= 5.0 {
                return CellValue::Error(ExcelError::Num);
            }
            raw_b.trunc() as i64
        }
    } else {
        0
    };
    match super::excel_formula_xll_calc::excel_yearfrac_with_text(
        s1, s2, basis, date_1904, s1_is_text, s2_is_text,
    ) {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(e) => CellValue::Error(match e {
            super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
            super::excel_formula_xll_calc::CalcError::Value => ExcelError::Value,
            super::excel_formula_xll_calc::CalcError::Ref => ExcelError::Ref,
            super::excel_formula_xll_calc::CalcError::Name => ExcelError::Name,
            super::excel_formula_xll_calc::CalcError::Na => ExcelError::Na,
            _ => ExcelError::Num,
        }),
    }
}

// ============================================================================
// Information Functions (13 remaining)
// ============================================================================

fn section_has_literal_parens(sec: &crate::format::parser::FormatSection) -> bool {
    sec.has_lotus_open_paren
}

/// Exact Safe Rust port of `EXCEL.EXE 20468` `CELL("format")` (`0x01969905`, `0x005b8802`,
/// `0x00e05b80`, `0x008448fb`, `0x0055abe2`, `0x005ed7c9`, `0x005edc5e`, `0x00624dc7`,
/// `ev_7a06120e8e195c0bc2d6498a65f1931e8b55ab0257551ceadbd9c0d8229047d5`,
/// `ev_9973c508b598d760ac3897ddffdab73223e0153a431d05999f4a78f00021c996`,
/// `ev_8966a9980e7cbc4e4f59d08e11607d8372803bbef10d2ff44eebd75ae3460015`,
/// `ev_58898b30f078f236b20c22d73fb9421e649d7258b460981c5b520d03569d1c20`,
/// `ev_5bde4f4ad7042082ddd9070b331cd08fe7de7b4a924c7f4b2ba54b512a96bd80`,
/// `ev_4c8e26d26874f903519629e073dee38378bb42809e6c6051a038d5ae7c990bc5`,
/// `ev_220f049998b9a581a4dcc5668148f37cfa20e665bff8bccd55399fa2856c2fb3`,
/// `ev_e8fe43a48679582565fcf30c9a2d834bd7a2d7571efabf7a131b6c72a1fd5a6e`):
/// maps `sec0` to its Lotus base code (classifying `D1..D5` from sequential date-unit slots,
/// distinguishing unbracketed/quoted `$` `C{dec}` from bracketed `[$...]`/`\$`), stops scientific
/// decimal counting at `FormatToken::Exponent`, and appends `"-"` when `[format_info + 0x87e]`
/// bit 1 (`has_color`) is set, followed by `"()"` when bit 2 (`has_lotus_open_paren` on section 0) is set.
fn map_excel_cell_format(num_fmt: &str) -> String {
    use crate::format::parser::{FormatToken, SectionKind};

    let trimmed = num_fmt.trim();
    if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("general") {
        return "G".to_string();
    }
    let Ok(parsed) = crate::format::parser::parse_format(num_fmt) else {
        return "G".to_string();
    };
    let Some(sec0) = parsed.sections.first() else {
        return "G".to_string();
    };
    let has_color = parsed.sections.len() >= 2
        && (parsed.sections[0].color_rgb.is_some() || parsed.sections[1].color_rgb.is_some());
    let has_parens = section_has_literal_parens(sec0);
    let base = match sec0.kind {
        SectionKind::General | SectionKind::Empty | SectionKind::TextOnly => "G".to_string(),
        SectionKind::DateTime => {
            if sec0.tokens.iter().any(|t| {
                matches!(
                    t,
                    FormatToken::ElapsedHours { .. }
                        | FormatToken::ElapsedMinutes { .. }
                        | FormatToken::ElapsedSeconds { .. }
                )
            }) {
                "G".to_string()
            } else {
                let is_min = crate::format::eval::resolve_m_tokens(&sec0.tokens);
                let mut date_units: Vec<u8> = Vec::new();
                // P48-T13 & P49-T11 (`EXCEL.EXE 20468` `0x00615101..0x00615375`, `0x006155c2`,
                // `ev_ea832029ee271d6c02ff5d9b1d0456ed1f684e34a63e2340f1473ee9bebdbd46`,
                // `ev_e8e6bc9faf52325353e544f03276676b60c3b370f7e58e6bc3baaf4f8dc01bef`,
                // `ev_058f21dac42bd37cd7877eeaa154477eaa9c9e63ead395e1e572c58392058285`):
                // Both `B1` (`0x30`) and `[$-XXXX]` / `[$curr-XXXX]` (`0x5e`, emitted as
                // `FormatToken::LocaleSlot` at its exact token position) dispatch to case 9 (`0x0061534f`),
                // each occupying 1 `D`-slot (`"[$-409]dd/mm/yyyy" -> "G"`, `"[$-409]mm/dd/yyyy" -> "D2"`,
                // `"[$-409]mmm-yy" -> "D1"`, `"mmm-[$-409]yy" -> "D4"`, `"[$-409]B1mmm-yy" -> "G"`,
                // `"[$-409]B2mmm-yy" -> "D1"`), while `B2` (`0x31`) occupies 0 slots.
                // P49-T11, P50-T09 & P51-T10: Unified 4-slot positional classifier (`EXCEL.EXE
                // 20468` `0x0061534f`,
                // `ev_e8e6bc9faf52325353e544f03276676b60c3b370f7e58e6bc3baaf4f8dc01bef`): `B1`,
                // `[$-XXXX]` (`LocaleSlot`), date units (`D`/`M`/`Y`/`E`), time units (`h`/`m`/`s`),
                // and `AM/PM` (`A`) append into the same positional slot buffer. Lone `h`/`hh`/
                // `h AM/PM`/`h:ss` classify as `"G"`, and `[$-XXXX]` before `AM/PM` sits in the
                // slot ahead of `A` (`h:mm[$-409] AM/PM -> D9`, `h:mm:ss[$-409] AM/PM -> D8`).
                if sec0.calendar_prefix == Some(crate::format::parser::CalendarPrefix::GregorianB1)
                    || sec0.post_locale_b_digit == Some(b'1')
                {
                    date_units.push(b'D');
                }
                for (idx, tok) in sec0.tokens.iter().enumerate() {
                    match tok {
                        FormatToken::LocaleSlot => {
                            date_units.push(b'D');
                        }
                        FormatToken::DateYear { .. } | FormatToken::DateBuddhistYear { .. } => {
                            date_units.push(b'Y');
                        }
                        FormatToken::DateEraYear { .. } | FormatToken::DateEra { .. } => {
                            date_units.push(b'E');
                        }
                        FormatToken::DateMonthOrMin { count } => {
                            if *count >= 3 || !is_min[idx] {
                                date_units.push(b'M');
                            } else {
                                date_units.push(b'm');
                            }
                        }
                        FormatToken::DateDay { .. } => {
                            date_units.push(b'D');
                        }
                        FormatToken::DateHour { .. } => {
                            date_units.push(b'h');
                        }
                        FormatToken::DateSecond { .. } => {
                            date_units.push(b's');
                        }
                        FormatToken::AmPm { .. } => {
                            date_units.push(b'A');
                        }
                        _ => {}
                    }
                }
                let code = match (
                    date_units.first().copied(),
                    date_units.get(1).copied(),
                    date_units.get(2).copied(),
                    date_units.get(3).copied(),
                ) {
                    (Some(b'D'), Some(b'M'), Some(b'Y'), _) => "D1",
                    (Some(b'D'), Some(b'M'), _, _) => "D2",
                    (Some(b'M'), Some(b'Y'), _, _) => "D3",
                    (Some(b'M'), Some(b'D'), Some(b'Y'), _) => "D4",
                    (Some(b'M'), Some(b'D'), _, _) => "D5",
                    (Some(b'h'), Some(b'm'), Some(b's'), Some(b'A')) => "D6",
                    (Some(b'h'), Some(b'm'), Some(b's'), _) => "D8",
                    (Some(b'h'), Some(b'm'), Some(b'A'), _) => "D7",
                    (Some(b'h'), Some(b'm'), _, _) => "D9",
                    _ => "G",
                };
                code.to_string()
            }
        }
        SectionKind::Number => {
            // P46-T05 (`EXCEL.EXE 20468` `0x0056a426`, `0x005b8802`, `0x0053a4d0`, `0x0053a6d0`,
            // `ev_c8d1a5ffd3ef076662c463d7e4a7fa2951e2a7eff88457f4da617d2439b8dee2`,
            // `ev_3295f5bd7a9fc2ba024af8e9a6e2c1a5fc1b356702ad244f23f5686a0ea174af`):
            // Lotus numeric code precedence is strictly `has_dollar (C{dec}) > has_exp (S{dec}) >
            // has_slash ("G") > has_percent (P{dec}) > has_grouping_comma (,{dec}) > F{dec}`, where
            // currency+fraction (`"$# ?/?" -> "C1"`, `"$# ??/?" -> "C2"`) uses the fraction numerator
            // digit-placeholder count when no decimal point is present.
            let is_digit = |t: &FormatToken| {
                matches!(
                    t,
                    FormatToken::DigitZero | FormatToken::DigitHash | FormatToken::DigitQuestion
                )
            };
            let slash_pos = sec0
                .tokens
                .iter()
                .position(|t| matches!(t, FormatToken::Slash));
            let dot_pos = sec0
                .tokens
                .iter()
                .position(|t| matches!(t, FormatToken::DecimalPoint));
            let dec = match dot_pos {
                Some(dp) => sec0.tokens[dp + 1..]
                    .iter()
                    .take_while(|t| !matches!(t, FormatToken::Exponent { .. }))
                    .filter(|t| is_digit(t))
                    .count(),
                None => match slash_pos {
                    Some(sp) => {
                        let pre = &sec0.tokens[..sp];
                        match pre.iter().rposition(is_digit) {
                            Some(end) => {
                                pre[..=end].iter().rev().take_while(|t| is_digit(t)).count()
                            }
                            None => 0,
                        }
                    }
                    None => 0,
                },
            };
            let int_slice = match dot_pos {
                Some(dp) => &sec0.tokens[..dp],
                None => sec0.tokens.as_slice(),
            };
            let mut saw_digit = false;
            let mut has_grouping_comma = false;
            for (idx, tok) in int_slice.iter().enumerate() {
                if is_digit(tok) {
                    saw_digit = true;
                } else if matches!(tok, FormatToken::GroupingOrScaleComma)
                    && saw_digit
                    && int_slice[idx + 1..].iter().any(is_digit)
                {
                    has_grouping_comma = true;
                }
            }
            let has_percent = sec0
                .tokens
                .iter()
                .any(|t| matches!(t, FormatToken::Percent));
            let has_exp = sec0
                .tokens
                .iter()
                .any(|t| matches!(t, FormatToken::Exponent { .. }));
            let has_dollar = sec0.has_lotus_currency;
            if has_dollar {
                format!("C{dec}")
            } else if has_exp {
                format!("S{dec}")
            } else if slash_pos.is_some() {
                "G".to_string()
            } else if has_percent {
                format!("P{dec}")
            } else if has_grouping_comma {
                format!(",{dec}")
            } else {
                format!("F{dec}")
            }
        }
    };
    let mut out = base;
    if has_color {
        out.push('-');
    }
    if has_parens {
        out.push_str("()");
    }
    out
}

/// Exact Safe Rust port of `EXCEL.EXE 20468` `CELL("color")` (`0x019695aa`, `0x0196967e`,
/// `ev_3a2234914c860768d57bda46b5ce1491bb6a5b3b26c2a8ed10fae0bf074d5c53`):
/// `[format_info + 0x87e]` bit 1 is set iff the parsed format has `>= 2` sections and either
/// section 0 or section 1 carries a color specification.
fn map_excel_cell_color(num_fmt: &str) -> bool {
    if num_fmt.trim().is_empty() {
        return false;
    }
    let Ok(parsed) = crate::format::parser::parse_format(num_fmt) else {
        return false;
    };
    parsed.sections.len() >= 2
        && (parsed.sections[0].color_rgb.is_some() || parsed.sections[1].color_rgb.is_some())
}

fn map_excel_cell_parens(num_fmt: &str) -> bool {
    if num_fmt.trim().is_empty() {
        return false;
    }
    let Ok(parsed) = crate::format::parser::parse_format(num_fmt) else {
        return false;
    };
    parsed
        .sections
        .first()
        .is_some_and(section_has_literal_parens)
}

fn estimate_calibri11_num_px(formatted: &str) -> f64 {
    // P55-T11 & P59-T09: On Windows, measure rendered Calibri 11pt (+ Office 16 script-fallback
    // faces) pixel width via Win32 GDI `GetTextExtentPoint32W` and apply Excel 16's 5px cell
    // margin + `cx / 28` (`floor(cx / (4 * MDW))`, exact to 0px on Calibri/Arabic/Indic/Khmer
    // AutoFit columns) so Latin, Indic, SE Asian, Georgian, Ethiopic, Arabic, Thai, Japanese,
    // Hebrew, and `[$-F800]`/`[$-F400]` match `CELL("width")` 1:1.
    if let Some(cx) = crate::win_locale::measure_calibri11_text_px(formatted) {
        return (cx + 5 + cx / 28) as f64;
    }
    let mut px: u32 = 8;
    for ch in formatted.chars() {
        px += match ch {
            '0'..='9' | '+' | '$' | 'E' | 'e' => 7,
            '.' | ',' | ':' | '/' => 4,
            '(' | ')' => 5,
            ' ' => 3,
            '-' => 6,
            '%' => 10,
            'P' | 'p' => 8,
            'A' | 'a' => 9,
            'M' | 'm' => 11,
            _ => 7,
        };
    }
    px as f64
}

fn format_excel_cell_filename(raw_path: &str, sheet_name: &str) -> String {
    let p = std::path::Path::new(raw_path);
    let Some(file_name) = p
        .file_name()
        .and_then(|s| s.to_str())
        .filter(|s| !s.is_empty())
    else {
        return String::new();
    };
    match p
        .parent()
        .and_then(|par| par.to_str())
        .filter(|s| !s.is_empty())
    {
        Some(dir) => {
            let dir_clean = dir.trim_end_matches(['\\', '/']);
            if dir.ends_with(['\\', '/']) && dir_clean.ends_with(':') {
                format!("{dir}[{file_name}]{sheet_name}")
            } else if dir == "/" {
                format!("/[{file_name}]{sheet_name}")
            } else {
                let sep = if dir.contains('/') && !dir.contains('\\') {
                    '/'
                } else {
                    '\\'
                };
                format!("{dir_clean}{sep}[{file_name}]{sheet_name}")
            }
        }
        None => format!("[{file_name}]{sheet_name}"),
    }
}

/// Exact Safe Rust port of `EXCEL.EXE 20468` `IsValidUnquotedIdent` (`0x0082275b`,
/// `0x00823b2d`, `0x00823ef4`,
/// `ev_effecf83bcc6f44dc07cbd70e4ea63ba0dc09944f2bef074fef2c60cd944a4dc`,
/// `ev_6fa1de016b78ca5154519d2cc1a92903842f3bbf7967cf1523e7a4b2050bb5ce`,
/// `ev_8e62585c4092f9429cb8ecccf957559a8fb7a9481f2d31e4f25693e306eace26`) called by
/// `FQuoteSheetBookName` (`0x007f93d2..=0x007f96a0`, `0x019d7cda`, `0x00ee42a0`,
/// `ev_4ff1ae5b7171275a067fc517a1f8a5bff09761835c8307f9133c343b1bb6e701`,
/// `ev_671647894e7e9c55505d0765994541993826c15f6a90ab253cf2ca6422d4983a`,
/// Exact Safe Rust port of `EXCEL.EXE 20468` `IsValidUnquotedIdent` (`0x0082275b(0, 0, 1, 0)`
/// -> `0x00823b2d..=0x00823edd`, `0x00823ef4`, `0x0084ef8f`, `0x00b5822a`, `0x00b582b4`,
/// P45-T08 (`EXCEL.EXE 20468` `0x00823d0d`, `0x00b5822a`, `0x00b582b4`,
/// `ev_3fb5e2f79efa506454a6ca43f5c8264b18be077e26014e4c735ac95851bb4f01`,
/// `ev_4048641e584c1fa03e2fe55d034430bef291aab13b057b52f3e8fd9e2df742e1`,
/// `ev_faf98b3ce1facbca26082aa06f310d48ca000914daaf81e6e5630d7eb1b4874d`):
/// `FQuoteSheetBookName` (`0x007f93d2`) calls `0x00823d0d` with `flags = 0` (disabling A1/R1C1
/// cell-ref collision checks and accepting `TRUE`/`FALSE`), sharing the exact 63,487-codepoint
/// BMP identifier table (`ADDRESS_BMP_REJ_START` / `ADDRESS_BMP_REJ_MID`) plus `'\\'` and UTF-16
/// surrogates (`> 0xFFFF`).
fn excel_is_valid_unquoted_ident(s: &str) -> bool {
    super::functions_lookup_text::is_valid_cell_unquoted_ident(s)
}

fn fn_cell(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    // P43-T10 (`EXCEL.EXE 20468` `0x0147feb6..=0x01480066`): exact case-insensitive keyword
    // comparison with NO whitespace trimming (`" ADDRESS "`, `" col"` -> `#VALUE!`).
    let info_type = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s.to_ascii_lowercase(),
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let (sheet_idx, coord, extra_areas) = if args.len() == 2 && args[1].is_some() {
        let areas = match eval_arg_ref(args[1].as_ref(), ctx) {
            Ok(a) if !a.is_empty() => a,
            Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        // P56-T04 (`EXCEL.EXE 20468` `0x02cc9ebc`, `0x02cd1bb4`, `0x0147e760`):
        // Missing single-sheet `Ref` (`sheet_indices.is_empty()`) returns `#N/A` in `CELL(...)`
        // (checked before keyword validation), while 3D / multi-sheet unions return `#VALUE!`.
        if areas.iter().any(|a| a.sheet_indices.is_empty()) {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Na));
        }
        if areas.iter().any(|a| a.sheet_indices.len() != 1) {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        let s0 = areas[0].sheet_indices[0];
        if areas.iter().any(|a| a.sheet_indices[0] != s0) {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        let c0 = CellCoord {
            row: areas[0].min_row,
            col: areas[0].min_col,
        };
        let rest: Vec<(u32, u32, u16, u16)> = areas[1..]
            .iter()
            .map(|a| (a.min_row, a.max_row, a.min_col, a.max_col))
            .collect();
        (s0, c0, rest)
    } else {
        (ctx.origin_sheet_idx, ctx.origin_coord, Vec::new())
    };
    let format_extra_areas = |base: String| -> String {
        if extra_areas.is_empty() {
            return base;
        }
        let mut out = base;
        for &(r0, r1, c0, c1) in &extra_areas {
            out.push(',');
            out.push_str(&format!("${}${}", col_to_letters(c0), r0 + 1));
            if r0 != r1 || c0 != c1 {
                out.push_str(&format!(":${}${}", col_to_letters(c1), r1 + 1));
            }
        }
        out
    };

    let ws = ctx.wb.sheet_by_index(sheet_idx);
    let is_self_formula = sheet_idx == ctx.origin_sheet_idx
        && coord == ctx.origin_coord
        && ws.get_record(coord).is_some_and(|r| r.formula.is_some());
    let val = if matches!(info_type.as_str(), "contents" | "type" | "prefix") {
        // P43-T11 (`EXCEL.EXE 20468` `0x014807fb` & `0x01480cfb`): in-progress formula flag
        // `0x20000000` resolves self-reference as numeric `0.0` (`contents=0`, `type="v"`, `prefix=""`).
        if is_self_formula {
            CellValue::Number(0.0)
        } else {
            ctx.get_cell_value(sheet_idx, coord.row, coord.col)
        }
    } else {
        CellValue::Empty
    };
    let sid = ws.effective_style_id(coord);
    let style = ctx.wb.styles().get(sid);

    if info_type == "width" {
        let (chars, is_default) = match ws.get_col_width_override(coord.col) {
            Ok(Some(px)) => (((px - 5.0) / 7.0).max(0.0).round(), false),
            _ => {
                let mut max_px = 64.0_f64;
                let d1904 = ctx.date_1904();
                let _ =
                    ws.visit_range_non_empty(0, MAX_ROWS - 1, coord.col, coord.col, |rc, rec| {
                        let c_sid = ws.effective_style_id(rc);
                        let fmt = &ctx.wb.styles().get(c_sid).num_format;
                        if !fmt.is_empty() && !fmt.trim().eq_ignore_ascii_case("general") {
                            let cv = if rec.formula.is_some() {
                                if sheet_idx == ctx.origin_sheet_idx && rc == ctx.origin_coord {
                                    CellValue::Empty
                                } else {
                                    ctx.get_cell_value(sheet_idx, rc.row, rc.col)
                                }
                            } else {
                                ctx.wb.resolve_value(&rec.value)
                            };
                            if matches!(cv, CellValue::Number(_)) {
                                if let Ok(rendered) =
                                    crate::format::format_cell_value(&cv, fmt, 0, d1904)
                                {
                                    if !rendered.text.starts_with('#') {
                                        let est = estimate_calibri11_num_px(&rendered.text);
                                        if est > max_px {
                                            max_px = est;
                                        }
                                    }
                                }
                            }
                        }
                        std::ops::ControlFlow::<()>::Continue(())
                    });
                if max_px > 65.0 {
                    (((max_px - 5.0) / 7.0).max(0.0).round(), false)
                } else {
                    (8.0, true)
                }
            }
        };
        return EvalValue::Array(vec![vec![
            CellValue::Number(chars),
            CellValue::Bool(is_default),
        ]]);
    }

    EvalValue::Scalar(match info_type.as_str() {
        "address" => {
            let addr = format!("${}${}", col_to_letters(coord.col), coord.row + 1);
            let base = if sheet_idx == ctx.origin_sheet_idx {
                addr
            } else {
                // P45-T09 & P46-T07 (`EXCEL.EXE 20468` `0x0147feb6`, `0x0148039b`, `0x007f93d2`,
                // `ev_faf98b3ce1facbca26082aa06f310d48ca000914daaf81e6e5630d7eb1b4874d`,
                // `ev_c049900a98478351e1c11250b5ab0fba9aafc657296284ebf8db05cadbf46557`,
                // `ev_1d2839f4268f8e77dc1c7bb968461bdc41eed2a9514fdaa24dd437e2fd60d8c9`):
                // Uses active workbook display title (`wb.Name`, defaulting to host `vi-VN`
                // `"Sổ làm việc1"` when unsaved while `CELL("filename")` remains `""`), and checks
                // `[book]` with continuation identifier rules (`is_valid_cell_unquoted_book`, allowing
                // leading digits like `[46plain_book.xlsx]Sheet2!$A$1`) while `sheet_name` requires a
                // valid start character (`excel_is_valid_unquoted_ident`).
                let book = ctx.wb.workbook_display_title();
                let sheet_name = ws.name();
                if super::functions_lookup_text::is_valid_cell_unquoted_book(&book)
                    && excel_is_valid_unquoted_ident(sheet_name)
                {
                    format!("[{book}]{sheet_name}!{addr}")
                } else {
                    let escaped_book = book.replace('\'', "''");
                    let escaped_sheet = sheet_name.replace('\'', "''");
                    format!("'[{escaped_book}]{escaped_sheet}'!{addr}")
                }
            };
            CellValue::Text(format_extra_areas(base))
        }
        "col" => CellValue::Number((coord.col + 1) as f64),
        "row" => CellValue::Number((coord.row + 1) as f64),
        // P50-T09: `CELL("contents", blank)` preserves `CellValue::Empty` so string concatenation
        // (`CELL("contents", A6)&"|p50"`) yields `"|p50"`, while top-level `apply_top_level_result`
        // still displays bare `=CELL("contents", A6)` as `0.0`.
        "contents" => val,
        "type" => match val {
            CellValue::Empty => CellValue::Text("b".into()),
            CellValue::Text(_) => CellValue::Text("l".into()),
            _ => CellValue::Text("v".into()),
        },
        "filename" => CellValue::Text(
            ctx.wb
                .source_path()
                .map(|raw| format_excel_cell_filename(&raw, ws.name()))
                .unwrap_or_default(),
        ),
        "format" => CellValue::Text(map_excel_cell_format(&style.num_format)),
        "color" => CellValue::Number(if map_excel_cell_color(&style.num_format) {
            1.0
        } else {
            0.0
        }),
        "parentheses" => CellValue::Number(if map_excel_cell_parens(&style.num_format) {
            1.0
        } else {
            0.0
        }),
        "prefix" => {
            if !matches!(&val, CellValue::Text(s) if !s.is_empty()) {
                CellValue::Text(String::new())
            } else {
                let p = match style.alignment.horizontal {
                    HorizontalAlign::Right => "\"",
                    HorizontalAlign::Center | HorizontalAlign::CenterAcrossSelection => "^",
                    HorizontalAlign::Fill => "\\",
                    _ => "'",
                };
                CellValue::Text(p.to_string())
            }
        }
        "protect" => CellValue::Number(if style.protection.locked { 1.0 } else { 0.0 }),
        "coord" => CellValue::Text(format_extra_areas(format!(
            "$A:${}${}",
            col_to_letters(coord.col),
            coord.row + 1
        ))),
        _ => CellValue::Error(ExcelError::Value),
    })
}

fn fn_error_type(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match eval_arg_scalar(args[0].as_ref(), ctx) {
        CellValue::Error(ExcelError::Null) => CellValue::Number(1.0),
        CellValue::Error(ExcelError::Div0) => CellValue::Number(2.0),
        CellValue::Error(ExcelError::Value) => CellValue::Number(3.0),
        CellValue::Error(ExcelError::Ref) => CellValue::Number(4.0),
        CellValue::Error(ExcelError::Name) => CellValue::Number(5.0),
        CellValue::Error(ExcelError::Num) => CellValue::Number(6.0),
        CellValue::Error(ExcelError::Na) => CellValue::Number(7.0),
        CellValue::Error(ExcelError::Spill) => CellValue::Number(9.0),
        CellValue::Error(ExcelError::Calc) => CellValue::Number(14.0),
        CellValue::Text(ref s)
            if super::excel_formula_xll_calc::excel_str_to_utf16(s).len() > 255 =>
        {
            CellValue::Number(3.0)
        }
        _ => CellValue::Error(ExcelError::Na),
    }
}

fn fn_fieldvalue(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    if let CellValue::Error(e) = eval_arg_scalar(args[0].as_ref(), ctx) {
        return CellValue::Error(e);
    }
    if let CellValue::Error(e) = eval_arg_scalar(args[1].as_ref(), ctx) {
        return CellValue::Error(e);
    }
    CellValue::Error(ExcelError::Value)
}

fn fn_info(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    // P43-T10 (`EXCEL.EXE 20468` `0x01481029`): exact case-insensitive keyword comparison with NO trim.
    let key = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s.to_ascii_lowercase(),
        Err(e) => return CellValue::Error(e),
    };
    match key.as_str() {
        "system" => CellValue::Text("pcdos".into()),
        // P44-T08: `EXCEL.EXE 20468` `0x019675cc`, `0x01967669`, `.rdata 0x02f389e8`
        // (`ev_2262118aaa65656eb363355645ea412a0806e6d73dd0109cf7d2367c1b6be214`,
        // `ev_a861bdb14ef2cf14799c97ba53c3b6b1beefba43691f332b711684264c51e773`):
        // PE32 `EXCEL.EXE` appends hardcoded `" (32-bit)"` + `" NT 10.00"`.
        "osversion" => CellValue::Text("Windows (32-bit) NT 10.00".into()),
        "release" => CellValue::Text("16.0".into()),
        // P44-T09: `EXCEL.EXE 20468` `0x01967716`
        // (`ev_4d89dc815719a5ea1b8ae9843ea9edab19cdb0d06f35d20c147b70df332a3789`):
        // host Office 16 UI resource string (`vi-VN` NFD `"Thu\u{0309} c\u{00f4}ng"` / `"T\u{01b0}\u{0323} \u{0111}\u{00f4}\u{0323}ng"`).
        "recalc" => CellValue::Text(match ctx.wb.options().calc_mode {
            CalcMode::Manual => "Thu\u{0309} c\u{00f4}ng".into(),
            CalcMode::Auto | CalcMode::AutoExceptTables => {
                "T\u{01b0}\u{0323} \u{0111}\u{00f4}\u{0323}ng".into()
            }
        }),
        "origin" => CellValue::Text("$A:$A$1".into()),
        "numfile" => CellValue::Number(ctx.wb.sheet_count() as f64),
        // P45-T10 (`EXCEL.EXE 20468` `0x01967920`, `0x019c253d`, `0x005a76d5`,
        // `ev_6c98e1d1c234cbab5da327c5711dc1f6ad163d67eddaf1e4a80501f58166e84c`,
        // `ev_d250e0542382c65aeefb40c6712f65c81cc7aacc084f047b479a8db2c2173264`,
        // `ev_fe93e7f43a4d96730361e08f363410811d346872f22b7313abc7cbfe5dd5ad28`):
        // `0x005a76d5` guarantees a trailing backslash `'\\'` on `INFO("directory")`.
        "directory" => CellValue::Text({
            let mut dir = std::env::current_dir()
                .map(|p| p.display().to_string())
                .unwrap_or_else(|_| "C:\\".to_string());
            if !dir.ends_with('\\') && !dir.ends_with('/') {
                dir.push('\\');
            }
            dir
        }),
        "memavail" | "totmem" | "memused" => CellValue::Error(ExcelError::Na),
        _ => CellValue::Error(ExcelError::Value),
    }
}

fn fn_iserr(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    CellValue::Bool(matches!(val, CellValue::Error(e) if e != ExcelError::Na))
}

fn fn_iseven_odd(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_even: bool) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    if matches!(val, CellValue::Bool(_)) {
        return CellValue::Error(ExcelError::Value);
    }
    let n = match coerce_to_number_in_epoch(&val, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if !n.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let t = n.trunc();
    let rem = (t % 2.0).abs();
    CellValue::Bool(if is_even { rem == 0.0 } else { rem != 0.0 })
}

fn fn_isformula(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let areas = match eval_arg_ref(args[0].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if areas.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    }
    if areas[0].sheet_indices.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Na));
    }
    if areas[0].sheet_indices.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let area = &areas[0];
    let ws = ctx.wb.sheet_by_index(area.sheet_indices[0]);
    if areas.len() > 1 || (area.min_row == area.max_row && area.min_col == area.max_col) {
        let has_f = ws
            .get_record(CellCoord {
                row: area.min_row,
                col: area.min_col,
            })
            .is_some_and(|r| r.formula.is_some());
        return EvalValue::Scalar(CellValue::Bool(has_f));
    }
    let (r0, r1, c0, c1) = super::eval::clipped_area_bounds(area, ctx.wb);
    let rows = (r1 - r0 + 1) as usize;
    let cols = (c1 - c0 + 1) as usize;
    if (rows as u64) * (cols as u64) > super::eval::MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut grid = Vec::with_capacity(rows);
    for r in r0..=r1 {
        let mut row_vec = Vec::with_capacity(cols);
        for c in c0..=c1 {
            let has_f = ws
                .get_record(CellCoord { row: r, col: c })
                .is_some_and(|rec| rec.formula.is_some());
            row_vec.push(CellValue::Bool(has_f));
        }
        grid.push(row_vec);
    }
    EvalValue::Array(grid)
}

fn fn_isnontext(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    CellValue::Bool(!matches!(val, CellValue::Text(_)))
}

fn fn_isthaidigit(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let s = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let ok = !s.is_empty() && s.chars().all(|c| ('\u{0E50}'..='\u{0E59}').contains(&c));
    CellValue::Bool(ok)
}

fn db_header_matches(h: &CellValue, needle_lower: &str) -> bool {
    match h {
        CellValue::Empty | CellValue::Error(_) => false,
        other => coerce_to_text(other)
            .map(|s| s.to_lowercase() == needle_lower)
            .unwrap_or(false),
    }
}

fn n_cell(v: CellValue) -> CellValue {
    match v {
        CellValue::Number(n) => CellValue::Number(normalize_zero(n)),
        CellValue::Bool(b) => CellValue::Number(if b { 1.0 } else { 0.0 }),
        CellValue::Error(e) => CellValue::Error(e),
        CellValue::Text(_) | CellValue::Empty => CellValue::Number(0.0),
    }
}

fn fn_n(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Number(0.0));
    };
    // Excel `N(ref)` reads the top-left cell of `areas[0]` (including multi-area unions) directly
    // without implicit intersection, while `N(array)` maps elementwise across dynamic arrays.
    match eval_expr(expr, ctx) {
        EvalValue::Missing => EvalValue::Scalar(CellValue::Number(0.0)),
        EvalValue::Scalar(v) => EvalValue::Scalar(n_cell(v)),
        EvalValue::Ref(r) => {
            if r.areas.is_empty() || r.areas[0].sheet_indices.is_empty() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if r.areas[0].sheet_indices.len() > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let a = &r.areas[0];
            let v = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
            EvalValue::Scalar(n_cell(v))
        }
        EvalValue::Array(rows) => EvalValue::Array(
            rows.into_iter()
                .map(|r| r.into_iter().map(n_cell).collect())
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
                                n_cell(ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col))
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

fn formulatext_at(ws: &crate::grid::Worksheet, row: u32, col: u16) -> CellValue {
    match ws
        .get_record(CellCoord { row, col })
        .and_then(|rec| rec.formula.as_deref())
    {
        Some(f) => CellValue::Text(super::parser::decompile_r1c1_fallback_to_a1(f, row, col)),
        None => CellValue::Error(ExcelError::Na),
    }
}

/// Exact `Excel_FORMULATEXT` (`0x0147ee0f`, `ev_9096800c7aa13`): returns formula string with leading `=`
/// for single-cell or union-ref `areas[0]`, spills elementwise for multi-cell single-area refs,
/// returns `#N/A` on non-formula cells, and `#VALUE!` on 3D refs.
fn fn_formulatext(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let areas = match eval_arg_ref(args[0].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if areas.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    }
    if areas[0].sheet_indices.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Na));
    }
    if areas[0].sheet_indices.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let area = &areas[0];
    let ws = ctx.wb.sheet_by_index(area.sheet_indices[0]);
    if areas.len() > 1 || (area.min_row == area.max_row && area.min_col == area.max_col) {
        return EvalValue::Scalar(formulatext_at(ws, area.min_row, area.min_col));
    }
    let (r0, r1, c0, c1) = super::eval::clipped_area_bounds(area, ctx.wb);
    let rows = (r1 - r0 + 1) as usize;
    let cols = (c1 - c0 + 1) as usize;
    if (rows as u64) * (cols as u64) > super::eval::MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut grid = Vec::with_capacity(rows);
    for r in r0..=r1 {
        let mut row_vec = Vec::with_capacity(cols);
        for c in c0..=c1 {
            row_vec.push(formulatext_at(ws, r, c));
        }
        grid.push(row_vec);
    }
    EvalValue::Array(grid)
}

/// Exact `Excel_SHEET` (`0x0148275b`, `ev_dd740adfbba3a`): 1-based sheet index for omitted arg
/// (formula sheet), reference (first sheet of `areas[0]`, including 3D/union/error cells), or
/// case-insensitive sheet name string (`#N/A` on unknown/empty/numeric inputs).
fn fn_sheet(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() > 1 {
        return CellValue::Error(ExcelError::Value);
    }
    if args.is_empty() || args[0].is_none() {
        return CellValue::Number((ctx.origin_sheet_idx + 1) as f64);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Number((ctx.origin_sheet_idx + 1) as f64);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Number((ctx.origin_sheet_idx + 1) as f64),
        EvalValue::Ref(r) => {
            if r.areas.is_empty() {
                CellValue::Error(ExcelError::Ref)
            } else if r.areas[0].sheet_indices.is_empty() {
                CellValue::Error(ExcelError::Na)
            } else {
                CellValue::Number((r.areas[0].sheet_indices[0] + 1) as f64)
            }
        }
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
            if super::eval::missing_single_sheet_ref_bounds(expr, ctx).is_some() =>
        {
            CellValue::Error(ExcelError::Na)
        }
        EvalValue::Scalar(CellValue::Error(e)) => CellValue::Error(e),
        EvalValue::Scalar(CellValue::Text(s)) => {
            if s.is_empty() {
                CellValue::Error(ExcelError::Na)
            } else if let Some(idx) = ctx.wb.sheet_index(&s) {
                CellValue::Number((idx + 1) as f64)
            } else {
                CellValue::Error(ExcelError::Na)
            }
        }
        EvalValue::Scalar(_)
        | EvalValue::Array(_)
        | EvalValue::RefArray { .. }
        | EvalValue::Lambda(_) => CellValue::Error(ExcelError::Na),
    }
}

/// Exact `Excel_SHEETS` (`0x0148298b`, `ev_4d6b40e722f46`): total sheet count when omitted,
/// distinct sheet count for references (1 for single-sheet/union/error refs, span for 3D refs),
/// `#N/A` for non-ref scalar/text/number values.
fn fn_sheets(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() > 1 {
        return CellValue::Error(ExcelError::Value);
    }
    if args.is_empty() || args[0].is_none() {
        return CellValue::Number(ctx.wb.sheet_count() as f64);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Number(ctx.wb.sheet_count() as f64);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Number(ctx.wb.sheet_count() as f64),
        EvalValue::Ref(r) => {
            if r.areas.is_empty() {
                return CellValue::Error(ExcelError::Ref);
            }
            if r.areas[0].sheet_indices.is_empty() {
                return CellValue::Error(ExcelError::Na);
            }
            let mut uniq: BTreeSet<usize> = BTreeSet::new();
            for a in &r.areas {
                for &si in &a.sheet_indices {
                    uniq.insert(si);
                }
            }
            CellValue::Number(uniq.len() as f64)
        }
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
            if super::eval::missing_single_sheet_ref_bounds(expr, ctx).is_some() =>
        {
            CellValue::Error(ExcelError::Na)
        }
        EvalValue::Scalar(CellValue::Error(e)) => CellValue::Error(e),
        EvalValue::Scalar(_)
        | EvalValue::Array(_)
        | EvalValue::RefArray { .. }
        | EvalValue::Lambda(_) => CellValue::Error(ExcelError::Na),
    }
}

fn fn_type(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Number(1.0);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Number(1.0),
        EvalValue::Array(_) | EvalValue::RefArray { .. } => CellValue::Number(64.0),
        EvalValue::Lambda(_) => CellValue::Number(128.0),
        EvalValue::Ref(r) => {
            if r.areas.is_empty() {
                CellValue::Error(ExcelError::Ref)
            } else if r.areas.len() > 1 || r.areas[0].sheet_indices.len() > 1 {
                // Multi-area union and 3D references evaluate to an error value (`#VALUE!`),
                // so Excel `TYPE` reports type code `16`.
                CellValue::Number(16.0)
            } else if r.areas[0].min_row != r.areas[0].max_row
                || r.areas[0].min_col != r.areas[0].max_col
            {
                CellValue::Number(64.0)
            } else if r.areas[0].sheet_indices.is_empty() {
                // Single-cell missing-sheet reference evaluates to `#REF!` (error type code 16).
                CellValue::Number(16.0)
            } else {
                let a = &r.areas[0];
                let v = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                scalar_type_code(&v)
            }
        }
        EvalValue::Scalar(v) => scalar_type_code(&v),
    }
}

fn scalar_type_code(v: &CellValue) -> CellValue {
    CellValue::Number(match v {
        CellValue::Number(_) | CellValue::Empty => 1.0,
        CellValue::Text(_) => 2.0,
        CellValue::Bool(_) => 4.0,
        CellValue::Error(_) => 16.0,
    })
}

// ============================================================================
// Web Functions (3): ENCODEURL, FILTERXML, WEBSERVICE
// ============================================================================

fn fn_encodeurl(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    let mut out = String::with_capacity(units.len());
    let mut utf8_buf = [0u8; 4];
    let mut i = 0usize;
    while i < units.len() {
        let u = units[i];
        let ch = if (0xD800..=0xDBFF).contains(&u) {
            if i + 1 >= units.len() {
                return CellValue::Error(ExcelError::Value);
            }
            let lo = units[i + 1];
            if !(0xDC00..=0xDFFF).contains(&lo) {
                return CellValue::Error(ExcelError::Value);
            }
            let cp = 0x10000 + (((u as u32 - 0xD800) << 10) | (lo as u32 - 0xDC00));
            i += 2;
            match char::from_u32(cp) {
                Some(c) => c,
                None => return CellValue::Error(ExcelError::Value),
            }
        } else if (0xDC00..=0xDFFF).contains(&u) {
            return CellValue::Error(ExcelError::Value);
        } else {
            i += 1;
            match char::from_u32(u as u32) {
                Some(c) => c,
                None => return CellValue::Error(ExcelError::Value),
            }
        };
        for &b in ch.encode_utf8(&mut utf8_buf).as_bytes() {
            if b.is_ascii_alphanumeric() || matches!(b, b'-' | b'_' | b'.') {
                out.push(b as char);
            } else {
                use std::fmt::Write;
                let _ = write!(&mut out, "%{b:02X}");
            }
            if out.len() > 32_766 {
                return CellValue::Error(ExcelError::Value);
            }
        }
    }
    CellValue::Text(out)
}

fn fn_webservice(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let url = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    match ctx.wb.eval_webservice_url(&url) {
        Ok(text) => CellValue::Text(text),
        Err(e) => CellValue::Error(e),
    }
}

#[derive(Debug)]
enum XmlChild {
    Element(XmlNode),
    Text {
        doc_id: usize,
        val: String,
        segments: Vec<(String, bool)>,
        last_was_cdata: bool,
    },
    Comment {
        doc_id: usize,
        val: String,
    },
    Pi {
        doc_id: usize,
        target: String,
        data: String,
    },
}

#[derive(Debug)]
struct XmlNode {
    doc_id: usize,
    end_doc_id: usize,
    name: String,
    ns_uri: String,
    ns_scope: Vec<(String, String)>,
    preserve_space: bool,
    attrs: Vec<(String, String, String)>,
    children: Vec<XmlChild>,
}

impl XmlNode {
    fn push_text(
        &mut self,
        part: String,
        is_cdata: bool,
        has_char_ref: bool,
        next_doc_id: &mut usize,
    ) {
        if part.is_empty() {
            return;
        }
        let preserve = is_cdata || self.preserve_space;
        // P37-T04 + P38-T06: Exact MSXML6 `preserveWhiteSpace = false` DOM construction drops
        // whitespace-only plain-text runs at parse time ONLY when they contain no CDATA, no
        // `xml:space="preserve"`, and no numeric character reference (`&#x20;`, `&#x9;`, etc.).
        // Numeric-entity whitespace runs remain as DOM `NODE_TEXT` segments (spilling separately
        // on `/text()` and counting in `string-length(.)`, while `direct_text()` still trims them).
        if !preserve && !has_char_ref && part.trim_matches([' ', '\t', '\r', '\n']).is_empty() {
            return;
        }
        if let Some(XmlChild::Text {
            val: existing,
            segments,
            last_was_cdata,
            ..
        }) = self.children.last_mut()
        {
            if is_cdata || *last_was_cdata {
                segments.push((part.clone(), preserve));
            } else if let Some((seg, _)) = segments.last_mut() {
                seg.push_str(&part);
            } else {
                segments.push((part.clone(), preserve));
            }
            *last_was_cdata = is_cdata;
            existing.push_str(&part);
            return;
        }
        let doc_id = *next_doc_id;
        *next_doc_id += 1;
        self.children.push(XmlChild::Text {
            doc_id,
            val: part.clone(),
            segments: vec![(part, preserve)],
            last_was_cdata: is_cdata,
        });
    }

    /// Exact MSXML6 / `EXCEL.EXE` `FILTERXML` direct-text extraction (`preserveWhiteSpace = false`):
    /// trims leading/trailing XML whitespace (`SP`/`HT`/`CR`/`LF`) on each non-preserved DOM text
    /// segment independently, while preserving raw whitespace inside CDATA and `xml:space="preserve"`.
    fn direct_text(&self) -> (String, bool) {
        let mut out = String::new();
        let mut any_preserved = false;
        for ch in &self.children {
            if let XmlChild::Text { segments, .. } = ch {
                for (seg, preserve) in segments {
                    if *preserve {
                        out.push_str(seg);
                        if !seg.is_empty() {
                            any_preserved = true;
                        }
                    } else {
                        out.push_str(seg.trim_matches([' ', '\t', '\r', '\n']));
                    }
                }
            }
        }
        (out, any_preserved)
    }

    /// XPath 1.0 `string(.)` descendant text concatenation for predicate evaluation.
    fn full_text(&self) -> String {
        fn collect(node: &XmlNode, out: &mut String) {
            for ch in &node.children {
                match ch {
                    XmlChild::Text { val: t, .. } => out.push_str(t),
                    XmlChild::Element(el) => collect(el, out),
                    XmlChild::Comment { .. } | XmlChild::Pi { .. } => {}
                }
            }
        }
        let mut out = String::new();
        collect(self, &mut out);
        out
    }

    fn child_elements(&self) -> impl Iterator<Item = &XmlNode> {
        self.children.iter().filter_map(|c| match c {
            XmlChild::Element(n) => Some(n),
            XmlChild::Text { .. } | XmlChild::Comment { .. } | XmlChild::Pi { .. } => None,
        })
    }
}

const MAX_XML_DEPTH: usize = 256;

/// W3C XML 1.0 `Char` production: `#x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD] | [#x10000-#x10FFFF]`.
fn is_xml10_char(c: char) -> bool {
    let u = c as u32;
    matches!(u, 0x09 | 0x0A | 0x0D | 0x20..=0xD7FF | 0xE000..=0xFFFD | 0x10000..=0x10FFFF)
}

const XML_NS_URI: &str = "http://www.w3.org/XML/1998/namespace";

/// P36-T11: MSXML6 / `EXCEL.EXE` attribute value decoding.
/// Preserves literal `\t` (`0x09`) and `\n` (`0x0A`), normalizes literal `\r\n` / `\r` to `\n`,
/// resolves predefined and numeric XML 1.0 character references, and rejects `<` or unknown entities.
fn decode_msxml_attr_value(raw: &str) -> Result<String, ExcelError> {
    let bytes = raw.as_bytes();
    let mut out = String::with_capacity(raw.len());
    let mut i = 0usize;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'\r' {
            out.push('\n');
            if bytes.get(i + 1) == Some(&b'\n') {
                i += 2;
            } else {
                i += 1;
            }
            continue;
        }
        if b == b'<' {
            return Err(ExcelError::Value);
        }
        if b == b'&' {
            let rest = raw.get(i + 1..).ok_or(ExcelError::Value)?;
            let semi_rel = rest.find(';').ok_or(ExcelError::Value)?;
            let ent = rest.get(..semi_rel).ok_or(ExcelError::Value)?;
            if let Some(hex) = ent.strip_prefix("#x") {
                if hex.is_empty() || !hex.bytes().all(|c| c.is_ascii_hexdigit()) {
                    return Err(ExcelError::Value);
                }
                let cp = u32::from_str_radix(hex, 16).map_err(|_| ExcelError::Value)?;
                let ch = char::from_u32(cp).ok_or(ExcelError::Value)?;
                if !is_xml10_char(ch) {
                    return Err(ExcelError::Value);
                }
                out.push(ch);
            } else if let Some(dec) = ent.strip_prefix('#') {
                if dec.is_empty() || !dec.bytes().all(|c| c.is_ascii_digit()) {
                    return Err(ExcelError::Value);
                }
                let cp = dec.parse::<u32>().map_err(|_| ExcelError::Value)?;
                let ch = char::from_u32(cp).ok_or(ExcelError::Value)?;
                if !is_xml10_char(ch) {
                    return Err(ExcelError::Value);
                }
                out.push(ch);
            } else if let Some(resolved) = resolve_predefined_entity(ent) {
                out.push_str(resolved);
            } else {
                return Err(ExcelError::Value);
            }
            i += 1 + semi_rel + 1;
            continue;
        }
        let ch = raw
            .get(i..)
            .and_then(|s| s.chars().next())
            .ok_or(ExcelError::Value)?;
        if !is_xml10_char(ch) {
            return Err(ExcelError::Value);
        }
        out.push(ch);
        i += ch.len_utf8();
    }
    Ok(out)
}

/// P36-T11 + P37-T05: Resolves in-scope XML namespaces, element URI, and attribute URIs matching
/// `EXCEL.EXE 0x01484053 -> 0x0131ea40` (`ev_fa06a26f614a6d84bb80280229a577fcb5a2f7795be80aa0af13b3b190cf37f5`):
/// `EXCEL.EXE` deduplicates identical `(prefix, uri)` pairs across the document before populating
/// MSXML6 `SelectionNamespaces`, rejecting only conflicting URIs for the same prefix or default
/// namespace (including `<b xmlns=''>` after non-empty default `xmlns='...'`) with `#VALUE!`.
type ResolvedXmlElemNs = (String, Vec<(String, String)>, Vec<(String, String, String)>);

fn resolve_elem_ns_and_attrs(
    qname: &str,
    raw_attrs: Vec<(String, String)>,
    parent_scope: &[(String, String)],
    global_ns_decls: &mut BTreeMap<String, String>,
) -> Result<ResolvedXmlElemNs, ExcelError> {
    let mut scope: Vec<(String, String)> = parent_scope.to_vec();
    if !scope.iter().any(|(p, _)| p == "xml") {
        scope.push(("xml".to_string(), XML_NS_URI.to_string()));
    }
    let mut plain_attrs: Vec<(String, String)> = Vec::new();
    for (k, v) in raw_attrs {
        if k == "xmlns" {
            if let Some(existing) = global_ns_decls.get("") {
                if existing != &v {
                    return Err(ExcelError::Value);
                }
            } else {
                global_ns_decls.insert(String::new(), v.clone());
            }
            scope.retain(|(p, _)| !p.is_empty());
            if !v.is_empty() {
                scope.push((String::new(), v));
            }
        } else if let Some(prefix) = k.strip_prefix("xmlns:") {
            if prefix.is_empty() || v.is_empty() {
                return Err(ExcelError::Value);
            }
            if let Some(existing) = global_ns_decls.get(prefix) {
                if existing != &v {
                    return Err(ExcelError::Value);
                }
            } else {
                global_ns_decls.insert(prefix.to_string(), v.clone());
            }
            scope.retain(|(p, _)| p != prefix);
            scope.push((prefix.to_string(), v));
        } else {
            plain_attrs.push((k, v));
        }
    }
    let elem_ns = if let Some((pref, _)) = qname.split_once(':') {
        scope
            .iter()
            .find(|(p, _)| p == pref)
            .map(|(_, u)| u.clone())
            .ok_or(ExcelError::Value)?
    } else {
        scope
            .iter()
            .find(|(p, _)| p.is_empty())
            .map(|(_, u)| u.clone())
            .unwrap_or_default()
    };
    let mut attrs = Vec::with_capacity(plain_attrs.len());
    for (k, v) in plain_attrs {
        let attr_ns = if let Some((pref, _)) = k.split_once(':') {
            scope
                .iter()
                .find(|(p, _)| p == pref)
                .map(|(_, u)| u.clone())
                .ok_or(ExcelError::Value)?
        } else {
            String::new()
        };
        attrs.push((k, v, attr_ns));
    }
    Ok((elem_ns, scope, attrs))
}

fn parse_xml_dom(xml: &str) -> Result<XmlNode, ExcelError> {
    if !xml.chars().all(is_xml10_char) {
        return Err(ExcelError::Value);
    }
    // P27-XML-02: XML 1.0 §2.8 forbids leading whitespace before `<?xml` declaration.
    let xml_no_bom = xml.strip_prefix('\u{FEFF}').unwrap_or(xml);
    if !xml_no_bom.starts_with("<?xml")
        && xml_no_bom
            .trim_start_matches([' ', '\t', '\r', '\n'])
            .starts_with("<?xml")
    {
        return Err(ExcelError::Value);
    }
    let mut reader = Reader::from_str(xml_no_bom);
    let mut stack: Vec<XmlNode> = Vec::new();
    // P35-T11: Synthetic XPath 1.0 document root (`doc_id == 0`) preserving document-level
    // prolog and epilog comments/PIs alongside the single root element.
    let mut doc_root = XmlNode {
        doc_id: 0,
        end_doc_id: 0,
        name: String::new(),
        ns_uri: String::new(),
        ns_scope: Vec::new(),
        preserve_space: false,
        attrs: Vec::new(),
        children: Vec::new(),
    };
    let mut global_ns_decls: BTreeMap<String, String> = BTreeMap::new();
    let mut seen_root = false;
    let mut buf = Vec::new();
    let mut next_doc_id: usize = 1;
    let mut seen_any_event = false;
    let mut pending_text = String::new();
    let mut pending_has_char_ref = false;
    let flush_pending_text = |stack: &mut [XmlNode],
                              pending: &mut String,
                              has_char_ref: &mut bool,
                              next_id: &mut usize| {
        let char_ref = std::mem::take(has_char_ref);
        if !pending.is_empty() {
            let txt = std::mem::take(pending);
            if let Some(top) = stack.last_mut() {
                top.push_text(txt, false, char_ref, next_id);
            }
        }
    };

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                flush_pending_text(
                    &mut stack,
                    &mut pending_text,
                    &mut pending_has_char_ref,
                    &mut next_doc_id,
                );
                seen_any_event = true;
                if stack.is_empty() && seen_root {
                    return Err(ExcelError::Value);
                }
                if stack.len() >= MAX_XML_DEPTH {
                    return Err(ExcelError::Value);
                }
                let qname = e.name().as_ref().to_string();
                let mut preserve_space = stack.last().is_some_and(|p| p.preserve_space);
                let mut seen_keys: Vec<String> = Vec::new();
                let mut raw_attrs: Vec<(String, String)> = Vec::new();
                for attr_res in e.attributes() {
                    let attr = attr_res.map_err(|_| ExcelError::Value)?;
                    let k = attr.key.as_ref().to_string();
                    if seen_keys.iter().any(|ek| ek == &k) {
                        return Err(ExcelError::Value);
                    }
                    let v = decode_msxml_attr_value(attr.value.as_ref())?;
                    seen_keys.push(k.clone());
                    if k == "xml:space" {
                        if v == "preserve" {
                            preserve_space = true;
                        } else if v == "default" {
                            preserve_space = false;
                        }
                    }
                    raw_attrs.push((k, v));
                }
                let parent_scope = stack.last().map(|p| p.ns_scope.as_slice()).unwrap_or(&[]);
                let (ns_uri, ns_scope, attrs) = resolve_elem_ns_and_attrs(
                    &qname,
                    raw_attrs,
                    parent_scope,
                    &mut global_ns_decls,
                )?;
                let doc_id = next_doc_id;
                next_doc_id += 1;
                stack.push(XmlNode {
                    doc_id,
                    end_doc_id: doc_id,
                    name: qname,
                    ns_uri,
                    ns_scope,
                    preserve_space,
                    attrs,
                    children: Vec::new(),
                });
            }
            Ok(Event::Empty(e)) => {
                flush_pending_text(
                    &mut stack,
                    &mut pending_text,
                    &mut pending_has_char_ref,
                    &mut next_doc_id,
                );
                seen_any_event = true;
                if stack.is_empty() && seen_root {
                    return Err(ExcelError::Value);
                }
                let qname = e.name().as_ref().to_string();
                let mut preserve_space = stack.last().is_some_and(|p| p.preserve_space);
                let mut seen_keys: Vec<String> = Vec::new();
                let mut raw_attrs: Vec<(String, String)> = Vec::new();
                for attr_res in e.attributes() {
                    let attr = attr_res.map_err(|_| ExcelError::Value)?;
                    let k = attr.key.as_ref().to_string();
                    if seen_keys.iter().any(|ek| ek == &k) {
                        return Err(ExcelError::Value);
                    }
                    let v = decode_msxml_attr_value(attr.value.as_ref())?;
                    seen_keys.push(k.clone());
                    if k == "xml:space" {
                        if v == "preserve" {
                            preserve_space = true;
                        } else if v == "default" {
                            preserve_space = false;
                        }
                    }
                    raw_attrs.push((k, v));
                }
                let parent_scope = stack.last().map(|p| p.ns_scope.as_slice()).unwrap_or(&[]);
                let (ns_uri, ns_scope, attrs) = resolve_elem_ns_and_attrs(
                    &qname,
                    raw_attrs,
                    parent_scope,
                    &mut global_ns_decls,
                )?;
                let doc_id = next_doc_id;
                next_doc_id += 1;
                let node = XmlNode {
                    doc_id,
                    end_doc_id: doc_id,
                    name: qname,
                    ns_uri,
                    ns_scope,
                    preserve_space,
                    attrs,
                    children: Vec::new(),
                };
                if let Some(parent) = stack.last_mut() {
                    parent.children.push(XmlChild::Element(node));
                } else {
                    seen_root = true;
                    doc_root.children.push(XmlChild::Element(node));
                }
            }
            Ok(Event::End(e)) => {
                flush_pending_text(
                    &mut stack,
                    &mut pending_text,
                    &mut pending_has_char_ref,
                    &mut next_doc_id,
                );
                let end_name = e.name().as_ref().to_string();
                let mut node = stack.pop().ok_or(ExcelError::Value)?;
                if node.name != end_name {
                    return Err(ExcelError::Value);
                }
                node.end_doc_id = next_doc_id.saturating_sub(1).max(node.doc_id);
                if let Some(parent) = stack.last_mut() {
                    parent.children.push(XmlChild::Element(node));
                } else if !seen_root {
                    seen_root = true;
                    doc_root.children.push(XmlChild::Element(node));
                } else {
                    return Err(ExcelError::Value);
                }
            }
            Ok(Event::Text(t)) => {
                // P27-XML-02: XML 1.0 §2.4 forbids literal `]]>` inside CharData.
                if t.as_ref().contains("]]>") {
                    return Err(ExcelError::Value);
                }
                let txt = t.xml10_content().to_string();
                if !txt.is_empty() {
                    seen_any_event = true;
                }
                if !stack.is_empty() {
                    pending_text.push_str(&txt);
                } else if !txt
                    .bytes()
                    .all(|b| matches!(b, b' ' | b'\t' | b'\r' | b'\n'))
                {
                    return Err(ExcelError::Value);
                }
            }
            Ok(Event::CData(t)) => {
                flush_pending_text(
                    &mut stack,
                    &mut pending_text,
                    &mut pending_has_char_ref,
                    &mut next_doc_id,
                );
                seen_any_event = true;
                if let Some(top) = stack.last_mut() {
                    top.push_text(t.xml10_content().to_string(), true, false, &mut next_doc_id);
                } else {
                    return Err(ExcelError::Value);
                }
            }
            Ok(Event::GeneralRef(r)) => {
                seen_any_event = true;
                if !stack.is_empty() {
                    if let Ok(Some(ch)) = r.resolve_char_ref() {
                        if !is_xml10_char(ch) {
                            return Err(ExcelError::Value);
                        }
                        pending_text.push(ch);
                        pending_has_char_ref = true;
                    } else if let Some(resolved) = resolve_predefined_entity(r.as_ref()) {
                        pending_text.push_str(resolved);
                    } else {
                        return Err(ExcelError::Value);
                    }
                } else {
                    return Err(ExcelError::Value);
                }
            }
            Ok(Event::Decl(d)) => {
                // P27-XML-02: XML declaration must appear at byte 0 and specify version="1.0".
                if seen_any_event {
                    return Err(ExcelError::Value);
                }
                seen_any_event = true;
                let ver = d.version().map_err(|_| ExcelError::Value)?;
                if ver.as_ref() != "1.0" {
                    return Err(ExcelError::Value);
                }
            }
            Ok(Event::Comment(c)) => {
                flush_pending_text(
                    &mut stack,
                    &mut pending_text,
                    &mut pending_has_char_ref,
                    &mut next_doc_id,
                );
                // P27-XML-02: XML 1.0 §2.5 forbids `--` inside comment or trailing `-`.
                let body = c.as_ref();
                if body.contains("--") || body.ends_with('-') {
                    return Err(ExcelError::Value);
                }
                seen_any_event = true;
                // P27-XML-03 + P34-T11 + P35-T11: Preserve comments both inside elements
                // and at document prolog/epilog level with monotonic `doc_id`.
                let doc_id = next_doc_id;
                next_doc_id += 1;
                let parent = stack.last_mut().unwrap_or(&mut doc_root);
                parent.children.push(XmlChild::Comment {
                    doc_id,
                    val: body.to_string(),
                });
            }
            Ok(Event::PI(pi)) => {
                flush_pending_text(
                    &mut stack,
                    &mut pending_text,
                    &mut pending_has_char_ref,
                    &mut next_doc_id,
                );
                seen_any_event = true;
                let raw = pi.as_ref();
                let (target, data) = match raw.find([' ', '\t', '\r', '\n']) {
                    Some(pos) => (
                        raw.get(..pos).unwrap_or(raw).to_string(),
                        raw.get(pos..)
                            .unwrap_or("")
                            .trim_start_matches([' ', '\t', '\r', '\n'])
                            .to_string(),
                    ),
                    None => (raw.to_string(), String::new()),
                };
                let doc_id = next_doc_id;
                next_doc_id += 1;
                let parent = stack.last_mut().unwrap_or(&mut doc_root);
                parent.children.push(XmlChild::Pi {
                    doc_id,
                    target,
                    data,
                });
            }
            Ok(Event::DocType(_)) => return Err(ExcelError::Value),
            Ok(Event::Eof) => break,
            Err(_) => return Err(ExcelError::Value),
        }
        buf.clear();
    }

    if !stack.is_empty() || !seen_root {
        return Err(ExcelError::Value);
    }
    doc_root
        .ns_scope
        .push(("xml".to_string(), XML_NS_URI.to_string()));
    for (pref, uri) in global_ns_decls {
        if !pref.is_empty() {
            doc_root.ns_scope.push((pref, uri));
        }
    }
    doc_root.end_doc_id = next_doc_id.saturating_sub(1);
    Ok(doc_root)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum XPathAxis {
    Child,
    DescendantShorthand, // `//` -> `/descendant-or-self::node()/child::` (groups per parent)
    Descendant,
    DescendantOrSelf,
    Parent,
    Ancestor,
    AncestorOrSelf,
    FollowingSibling,
    PrecedingSibling,
    Following,
    Preceding,
    Attribute,
    Namespace,
    SelfAxis,
}

impl XPathAxis {
    fn is_reverse(self) -> bool {
        matches!(
            self,
            XPathAxis::Ancestor
                | XPathAxis::AncestorOrSelf
                | XPathAxis::PrecedingSibling
                | XPathAxis::Preceding
        )
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum XPathBinOp {
    Or,
    And,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    Add,
    Sub,
    Mul,
    Div,
    Mod,
}

#[derive(Clone)]
struct XPathStep {
    axis: XPathAxis,
    node_test: String,
    preds: Vec<XPathExpr>,
}

#[derive(Clone)]
enum XPathExpr {
    Num(f64),
    Str(String),
    Path {
        absolute: bool,
        steps: Vec<XPathStep>,
    },
    Filter {
        primary: Box<XPathExpr>,
        preds: Vec<XPathExpr>,
        tail: Vec<XPathStep>,
    },
    Union(Vec<XPathExpr>),
    UnaryNeg(Box<XPathExpr>),
    Binary(Box<XPathExpr>, XPathBinOp, Box<XPathExpr>),
    FuncCall {
        name: String,
        args: Vec<XPathExpr>,
    },
}

#[derive(Clone, PartialEq)]
enum XTok {
    Slash,
    DoubleSlash,
    Pipe,
    LParen,
    RParen,
    LBracket,
    RBracket,
    Comma,
    At,
    DoubleColon,
    Dot,
    DotDot,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    Plus,
    Minus,
    Star,
    Str(String),
    Num(f64),
    Ident(String),
}

fn tokenize_xpath(input: &str) -> Result<Vec<XTok>, ExcelError> {
    let bytes = input.as_bytes();
    let mut i = 0usize;
    let mut out = Vec::new();
    while i < bytes.len() {
        let b = bytes[i];
        if b.is_ascii_whitespace() {
            i += 1;
            continue;
        }
        if b == b'\'' || b == b'"' {
            let q = b;
            i += 1;
            let start = i;
            while i < bytes.len() && bytes[i] != q {
                i += 1;
            }
            if i >= bytes.len() {
                return Err(ExcelError::Value);
            }
            out.push(XTok::Str(input[start..i].to_string()));
            i += 1;
            continue;
        }
        if b.is_ascii_digit() || (b == b'.' && i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit())
        {
            let start = i;
            let mut seen_dot = false;
            while i < bytes.len() {
                if bytes[i].is_ascii_digit() {
                    i += 1;
                } else if bytes[i] == b'.' && !seen_dot {
                    seen_dot = true;
                    i += 1;
                } else {
                    break;
                }
            }
            let n: f64 = input[start..i].parse().map_err(|_| ExcelError::Value)?;
            if !n.is_finite() {
                return Err(ExcelError::Value);
            }
            out.push(XTok::Num(n));
            continue;
        }
        if i + 1 < bytes.len() {
            let two = &bytes[i..i + 2];
            let tok = match two {
                b"//" => Some(XTok::DoubleSlash),
                b"::" => Some(XTok::DoubleColon),
                b".." => Some(XTok::DotDot),
                b"!=" => Some(XTok::Ne),
                b"<=" => Some(XTok::Le),
                b">=" => Some(XTok::Ge),
                _ => None,
            };
            if let Some(t) = tok {
                out.push(t);
                i += 2;
                continue;
            }
        }
        let single = match b {
            b'/' => Some(XTok::Slash),
            b'|' => Some(XTok::Pipe),
            b'(' => Some(XTok::LParen),
            b')' => Some(XTok::RParen),
            b'[' => Some(XTok::LBracket),
            b']' => Some(XTok::RBracket),
            b',' => Some(XTok::Comma),
            b'@' => Some(XTok::At),
            b'.' => Some(XTok::Dot),
            b'=' => Some(XTok::Eq),
            b'<' => Some(XTok::Lt),
            b'>' => Some(XTok::Gt),
            b'+' => Some(XTok::Plus),
            b'-' => Some(XTok::Minus),
            b'*' => Some(XTok::Star),
            _ => None,
        };
        if let Some(t) = single {
            out.push(t);
            i += 1;
            continue;
        }
        // XML NCName / QName (stop before `::`!)
        let ch = input[i..].chars().next().ok_or(ExcelError::Value)?;
        if ch.is_alphabetic() || ch == '_' {
            let start = i;
            i += ch.len_utf8();
            while i < bytes.len() {
                if i + 1 < bytes.len() && &bytes[i..i + 2] == b"::" {
                    break;
                }
                let Some(c) = input[i..].chars().next() else {
                    break;
                };
                if c.is_alphanumeric() || matches!(c, '_' | '-' | '.' | ':') {
                    i += c.len_utf8();
                } else {
                    break;
                }
            }
            out.push(XTok::Ident(input[start..i].to_string()));
            continue;
        }
        return Err(ExcelError::Value);
    }
    Ok(out)
}

struct XPathParser {
    toks: Vec<XTok>,
    pos: usize,
    depth: usize,
}

impl XPathParser {
    fn peek(&self) -> Option<&XTok> {
        self.toks.get(self.pos)
    }

    fn peek_at(&self, off: usize) -> Option<&XTok> {
        self.toks.get(self.pos + off)
    }

    fn bump(&mut self) -> Option<XTok> {
        let t = self.toks.get(self.pos).cloned();
        if t.is_some() {
            self.pos += 1;
        }
        t
    }

    fn eat_kw(&mut self, kw: &str) -> bool {
        if matches!(self.peek(), Some(XTok::Ident(s)) if s == kw) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    fn parse_expr(&mut self) -> Result<XPathExpr, ExcelError> {
        if self.depth >= 128 {
            return Err(ExcelError::Value);
        }
        self.depth += 1;
        let res = self.parse_or();
        self.depth -= 1;
        res
    }

    fn parse_or(&mut self) -> Result<XPathExpr, ExcelError> {
        let mut lhs = self.parse_and()?;
        while self.eat_kw("or") {
            let rhs = self.parse_and()?;
            lhs = XPathExpr::Binary(Box::new(lhs), XPathBinOp::Or, Box::new(rhs));
        }
        Ok(lhs)
    }

    fn parse_and(&mut self) -> Result<XPathExpr, ExcelError> {
        let mut lhs = self.parse_eq()?;
        while self.eat_kw("and") {
            let rhs = self.parse_eq()?;
            lhs = XPathExpr::Binary(Box::new(lhs), XPathBinOp::And, Box::new(rhs));
        }
        Ok(lhs)
    }

    fn parse_eq(&mut self) -> Result<XPathExpr, ExcelError> {
        let mut lhs = self.parse_rel()?;
        loop {
            let op = match self.peek() {
                Some(XTok::Eq) => XPathBinOp::Eq,
                Some(XTok::Ne) => XPathBinOp::Ne,
                _ => break,
            };
            self.bump();
            let rhs = self.parse_rel()?;
            lhs = XPathExpr::Binary(Box::new(lhs), op, Box::new(rhs));
        }
        Ok(lhs)
    }

    fn parse_rel(&mut self) -> Result<XPathExpr, ExcelError> {
        let mut lhs = self.parse_add()?;
        loop {
            let op = match self.peek() {
                Some(XTok::Lt) => XPathBinOp::Lt,
                Some(XTok::Le) => XPathBinOp::Le,
                Some(XTok::Gt) => XPathBinOp::Gt,
                Some(XTok::Ge) => XPathBinOp::Ge,
                _ => break,
            };
            self.bump();
            let rhs = self.parse_add()?;
            lhs = XPathExpr::Binary(Box::new(lhs), op, Box::new(rhs));
        }
        Ok(lhs)
    }

    fn parse_add(&mut self) -> Result<XPathExpr, ExcelError> {
        let mut lhs = self.parse_mul()?;
        loop {
            let op = match self.peek() {
                Some(XTok::Plus) => XPathBinOp::Add,
                Some(XTok::Minus) => XPathBinOp::Sub,
                _ => break,
            };
            self.bump();
            let rhs = self.parse_mul()?;
            lhs = XPathExpr::Binary(Box::new(lhs), op, Box::new(rhs));
        }
        Ok(lhs)
    }

    fn parse_mul(&mut self) -> Result<XPathExpr, ExcelError> {
        let mut lhs = self.parse_unary()?;
        loop {
            let op = match self.peek() {
                Some(XTok::Star) => {
                    self.bump();
                    XPathBinOp::Mul
                }
                Some(XTok::Ident(s)) if s == "div" => {
                    self.bump();
                    XPathBinOp::Div
                }
                Some(XTok::Ident(s)) if s == "mod" => {
                    self.bump();
                    XPathBinOp::Mod
                }
                _ => break,
            };
            let rhs = self.parse_unary()?;
            lhs = XPathExpr::Binary(Box::new(lhs), op, Box::new(rhs));
        }
        Ok(lhs)
    }

    fn parse_unary(&mut self) -> Result<XPathExpr, ExcelError> {
        if matches!(self.peek(), Some(XTok::Minus)) {
            self.bump();
            let inner = self.parse_unary()?;
            return Ok(XPathExpr::UnaryNeg(Box::new(inner)));
        }
        self.parse_union()
    }

    fn parse_union(&mut self) -> Result<XPathExpr, ExcelError> {
        let first = self.parse_path_or_filter()?;
        if !matches!(self.peek(), Some(XTok::Pipe)) {
            return Ok(first);
        }
        let mut branches = vec![first];
        while matches!(self.peek(), Some(XTok::Pipe)) {
            self.bump();
            branches.push(self.parse_path_or_filter()?);
        }
        Ok(XPathExpr::Union(branches))
    }

    fn parse_preds(&mut self) -> Result<Vec<XPathExpr>, ExcelError> {
        let mut preds = Vec::new();
        while matches!(self.peek(), Some(XTok::LBracket)) {
            self.bump();
            let expr = self.parse_expr()?;
            if !matches!(self.bump(), Some(XTok::RBracket)) {
                return Err(ExcelError::Value);
            }
            preds.push(expr);
        }
        Ok(preds)
    }

    fn is_node_type_test(&self) -> bool {
        match (self.peek(), self.peek_at(1), self.peek_at(2)) {
            (Some(XTok::Ident(s)), Some(XTok::LParen), Some(XTok::RParen))
                if matches!(
                    s.as_str(),
                    "node" | "text" | "comment" | "processing-instruction"
                ) =>
            {
                true
            }
            (Some(XTok::Ident(s)), Some(XTok::LParen), Some(XTok::Str(_)))
                if s == "processing-instruction"
                    && matches!(self.peek_at(3), Some(XTok::RParen)) =>
            {
                true
            }
            _ => false,
        }
    }

    fn parse_step(&mut self, default_axis: XPathAxis) -> Result<XPathStep, ExcelError> {
        match self.peek() {
            Some(XTok::Dot) => {
                self.bump();
                let preds = self.parse_preds()?;
                return Ok(XPathStep {
                    axis: XPathAxis::SelfAxis,
                    node_test: "node()".to_string(),
                    preds,
                });
            }
            Some(XTok::DotDot) => {
                self.bump();
                let preds = self.parse_preds()?;
                return Ok(XPathStep {
                    axis: XPathAxis::Parent,
                    node_test: "node()".to_string(),
                    preds,
                });
            }
            _ => {}
        }

        let mut axis = default_axis;
        let mut explicit_attr_descendant = false;
        if matches!(self.peek(), Some(XTok::At)) {
            self.bump();
            if axis == XPathAxis::DescendantShorthand {
                explicit_attr_descendant = true;
            }
            axis = XPathAxis::Attribute;
        } else if matches!(
            (self.peek(), self.peek_at(1)),
            (Some(XTok::Ident(_)), Some(XTok::DoubleColon))
        ) {
            let Some(XTok::Ident(ax_name)) = self.bump() else {
                return Err(ExcelError::Value);
            };
            self.bump(); // `::`
            axis = match ax_name.as_str() {
                "child" => {
                    if default_axis == XPathAxis::DescendantShorthand {
                        XPathAxis::DescendantShorthand
                    } else {
                        XPathAxis::Child
                    }
                }
                "descendant" => XPathAxis::Descendant,
                "descendant-or-self" => XPathAxis::DescendantOrSelf,
                "parent" => XPathAxis::Parent,
                "ancestor" => XPathAxis::Ancestor,
                "ancestor-or-self" => XPathAxis::AncestorOrSelf,
                "following-sibling" => XPathAxis::FollowingSibling,
                "preceding-sibling" => XPathAxis::PrecedingSibling,
                "following" => XPathAxis::Following,
                "preceding" => XPathAxis::Preceding,
                "attribute" => {
                    if default_axis == XPathAxis::DescendantShorthand {
                        explicit_attr_descendant = true;
                    }
                    XPathAxis::Attribute
                }
                "self" => XPathAxis::SelfAxis,
                "namespace" => XPathAxis::Namespace,
                _ => return Err(ExcelError::Value),
            };
        }

        let node_test = if matches!(self.peek(), Some(XTok::Star)) {
            self.bump();
            "*".to_string()
        } else if self.is_node_type_test() {
            let Some(XTok::Ident(nt)) = self.bump() else {
                return Err(ExcelError::Value);
            };
            self.bump(); // `(`
            if let Some(XTok::Str(lit)) = self.peek().cloned() {
                self.bump(); // target literal
                self.bump(); // `)`
                format!("{nt}(\"{lit}\")")
            } else {
                self.bump(); // `)`
                format!("{nt}()")
            }
        } else if let Some(XTok::Ident(name)) = self.peek().cloned() {
            self.bump();
            // P37-T05: W3C XPath 1.0 `NCName:*` wildcard (`p:*`, `@p:*`) tokenizes as `Ident("p:")` + `Star`.
            if name.ends_with(':') {
                if matches!(self.peek(), Some(XTok::Star)) {
                    self.bump();
                    format!("{name}*")
                } else {
                    return Err(ExcelError::Value);
                }
            } else {
                name
            }
        } else {
            return Err(ExcelError::Value);
        };

        let preds = self.parse_preds()?;
        if explicit_attr_descendant {
            // `//@id` -> encode with `@` sentinel on `DescendantShorthand`
            return Ok(XPathStep {
                axis: XPathAxis::DescendantShorthand,
                node_test: format!("@{node_test}"),
                preds,
            });
        }
        Ok(XPathStep {
            axis,
            node_test,
            preds,
        })
    }

    fn parse_step_with_axis(
        &mut self,
        default_axis: XPathAxis,
        out: &mut Vec<XPathStep>,
    ) -> Result<(), ExcelError> {
        // P28-T12: W3C XPath 1.0 §2.5 desugars `//` as `/descendant-or-self::node()/` whenever
        // followed by `.`, `..`, or any explicit axis other than `child::`/`attribute::`.
        if default_axis == XPathAxis::DescendantShorthand {
            let needs_explicit_desugar = match (self.peek(), self.peek_at(1)) {
                (Some(XTok::Dot | XTok::DotDot), _) => true,
                (Some(XTok::Ident(ax)), Some(XTok::DoubleColon)) => {
                    !matches!(ax.as_str(), "child" | "attribute")
                }
                _ => false,
            };
            if needs_explicit_desugar {
                out.push(XPathStep {
                    axis: XPathAxis::DescendantOrSelf,
                    node_test: "node()".to_string(),
                    preds: Vec::new(),
                });
                out.push(self.parse_step(XPathAxis::Child)?);
                return Ok(());
            }
        }
        out.push(self.parse_step(default_axis)?);
        Ok(())
    }

    fn parse_tail_steps(&mut self) -> Result<Vec<XPathStep>, ExcelError> {
        let mut steps = Vec::new();
        loop {
            let default_axis = match self.peek() {
                Some(XTok::Slash) => {
                    self.bump();
                    XPathAxis::Child
                }
                Some(XTok::DoubleSlash) => {
                    self.bump();
                    XPathAxis::DescendantShorthand
                }
                _ => break,
            };
            self.parse_step_with_axis(default_axis, &mut steps)?;
        }
        Ok(steps)
    }

    fn parse_path_or_filter(&mut self) -> Result<XPathExpr, ExcelError> {
        // Primary expressions: `(expr)`, literal, number, function call (NOT node-type tests)
        let primary_opt = match self.peek().cloned() {
            Some(XTok::Num(n)) => {
                self.bump();
                Some(XPathExpr::Num(n))
            }
            Some(XTok::Str(s)) => {
                self.bump();
                Some(XPathExpr::Str(s))
            }
            Some(XTok::LParen) => {
                self.bump();
                let inner = self.parse_expr()?;
                if !matches!(self.bump(), Some(XTok::RParen)) {
                    return Err(ExcelError::Value);
                }
                Some(inner)
            }
            Some(XTok::Ident(name))
                if matches!(self.peek_at(1), Some(XTok::LParen)) && !self.is_node_type_test() =>
            {
                self.bump(); // name
                self.bump(); // `(`
                let mut args = Vec::new();
                if !matches!(self.peek(), Some(XTok::RParen)) {
                    loop {
                        args.push(self.parse_expr()?);
                        if matches!(self.peek(), Some(XTok::Comma)) {
                            self.bump();
                        } else {
                            break;
                        }
                    }
                }
                if !matches!(self.bump(), Some(XTok::RParen)) {
                    return Err(ExcelError::Value);
                }
                Some(XPathExpr::FuncCall { name, args })
            }
            _ => None,
        };

        if let Some(primary) = primary_opt {
            let preds = self.parse_preds()?;
            let tail = self.parse_tail_steps()?;
            if preds.is_empty() && tail.is_empty() {
                return Ok(primary);
            }
            return Ok(XPathExpr::Filter {
                primary: Box::new(primary),
                preds,
                tail,
            });
        }

        // Location path (absolute or relative)
        let (absolute, first_axis) = match self.peek() {
            Some(XTok::DoubleSlash) => {
                self.bump();
                (true, XPathAxis::DescendantShorthand)
            }
            Some(XTok::Slash) => {
                self.bump();
                // P36-T11: W3C XPath 1.0 §2.1 bare `/` selects the synthetic document root
                // node (e.g., `string(/)`, `name(/)`, `local-name(/)`, `namespace-uri(/)`).
                let starts_step = matches!(
                    self.peek(),
                    Some(XTok::Dot | XTok::DotDot | XTok::At | XTok::Star | XTok::Ident(_))
                );
                if !starts_step {
                    return Ok(XPathExpr::Path {
                        absolute: true,
                        steps: Vec::new(),
                    });
                }
                (true, XPathAxis::Child)
            }
            _ => (false, XPathAxis::Child),
        };
        let mut steps = Vec::new();
        self.parse_step_with_axis(first_axis, &mut steps)?;
        steps.extend(self.parse_tail_steps()?);
        Ok(XPathExpr::Path { absolute, steps })
    }
}

fn parse_xpath_expr(raw: &str) -> Result<XPathExpr, ExcelError> {
    let toks = tokenize_xpath(raw.trim())?;
    if toks.is_empty() {
        return Err(ExcelError::Value);
    }
    let mut parser = XPathParser {
        toks,
        pos: 0,
        depth: 0,
    };
    let expr = parser.parse_expr()?;
    if parser.pos != parser.toks.len() {
        return Err(ExcelError::Value);
    }
    Ok(expr)
}

#[derive(Clone)]
enum SelectedXml<'a> {
    Element(Vec<&'a XmlNode>),
    Attr {
        owner_path: Vec<&'a XmlNode>,
        doc_id: usize,
        attr_idx: usize,
        name: String,
        val: String,
        ns_uri: String,
    },
    NamespaceNode {
        owner_path: Vec<&'a XmlNode>,
        doc_id: usize,
        ns_idx: usize,
        prefix: String,
        uri: String,
    },
    TextNode {
        owner_path: Vec<&'a XmlNode>,
        doc_id: usize,
        sub_idx: usize,
        val: String,
        dom_segments: usize,
    },
    CommentNode {
        owner_path: Vec<&'a XmlNode>,
        doc_id: usize,
        sub_idx: usize,
        val: String,
    },
    PiNode {
        owner_path: Vec<&'a XmlNode>,
        doc_id: usize,
        sub_idx: usize,
        target: String,
        data: String,
    },
}

impl<'a> SelectedXml<'a> {
    fn sort_key(&self) -> (usize, u8, usize) {
        match self {
            SelectedXml::Element(path) => (path.last().map_or(0, |n| n.doc_id), 0, 0),
            SelectedXml::NamespaceNode { doc_id, ns_idx, .. } => (*doc_id, 1, *ns_idx),
            SelectedXml::Attr {
                doc_id, attr_idx, ..
            } => (*doc_id, 2, *attr_idx),
            SelectedXml::TextNode { doc_id, .. }
            | SelectedXml::CommentNode { doc_id, .. }
            | SelectedXml::PiNode { doc_id, .. } => (*doc_id, 0, 0),
        }
    }

    fn extract_text(&self) -> (String, bool) {
        match self {
            SelectedXml::Element(path) => path.last().map(|n| n.direct_text()).unwrap_or_default(),
            // P28-T14: MSXML6 / EXCEL.EXE trims outer XML `S` whitespace on returned attribute
            // values even inside `xml:space="preserve"` scopes.
            SelectedXml::Attr { val, .. } => {
                (val.trim_matches([' ', '\t', '\r', '\n']).to_string(), false)
            }
            SelectedXml::NamespaceNode { uri, .. } => (uri.clone(), false),
            SelectedXml::TextNode { val, .. } | SelectedXml::CommentNode { val, .. } => {
                (val.clone(), false)
            }
            SelectedXml::PiNode { data, .. } => (data.clone(), false),
        }
    }

    fn string_value(&self) -> String {
        match self {
            SelectedXml::Element(path) => path.last().map(|n| n.full_text()).unwrap_or_default(),
            SelectedXml::Attr { val, .. }
            | SelectedXml::TextNode { val, .. }
            | SelectedXml::CommentNode { val, .. } => val.clone(),
            SelectedXml::NamespaceNode { uri, .. } => uri.clone(),
            SelectedXml::PiNode { data, .. } => data.clone(),
        }
    }

    fn node_name(&self) -> &str {
        match self {
            SelectedXml::Element(path) => path.last().map(|n| n.name.as_str()).unwrap_or(""),
            SelectedXml::Attr { name, .. } => name.as_str(),
            SelectedXml::NamespaceNode { prefix, .. } => prefix.as_str(),
            SelectedXml::PiNode { target, .. } => target.as_str(),
            SelectedXml::TextNode { .. } | SelectedXml::CommentNode { .. } => "",
        }
    }

    fn namespace_uri(&self) -> &str {
        match self {
            SelectedXml::Element(path) => path.last().map(|n| n.ns_uri.as_str()).unwrap_or(""),
            SelectedXml::Attr { ns_uri, .. } => ns_uri.as_str(),
            // P37-T05: MSXML6 exposes `http://www.w3.org/2000/xmlns/` as `namespace-uri()`
            // for `namespace::*` nodes (including `namespace::xml`).
            SelectedXml::NamespaceNode { .. } => "http://www.w3.org/2000/xmlns/",
            SelectedXml::TextNode { .. }
            | SelectedXml::CommentNode { .. }
            | SelectedXml::PiNode { .. } => "",
        }
    }
}

#[derive(Clone)]
enum XPathVal<'a> {
    NodeSet(Vec<SelectedXml<'a>>),
    Num(f64),
    Str(String),
    Bool(bool),
}

/// P27-XML-04: Strict W3C XPath 1.0 / MSXML6 `number()` parser:
/// trims ONLY XML `S` (`SP`/`HT`/`CR`/`LF`), allows optional `-` followed by optional XML `S`
/// (`"- 5" -> -5.0`), rejects `+`, `e`/`E` scientific notation, `inf`/`nan`, and non-XML whitespace.
fn parse_xpath_number(s: &str) -> f64 {
    let trimmed = s.trim_matches([' ', '\t', '\r', '\n']);
    if trimmed.is_empty() {
        return f64::NAN;
    }
    let (neg, rest) = if let Some(after) = trimmed.strip_prefix('-') {
        (true, after.trim_start_matches([' ', '\t', '\r', '\n']))
    } else {
        (false, trimmed)
    };
    if rest.is_empty() {
        return f64::NAN;
    }
    let bytes = rest.as_bytes();
    let mut i = 0usize;
    let mut int_digits = 0usize;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        int_digits += 1;
        i += 1;
    }
    let mut frac_digits = 0usize;
    if i < bytes.len() && bytes[i] == b'.' {
        i += 1;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            frac_digits += 1;
            i += 1;
        }
    }
    if i != bytes.len() || (int_digits == 0 && frac_digits == 0) {
        return f64::NAN;
    }
    match rest.parse::<f64>() {
        Ok(v) if v.is_finite() => {
            if neg {
                -v
            } else {
                v
            }
        }
        _ => f64::NAN,
    }
}

impl<'a> XPathVal<'a> {
    fn to_bool(&self) -> bool {
        match self {
            XPathVal::Bool(b) => *b,
            XPathVal::Num(n) => !n.is_nan() && *n != 0.0,
            XPathVal::Str(s) => !s.is_empty(),
            XPathVal::NodeSet(ns) => !ns.is_empty(),
        }
    }

    fn to_str(&self) -> String {
        match self {
            XPathVal::Str(s) => s.clone(),
            XPathVal::Bool(b) => if *b { "true" } else { "false" }.to_string(),
            XPathVal::Num(n) => {
                if n.is_nan() {
                    "NaN".to_string()
                } else if n.is_infinite() {
                    if *n < 0.0 { "-Infinity" } else { "Infinity" }.to_string()
                } else if *n == 0.0 {
                    "0".to_string()
                } else {
                    format!("{n}")
                }
            }
            XPathVal::NodeSet(ns) => ns
                .first()
                .map(SelectedXml::string_value)
                .unwrap_or_default(),
        }
    }

    fn to_num(&self) -> f64 {
        match self {
            XPathVal::Num(n) => *n,
            XPathVal::Bool(b) => {
                if *b {
                    1.0
                } else {
                    0.0
                }
            }
            XPathVal::Str(s) => parse_xpath_number(s),
            XPathVal::NodeSet(_) => parse_xpath_number(&self.to_str()),
        }
    }
}

fn resolve_xpath_prefix_uri<'a>(root: &'a XmlNode, pref: &str) -> Result<&'a str, ExcelError> {
    root.ns_scope
        .iter()
        .find(|(p, _)| p == pref)
        .map(|(_, u)| u.as_str())
        .ok_or(ExcelError::Value)
}

fn validate_step_node_test_prefix(
    root: &XmlNode,
    axis: XPathAxis,
    test: &str,
) -> Result<(), ExcelError> {
    if axis == XPathAxis::Namespace || parse_pi_node_test(test).is_some() {
        return Ok(());
    }
    let clean = test.strip_prefix('@').unwrap_or(test);
    if let Some(pref) = clean.strip_suffix(":*") {
        let _ = resolve_xpath_prefix_uri(root, pref)?;
    } else if let Some((pref, _)) = clean.split_once(':') {
        let _ = resolve_xpath_prefix_uri(root, pref)?;
    }
    Ok(())
}

fn xpath_node_test_matches(root: &XmlNode, node: &XmlNode, test: &str) -> bool {
    if node.doc_id == 0 {
        test == "node()"
    } else if test == "*" || test == "node()" {
        true
    } else if let Some(pref) = test.strip_suffix(":*") {
        resolve_xpath_prefix_uri(root, pref).is_ok_and(|uri| !uri.is_empty() && node.ns_uri == uri)
    } else if let Some((pref, local)) = test.split_once(':') {
        let node_local = node
            .name
            .rsplit_once(':')
            .map_or(node.name.as_str(), |(_, l)| l);
        resolve_xpath_prefix_uri(root, pref)
            .is_ok_and(|uri| node.ns_uri == uri && node_local == local)
    } else {
        node.name == test
    }
}

fn xpath_attr_test_matches(root: &XmlNode, attr_name: &str, attr_ns_uri: &str, test: &str) -> bool {
    if test == "*" || test == "node()" {
        true
    } else if let Some(pref) = test.strip_suffix(":*") {
        resolve_xpath_prefix_uri(root, pref).is_ok_and(|uri| !uri.is_empty() && attr_ns_uri == uri)
    } else if let Some((pref, local)) = test.split_once(':') {
        let attr_local = attr_name.rsplit_once(':').map_or(attr_name, |(_, l)| l);
        resolve_xpath_prefix_uri(root, pref)
            .is_ok_and(|uri| attr_ns_uri == uri && attr_local == local)
    } else {
        attr_name == test
    }
}

fn parse_pi_node_test(test: &str) -> Option<Option<&str>> {
    if test == "processing-instruction()" {
        return Some(None);
    }
    let inner = test
        .strip_prefix("processing-instruction(\"")?
        .strip_suffix("\")")?;
    Some(Some(inner))
}

fn push_matching_child<'a>(
    root: &'a XmlNode,
    owner_path: &[&'a XmlNode],
    sub_idx: usize,
    child: &'a XmlChild,
    test: &str,
    out: &mut Vec<SelectedXml<'a>>,
) {
    match child {
        XmlChild::Element(el) => {
            if xpath_node_test_matches(root, el, test) {
                let mut p = owner_path.to_vec();
                p.push(el);
                out.push(SelectedXml::Element(p));
            }
        }
        XmlChild::Text {
            doc_id,
            val,
            segments,
            ..
        } => {
            // P38-T06: `XmlNode::push_text` already enforces MSXML6 `preserveWhiteSpace = false`
            // DOM stripping (dropping whitespace-only runs only when `!preserve && !has_char_ref`),
            // so every surviving non-empty `XmlChild::Text` is a real MSXML6 `NODE_TEXT` / `NODE_CDATA`
            // node (preserving `[2, 1]` spills on `&#x20;<!--c-->&#x20;` and `&#x20;&#x9;<![CDATA[x]]>`).
            if (test == "text()" || test == "node()") && !val.is_empty() {
                out.push(SelectedXml::TextNode {
                    owner_path: owner_path.to_vec(),
                    doc_id: *doc_id,
                    sub_idx,
                    val: val.clone(),
                    dom_segments: segments.len().max(1),
                });
            }
        }
        XmlChild::Comment { doc_id, val } => {
            if test == "comment()" || test == "node()" {
                out.push(SelectedXml::CommentNode {
                    owner_path: owner_path.to_vec(),
                    doc_id: *doc_id,
                    sub_idx,
                    val: val.clone(),
                });
            }
        }
        XmlChild::Pi {
            doc_id,
            target,
            data,
        } => {
            let matches_pi = test == "node()"
                || parse_pi_node_test(test).is_some_and(|want| want.is_none_or(|w| w == target));
            if matches_pi {
                out.push(SelectedXml::PiNode {
                    owner_path: owner_path.to_vec(),
                    doc_id: *doc_id,
                    sub_idx,
                    target: target.clone(),
                    data: data.clone(),
                });
            }
        }
    }
}

fn non_elem_matches_self(item: &SelectedXml<'_>, test: &str) -> bool {
    match item {
        SelectedXml::TextNode { .. } => test == "node()" || test == "text()",
        SelectedXml::CommentNode { .. } => test == "node()" || test == "comment()",
        SelectedXml::PiNode { target, .. } => {
            test == "node()"
                || parse_pi_node_test(test).is_some_and(|want| want.is_none_or(|w| w == target))
        }
        _ => false,
    }
}

fn collect_descendant_groups<'a>(
    root: &'a XmlNode,
    path: &[&'a XmlNode],
    node_test: &str,
    out: &mut Vec<Vec<SelectedXml<'a>>>,
) {
    let Some(&node) = path.last() else {
        return;
    };
    let mut child_group = Vec::new();
    for (ci, ch) in node.children.iter().enumerate() {
        push_matching_child(root, path, ci, ch, node_test, &mut child_group);
    }
    if !child_group.is_empty() {
        out.push(child_group);
    }
    for ch in node.child_elements() {
        let mut p = path.to_vec();
        p.push(ch);
        collect_descendant_groups(root, &p, node_test, out);
    }
}

fn collect_descendants_flat<'a>(
    root: &'a XmlNode,
    path: &[&'a XmlNode],
    node_test: &str,
    out: &mut Vec<SelectedXml<'a>>,
) {
    let Some(&node) = path.last() else {
        return;
    };
    for (ci, ch) in node.children.iter().enumerate() {
        push_matching_child(root, path, ci, ch, node_test, out);
        if let XmlChild::Element(el) = ch {
            let mut p = path.to_vec();
            p.push(el);
            collect_descendants_flat(root, &p, node_test, out);
        }
    }
}

/// P35-T10: Collects all non-root document nodes (elements, text, comments, PIs) matching
/// `node_test` in document order together with their `(start_doc_id, end_doc_id)` interval.
fn collect_all_doc_nodes<'a>(
    root: &'a XmlNode,
    path: &[&'a XmlNode],
    node_test: &str,
    out: &mut Vec<(usize, usize, SelectedXml<'a>)>,
) {
    let Some(&node) = path.last() else {
        return;
    };
    for (ci, ch) in node.children.iter().enumerate() {
        match ch {
            XmlChild::Element(el) => {
                let mut child_path = path.to_vec();
                child_path.push(el);
                if xpath_node_test_matches(root, el, node_test) {
                    out.push((
                        el.doc_id,
                        el.end_doc_id,
                        SelectedXml::Element(child_path.clone()),
                    ));
                }
                collect_all_doc_nodes(root, &child_path, node_test, out);
            }
            XmlChild::Text { doc_id, .. }
            | XmlChild::Comment { doc_id, .. }
            | XmlChild::Pi { doc_id, .. } => {
                let mut matched = Vec::with_capacity(1);
                push_matching_child(root, path, ci, ch, node_test, &mut matched);
                for sel in matched {
                    out.push((*doc_id, *doc_id, sel));
                }
            }
        }
    }
}

/// P35-T10: Unified XPath 1.0 §2.2 `following::` and `preceding::` evaluation for ALL context
/// node kinds (elements, attributes, text nodes, comments, and PIs).
fn eval_following_or_preceding<'a>(
    root: &'a XmlNode,
    item: &SelectedXml<'a>,
    is_following: bool,
    node_test: &str,
) -> Vec<SelectedXml<'a>> {
    let mut all_nodes = Vec::new();
    collect_all_doc_nodes(root, &[root], node_test, &mut all_nodes);
    let mut grp = Vec::new();
    if is_following {
        let ctx_end = match item {
            SelectedXml::Element(p) => p.last().map_or(0, |n| n.end_doc_id),
            // Per XPath 1.0 §2.2, `following::` from an attribute/namespace includes descendants of its owner element.
            SelectedXml::Attr { owner_path, .. }
            | SelectedXml::NamespaceNode { owner_path, .. } => {
                owner_path.last().map_or(0, |n| n.doc_id)
            }
            SelectedXml::TextNode { doc_id, .. }
            | SelectedXml::CommentNode { doc_id, .. }
            | SelectedXml::PiNode { doc_id, .. } => *doc_id,
        };
        for (cand_start, _, sel) in all_nodes {
            if cand_start > ctx_end {
                grp.push(sel);
            }
        }
    } else {
        let ctx_start = match item {
            SelectedXml::Element(p) => p.last().map_or(0, |n| n.doc_id),
            SelectedXml::Attr { owner_path, .. }
            | SelectedXml::NamespaceNode { owner_path, .. } => {
                owner_path.last().map_or(0, |n| n.doc_id)
            }
            SelectedXml::TextNode { doc_id, .. }
            | SelectedXml::CommentNode { doc_id, .. }
            | SelectedXml::PiNode { doc_id, .. } => *doc_id,
        };
        for (_, cand_end, sel) in all_nodes.into_iter().rev() {
            if cand_end < ctx_start {
                grp.push(sel);
            }
        }
    }
    grp
}

fn collect_descendant_attrs<'a>(
    root: &'a XmlNode,
    path: &[&'a XmlNode],
    attr_name: &str,
    out: &mut Vec<SelectedXml<'a>>,
) {
    let Some(&node) = path.last() else {
        return;
    };
    for (idx, (k, v, ns_uri)) in node.attrs.iter().enumerate() {
        if xpath_attr_test_matches(root, k, ns_uri, attr_name) {
            out.push(SelectedXml::Attr {
                owner_path: path.to_vec(),
                doc_id: node.doc_id,
                attr_idx: idx + 1,
                name: k.clone(),
                val: v.clone(),
                ns_uri: ns_uri.clone(),
            });
        }
    }
    for ch in node.child_elements() {
        let mut p = path.to_vec();
        p.push(ch);
        collect_descendant_attrs(root, &p, attr_name, out);
    }
}

fn xpath_cmp_f64(a: f64, op: XPathBinOp, b: f64) -> bool {
    if a.is_nan() || b.is_nan() {
        return matches!(op, XPathBinOp::Ne);
    }
    match op {
        XPathBinOp::Eq => a == b,
        XPathBinOp::Ne => a != b,
        XPathBinOp::Lt => a < b,
        XPathBinOp::Le => a <= b,
        XPathBinOp::Gt => a > b,
        XPathBinOp::Ge => a >= b,
        _ => false,
    }
}

fn xpath_cmp_str_pair(a: &str, op: XPathBinOp, b: &str) -> bool {
    match op {
        XPathBinOp::Eq => a == b,
        XPathBinOp::Ne => a != b,
        XPathBinOp::Lt | XPathBinOp::Le | XPathBinOp::Gt | XPathBinOp::Ge => {
            let na = parse_xpath_number(a);
            let nb = parse_xpath_number(b);
            if na.is_nan() || nb.is_nan() {
                false
            } else {
                xpath_cmp_f64(na, op, nb)
            }
        }
        _ => false,
    }
}

fn xpath_eval_cmp(lhs: &XPathVal<'_>, op: XPathBinOp, rhs: &XPathVal<'_>) -> bool {
    match (lhs, rhs) {
        (XPathVal::NodeSet(a), XPathVal::NodeSet(b)) => {
            for x in a {
                let sx = x.string_value();
                for y in b {
                    if xpath_cmp_str_pair(&sx, op, &y.string_value()) {
                        return true;
                    }
                }
            }
            false
        }
        (XPathVal::NodeSet(ns), XPathVal::Num(y)) => ns
            .iter()
            .any(|n| xpath_cmp_f64(parse_xpath_number(&n.string_value()), op, *y)),
        (XPathVal::Num(x), XPathVal::NodeSet(ns)) => ns
            .iter()
            .any(|n| xpath_cmp_f64(*x, op, parse_xpath_number(&n.string_value()))),
        (XPathVal::NodeSet(ns), XPathVal::Str(s)) => ns
            .iter()
            .any(|n| xpath_cmp_str_pair(&n.string_value(), op, s)),
        (XPathVal::Str(s), XPathVal::NodeSet(ns)) => ns
            .iter()
            .any(|n| xpath_cmp_str_pair(s, op, &n.string_value())),
        (XPathVal::NodeSet(ns), XPathVal::Bool(b)) => {
            xpath_eval_cmp(&XPathVal::Bool(!ns.is_empty()), op, &XPathVal::Bool(*b))
        }
        (XPathVal::Bool(b), XPathVal::NodeSet(ns)) => {
            xpath_eval_cmp(&XPathVal::Bool(*b), op, &XPathVal::Bool(!ns.is_empty()))
        }
        _ => match op {
            XPathBinOp::Eq | XPathBinOp::Ne => {
                if matches!(lhs, XPathVal::Bool(_)) || matches!(rhs, XPathVal::Bool(_)) {
                    let eq = lhs.to_bool() == rhs.to_bool();
                    if matches!(op, XPathBinOp::Eq) {
                        eq
                    } else {
                        !eq
                    }
                } else if matches!(lhs, XPathVal::Num(_)) || matches!(rhs, XPathVal::Num(_)) {
                    xpath_cmp_f64(lhs.to_num(), op, rhs.to_num())
                } else {
                    let eq = lhs.to_str() == rhs.to_str();
                    if matches!(op, XPathBinOp::Eq) {
                        eq
                    } else {
                        !eq
                    }
                }
            }
            _ => {
                let na = lhs.to_num();
                let nb = rhs.to_num();
                if na.is_nan() || nb.is_nan() {
                    false
                } else {
                    xpath_cmp_f64(na, op, nb)
                }
            }
        },
    }
}

fn eval_xpath_pred_list<'a>(
    root: &'a XmlNode,
    mut group: Vec<SelectedXml<'a>>,
    preds: &[XPathExpr],
    in_pred_depth: usize,
) -> Result<Vec<SelectedXml<'a>>, ExcelError> {
    for pred in preds {
        let total = group.len();
        let mut next = Vec::with_capacity(total);
        for (idx, item) in group.into_iter().enumerate() {
            let val = eval_xpath_expr(root, pred, &item, idx + 1, total, in_pred_depth + 1)?;
            let keep = match val {
                XPathVal::Num(n) => !n.is_nan() && n == ((idx + 1) as f64),
                other => other.to_bool(),
            };
            if keep {
                next.push(item);
            }
        }
        group = next;
    }
    Ok(group)
}

fn apply_xpath_steps<'a>(
    root: &'a XmlNode,
    mut current: Vec<SelectedXml<'a>>,
    steps: &[XPathStep],
    in_pred_depth: usize,
) -> Result<Vec<SelectedXml<'a>>, ExcelError> {
    for step in steps {
        // Note: `text()` steps evaluate into `SelectedXml::TextNode` so `fn_filterxml` maps each
        // selected text node to `#VALUE!` (scalar `#VALUE!` for 1 node, `N x 1` spill for `N > 1`
        // such as `//r/text()` split by XML comments), while intermediate `text()` steps and
        // predicate `text()` steps retain full axis/string semantics.

        let mut candidate_groups: Vec<Vec<SelectedXml<'a>>> = Vec::new();
        validate_step_node_test_prefix(root, step.axis, &step.node_test)?;
        for item in &current {
            if let SelectedXml::Attr { owner_path, .. }
            | SelectedXml::NamespaceNode { owner_path, .. } = item
            {
                // P27-XML-05 + P35-T10 + P36-T11: Support `self::`, `descendant-or-self::`,
                // `..`/`parent::`, `ancestor::`, `ancestor-or-self::`, `following::`,
                // `preceding::` starting from attribute or namespace nodes.
                match step.axis {
                    XPathAxis::SelfAxis | XPathAxis::DescendantOrSelf => {
                        if step.node_test == "node()" {
                            candidate_groups.push(vec![item.clone()]);
                        }
                    }
                    XPathAxis::Parent => {
                        if let Some(&owner) = owner_path.last() {
                            if xpath_node_test_matches(root, owner, &step.node_test) {
                                candidate_groups
                                    .push(vec![SelectedXml::Element(owner_path.clone())]);
                            }
                        }
                    }
                    XPathAxis::Ancestor | XPathAxis::AncestorOrSelf => {
                        let mut grp = Vec::new();
                        if step.axis == XPathAxis::AncestorOrSelf && step.node_test == "node()" {
                            grp.push(item.clone());
                        }
                        for len in (1..=owner_path.len()).rev() {
                            let sub = owner_path[..len].to_vec();
                            if let Some(&anc) = sub.last() {
                                if xpath_node_test_matches(root, anc, &step.node_test) {
                                    grp.push(SelectedXml::Element(sub));
                                }
                            }
                        }
                        if !grp.is_empty() {
                            candidate_groups.push(grp);
                        }
                    }
                    XPathAxis::Following | XPathAxis::Preceding => {
                        let grp = eval_following_or_preceding(
                            root,
                            item,
                            step.axis == XPathAxis::Following,
                            &step.node_test,
                        );
                        if !grp.is_empty() {
                            candidate_groups.push(grp);
                        }
                    }
                    _ => {}
                }
                continue;
            }
            if let SelectedXml::TextNode {
                owner_path,
                sub_idx,
                ..
            }
            | SelectedXml::CommentNode {
                owner_path,
                sub_idx,
                ..
            }
            | SelectedXml::PiNode {
                owner_path,
                sub_idx,
                ..
            } = item
            {
                // P28-T15 + P34-T11 + P35-T10 + P36-T11: Support axis navigation starting from non-element nodes.
                match step.axis {
                    XPathAxis::SelfAxis | XPathAxis::DescendantOrSelf => {
                        if non_elem_matches_self(item, &step.node_test) {
                            candidate_groups.push(vec![item.clone()]);
                        }
                    }
                    XPathAxis::Parent => {
                        if let Some(&owner) = owner_path.last() {
                            if xpath_node_test_matches(root, owner, &step.node_test) {
                                candidate_groups
                                    .push(vec![SelectedXml::Element(owner_path.clone())]);
                            }
                        }
                    }
                    XPathAxis::Ancestor | XPathAxis::AncestorOrSelf => {
                        let mut grp = Vec::new();
                        if step.axis == XPathAxis::AncestorOrSelf
                            && non_elem_matches_self(item, &step.node_test)
                        {
                            grp.push(item.clone());
                        }
                        for len in (1..=owner_path.len()).rev() {
                            let sub = owner_path[..len].to_vec();
                            if let Some(&anc) = sub.last() {
                                if xpath_node_test_matches(root, anc, &step.node_test) {
                                    grp.push(SelectedXml::Element(sub));
                                }
                            }
                        }
                        if !grp.is_empty() {
                            candidate_groups.push(grp);
                        }
                    }
                    XPathAxis::FollowingSibling | XPathAxis::PrecedingSibling => {
                        if let Some(&owner) = owner_path.last() {
                            let mut grp = Vec::new();
                            let indices: Vec<usize> = if step.axis == XPathAxis::FollowingSibling {
                                ((*sub_idx + 1)..owner.children.len()).collect()
                            } else {
                                (0..*sub_idx).rev().collect()
                            };
                            for ci in indices {
                                if let Some(ch) = owner.children.get(ci) {
                                    push_matching_child(
                                        root,
                                        owner_path,
                                        ci,
                                        ch,
                                        &step.node_test,
                                        &mut grp,
                                    );
                                }
                            }
                            if !grp.is_empty() {
                                candidate_groups.push(grp);
                            }
                        }
                    }
                    XPathAxis::Following | XPathAxis::Preceding => {
                        let grp = eval_following_or_preceding(
                            root,
                            item,
                            step.axis == XPathAxis::Following,
                            &step.node_test,
                        );
                        if !grp.is_empty() {
                            candidate_groups.push(grp);
                        }
                    }
                    _ => {}
                }
                continue;
            }
            let SelectedXml::Element(path) = item else {
                continue;
            };
            let Some(&node) = path.last() else {
                continue;
            };

            // `//@attr` shorthand
            if step.axis == XPathAxis::DescendantShorthand {
                if let Some(attr_name) = step.node_test.strip_prefix('@') {
                    let mut grp = Vec::new();
                    collect_descendant_attrs(root, path, attr_name, &mut grp);
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                    continue;
                }
            }

            match step.axis {
                XPathAxis::Attribute => {
                    let mut grp = Vec::new();
                    for (idx, (k, v, ns_uri)) in node.attrs.iter().enumerate() {
                        if xpath_attr_test_matches(root, k, ns_uri, &step.node_test) {
                            grp.push(SelectedXml::Attr {
                                owner_path: path.clone(),
                                doc_id: node.doc_id,
                                attr_idx: idx + 1,
                                name: k.clone(),
                                val: v.clone(),
                                ns_uri: ns_uri.clone(),
                            });
                        }
                    }
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                }
                XPathAxis::Namespace => {
                    let mut grp = Vec::new();
                    for (idx, (pref, uri)) in node.ns_scope.iter().enumerate() {
                        if step.node_test == "*"
                            || step.node_test == "node()"
                            || pref == &step.node_test
                        {
                            grp.push(SelectedXml::NamespaceNode {
                                owner_path: path.clone(),
                                doc_id: node.doc_id,
                                ns_idx: idx + 1,
                                prefix: pref.clone(),
                                uri: uri.clone(),
                            });
                        }
                    }
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                }
                XPathAxis::SelfAxis => {
                    if xpath_node_test_matches(root, node, &step.node_test) {
                        candidate_groups.push(vec![SelectedXml::Element(path.clone())]);
                    }
                }
                XPathAxis::Parent => {
                    if path.len() > 1 {
                        let mut p = path.clone();
                        p.pop();
                        if let Some(&par) = p.last() {
                            if xpath_node_test_matches(root, par, &step.node_test) {
                                candidate_groups.push(vec![SelectedXml::Element(p)]);
                            }
                        }
                    }
                }
                XPathAxis::Ancestor | XPathAxis::AncestorOrSelf => {
                    let mut grp = Vec::new();
                    let max_len = if step.axis == XPathAxis::AncestorOrSelf {
                        path.len()
                    } else {
                        path.len().saturating_sub(1)
                    };
                    for len in (1..=max_len).rev() {
                        let sub = path[..len].to_vec();
                        if let Some(&anc) = sub.last() {
                            if xpath_node_test_matches(root, anc, &step.node_test) {
                                grp.push(SelectedXml::Element(sub));
                            }
                        }
                    }
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                }
                XPathAxis::Child => {
                    let mut grp = Vec::new();
                    for (ci, ch) in node.children.iter().enumerate() {
                        push_matching_child(root, path, ci, ch, &step.node_test, &mut grp);
                    }
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                }
                XPathAxis::DescendantShorthand => {
                    collect_descendant_groups(root, path, &step.node_test, &mut candidate_groups);
                }
                XPathAxis::Descendant | XPathAxis::DescendantOrSelf => {
                    let mut grp = Vec::new();
                    if step.axis == XPathAxis::DescendantOrSelf
                        && xpath_node_test_matches(root, node, &step.node_test)
                    {
                        grp.push(SelectedXml::Element(path.clone()));
                    }
                    collect_descendants_flat(root, path, &step.node_test, &mut grp);
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                }
                XPathAxis::FollowingSibling | XPathAxis::PrecedingSibling => {
                    if path.len() > 1 {
                        let parent_path = &path[..path.len() - 1];
                        if let Some(&parent) = parent_path.last() {
                            if let Some(pos) = parent.children.iter().position(
                                |c| matches!(c, XmlChild::Element(el) if el.doc_id == node.doc_id),
                            ) {
                                let mut grp = Vec::new();
                                let indices: Vec<usize> =
                                    if step.axis == XPathAxis::FollowingSibling {
                                        ((pos + 1)..parent.children.len()).collect()
                                    } else {
                                        (0..pos).rev().collect()
                                    };
                                for ci in indices {
                                    if let Some(ch) = parent.children.get(ci) {
                                        push_matching_child(
                                            root,
                                            parent_path,
                                            ci,
                                            ch,
                                            &step.node_test,
                                            &mut grp,
                                        );
                                    }
                                }
                                if !grp.is_empty() {
                                    candidate_groups.push(grp);
                                }
                            }
                        }
                    }
                }
                XPathAxis::Following | XPathAxis::Preceding => {
                    let grp = eval_following_or_preceding(
                        root,
                        item,
                        step.axis == XPathAxis::Following,
                        &step.node_test,
                    );
                    if !grp.is_empty() {
                        candidate_groups.push(grp);
                    }
                }
            }
        }

        let mut survived = Vec::new();
        for grp in candidate_groups {
            let kept = eval_xpath_pred_list(root, grp, &step.preds, in_pred_depth)?;
            survived.extend(kept);
        }
        if step.axis.is_reverse() || survived.len() > 1 {
            survived.sort_by_key(SelectedXml::sort_key);
            survived.dedup_by(|a, b| a.sort_key() == b.sort_key());
        }
        current = survived;
    }
    Ok(current)
}

fn eval_xpath_expr<'a>(
    root: &'a XmlNode,
    expr: &XPathExpr,
    ctx_node: &SelectedXml<'a>,
    one_based: usize,
    total: usize,
    in_pred_depth: usize,
) -> Result<XPathVal<'a>, ExcelError> {
    if in_pred_depth > 64 {
        return Err(ExcelError::Value);
    }
    match expr {
        XPathExpr::Num(n) => Ok(XPathVal::Num(*n)),
        XPathExpr::Str(s) => Ok(XPathVal::Str(s.clone())),
        XPathExpr::UnaryNeg(inner) => {
            let v = eval_xpath_expr(root, inner, ctx_node, one_based, total, in_pred_depth)?;
            Ok(XPathVal::Num(-v.to_num()))
        }
        XPathExpr::Path { absolute, steps } => {
            let start_nodes = if *absolute {
                vec![SelectedXml::Element(vec![root])]
            } else {
                vec![ctx_node.clone()]
            };
            let ns = apply_xpath_steps(root, start_nodes, steps, in_pred_depth)?;
            Ok(XPathVal::NodeSet(ns))
        }
        XPathExpr::Filter {
            primary,
            preds,
            tail,
        } => {
            let v = eval_xpath_expr(root, primary, ctx_node, one_based, total, in_pred_depth)?;
            let XPathVal::NodeSet(mut ns) = v else {
                return Err(ExcelError::Value);
            };
            if !preds.is_empty() {
                ns = eval_xpath_pred_list(root, ns, preds, in_pred_depth)?;
            }
            if !tail.is_empty() {
                ns = apply_xpath_steps(root, ns, tail, in_pred_depth)?;
            }
            Ok(XPathVal::NodeSet(ns))
        }
        XPathExpr::Union(branches) => {
            let mut all = Vec::new();
            for b in branches {
                let XPathVal::NodeSet(ns) =
                    eval_xpath_expr(root, b, ctx_node, one_based, total, in_pred_depth)?
                else {
                    return Err(ExcelError::Value);
                };
                all.extend(ns);
            }
            all.sort_by_key(SelectedXml::sort_key);
            all.dedup_by(|a, b| a.sort_key() == b.sort_key());
            Ok(XPathVal::NodeSet(all))
        }
        XPathExpr::Binary(lhs_e, op, rhs_e) => match op {
            XPathBinOp::Or => {
                let l = eval_xpath_expr(root, lhs_e, ctx_node, one_based, total, in_pred_depth)?;
                if l.to_bool() {
                    Ok(XPathVal::Bool(true))
                } else {
                    let r =
                        eval_xpath_expr(root, rhs_e, ctx_node, one_based, total, in_pred_depth)?;
                    Ok(XPathVal::Bool(r.to_bool()))
                }
            }
            XPathBinOp::And => {
                let l = eval_xpath_expr(root, lhs_e, ctx_node, one_based, total, in_pred_depth)?;
                if !l.to_bool() {
                    Ok(XPathVal::Bool(false))
                } else {
                    let r =
                        eval_xpath_expr(root, rhs_e, ctx_node, one_based, total, in_pred_depth)?;
                    Ok(XPathVal::Bool(r.to_bool()))
                }
            }
            XPathBinOp::Eq
            | XPathBinOp::Ne
            | XPathBinOp::Lt
            | XPathBinOp::Le
            | XPathBinOp::Gt
            | XPathBinOp::Ge => {
                let l = eval_xpath_expr(root, lhs_e, ctx_node, one_based, total, in_pred_depth)?;
                let r = eval_xpath_expr(root, rhs_e, ctx_node, one_based, total, in_pred_depth)?;
                Ok(XPathVal::Bool(xpath_eval_cmp(&l, *op, &r)))
            }
            XPathBinOp::Add
            | XPathBinOp::Sub
            | XPathBinOp::Mul
            | XPathBinOp::Div
            | XPathBinOp::Mod => {
                let a = eval_xpath_expr(root, lhs_e, ctx_node, one_based, total, in_pred_depth)?
                    .to_num();
                let b = eval_xpath_expr(root, rhs_e, ctx_node, one_based, total, in_pred_depth)?
                    .to_num();
                let out = match op {
                    XPathBinOp::Add => a + b,
                    XPathBinOp::Sub => a - b,
                    XPathBinOp::Mul => a * b,
                    XPathBinOp::Div => a / b,
                    XPathBinOp::Mod => a % b,
                    _ => f64::NAN,
                };
                Ok(XPathVal::Num(out))
            }
        },
        XPathExpr::FuncCall { name, args } => {
            let mut vals = Vec::with_capacity(args.len());
            for a in args {
                vals.push(eval_xpath_expr(
                    root,
                    a,
                    ctx_node,
                    one_based,
                    total,
                    in_pred_depth,
                )?);
            }
            match name.as_str() {
                "position" => {
                    if !vals.is_empty() {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Num(one_based as f64))
                }
                "last" => {
                    if !vals.is_empty() {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Num(total as f64))
                }
                "true" => {
                    if !vals.is_empty() {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Bool(true))
                }
                "false" => {
                    if !vals.is_empty() {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Bool(false))
                }
                "not" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Bool(!vals[0].to_bool()))
                }
                "boolean" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Bool(vals[0].to_bool()))
                }
                "count" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    let XPathVal::NodeSet(ns) = &vals[0] else {
                        return Err(ExcelError::Value);
                    };
                    Ok(XPathVal::Num(ns.len() as f64))
                }
                "sum" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    let XPathVal::NodeSet(ns) = &vals[0] else {
                        return Err(ExcelError::Value);
                    };
                    let mut s = 0.0_f64;
                    for n in ns {
                        s += parse_xpath_number(&n.string_value());
                    }
                    Ok(XPathVal::Num(s))
                }
                "string" => {
                    if vals.len() > 1 {
                        return Err(ExcelError::Value);
                    }
                    let s = if vals.is_empty() {
                        ctx_node.string_value()
                    } else {
                        vals[0].to_str()
                    };
                    Ok(XPathVal::Str(s))
                }
                "string-length" => {
                    if vals.len() > 1 {
                        return Err(ExcelError::Value);
                    }
                    let s = if vals.is_empty() {
                        ctx_node.string_value()
                    } else {
                        vals[0].to_str()
                    };
                    // P36-T11: MSXML6 `string-length()` counts valid Unicode scalar values
                    // (combining valid UTF-16 surrogate pairs to 1, skipping lone surrogates
                    // produced by UTF-16 `substring()` slices such as `substring('😀ab',1,1)`).
                    let u16s = super::excel_formula_xll_calc::excel_str_to_utf16(&s);
                    let mut count = 0usize;
                    let mut idx = 0usize;
                    while idx < u16s.len() {
                        let u = u16s[idx];
                        if (0xD800..=0xDBFF).contains(&u) {
                            if u16s
                                .get(idx + 1)
                                .is_some_and(|&lo| (0xDC00..=0xDFFF).contains(&lo))
                            {
                                count += 1;
                                idx += 2;
                            } else {
                                idx += 1;
                            }
                        } else if (0xDC00..=0xDFFF).contains(&u) {
                            idx += 1;
                        } else {
                            count += 1;
                            idx += 1;
                        }
                    }
                    Ok(XPathVal::Num(count as f64))
                }
                "contains" => {
                    if vals.len() != 2 {
                        return Err(ExcelError::Value);
                    }
                    // P37-T06: MSXML6 XPath string ops operate on UTF-16 `WCHAR` units so lone
                    // surrogates from `substring()` match halves of astral surrogate pairs.
                    let hay = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[0].to_str());
                    let ndl = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[1].to_str());
                    let matched =
                        ndl.is_empty() || hay.windows(ndl.len()).any(|w| w == ndl.as_slice());
                    Ok(XPathVal::Bool(matched))
                }
                "starts-with" => {
                    if vals.len() != 2 {
                        return Err(ExcelError::Value);
                    }
                    let hay = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[0].to_str());
                    let ndl = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[1].to_str());
                    Ok(XPathVal::Bool(hay.starts_with(&ndl)))
                }
                "concat" => {
                    if vals.len() < 2 {
                        return Err(ExcelError::Value);
                    }
                    let mut out_u16: Vec<u16> = Vec::new();
                    for v in &vals {
                        out_u16.extend_from_slice(
                            &super::excel_formula_xll_calc::excel_str_to_utf16(&v.to_str()),
                        );
                    }
                    Ok(XPathVal::Str(
                        super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16),
                    ))
                }
                "normalize-space" => {
                    if vals.len() > 1 {
                        return Err(ExcelError::Value);
                    }
                    let s = if vals.is_empty() {
                        ctx_node.string_value()
                    } else {
                        vals[0].to_str()
                    };
                    // W3C XPath 1.0 `normalize-space`: collapse ONLY XML `S` (`#x20 | #x9 | #xD | #xA`).
                    let norm = s
                        .split([' ', '\t', '\r', '\n'])
                        .filter(|part| !part.is_empty())
                        .collect::<Vec<_>>()
                        .join(" ");
                    Ok(XPathVal::Str(norm))
                }
                "substring" => {
                    if vals.len() < 2 || vals.len() > 3 {
                        return Err(ExcelError::Value);
                    }
                    let xpath_round = |v: f64| -> f64 {
                        if v.is_nan() || v.is_infinite() || v == 0.0 {
                            v
                        } else if (-0.5..0.0).contains(&v) {
                            -0.0_f64
                        } else {
                            (v + 0.5).floor()
                        }
                    };
                    // P36-T11: MSXML6 `substring()` indexes UTF-16 `WCHAR` code units
                    // (splitting astral surrogate pairs on 1-based UTF-16 positions).
                    let units =
                        super::excel_formula_xll_calc::excel_str_to_utf16(&vals[0].to_str());
                    let start = xpath_round(vals[1].to_num());
                    if start.is_nan() {
                        return Ok(XPathVal::Str(String::new()));
                    }
                    let len = if vals.len() == 3 {
                        xpath_round(vals[2].to_num())
                    } else {
                        f64::INFINITY
                    };
                    if len.is_nan() {
                        return Ok(XPathVal::Str(String::new()));
                    }
                    let end = start + len;
                    let mut sliced: Vec<u16> = Vec::new();
                    for (idx, u) in units.into_iter().enumerate() {
                        let p = (idx + 1) as f64;
                        if p >= start && p < end {
                            sliced.push(u);
                        }
                    }
                    Ok(XPathVal::Str(
                        super::excel_formula_xll_calc::excel_utf16_to_str(&sliced),
                    ))
                }
                "substring-before" => {
                    if vals.len() != 2 {
                        return Err(ExcelError::Value);
                    }
                    let hay = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[0].to_str());
                    let sep = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[1].to_str());
                    let res = if sep.is_empty() {
                        String::new()
                    } else if let Some(pos) =
                        hay.windows(sep.len()).position(|w| w == sep.as_slice())
                    {
                        super::excel_formula_xll_calc::excel_utf16_to_str(&hay[..pos])
                    } else {
                        String::new()
                    };
                    Ok(XPathVal::Str(res))
                }
                "substring-after" => {
                    if vals.len() != 2 {
                        return Err(ExcelError::Value);
                    }
                    let hay = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[0].to_str());
                    let sep = super::excel_formula_xll_calc::excel_str_to_utf16(&vals[1].to_str());
                    let res = if sep.is_empty() {
                        super::excel_formula_xll_calc::excel_utf16_to_str(&hay)
                    } else if let Some(pos) =
                        hay.windows(sep.len()).position(|w| w == sep.as_slice())
                    {
                        super::excel_formula_xll_calc::excel_utf16_to_str(&hay[pos + sep.len()..])
                    } else {
                        String::new()
                    };
                    Ok(XPathVal::Str(res))
                }
                "translate" => {
                    if vals.len() != 3 {
                        return Err(ExcelError::Value);
                    }
                    // P37-T06 + P38-T06: Exact MSXML6 `translate` UTF-16 `wchar_t` stepping:
                    // valid surrogate pairs (`hi in 0xD800..=0xDBFF`, `lo in 0xDC00..=0xDFFF`)
                    // consume 2 `wchar_t`; lone high surrogates key on `(hi, next_or_nul)` while
                    // advancing 1 `wchar_t` (leaving trailing BMP chars like `'x'` translatable and
                    // preventing lone high surrogates in `src` from matching trailing-NUL `from`),
                    // while `to` substitution emits both `[hi, next_or_nul]`.
                    #[derive(Clone, Copy, PartialEq, Eq)]
                    enum MsxmlTranslateUnit {
                        Single(u16),
                        ValidPair(u16, u16),
                        LoneHigh { hi: u16, next: u16 },
                    }
                    let key_of = |u: MsxmlTranslateUnit| -> (u16, Option<u16>) {
                        match u {
                            MsxmlTranslateUnit::Single(w) => (w, None),
                            MsxmlTranslateUnit::ValidPair(hi, lo) => (hi, Some(lo)),
                            MsxmlTranslateUnit::LoneHigh { hi, next } => (hi, Some(next)),
                        }
                    };
                    let decode_units = |s: &str| -> Vec<MsxmlTranslateUnit> {
                        let u16s = super::excel_formula_xll_calc::excel_str_to_utf16(s);
                        let mut out = Vec::with_capacity(u16s.len());
                        let mut i = 0usize;
                        while i < u16s.len() {
                            let w = u16s[i];
                            if (0xD800..=0xDBFF).contains(&w) {
                                let next = u16s.get(i + 1).copied().unwrap_or(0x0000);
                                if i + 1 < u16s.len() && (0xDC00..=0xDFFF).contains(&next) {
                                    out.push(MsxmlTranslateUnit::ValidPair(w, next));
                                    i += 2;
                                } else {
                                    out.push(MsxmlTranslateUnit::LoneHigh { hi: w, next });
                                    i += 1;
                                }
                            } else {
                                out.push(MsxmlTranslateUnit::Single(w));
                                i += 1;
                            }
                        }
                        out
                    };
                    let s_units = decode_units(&vals[0].to_str());
                    let from_units = decode_units(&vals[1].to_str());
                    let to_units = decode_units(&vals[2].to_str());
                    let mut out_u16: Vec<u16> = Vec::with_capacity(s_units.len() * 2);
                    for u in s_units {
                        let k = key_of(u);
                        if let Some(pos) = from_units.iter().position(|&fu| key_of(fu) == k) {
                            if let Some(&rep) = to_units.get(pos) {
                                match rep {
                                    MsxmlTranslateUnit::Single(w) => out_u16.push(w),
                                    MsxmlTranslateUnit::ValidPair(hi, lo) => {
                                        out_u16.push(hi);
                                        out_u16.push(lo);
                                    }
                                    MsxmlTranslateUnit::LoneHigh { hi, next } => {
                                        out_u16.push(hi);
                                        out_u16.push(next);
                                    }
                                }
                            }
                        } else {
                            match u {
                                MsxmlTranslateUnit::Single(w) => out_u16.push(w),
                                MsxmlTranslateUnit::ValidPair(hi, lo) => {
                                    out_u16.push(hi);
                                    out_u16.push(lo);
                                }
                                MsxmlTranslateUnit::LoneHigh { hi, .. } => {
                                    out_u16.push(hi);
                                }
                            }
                        }
                    }
                    Ok(XPathVal::Str(
                        super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16),
                    ))
                }
                "namespace-uri" => {
                    if vals.len() > 1 {
                        return Err(ExcelError::Value);
                    }
                    let uri = if vals.is_empty() {
                        ctx_node.namespace_uri().to_string()
                    } else if let XPathVal::NodeSet(ns) = &vals[0] {
                        ns.first()
                            .map(|n| n.namespace_uri().to_string())
                            .unwrap_or_default()
                    } else {
                        return Err(ExcelError::Value);
                    };
                    Ok(XPathVal::Str(uri))
                }
                "name" | "local-name" => {
                    if vals.len() > 1 {
                        return Err(ExcelError::Value);
                    }
                    let raw_name = if vals.is_empty() {
                        ctx_node.node_name().to_string()
                    } else if let XPathVal::NodeSet(ns) = &vals[0] {
                        ns.first()
                            .map(|n| n.node_name().to_string())
                            .unwrap_or_default()
                    } else {
                        return Err(ExcelError::Value);
                    };
                    let out = if name == "local-name" {
                        raw_name
                            .rsplit_once(':')
                            .map(|(_, loc)| loc.to_string())
                            .unwrap_or(raw_name)
                    } else {
                        raw_name
                    };
                    Ok(XPathVal::Str(out))
                }
                "number" => {
                    if vals.len() > 1 {
                        return Err(ExcelError::Value);
                    }
                    let n = if vals.is_empty() {
                        parse_xpath_number(&ctx_node.string_value())
                    } else {
                        vals[0].to_num()
                    };
                    Ok(XPathVal::Num(n))
                }
                "floor" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Num(vals[0].to_num().floor()))
                }
                "ceiling" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    Ok(XPathVal::Num(vals[0].to_num().ceil()))
                }
                "round" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    let x = vals[0].to_num();
                    // P36-T11: W3C XPath 1.0 §4.4 / MSXML6 preserves `-0.0` for `-0.5 <= x < 0.0`
                    // so `1 div round(-0.5)` evaluates to `-Infinity < 0`.
                    let r = if x.is_nan() || x.is_infinite() || x == 0.0 {
                        x
                    } else if (-0.5..0.0).contains(&x) {
                        -0.0_f64
                    } else {
                        (x + 0.5).floor()
                    };
                    Ok(XPathVal::Num(r))
                }
                "lang" => {
                    if vals.len() != 1 {
                        return Err(ExcelError::Value);
                    }
                    let target = vals[0].to_str();
                    let path: &[&XmlNode] = match ctx_node {
                        SelectedXml::Element(p) => p,
                        SelectedXml::Attr { owner_path, .. }
                        | SelectedXml::NamespaceNode { owner_path, .. }
                        | SelectedXml::TextNode { owner_path, .. }
                        | SelectedXml::CommentNode { owner_path, .. }
                        | SelectedXml::PiNode { owner_path, .. } => owner_path,
                    };
                    let found_lang = path.iter().rev().find_map(|el| {
                        el.attrs
                            .iter()
                            .find(|(k, _, _)| k == "xml:lang")
                            .map(|(_, v, _)| v.as_str())
                    });
                    let matched = if let Some(lang) = found_lang {
                        lang.eq_ignore_ascii_case(&target)
                            || (lang.len() > target.len()
                                && lang
                                    .get(..target.len())
                                    .is_some_and(|pref| pref.eq_ignore_ascii_case(&target))
                                && lang.as_bytes().get(target.len()) == Some(&b'-'))
                    } else {
                        false
                    };
                    Ok(XPathVal::Bool(matched))
                }
                _ => Err(ExcelError::Value),
            }
        }
    }
}

fn eval_xpath_union<'a>(root: &'a XmlNode, expr: &str) -> Result<Vec<SelectedXml<'a>>, ExcelError> {
    let parsed = parse_xpath_expr(expr)?;
    let root_ctx = SelectedXml::Element(vec![root]);
    match eval_xpath_expr(root, &parsed, &root_ctx, 1, 1, 0)? {
        XPathVal::NodeSet(ns) => Ok(ns),
        _ => Err(ExcelError::Value),
    }
}

fn xml_text_to_cell_value(s: String, preserve_ws: bool, date_1904: bool) -> CellValue {
    // P27-XML-01: Normalize `\r\n` and standalone `\r` (including decoded `&#13;`) to `\n`
    // matching Excel's cell-string normalization on `FILTERXML` outputs.
    let s = if s.contains('\r') {
        s.replace("\r\n", "\n").replace('\r', "\n")
    } else {
        s
    };
    // Exact XML 1.0 `S` whitespace (`SP`/`HT`/`CR`/`LF`): preserve NBSP (`\u{00A0}`) and
    // ideographic space (`\u{3000}`) as non-empty text without numeric coercion, and preserve
    // whitespace-only CDATA / `xml:space="preserve"` text nodes (P28-T14).
    let trimmed = s.trim_matches([' ', '\t', '\r', '\n']);
    if trimmed.is_empty() {
        return if preserve_ws && !s.is_empty() {
            CellValue::Text(s)
        } else {
            CellValue::Error(ExcelError::Value)
        };
    }
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return CellValue::Bool(true);
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return CellValue::Bool(false);
    }
    // Exact EXCEL.EXE cell-input coercion: 15-sig-fig numeric parsing, currency (`$100`),
    // percent (`50%`), comma grouping (`1,234.5`), accounting negatives (`(100)`), and
    // ISO date/time strings (`2026-06-15`, `12:30:00`).
    if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(trimmed) {
        if n.is_finite() {
            return CellValue::Number(normalize_zero(n));
        }
    }
    if let Ok(Some((full, _, _))) = parse_datetime_text_f64(trimmed, date_1904) {
        if full.is_finite() {
            return CellValue::Number(normalize_zero(full));
        }
    }
    CellValue::Text(s)
}

fn fn_filterxml(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let xml_str = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let xpath_str = match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let root = match parse_xml_dom(&xml_str) {
        Ok(r) => r,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };

    let selected = match eval_xpath_union(&root, &xpath_str) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if selected.is_empty() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let date_1904 = ctx.date_1904();
    // Excel 16 / MSXML6 `selectNodes` (`EXCEL.EXE 0x01483985..0x01483b3b`,
    // `ev_8752b97b09c0278280d0c88189a8736f2971c731740603667b953d2fbfe05715`):
    // iterates `node->get_firstChild()` concatenating direct `NODE_TEXT`/`NODE_CDATA` children;
    // MSXML `Attribute` has a `NODE_TEXT` child while `TextNode`/`CommentNode`/`PiNode`/
    // `NamespaceNode` return `S_FALSE` -> `#VALUE!`, spilling `N x 1` when `N > 1`
    // (with each merged Text+CDATA segment expanding to its DOM node count on `/text()`).
    let mut cells: Vec<CellValue> = Vec::with_capacity(selected.len());
    for node in &selected {
        match node {
            SelectedXml::TextNode { dom_segments, .. } => {
                for _ in 0..(*dom_segments).max(1) {
                    cells.push(CellValue::Error(ExcelError::Value));
                }
            }
            SelectedXml::CommentNode { .. } | SelectedXml::PiNode { .. } => {
                cells.push(CellValue::Error(ExcelError::Value));
            }
            _ => {
                let (s, p) = node.extract_text();
                cells.push(xml_text_to_cell_value(s, p, date_1904));
            }
        }
    }
    if cells.len() == 1 {
        return EvalValue::Scalar(
            cells
                .into_iter()
                .next()
                .unwrap_or(CellValue::Error(ExcelError::Value)),
        );
    }
    EvalValue::Array(cells.into_iter().map(|c| vec![c]).collect())
}

#[derive(Debug, Clone, PartialEq)]
pub(crate) struct EvaluatedImageCell {
    pub source: String,
    pub alt_text: String,
    pub sizing: u8,
    pub height: Option<f64>,
    pub width: Option<f64>,
}

/// Validates inline `data:image/*;base64,...` URIs for cell `=IMAGE()` rendering without network calls.
pub(crate) fn is_data_image_uri(source: &str) -> bool {
    if source.is_empty()
        || source.len() > 16_000_000
        || source.chars().any(|c| c.is_whitespace() || c.is_control())
    {
        return false;
    }
    let Some(rest) = source.get(5..).filter(|_| {
        source
            .as_bytes()
            .get(..5)
            .is_some_and(|p| p.eq_ignore_ascii_case(b"data:"))
    }) else {
        return false;
    };
    let Some((header, payload)) = rest.split_once(',') else {
        return false;
    };
    if payload.len() < 4 {
        return false;
    }
    matches!(
        header.to_ascii_lowercase().as_str(),
        "image/png;base64"
            | "image/jpeg;base64"
            | "image/jpg;base64"
            | "image/gif;base64"
            | "image/bmp;base64"
            | "image/webp;base64"
    )
}

/// Validates `=IMAGE()` sources (`https://`, `http://`, or bounded `data:image/*;base64,...` URIs).
pub(crate) fn is_valid_image_source(source: &str) -> bool {
    is_data_image_uri(source) || crate::grid::workbook::is_valid_webservice_url(source)
}

fn eval_image_cell_args(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Result<EvaluatedImageCell, ExcelError> {
    if args.is_empty() || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let Some(src_expr) = args[0].as_ref() else {
        return Err(ExcelError::Value);
    };
    let source = coerce_to_text(&eval_to_scalar(src_expr, ctx))?
        .trim()
        .to_string();
    if !is_valid_image_source(&source) {
        return Err(ExcelError::Value);
    }
    let alt_text = if let Some(Some(alt_expr)) = args.get(1) {
        coerce_to_text(&eval_to_scalar(alt_expr, ctx))?
    } else {
        String::new()
    };
    let sizing = if let Some(Some(sz_expr)) = args.get(2) {
        let num = coerce_to_number_in_epoch(&eval_to_scalar(sz_expr, ctx), ctx.date_1904())?;
        let val = f64_to_i64_finite(num)?;
        if !(0..=3).contains(&val) {
            return Err(ExcelError::Value);
        }
        val as u8
    } else {
        0
    };
    let parse_dim = |idx: usize| -> Result<Option<f64>, ExcelError> {
        let Some(expr) = args.get(idx).and_then(|o| o.as_ref()) else {
            return Ok(None);
        };
        let n = coerce_to_number_in_epoch(&eval_to_scalar(expr, ctx), ctx.date_1904())?;
        if !n.is_finite() || n <= 0.0 {
            return Err(ExcelError::Value);
        }
        Ok(Some(n))
    };
    let height = parse_dim(3)?;
    let width = parse_dim(4)?;
    if sizing == 3 && (height.is_none() || width.is_none()) {
        return Err(ExcelError::Value);
    }
    Ok(EvaluatedImageCell {
        source,
        alt_text,
        sizing,
        height,
        width,
    })
}

fn evaluate_image_expr(expr: &Expr, ctx: &EvalContext<'_>) -> Option<EvaluatedImageCell> {
    match expr {
        Expr::Call { name, args } => {
            let upper = name.to_ascii_uppercase();
            match upper.as_str() {
                "IMAGE" | "_XLFN.IMAGE" => eval_image_cell_args(args, ctx).ok(),
                "IF" => {
                    if args.len() < 2 {
                        return None;
                    }
                    let cond_expr = args[0].as_ref()?;
                    let cond = coerce_to_bool(&eval_to_scalar(cond_expr, ctx)).ok()?;
                    let branch = if cond {
                        args.get(1)?.as_ref()?
                    } else {
                        args.get(2)?.as_ref()?
                    };
                    evaluate_image_expr(branch, ctx)
                }
                "IFERROR" => {
                    if args.len() != 2 {
                        return None;
                    }
                    let first = args[0].as_ref()?;
                    let val = eval_to_scalar(first, ctx);
                    if matches!(val, CellValue::Error(_)) {
                        evaluate_image_expr(args[1].as_ref()?, ctx)
                    } else {
                        evaluate_image_expr(first, ctx)
                    }
                }
                "IFNA" => {
                    if args.len() != 2 {
                        return None;
                    }
                    let first = args[0].as_ref()?;
                    let val = eval_to_scalar(first, ctx);
                    if matches!(val, CellValue::Error(ExcelError::Na)) {
                        evaluate_image_expr(args[1].as_ref()?, ctx)
                    } else {
                        evaluate_image_expr(first, ctx)
                    }
                }
                _ => None,
            }
        }
        _ => None,
    }
}

pub(crate) fn evaluate_cell_image_formula(
    wb: &crate::grid::Workbook,
    sheet_idx: usize,
    coord: CellCoord,
    formula_str: &str,
) -> Option<EvaluatedImageCell> {
    let parsed = super::parser::parse_formula(formula_str).ok()?;
    let ctx = EvalContext::new(wb, sheet_idx, coord);
    evaluate_image_expr(&parsed, &ctx)
}

fn fn_image(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let meta = match eval_image_cell_args(args, ctx) {
        Ok(m) => m,
        Err(e) => return CellValue::Error(e),
    };
    if !is_data_image_uri(&meta.source) && !ctx.wb.webservice_enabled() {
        ctx.wb.record_blocked_webservice_url(&meta.source);
    }
    if meta.alt_text.is_empty() {
        CellValue::Text(meta.source)
    } else {
        CellValue::Text(meta.alt_text)
    }
}
