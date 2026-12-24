use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::ops::ControlFlow;
use std::sync::Arc;

use crate::grid::{CellCoord, GridError, StoredValue, Workbook};
use crate::{MAX_COLS, MAX_ROWS};

use super::ast::{Expr, PostfixOp, R1C1Axis, SheetRefTarget};
use super::eval::{resolve_structured_ref_area, MAX_ARRAY_CELLS};
use super::functions::is_builtin_function;
use super::parser::parse_formula;

/// Canonical workbook-wide cell identifier: `(lowercased_sheet_name_arc, CellCoord)`.
pub type CellKey = (Arc<str>, CellCoord);

/// Constructs a canonical `CellKey` with lowercased sheet name.
#[inline]
pub fn make_cell_key(sheet_name: &str, coord: CellCoord) -> CellKey {
    (Arc::from(sheet_name.to_lowercase()), coord)
}

/// Topological level batch emitted by `DependencyGraph::eval_levels_from`.
#[derive(Debug, Clone)]
pub struct EvalLevel {
    pub acyclic_cells: Vec<CellKey>,
    pub cycle_groups: Vec<Vec<CellKey>>,
}

/// Bounding box for a range precedent tracked without expanding millions of cells.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct RangeBox {
    pub sheet: SheetRefTarget,
    pub min_row: u32,
    pub max_row: u32,
    pub min_col: u16,
    pub max_col: u16,
}

impl RangeBox {
    pub fn contains_coord(&self, coord: CellCoord) -> bool {
        coord.row >= self.min_row
            && coord.row <= self.max_row
            && coord.col >= self.min_col
            && coord.col <= self.max_col
    }

    pub fn matches_sheet(&self, sheet_lower: &str, sheet_order_lower: &[String]) -> bool {
        match &self.sheet {
            SheetRefTarget::Current => false,
            SheetRefTarget::Sheet(s) => s.to_lowercase() == sheet_lower,
            SheetRefTarget::SheetRange(a, b) => {
                let a_low = a.to_lowercase();
                let b_low = b.to_lowercase();
                let pos_a = sheet_order_lower.iter().position(|s| s == &a_low);
                let pos_b = sheet_order_lower.iter().position(|s| s == &b_low);
                let pos_s = sheet_order_lower.iter().position(|s| s == sheet_lower);
                if let (Some(ia), Some(ib), Some(is)) = (pos_a, pos_b, pos_s) {
                    let (lo, hi) = if ia <= ib { (ia, ib) } else { (ib, ia) };
                    is >= lo && is <= hi
                } else {
                    false
                }
            }
            SheetRefTarget::External { .. } => false,
        }
    }
}

/// Extracted static precedents of a formula cell.
#[derive(Debug, Default, Clone)]
pub struct CellDeps {
    pub points: BTreeSet<CellKey>,
    pub ranges: Vec<RangeBox>,
    pub spill_origins: BTreeSet<CellKey>,
    pub sheets_referenced: BTreeSet<Arc<str>>,
    pub names_referenced: BTreeSet<String>,
    pub tables_referenced: BTreeSet<String>,
    pub has_3d_ref: bool,
    pub is_volatile: bool,
    pub uses_pivot_data: bool,
}

/// Walks an AST `Expr` and collects all cell, range, sheet, and defined-name dependencies.
pub fn extract_deps(expr: &Expr, current_sheet_lower: &str) -> CellDeps {
    extract_deps_with_names_at(expr, current_sheet_lower, None, None)
}

/// Walks an AST `Expr` and collects cell, range, sheet, and defined-name dependencies,
/// expanding transitive references inside workbook `DefinedName` definitions when `wb` is provided.
pub fn extract_deps_with_names(
    expr: &Expr,
    current_sheet_lower: &str,
    wb: Option<&Workbook>,
) -> CellDeps {
    extract_deps_with_names_at(expr, current_sheet_lower, None, wb)
}

/// Walks an AST `Expr` at `origin_coord` and collects cell, range, sheet, defined-name,
/// and structured-table dependencies.
pub fn extract_deps_with_names_at(
    expr: &Expr,
    current_sheet_lower: &str,
    origin_coord: Option<CellCoord>,
    wb: Option<&Workbook>,
) -> CellDeps {
    let sheet_arc: Arc<str> = Arc::from(current_sheet_lower);
    extract_deps_with_sheet_arc(expr, &sheet_arc, origin_coord, wb)
}

/// Fast-path dependency extraction reusing an already-interned `Arc<str>` sheet name.
pub fn extract_deps_with_sheet_arc(
    expr: &Expr,
    current_sheet_arc: &Arc<str>,
    origin_coord: Option<CellCoord>,
    wb: Option<&Workbook>,
) -> CellDeps {
    let mut deps = CellDeps::default();
    let mut visited_names: BTreeSet<(Option<String>, String)> = BTreeSet::new();
    let bound_locals: BTreeSet<String> = BTreeSet::new();
    collect_expr_deps(
        expr,
        current_sheet_arc,
        origin_coord,
        wb,
        &mut visited_names,
        &bound_locals,
        &mut deps,
    );
    deps
}

fn resolve_sheet_target(target: &SheetRefTarget, current_sheet_lower: &str) -> SheetRefTarget {
    match target {
        SheetRefTarget::Current => SheetRefTarget::Sheet(current_sheet_lower.to_string()),
        SheetRefTarget::Sheet(s) => SheetRefTarget::Sheet(s.to_lowercase()),
        SheetRefTarget::SheetRange(a, b) => {
            SheetRefTarget::SheetRange(a.to_lowercase(), b.to_lowercase())
        }
        SheetRefTarget::External { workbook, sheet } => SheetRefTarget::External {
            workbook: workbook.to_lowercase(),
            sheet: sheet.to_lowercase(),
        },
    }
}

fn record_sheet_target(target: &SheetRefTarget, deps: &mut CellDeps) {
    match target {
        SheetRefTarget::Current | SheetRefTarget::External { .. } => {}
        SheetRefTarget::Sheet(s) => {
            deps.sheets_referenced.insert(Arc::from(s.as_str()));
        }
        SheetRefTarget::SheetRange(a, b) => {
            deps.sheets_referenced.insert(Arc::from(a.as_str()));
            deps.sheets_referenced.insert(Arc::from(b.as_str()));
            deps.has_3d_ref = true;
        }
    }
}

fn expand_defined_name_deps(
    name: &str,
    lookup_sheet_arc: &Arc<str>,
    strict_scope: bool,
    wb: Option<&Workbook>,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
    deps: &mut CellDeps,
) {
    expand_defined_name_deps_mode(
        name,
        lookup_sheet_arc,
        strict_scope,
        wb,
        visited_names,
        deps,
        false,
    );
}

fn expand_defined_name_deps_mode(
    name: &str,
    lookup_sheet_arc: &Arc<str>,
    strict_scope: bool,
    wb: Option<&Workbook>,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
    deps: &mut CellDeps,
    ref_shape_only: bool,
) {
    let Some(workbook) = wb else {
        return;
    };
    let dn_opt = if strict_scope {
        // P54-T08: Existing-sheet qualified names (`Sheet2!OnlyGlobal`) check sheet-local names
        // first and fall back to workbook-scoped names, matching `eval_scoped_name` /
        // `eval_defined_name`; missing-sheet names (`NoSheet!OnlyGlobal`) yield `#NAME?` and bind
        // no DAG precedents.
        if workbook.sheet_index(lookup_sheet_arc.as_ref()).is_none() {
            return;
        }
        workbook.lookup_defined_name(name, lookup_sheet_arc.as_ref())
    } else {
        workbook.lookup_defined_name(name, lookup_sheet_arc.as_ref())
    };
    let Some(dn) = dn_opt else {
        // P52-T02: Bare table names (`=SUM(Ledger52)`, `=SUM(Sheet2!Rates52)`) resolve to the
        // table's `#Data` range; register table + sheet + `#Data` range dependencies so edits to
        // table cells/structure trigger recalculation.
        if let Some((t_sheet_idx, tbl)) = workbook.find_table_by_name(name) {
            deps.tables_referenced.insert(tbl.name.to_lowercase());
            let target_s_low = workbook.sheet_by_index(t_sheet_idx).name().to_lowercase();
            deps.sheets_referenced
                .insert(Arc::from(target_s_low.as_str()));
            if !ref_shape_only {
                if let Some((r0, r1)) = tbl.data_row_range() {
                    let c0 = tbl.range.0.col;
                    let c1 = tbl.range.1.col;
                    if r0 == r1 && c0 == c1 {
                        deps.points
                            .insert((Arc::from(target_s_low), CellCoord { row: r0, col: c0 }));
                    } else {
                        deps.ranges.push(RangeBox {
                            sheet: SheetRefTarget::Sheet(target_s_low),
                            min_row: r0,
                            max_row: r1,
                            min_col: c0,
                            max_col: c1,
                        });
                    }
                }
            }
        }
        return;
    };
    let mut to_expand = vec![dn];
    // P56-T11: When a sheet-local shadow exists alongside a workbook-scoped name of the same
    // name, cells/names compiled BEFORE the shadow was added remain workbook-bound; include the
    // workbook-scoped definition's precedents as well so edits to its precedents always trigger
    // incremental recalculation.
    if strict_scope && dn.scope.is_some() {
        if let Some(wb_dn) = workbook.get_defined_name(name, None) {
            to_expand.push(wb_dn);
        }
    }
    for dn_item in to_expand {
        let scope_key = dn_item.scope.as_deref().map(str::to_lowercase);
        let visit_key = (scope_key.clone(), dn_item.name.to_lowercase());
        if !visited_names.insert(visit_key) {
            continue;
        }
        let Ok(dn_expr) = super::parser::parse_defined_name_formula(&dn_item.formula_or_ref) else {
            continue;
        };
        let eval_sheet_arc: Arc<str> = match scope_key {
            Some(sc) => Arc::from(sc),
            None => Arc::clone(lookup_sheet_arc),
        };
        let fresh_locals: BTreeSet<String> = BTreeSet::new();
        if ref_shape_only {
            collect_ref_shape_only_deps(
                &dn_expr,
                &eval_sheet_arc,
                None,
                wb,
                visited_names,
                &fresh_locals,
                deps,
            );
        } else {
            collect_expr_deps(
                &dn_expr,
                &eval_sheet_arc,
                None,
                wb,
                visited_names,
                &fresh_locals,
                deps,
            );
        }
    }
}

/// Collects structural / volatile / dynamic-subexpression dependencies for reference-shape
/// metadata arguments (`ROW`/`COLUMN`/`ROWS`/`COLUMNS`/`AREAS`/`ISREF`/`SHEET`/`SHEETS`/
/// `FORMULATEXT`/`ISFORMULA`, and non-value `CELL(...)` info types) without adding static
/// cell-value edges (`points`/`ranges`) that would cause false mutual cycles (e.g., two cells
/// in the same column both evaluating `COLUMNS(Sheet1!B:Sheet1!C)` or `ROWS(F1:F2)`).
fn collect_ref_shape_only_deps(
    expr: &Expr,
    current_sheet_arc: &Arc<str>,
    origin_coord: Option<CellCoord>,
    wb: Option<&Workbook>,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
    bound_locals: &BTreeSet<String>,
    deps: &mut CellDeps,
) {
    let current_sheet_lower = current_sheet_arc.as_ref();
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) => {}
        Expr::CellRef { sheet, .. }
        | Expr::RangeRef { sheet, .. }
        | Expr::ColRange { sheet, .. }
        | Expr::RowRange { sheet, .. }
        | Expr::R1C1Ref { sheet, .. }
        | Expr::R1C1Range { sheet, .. }
        | Expr::R1C1ColRange { sheet, .. }
        | Expr::R1C1RowRange { sheet, .. } => {
            if !matches!(sheet, SheetRefTarget::Current) {
                let resolved = resolve_sheet_target(sheet, current_sheet_lower);
                record_sheet_target(&resolved, deps);
            }
        }
        Expr::StructuredRef { sheet, table, spec } => {
            if !matches!(sheet, SheetRefTarget::Current) {
                let resolved_sheet = resolve_sheet_target(sheet, current_sheet_lower);
                record_sheet_target(&resolved_sheet, deps);
            }
            let origin_s_idx = wb.and_then(|w| w.sheet_index(current_sheet_lower));
            if let Some(tname) = table {
                deps.tables_referenced.insert(tname.to_lowercase());
            } else if let (Some(w), Some(si), Some(coord)) = (wb, origin_s_idx, origin_coord) {
                if let Some(tbl) = w.sheet_by_index(si).table_at(coord.row, coord.col) {
                    deps.tables_referenced.insert(tbl.name.to_lowercase());
                }
            }
            if let (Some(w), Some(si)) = (wb, origin_s_idx) {
                if let Ok(area) =
                    resolve_structured_ref_area(sheet, table.as_deref(), spec, si, origin_coord, w)
                {
                    let target_s_low = w
                        .sheet_by_index(area.sheet_indices[0])
                        .name()
                        .to_lowercase();
                    deps.sheets_referenced
                        .insert(Arc::from(target_s_low.as_str()));
                }
            }
        }
        Expr::Name(ident) => {
            let low = ident.to_lowercase();
            if !bound_locals.contains(&low) {
                deps.names_referenced.insert(low);
                expand_defined_name_deps_mode(
                    ident,
                    current_sheet_arc,
                    false,
                    wb,
                    visited_names,
                    deps,
                    true,
                );
            }
        }
        Expr::ScopedName { sheet, name } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            deps.names_referenced.insert(name.to_lowercase());
            if let SheetRefTarget::Sheet(target_sheet) = resolved {
                let target_arc: Arc<str> = if target_sheet == current_sheet_lower {
                    Arc::clone(current_sheet_arc)
                } else {
                    Arc::from(target_sheet)
                };
                expand_defined_name_deps_mode(
                    name,
                    &target_arc,
                    true,
                    wb,
                    visited_names,
                    deps,
                    true,
                );
            }
        }
        Expr::Paren(inner)
        | Expr::Unary {
            op: super::ast::UnaryOp::ImplicitIntersect,
            expr: inner,
        } => {
            collect_ref_shape_only_deps(
                inner,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
        Expr::Intersect(l, r) | Expr::Range(l, r) => {
            collect_ref_shape_only_deps(
                l,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
            collect_ref_shape_only_deps(
                r,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
        Expr::Union(items) => {
            for item in items {
                collect_ref_shape_only_deps(
                    item,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
        }
        Expr::Call { name, args }
            if ((3..=5).contains(&args.len()) && name.eq_ignore_ascii_case("OFFSET"))
                || ((2..=4).contains(&args.len()) && name.eq_ignore_ascii_case("INDEX")) =>
        {
            if is_volatile_function(name) {
                deps.is_volatile = true;
            }
            if let Some(a0) = args[0].as_ref() {
                collect_ref_shape_only_deps(
                    a0,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
            for arg in args[1..].iter().flatten() {
                collect_expr_deps(
                    arg,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
        }
        Expr::Call { name, args }
            if ((2..=3).contains(&args.len()) && name.eq_ignore_ascii_case("IF"))
                || (args.len() >= 2 && name.eq_ignore_ascii_case("CHOOSE")) =>
        {
            if let Some(a0) = args[0].as_ref() {
                collect_expr_deps(
                    a0,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
            for arg in args[1..].iter().flatten() {
                collect_ref_shape_only_deps(
                    arg,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
        }
        _ => {
            collect_expr_deps(
                expr,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
    }
}

fn is_volatile_function(name: &str) -> bool {
    matches!(
        name,
        "INDIRECT"
            | "OFFSET"
            | "RAND"
            | "RANDARRAY"
            | "RANDBETWEEN"
            | "TODAY"
            | "NOW"
            | "CELL"
            | "INFO"
    )
}

fn is_lambda_expr(expr: &Expr) -> bool {
    matches!(expr, Expr::Call { name, .. } if name == "LAMBDA")
}

fn collect_expr_deps(
    expr: &Expr,
    current_sheet_arc: &Arc<str>,
    origin_coord: Option<CellCoord>,
    wb: Option<&Workbook>,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
    bound_locals: &BTreeSet<String>,
    deps: &mut CellDeps,
) {
    let current_sheet_lower = current_sheet_arc.as_ref();
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) => {}
        Expr::Name(ident) => {
            let low = ident.to_lowercase();
            if !bound_locals.contains(&low) {
                deps.names_referenced.insert(low);
                expand_defined_name_deps(ident, current_sheet_arc, false, wb, visited_names, deps);
            }
        }
        Expr::ScopedName { sheet, name } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            deps.names_referenced.insert(name.to_lowercase());
            if let SheetRefTarget::Sheet(target_sheet) = resolved {
                let target_arc: Arc<str> = if target_sheet == current_sheet_lower {
                    Arc::clone(current_sheet_arc)
                } else {
                    Arc::from(target_sheet)
                };
                expand_defined_name_deps(name, &target_arc, true, wb, visited_names, deps);
            }
        }
        Expr::ArrayLit(rows) => {
            for row in rows {
                for elem in row {
                    collect_expr_deps(
                        elem,
                        current_sheet_arc,
                        origin_coord,
                        wb,
                        visited_names,
                        bound_locals,
                        deps,
                    );
                }
            }
        }
        Expr::CellRef { sheet, coord } => {
            let cell_coord = CellCoord {
                row: coord.row,
                col: coord.col,
            };
            match sheet {
                SheetRefTarget::Current => {
                    deps.points
                        .insert((Arc::clone(current_sheet_arc), cell_coord));
                }
                SheetRefTarget::Sheet(s) => {
                    let s_low = s.to_lowercase();
                    deps.sheets_referenced.insert(Arc::from(s_low.as_str()));
                    deps.points.insert((Arc::from(s_low), cell_coord));
                }
                SheetRefTarget::SheetRange(a, b) => {
                    let resolved = SheetRefTarget::SheetRange(a.to_lowercase(), b.to_lowercase());
                    record_sheet_target(&resolved, deps);
                    deps.ranges.push(RangeBox {
                        sheet: resolved,
                        min_row: cell_coord.row,
                        max_row: cell_coord.row,
                        min_col: cell_coord.col,
                        max_col: cell_coord.col,
                    });
                }
                SheetRefTarget::External { .. } => {}
            }
        }
        Expr::RangeRef { sheet, start, end } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            deps.ranges.push(RangeBox {
                sheet: resolved,
                min_row: start.row.min(end.row),
                max_row: start.row.max(end.row),
                min_col: start.col.min(end.col),
                max_col: start.col.max(end.col),
            });
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => {
            // P34-T03: Unquoted bare `a:b` / `xfd:a` inside `LET` refers to local bindings
            // rather than a whole-column worksheet range (prevents false self-cycles when the
            // formula cell sits inside `min(start_col, end_col)..=max(start_col, end_col)`).
            if matches!(sheet, SheetRefTarget::Current) && !*abs_start && !*abs_end {
                let lhs_name = crate::grid::col_to_letters(*start_col).to_ascii_lowercase();
                if bound_locals.contains(&lhs_name) {
                    return;
                }
            }
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            deps.ranges.push(RangeBox {
                sheet: resolved,
                min_row: 0,
                max_row: MAX_ROWS - 1,
                min_col: (*start_col).min(*end_col),
                max_col: (*start_col).max(*end_col),
            });
        }
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            ..
        } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            deps.ranges.push(RangeBox {
                sheet: resolved,
                min_row: (*start_row).min(*end_row),
                max_row: (*start_row).max(*end_row),
                min_col: 0,
                max_col: MAX_COLS - 1,
            });
        }
        Expr::R1C1Ref { sheet, coord } => {
            if let Some(oc) = origin_coord {
                let (r, c) = coord.resolve(oc.row, oc.col);
                let cell_coord = CellCoord { row: r, col: c };
                match sheet {
                    SheetRefTarget::Current => {
                        deps.points
                            .insert((Arc::clone(current_sheet_arc), cell_coord));
                    }
                    SheetRefTarget::Sheet(s) => {
                        let s_low = s.to_lowercase();
                        deps.sheets_referenced.insert(Arc::from(s_low.as_str()));
                        deps.points.insert((Arc::from(s_low), cell_coord));
                    }
                    SheetRefTarget::SheetRange(a, b) => {
                        let resolved =
                            SheetRefTarget::SheetRange(a.to_lowercase(), b.to_lowercase());
                        record_sheet_target(&resolved, deps);
                        deps.ranges.push(RangeBox {
                            sheet: resolved,
                            min_row: cell_coord.row,
                            max_row: cell_coord.row,
                            min_col: cell_coord.col,
                            max_col: cell_coord.col,
                        });
                    }
                    SheetRefTarget::External { .. } => {}
                }
            } else {
                let (min_row, max_row) = match coord.row {
                    R1C1Axis::Abs(r) => (r, r),
                    R1C1Axis::Rel(_) => (0, MAX_ROWS - 1),
                };
                let (min_col, max_col) = match coord.col {
                    R1C1Axis::Abs(c) => (c as u16, c as u16),
                    R1C1Axis::Rel(_) => (0, MAX_COLS - 1),
                };
                let resolved = resolve_sheet_target(sheet, current_sheet_lower);
                if !matches!(sheet, SheetRefTarget::Current) {
                    record_sheet_target(&resolved, deps);
                }
                deps.ranges.push(RangeBox {
                    sheet: resolved,
                    min_row,
                    max_row,
                    min_col,
                    max_col,
                });
            }
        }
        Expr::R1C1Range { sheet, start, end } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            let (min_row, max_row, min_col, max_col) = if let Some(oc) = origin_coord {
                let (r0, c0) = start.resolve(oc.row, oc.col);
                let (r1, c1) = end.resolve(oc.row, oc.col);
                (r0.min(r1), r0.max(r1), c0.min(c1), c0.max(c1))
            } else {
                let (r0, r1) = match (start.row, end.row) {
                    (R1C1Axis::Abs(a), R1C1Axis::Abs(b)) => (a.min(b), a.max(b)),
                    _ => (0, MAX_ROWS - 1),
                };
                let (c0, c1) = match (start.col, end.col) {
                    (R1C1Axis::Abs(a), R1C1Axis::Abs(b)) => (a.min(b) as u16, a.max(b) as u16),
                    _ => (0, MAX_COLS - 1),
                };
                (r0, r1, c0, c1)
            };
            deps.ranges.push(RangeBox {
                sheet: resolved,
                min_row,
                max_row,
                min_col,
                max_col,
            });
        }
        Expr::R1C1ColRange { sheet, start, end } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            let (min_col, max_col) = if let Some(oc) = origin_coord {
                let c0 = start.resolve(oc.col as u32, MAX_COLS as u32) as u16;
                let c1 = end.resolve(oc.col as u32, MAX_COLS as u32) as u16;
                (c0.min(c1), c0.max(c1))
            } else if let (R1C1Axis::Abs(a), R1C1Axis::Abs(b)) = (*start, *end) {
                (a.min(b) as u16, a.max(b) as u16)
            } else {
                (0, MAX_COLS - 1)
            };
            deps.ranges.push(RangeBox {
                sheet: resolved,
                min_row: 0,
                max_row: MAX_ROWS - 1,
                min_col,
                max_col,
            });
        }
        Expr::R1C1RowRange { sheet, start, end } => {
            let resolved = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved, deps);
            }
            let (min_row, max_row) = if let Some(oc) = origin_coord {
                let r0 = start.resolve(oc.row, MAX_ROWS);
                let r1 = end.resolve(oc.row, MAX_ROWS);
                (r0.min(r1), r0.max(r1))
            } else if let (R1C1Axis::Abs(a), R1C1Axis::Abs(b)) = (*start, *end) {
                (a.min(b), a.max(b))
            } else {
                (0, MAX_ROWS - 1)
            };
            deps.ranges.push(RangeBox {
                sheet: resolved,
                min_row,
                max_row,
                min_col: 0,
                max_col: MAX_COLS - 1,
            });
        }
        Expr::StructuredRef { sheet, table, spec } => {
            let resolved_sheet = resolve_sheet_target(sheet, current_sheet_lower);
            if !matches!(sheet, SheetRefTarget::Current) {
                record_sheet_target(&resolved_sheet, deps);
            }
            let origin_s_idx = wb.and_then(|w| w.sheet_index(current_sheet_lower));
            if let Some(tname) = table {
                deps.tables_referenced.insert(tname.to_lowercase());
            } else if let (Some(w), Some(si), Some(coord)) = (wb, origin_s_idx, origin_coord) {
                if let Some(tbl) = w.sheet_by_index(si).table_at(coord.row, coord.col) {
                    deps.tables_referenced.insert(tbl.name.to_lowercase());
                }
            }
            if let (Some(w), Some(si)) = (wb, origin_s_idx) {
                if let Ok(area) =
                    resolve_structured_ref_area(sheet, table.as_deref(), spec, si, origin_coord, w)
                {
                    let target_s_low = w
                        .sheet_by_index(area.sheet_indices[0])
                        .name()
                        .to_lowercase();
                    deps.sheets_referenced
                        .insert(Arc::from(target_s_low.as_str()));
                    if area.min_row == area.max_row && area.min_col == area.max_col {
                        deps.points.insert((
                            Arc::from(target_s_low),
                            CellCoord {
                                row: area.min_row,
                                col: area.min_col,
                            },
                        ));
                    } else {
                        deps.ranges.push(RangeBox {
                            sheet: SheetRefTarget::Sheet(target_s_low),
                            min_row: area.min_row,
                            max_row: area.max_row,
                            min_col: area.min_col,
                            max_col: area.max_col,
                        });
                    }
                }
            }
        }
        Expr::Unary { expr, .. } => {
            collect_expr_deps(
                expr,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
        Expr::Postfix { op, expr } => {
            if *op == PostfixOp::SpillRange {
                record_spill_origin_target(
                    expr,
                    current_sheet_lower,
                    origin_coord,
                    wb,
                    bound_locals,
                    deps,
                );
            }
            collect_expr_deps(
                expr,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
        Expr::Paren(expr) => {
            collect_expr_deps(
                expr,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            collect_expr_deps(
                left,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
            collect_expr_deps(
                right,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
        }
        Expr::Union(items) => {
            for item in items {
                collect_expr_deps(
                    item,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
        }
        Expr::Call { name, args } => {
            if is_volatile_function(name) || wb.is_some_and(|w| w.is_udf_volatile(name)) {
                deps.is_volatile = true;
            }
            if name == "LET" && args.len() >= 3 && args.len() % 2 == 1 {
                let mut local_scope = bound_locals.clone();
                let pair_count = (args.len() - 1) / 2;
                for i in 0..pair_count {
                    let name_opt = args[i * 2].as_ref();
                    let val_opt = args[i * 2 + 1].as_ref();
                    let bound_name = match name_opt {
                        Some(Expr::Name(n)) => Some(n.to_lowercase()),
                        _ => None,
                    };
                    if let Some(bn) = &bound_name {
                        if let Some(val_expr) = val_opt {
                            if is_lambda_expr(val_expr) {
                                local_scope.insert(bn.clone());
                            }
                            collect_expr_deps(
                                val_expr,
                                current_sheet_arc,
                                origin_coord,
                                wb,
                                visited_names,
                                &local_scope,
                                deps,
                            );
                        }
                        local_scope.insert(bn.clone());
                    } else {
                        if let Some(ne) = name_opt {
                            collect_expr_deps(
                                ne,
                                current_sheet_arc,
                                origin_coord,
                                wb,
                                visited_names,
                                &local_scope,
                                deps,
                            );
                        }
                        if let Some(ve) = val_opt {
                            collect_expr_deps(
                                ve,
                                current_sheet_arc,
                                origin_coord,
                                wb,
                                visited_names,
                                &local_scope,
                                deps,
                            );
                        }
                    }
                }
                if let Some(body) = args.last().and_then(|o| o.as_ref()) {
                    collect_expr_deps(
                        body,
                        current_sheet_arc,
                        origin_coord,
                        wb,
                        visited_names,
                        &local_scope,
                        deps,
                    );
                }
                return;
            }
            if name == "LAMBDA" && !args.is_empty() {
                let mut local_scope = bound_locals.clone();
                for param in &args[..args.len() - 1] {
                    if let Some(Expr::Name(p)) = param.as_ref() {
                        local_scope.insert(p.to_lowercase());
                    }
                }
                if let Some(body) = args.last().and_then(|o| o.as_ref()) {
                    collect_expr_deps(
                        body,
                        current_sheet_arc,
                        origin_coord,
                        wb,
                        visited_names,
                        &local_scope,
                        deps,
                    );
                }
                return;
            }
            let low = name.to_lowercase();
            if name.eq_ignore_ascii_case("GETPIVOTDATA") {
                deps.uses_pivot_data = true;
            }
            if !is_builtin_function(name) && !bound_locals.contains(&low) {
                deps.names_referenced.insert(low);
                expand_defined_name_deps(name, current_sheet_arc, false, wb, visited_names, deps);
            }
            // P42-T09 + P43-T11 + P47-T01 + P48-T05 (`EXCEL.EXE 20468` `0x0147e760`,
            // `0x01480764..=0x0148081f`, `0x01480c64..=0x01480d1f`, `0x00b347bc`, `0x00b3c3c4`,
            // `ev_50e78264266c59b9be9fc7a4f8573db25abfd2fd24d173cdd29d31533067bd49`):
            // - Pure reference-shape & formula-definition metadata arguments (`ROW`/`COLUMN`/
            //   `ROWS`/`COLUMNS`/`AREAS`/`ISREF`/`SHEET`/`SHEETS`/`FORMULATEXT`/`ISFORMULA`,
            //   plus non-value `CELL(info_type, ref)` info types) never depend on cell values
            //   at all (so mutual `COLUMNS(Sheet1!B:Sheet1!C)` / `ROWS(F1:F2)` / `FORMULATEXT`
            //   never create false cycles; `FORMULATEXT`/`ISFORMULA` mark `is_volatile = true`
            //   so edits to any referenced cell's formula refresh them on recalc).
            // - Value-capable `CELL("contents"/"type"/"prefix"/"width", ref)`, `OFFSET`, and
            //   `INDEX` still split only `origin_coord` out of their ref arg so non-cyclic
            //   self-containing areas (`INDEX(R1C1:RC,2,1)`) work while true 2-cell cycles do not.
            let ref_shape_only_arg_idx: Option<usize> = if args.len() == 1
                && (name.eq_ignore_ascii_case("ROW")
                    || name.eq_ignore_ascii_case("COLUMN")
                    || name.eq_ignore_ascii_case("ROWS")
                    || name.eq_ignore_ascii_case("COLUMNS")
                    || name.eq_ignore_ascii_case("AREAS")
                    || name.eq_ignore_ascii_case("ISREF")
                    || name.eq_ignore_ascii_case("SHEET")
                    || name.eq_ignore_ascii_case("SHEETS"))
            {
                Some(0)
            } else if args.len() == 1
                && (name.eq_ignore_ascii_case("FORMULATEXT")
                    || name.eq_ignore_ascii_case("ISFORMULA"))
            {
                deps.is_volatile = true;
                Some(0)
            } else if name.eq_ignore_ascii_case("CELL")
                && args.len() == 2
                && matches!(
                    args[0].as_ref(),
                    Some(Expr::Text(s))
                        if !matches!(
                            s.to_ascii_lowercase().as_str(),
                            "contents" | "type" | "prefix" | "width"
                        )
                )
            {
                Some(1)
            } else {
                None
            };
            let skip_self_ref_arg_idx: Option<usize> = if ref_shape_only_arg_idx.is_some() {
                None
            } else if name.eq_ignore_ascii_case("CELL") && args.len() == 2 {
                Some(1)
            } else if ((3..=5).contains(&args.len()) && name.eq_ignore_ascii_case("OFFSET"))
                || ((2..=4).contains(&args.len()) && name.eq_ignore_ascii_case("INDEX"))
            {
                Some(0)
            } else {
                None
            };
            for (arg_idx, arg_opt) in args.iter().enumerate() {
                let Some(arg) = arg_opt.as_ref() else {
                    continue;
                };
                if ref_shape_only_arg_idx == Some(arg_idx) {
                    collect_ref_shape_only_deps(
                        arg,
                        current_sheet_arc,
                        origin_coord,
                        wb,
                        visited_names,
                        bound_locals,
                        deps,
                    );
                    continue;
                }
                if skip_self_ref_arg_idx == Some(arg_idx) {
                    if let Some(oc) = origin_coord {
                        let mut sub_deps = CellDeps::default();
                        collect_expr_deps(
                            arg,
                            current_sheet_arc,
                            origin_coord,
                            wb,
                            visited_names,
                            bound_locals,
                            &mut sub_deps,
                        );
                        sub_deps.points.remove(&(Arc::clone(current_sheet_arc), oc));
                        deps.points.extend(sub_deps.points);
                        for rb in sub_deps.ranges {
                            let contains_self = rb.min_row <= oc.row
                                && oc.row <= rb.max_row
                                && rb.min_col <= oc.col
                                && oc.col <= rb.max_col
                                && matches!(&rb.sheet, SheetRefTarget::Sheet(s) if s == current_sheet_lower);
                            if !contains_self {
                                deps.ranges.push(rb);
                            } else {
                                if rb.min_row < oc.row {
                                    deps.ranges.push(RangeBox {
                                        sheet: rb.sheet.clone(),
                                        min_row: rb.min_row,
                                        max_row: oc.row - 1,
                                        min_col: rb.min_col,
                                        max_col: rb.max_col,
                                    });
                                }
                                if oc.row < rb.max_row {
                                    deps.ranges.push(RangeBox {
                                        sheet: rb.sheet.clone(),
                                        min_row: oc.row + 1,
                                        max_row: rb.max_row,
                                        min_col: rb.min_col,
                                        max_col: rb.max_col,
                                    });
                                }
                                if rb.min_col < oc.col {
                                    deps.ranges.push(RangeBox {
                                        sheet: rb.sheet.clone(),
                                        min_row: oc.row,
                                        max_row: oc.row,
                                        min_col: rb.min_col,
                                        max_col: oc.col - 1,
                                    });
                                }
                                if oc.col < rb.max_col {
                                    deps.ranges.push(RangeBox {
                                        sheet: rb.sheet.clone(),
                                        min_row: oc.row,
                                        max_row: oc.row,
                                        min_col: oc.col + 1,
                                        max_col: rb.max_col,
                                    });
                                }
                            }
                        }
                        deps.spill_origins.extend(sub_deps.spill_origins);
                        deps.sheets_referenced.extend(sub_deps.sheets_referenced);
                        deps.names_referenced.extend(sub_deps.names_referenced);
                        deps.tables_referenced.extend(sub_deps.tables_referenced);
                        deps.has_3d_ref |= sub_deps.has_3d_ref;
                        deps.is_volatile |= sub_deps.is_volatile;
                        deps.uses_pivot_data |= sub_deps.uses_pivot_data;
                        continue;
                    }
                }
                collect_expr_deps(
                    arg,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
        }
        Expr::DynamicCall { callee, args } => {
            collect_expr_deps(
                callee,
                current_sheet_arc,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                deps,
            );
            for arg in args.iter().flatten() {
                collect_expr_deps(
                    arg,
                    current_sheet_arc,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    deps,
                );
            }
        }
    }
}

fn resolve_static_spill_cell(
    expr: &Expr,
    current_sheet_lower: &str,
    origin_coord: Option<CellCoord>,
    wb: Option<&Workbook>,
    bound_locals: &BTreeSet<String>,
    depth: usize,
) -> Option<CellKey> {
    if depth >= 32 {
        return None;
    }
    match expr {
        Expr::CellRef { sheet, coord } => match resolve_sheet_target(sheet, current_sheet_lower) {
            SheetRefTarget::Sheet(s) => Some((
                Arc::from(s),
                CellCoord {
                    row: coord.row,
                    col: coord.col,
                },
            )),
            _ => None,
        },
        Expr::R1C1Ref { sheet, coord } => {
            let (r, c) = match (origin_coord, coord.row, coord.col) {
                (Some(oc), _, _) => coord.resolve(oc.row, oc.col),
                (None, R1C1Axis::Abs(ra), R1C1Axis::Abs(ca)) => (ra, ca as u16),
                _ => return None,
            };
            match resolve_sheet_target(sheet, current_sheet_lower) {
                SheetRefTarget::Sheet(s) => Some((Arc::from(s), CellCoord { row: r, col: c })),
                _ => None,
            }
        }
        Expr::Name(ident) => {
            if bound_locals.contains(&ident.to_lowercase()) {
                return None;
            }
            let dn = wb?.lookup_defined_name(ident, current_sheet_lower)?;
            let dn_expr = parse_formula(&dn.formula_or_ref).ok()?;
            let next_sheet = dn
                .scope
                .as_deref()
                .map(str::to_lowercase)
                .unwrap_or_else(|| current_sheet_lower.to_string());
            let fresh = BTreeSet::new();
            resolve_static_spill_cell(&dn_expr, &next_sheet, origin_coord, wb, &fresh, depth + 1)
        }
        Expr::ScopedName { sheet, name } => {
            let SheetRefTarget::Sheet(target_sheet) =
                resolve_sheet_target(sheet, current_sheet_lower)
            else {
                return None;
            };
            wb?.sheet_index(&target_sheet)?;
            let dn = wb?.lookup_defined_name(name, &target_sheet)?;
            let dn_expr = parse_formula(&dn.formula_or_ref).ok()?;
            let next_sheet = dn
                .scope
                .as_deref()
                .map(str::to_lowercase)
                .unwrap_or(target_sheet);
            let fresh = BTreeSet::new();
            resolve_static_spill_cell(&dn_expr, &next_sheet, origin_coord, wb, &fresh, depth + 1)
        }
        _ => None,
    }
}

fn record_spill_origin_target(
    expr: &Expr,
    current_sheet_lower: &str,
    origin_coord: Option<CellCoord>,
    wb: Option<&Workbook>,
    bound_locals: &BTreeSet<String>,
    deps: &mut CellDeps,
) {
    if let Some(key) =
        resolve_static_spill_cell(expr, current_sheet_lower, origin_coord, wb, bound_locals, 0)
    {
        deps.spill_origins.insert(key);
    }
}

#[derive(Debug, Clone)]
enum ReverseEdgeSet {
    One(CellKey),
    Many(BTreeSet<CellKey>),
}

impl ReverseEdgeSet {
    #[inline]
    fn insert(&mut self, key: CellKey) {
        match self {
            ReverseEdgeSet::One(existing) => {
                if *existing != key {
                    let prev = existing.clone();
                    let mut set = BTreeSet::new();
                    set.insert(prev);
                    set.insert(key);
                    *self = ReverseEdgeSet::Many(set);
                }
            }
            ReverseEdgeSet::Many(set) => {
                set.insert(key);
            }
        }
    }

    #[inline]
    fn remove(&mut self, key: &CellKey) -> bool {
        match self {
            ReverseEdgeSet::One(existing) => existing == key,
            ReverseEdgeSet::Many(set) => {
                set.remove(key);
                set.is_empty()
            }
        }
    }

    #[inline]
    fn for_each(&self, mut f: impl FnMut(&CellKey)) {
        match self {
            ReverseEdgeSet::One(k) => f(k),
            ReverseEdgeSet::Many(set) => {
                for k in set {
                    f(k);
                }
            }
        }
    }
}

/// Sparse-safe formula dependency DAG supporting point refs, rectangular ranges,
/// 3D sheet ranges, topological incremental recalc, and iterative Tarjan cycle detection.
#[derive(Debug, Default, Clone)]
pub struct DependencyGraph {
    forward: BTreeMap<CellKey, CellDeps>,
    reverse_points: BTreeMap<CellKey, ReverseEdgeSet>,
    reverse_spill_origins: BTreeMap<CellKey, BTreeSet<CellKey>>,
    /// Single-sheet range watchers indexed by target sheet (lowercased).
    sheet_range_watchers: BTreeMap<String, Vec<(RangeBox, CellKey)>>,
    /// 3D sheet-range watchers (`Sheet1:Sheet3!...`).
    range_watchers_3d: Vec<(RangeBox, CellKey)>,
    /// Formulas referencing each sheet name (for sheet add/rename/delete invalidation).
    sheet_ref_dependents: BTreeMap<Arc<str>, BTreeSet<CellKey>>,
    /// Formulas referencing each defined/local name (lowercased).
    reverse_names: BTreeMap<String, BTreeSet<CellKey>>,
    /// Formulas referencing each Excel Table name (lowercased).
    reverse_tables: BTreeMap<String, BTreeSet<CellKey>>,
    formulas_3d: BTreeSet<CellKey>,
    volatile_cells: BTreeSet<CellKey>,
    pivot_formulas: BTreeSet<CellKey>,
}

struct IndexedSccs {
    nodes: Vec<CellKey>,
    offsets: Vec<(usize, usize)>,
    edges: Vec<usize>,
    sccs: Vec<Vec<usize>>,
}

impl DependencyGraph {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn len(&self) -> usize {
        self.forward.len()
    }

    pub fn is_empty(&self) -> bool {
        self.forward.is_empty()
    }

    pub fn formula_keys(&self) -> Vec<CellKey> {
        self.forward.keys().cloned().collect()
    }

    pub fn non_volatile_formula_set(&self) -> BTreeSet<CellKey> {
        let mut out = BTreeSet::new();
        for k in self.forward.keys() {
            if !self.volatile_cells.contains(k) {
                out.insert(k.clone());
            }
        }
        out
    }

    pub fn has_volatile(&self) -> bool {
        !self.volatile_cells.is_empty()
    }

    pub fn volatile_keys(&self) -> Vec<CellKey> {
        self.volatile_cells.iter().cloned().collect()
    }

    pub fn pivot_formula_keys(&self) -> Vec<CellKey> {
        self.pivot_formulas.iter().cloned().collect()
    }

    pub fn set_deps(&mut self, cell: CellKey, deps: CellDeps) {
        self.clear_deps(&cell);

        for pt in &deps.points {
            match self.reverse_points.entry(pt.clone()) {
                std::collections::btree_map::Entry::Occupied(mut e) => {
                    e.get_mut().insert(cell.clone());
                }
                std::collections::btree_map::Entry::Vacant(e) => {
                    e.insert(ReverseEdgeSet::One(cell.clone()));
                }
            }
        }

        for sp in &deps.spill_origins {
            self.reverse_spill_origins
                .entry(sp.clone())
                .or_default()
                .insert(cell.clone());
        }

        for rng in &deps.ranges {
            match &rng.sheet {
                SheetRefTarget::Sheet(s) => {
                    self.sheet_range_watchers
                        .entry(s.clone())
                        .or_default()
                        .push((rng.clone(), cell.clone()));
                }
                SheetRefTarget::SheetRange(_, _) => {
                    self.range_watchers_3d.push((rng.clone(), cell.clone()));
                }
                SheetRefTarget::Current | SheetRefTarget::External { .. } => {}
            }
        }

        for s in &deps.sheets_referenced {
            self.sheet_ref_dependents
                .entry(Arc::clone(s))
                .or_default()
                .insert(cell.clone());
        }

        for n in &deps.names_referenced {
            self.reverse_names
                .entry(n.clone())
                .or_default()
                .insert(cell.clone());
        }

        for t in &deps.tables_referenced {
            self.reverse_tables
                .entry(t.clone())
                .or_default()
                .insert(cell.clone());
        }

        if deps.has_3d_ref {
            self.formulas_3d.insert(cell.clone());
        }

        if deps.is_volatile {
            self.volatile_cells.insert(cell.clone());
        }

        if deps.uses_pivot_data {
            self.pivot_formulas.insert(cell.clone());
        }

        self.forward.insert(cell, deps);
    }

    pub fn clear_deps(&mut self, cell: &CellKey) {
        let Some(old) = self.forward.remove(cell) else {
            return;
        };
        self.volatile_cells.remove(cell);
        self.pivot_formulas.remove(cell);

        for pt in &old.points {
            if let Some(set) = self.reverse_points.get_mut(pt) {
                if set.remove(cell) {
                    self.reverse_points.remove(pt);
                }
            }
        }

        for sp in &old.spill_origins {
            if let Some(set) = self.reverse_spill_origins.get_mut(sp) {
                set.remove(cell);
                if set.is_empty() {
                    self.reverse_spill_origins.remove(sp);
                }
            }
        }

        for rng in &old.ranges {
            match &rng.sheet {
                SheetRefTarget::Sheet(s) => {
                    if let Some(list) = self.sheet_range_watchers.get_mut(s) {
                        list.retain(|(_, owner)| owner != cell);
                        if list.is_empty() {
                            self.sheet_range_watchers.remove(s);
                        }
                    }
                }
                SheetRefTarget::SheetRange(_, _) => {
                    self.range_watchers_3d.retain(|(_, owner)| owner != cell);
                }
                SheetRefTarget::Current | SheetRefTarget::External { .. } => {}
            }
        }

        for s in &old.sheets_referenced {
            if let Some(set) = self.sheet_ref_dependents.get_mut(s) {
                set.remove(cell);
                if set.is_empty() {
                    self.sheet_ref_dependents.remove(s);
                }
            }
        }

        for n in &old.names_referenced {
            if let Some(set) = self.reverse_names.get_mut(n) {
                set.remove(cell);
                if set.is_empty() {
                    self.reverse_names.remove(n);
                }
            }
        }

        for t in &old.tables_referenced {
            if let Some(set) = self.reverse_tables.get_mut(t) {
                set.remove(cell);
                if set.is_empty() {
                    self.reverse_tables.remove(t);
                }
            }
        }

        self.formulas_3d.remove(cell);
    }

    pub fn remove_sheet(&mut self, sheet_lower: &str) {
        let owned: Vec<CellKey> = self
            .forward
            .keys()
            .filter(|(s, _)| s.as_ref() == sheet_lower)
            .cloned()
            .collect();
        for key in owned {
            self.clear_deps(&key);
        }
    }

    pub fn formulas_referencing_sheet(&self, sheet_lower: &str) -> Vec<CellKey> {
        let mut out: BTreeSet<CellKey> = BTreeSet::new();
        if let Some(set) = self.sheet_ref_dependents.get(sheet_lower) {
            out.extend(set.iter().cloned());
        }
        out.extend(self.formulas_3d.iter().cloned());
        out.into_iter().collect()
    }

    pub fn formulas_referencing_name(&self, name_lower: &str) -> Vec<CellKey> {
        self.reverse_names
            .get(name_lower)
            .map(|set| set.iter().cloned().collect())
            .unwrap_or_default()
    }

    pub fn formulas_referencing_table(&self, table_lower: &str) -> Vec<CellKey> {
        self.reverse_tables
            .get(table_lower)
            .map(|set| set.iter().cloned().collect())
            .unwrap_or_default()
    }

    /// Collects all formula cells affected downstream from `dirty_roots`.
    pub fn affected_formulas(
        &self,
        dirty_roots: &BTreeSet<CellKey>,
        sheet_order_lower: &[String],
    ) -> BTreeSet<CellKey> {
        if dirty_roots.is_empty() || self.forward.is_empty() {
            return BTreeSet::new();
        }
        let mut affected = BTreeSet::new();
        let mut queue: VecDeque<CellKey> = VecDeque::with_capacity(dirty_roots.len());
        let mut non_formula_visited: BTreeSet<CellKey> = BTreeSet::new();

        for root in dirty_roots {
            if self.forward.contains_key(root) {
                if affected.insert(root.clone()) {
                    queue.push_back(root.clone());
                }
            } else if non_formula_visited.insert(root.clone()) {
                queue.push_back(root.clone());
            }
        }

        // Build row-bucketed watcher index only for sheets with large watcher lists (> 64)
        struct SheetWatcherIndex<'a> {
            watchers: &'a [(RangeBox, CellKey)],
            buckets: BTreeMap<u32, Vec<usize>>,
            wide: Vec<usize>,
            triggered: Vec<bool>,
        }
        let mut watcher_indices: BTreeMap<&str, SheetWatcherIndex<'_>> = BTreeMap::new();
        for (s, list) in &self.sheet_range_watchers {
            if list.len() > 64 {
                let mut buckets: BTreeMap<u32, Vec<usize>> = BTreeMap::new();
                let mut wide = Vec::new();
                for (idx, (rng, _)) in list.iter().enumerate() {
                    if rng.max_row.saturating_sub(rng.min_row) <= 4096 {
                        let b0 = rng.min_row / 64;
                        let b1 = rng.max_row / 64;
                        for b in b0..=b1 {
                            buckets.entry(b).or_default().push(idx);
                        }
                    } else {
                        wide.push(idx);
                    }
                }
                watcher_indices.insert(
                    s.as_str(),
                    SheetWatcherIndex {
                        watchers: list.as_slice(),
                        buckets,
                        wide,
                        triggered: vec![false; list.len()],
                    },
                );
            }
        }

        while let Some(node) = queue.pop_front() {
            if let Some(deps) = self.reverse_points.get(&node) {
                deps.for_each(|dep| {
                    if self.forward.contains_key(dep) && affected.insert(dep.clone()) {
                        queue.push_back(dep.clone());
                    }
                });
            }

            if let Some(wi) = watcher_indices.get_mut(node.0.as_ref()) {
                let b = node.1.row / 64;
                if let Some(cand_ids) = wi.buckets.get(&b) {
                    for &idx in cand_ids {
                        if wi.triggered[idx] {
                            continue;
                        }
                        let (rng, dep) = &wi.watchers[idx];
                        if rng.contains_coord(node.1) {
                            wi.triggered[idx] = true;
                            if self.forward.contains_key(dep) && affected.insert(dep.clone()) {
                                queue.push_back(dep.clone());
                            }
                        }
                    }
                }
                for &idx in &wi.wide {
                    if wi.triggered[idx] {
                        continue;
                    }
                    let (rng, dep) = &wi.watchers[idx];
                    if rng.contains_coord(node.1) {
                        wi.triggered[idx] = true;
                        if self.forward.contains_key(dep) && affected.insert(dep.clone()) {
                            queue.push_back(dep.clone());
                        }
                    }
                }
            } else if let Some(watchers) = self.sheet_range_watchers.get(node.0.as_ref()) {
                for (rng, dep) in watchers {
                    if !affected.contains(dep)
                        && rng.contains_coord(node.1)
                        && self.forward.contains_key(dep)
                        && affected.insert(dep.clone())
                    {
                        queue.push_back(dep.clone());
                    }
                }
            }

            for (rng, dep) in &self.range_watchers_3d {
                if !affected.contains(dep)
                    && rng.contains_coord(node.1)
                    && rng.matches_sheet(node.0.as_ref(), sheet_order_lower)
                    && self.forward.contains_key(dep)
                    && affected.insert(dep.clone())
                {
                    queue.push_back(dep.clone());
                }
            }
        }

        affected
    }

    /// Returns whether `cell` directly depends on itself (e.g. `=A1+1` or `=SUM(A1:A5)` in `A1`).
    pub fn has_self_edge(&self, cell: &CellKey, sheet_order_lower: &[String]) -> bool {
        let Some(deps) = self.forward.get(cell) else {
            return false;
        };
        if deps.points.contains(cell) {
            return true;
        }
        deps.ranges.iter().any(|rng| {
            rng.contains_coord(cell.1) && rng.matches_sheet(cell.0.as_ref(), sheet_order_lower)
        })
    }

    fn compute_eval_sccs_indexed(
        &self,
        scope: &BTreeSet<CellKey>,
        sheet_order_lower: &[String],
    ) -> IndexedSccs {
        let mut nodes: Vec<CellKey> = scope.iter().cloned().collect();
        nodes.sort_unstable();

        let n = nodes.len();
        let mut node_to_idx: BTreeMap<(&str, CellCoord), usize> = BTreeMap::new();
        let mut by_sheet: BTreeMap<&str, Vec<(CellCoord, usize)>> = BTreeMap::new();
        for (idx, key) in nodes.iter().enumerate() {
            node_to_idx.insert((key.0.as_ref(), key.1), idx);
            by_sheet
                .entry(key.0.as_ref())
                .or_default()
                .push((key.1, idx));
        }

        type SheetColBuckets<'a> = BTreeMap<&'a str, BTreeMap<u16, Vec<(u32, usize)>>>;
        let mut by_sheet_col: Option<SheetColBuckets<'_>> = None;

        // Build precedent adjacency in flat CSR: u -> precedent p (both inside `scope`)
        let mut offsets: Vec<(usize, usize)> = Vec::with_capacity(n);
        let mut edges: Vec<usize> = Vec::with_capacity(n);
        let mut seen_mark: Vec<u32> = Vec::new();
        let mut stamp: u32 = 0;

        for u_key in &nodes {
            let start = edges.len();
            if let Some(deps) = self.forward.get(u_key) {
                if deps.ranges.is_empty() && deps.points.len() <= 8 {
                    for pt in &deps.points {
                        if let Some(&p_idx) = node_to_idx.get(&(pt.0.as_ref(), pt.1)) {
                            edges.push(p_idx);
                        }
                    }
                } else {
                    if seen_mark.len() != n {
                        seen_mark.resize(n, 0);
                    }
                    stamp = stamp.wrapping_add(1);
                    if stamp == 0 {
                        seen_mark.fill(0);
                        stamp = 1;
                    }
                    for pt in &deps.points {
                        if let Some(&p_idx) = node_to_idx.get(&(pt.0.as_ref(), pt.1)) {
                            if seen_mark[p_idx] != stamp {
                                seen_mark[p_idx] = stamp;
                                edges.push(p_idx);
                            }
                        }
                    }
                    for rng in &deps.ranges {
                        match &rng.sheet {
                            SheetRefTarget::Sheet(s) => {
                                if let Some(cands) = by_sheet.get(s.as_str()) {
                                    let lo = cands.partition_point(|&(c, _)| c.row < rng.min_row);
                                    let hi = cands.partition_point(|&(c, _)| c.row <= rng.max_row);
                                    if (hi - lo) > 256 && (rng.max_col - rng.min_col) <= 16 {
                                        let col_map = by_sheet_col.get_or_insert_with(|| {
                                            let mut m: SheetColBuckets<'_> = BTreeMap::new();
                                            for (&s, list) in &by_sheet {
                                                let mut cols: BTreeMap<u16, Vec<(u32, usize)>> =
                                                    BTreeMap::new();
                                                for &(coord, idx) in list {
                                                    cols.entry(coord.col)
                                                        .or_default()
                                                        .push((coord.row, idx));
                                                }
                                                m.insert(s, cols);
                                            }
                                            m
                                        });
                                        if let Some(cols) = col_map.get(s.as_str()) {
                                            for col in rng.min_col..=rng.max_col {
                                                if let Some(rlist) = cols.get(&col) {
                                                    let r_lo = rlist
                                                        .partition_point(|&(r, _)| r < rng.min_row);
                                                    let r_hi = rlist.partition_point(|&(r, _)| {
                                                        r <= rng.max_row
                                                    });
                                                    for &(_, p_idx) in &rlist[r_lo..r_hi] {
                                                        if seen_mark[p_idx] != stamp {
                                                            seen_mark[p_idx] = stamp;
                                                            edges.push(p_idx);
                                                        }
                                                    }
                                                }
                                            }
                                        }
                                    } else {
                                        for &(coord, p_idx) in &cands[lo..hi] {
                                            if coord.col >= rng.min_col
                                                && coord.col <= rng.max_col
                                                && seen_mark[p_idx] != stamp
                                            {
                                                seen_mark[p_idx] = stamp;
                                                edges.push(p_idx);
                                            }
                                        }
                                    }
                                }
                            }
                            SheetRefTarget::SheetRange(_, _) => {
                                for (s, cands) in &by_sheet {
                                    if rng.matches_sheet(s, sheet_order_lower) {
                                        let lo =
                                            cands.partition_point(|&(c, _)| c.row < rng.min_row);
                                        let hi =
                                            cands.partition_point(|&(c, _)| c.row <= rng.max_row);
                                        for &(coord, p_idx) in &cands[lo..hi] {
                                            if coord.col >= rng.min_col
                                                && coord.col <= rng.max_col
                                                && seen_mark[p_idx] != stamp
                                            {
                                                seen_mark[p_idx] = stamp;
                                                edges.push(p_idx);
                                            }
                                        }
                                    }
                                }
                            }
                            SheetRefTarget::Current | SheetRefTarget::External { .. } => {}
                        }
                    }
                }
            }
            let end = edges.len();
            if end - start > 1 {
                edges[start..end].sort_unstable();
            }
            offsets.push((start, end));
        }

        // Iterative Tarjan's SCC algorithm (zero call-stack recursion -> safe on 1M+ chains)
        let mut next_index = 0usize;
        let mut indices: Vec<usize> = vec![usize::MAX; n];
        let mut lowlink: Vec<usize> = vec![0; n];
        let mut on_stack: Vec<bool> = vec![false; n];
        let mut tarjan_stack: Vec<usize> = Vec::new();
        let mut frames: Vec<(usize, usize)> = Vec::new();
        let mut sccs: Vec<Vec<usize>> = Vec::with_capacity(n);

        for start in 0..n {
            if indices[start] != usize::MAX {
                continue;
            }
            indices[start] = next_index;
            lowlink[start] = next_index;
            next_index += 1;
            tarjan_stack.push(start);
            on_stack[start] = true;
            frames.push((start, offsets[start].0));

            while let Some((v, cursor)) = frames.last_mut() {
                let v = *v;
                let end = offsets[v].1;
                if *cursor < end {
                    let w = edges[*cursor];
                    *cursor += 1;
                    if indices[w] == usize::MAX {
                        indices[w] = next_index;
                        lowlink[w] = next_index;
                        next_index += 1;
                        tarjan_stack.push(w);
                        on_stack[w] = true;
                        frames.push((w, offsets[w].0));
                    } else if on_stack[w] {
                        lowlink[v] = lowlink[v].min(indices[w]);
                    }
                } else {
                    if lowlink[v] == indices[v] {
                        let mut component = Vec::new();
                        while let Some(w) = tarjan_stack.pop() {
                            on_stack[w] = false;
                            component.push(w);
                            if w == v {
                                break;
                            }
                        }
                        sccs.push(component);
                    }
                    frames.pop();
                    if let Some(&(parent, _)) = frames.last() {
                        lowlink[parent] = lowlink[parent].min(lowlink[v]);
                    }
                }
            }
        }

        IndexedSccs {
            nodes,
            offsets,
            edges,
            sccs,
        }
    }

    /// Computes Strongly Connected Components within `scope` in evaluation order
    /// (precedents emitted before dependents) using iterative stack-safe Tarjan.
    pub fn tarjan_eval_sccs(
        &self,
        scope: &BTreeSet<CellKey>,
        sheet_order_lower: &[String],
    ) -> Vec<Vec<CellKey>> {
        if scope.is_empty() {
            return Vec::new();
        }
        let indexed = self.compute_eval_sccs_indexed(scope, sheet_order_lower);
        indexed
            .sccs
            .into_iter()
            .map(|comp| comp.into_iter().map(|i| indexed.nodes[i].clone()).collect())
            .collect()
    }

    /// Groups SCCs inside `scope` into deterministic topological `EvalLevel` batches
    /// (level `0` has 0 in-scope precedent dependencies; level `k` depends only on `< k`).
    pub fn eval_levels_from(
        &self,
        scope: &BTreeSet<CellKey>,
        sheet_order_lower: &[String],
    ) -> Vec<EvalLevel> {
        if scope.is_empty() {
            return Vec::new();
        }
        let indexed = self.compute_eval_sccs_indexed(scope, sheet_order_lower);
        let n = indexed.nodes.len();
        let num_sccs = indexed.sccs.len();

        let mut scc_of_node = vec![0usize; n];
        for (s_idx, comp) in indexed.sccs.iter().enumerate() {
            for &u in comp {
                scc_of_node[u] = s_idx;
            }
        }

        let mut scc_level = vec![0usize; num_sccs];
        let mut max_level = 0usize;
        for (s_idx, comp) in indexed.sccs.iter().enumerate() {
            let mut lvl = 0usize;
            for &u in comp {
                let (e_start, e_end) = indexed.offsets[u];
                for &p in &indexed.edges[e_start..e_end] {
                    let p_scc = scc_of_node[p];
                    if p_scc != s_idx {
                        lvl = lvl.max(scc_level[p_scc] + 1);
                    }
                }
            }
            scc_level[s_idx] = lvl;
            max_level = max_level.max(lvl);
        }

        let mut levels: Vec<EvalLevel> = (0..=max_level)
            .map(|_| EvalLevel {
                acyclic_cells: Vec::new(),
                cycle_groups: Vec::new(),
            })
            .collect();

        let mut opt_nodes: Vec<Option<CellKey>> = indexed.nodes.into_iter().map(Some).collect();
        for (s_idx, comp) in indexed.sccs.into_iter().enumerate() {
            let lvl = scc_level[s_idx];
            if comp.len() > 1 {
                let mut grp: Vec<CellKey> = comp
                    .into_iter()
                    .filter_map(|i| opt_nodes[i].take())
                    .collect();
                grp.sort();
                if !grp.is_empty() {
                    levels[lvl].cycle_groups.push(grp);
                }
            } else if let Some(key) = comp.first().and_then(|&u| opt_nodes[u].take()) {
                if self.has_self_edge(&key, sheet_order_lower) {
                    levels[lvl].cycle_groups.push(vec![key]);
                } else {
                    levels[lvl].acyclic_cells.push(key);
                }
            }
        }

        for lvl in &mut levels {
            if lvl.acyclic_cells.len() > 1 {
                lvl.acyclic_cells.sort();
            }
            if lvl.cycle_groups.len() > 1 {
                lvl.cycle_groups.sort_by(|a, b| a[0].cmp(&b[0]));
            }
        }

        levels
    }

    /// Returns acyclic recalculation order from `dirty_roots` plus all detected cycle groups.
    pub fn recalc_order_from(
        &self,
        dirty_roots: &BTreeSet<CellKey>,
        sheet_order_lower: &[String],
    ) -> (Vec<CellKey>, Vec<Vec<CellKey>>) {
        let affected = self.affected_formulas(dirty_roots, sheet_order_lower);
        let sccs = self.tarjan_eval_sccs(&affected, sheet_order_lower);
        let mut ordered = Vec::new();
        let mut cycles = Vec::new();
        for scc in sccs {
            if scc.len() > 1 || (scc.len() == 1 && self.has_self_edge(&scc[0], sheet_order_lower)) {
                cycles.push(scc);
            } else {
                ordered.extend(scc);
            }
        }
        (ordered, cycles)
    }

    /// Detects all cycle SCCs currently present in the dependency graph.
    pub fn detect_cycles(&self, sheet_order_lower: &[String]) -> Vec<Vec<CellKey>> {
        let all: BTreeSet<CellKey> = self.forward.keys().cloned().collect();
        self.tarjan_eval_sccs(&all, sheet_order_lower)
            .into_iter()
            .filter(|scc| {
                scc.len() > 1 || (scc.len() == 1 && self.has_self_edge(&scc[0], sheet_order_lower))
            })
            .collect()
    }

    pub fn collect_direct_dependents(
        &self,
        target_sheet_low: &str,
        target_coord: CellCoord,
        spill_bounds: Option<(u32, u16, u32, u16)>,
        spill_origin: Option<CellCoord>,
        sheet_order_lower: &[String],
    ) -> BTreeSet<CellKey> {
        let mut out = BTreeSet::new();
        let target_arc: Arc<str> = Arc::from(target_sheet_low);
        let target_key = (Arc::clone(&target_arc), target_coord);
        if let Some(deps) = self.reverse_points.get(&target_key) {
            deps.for_each(|d| {
                out.insert(d.clone());
            });
        }
        if let Some(watchers) = self.sheet_range_watchers.get(target_sheet_low) {
            for (rng, dep) in watchers {
                if rng.contains_coord(target_coord) {
                    out.insert(dep.clone());
                }
            }
        }
        for (rng, dep) in &self.range_watchers_3d {
            if rng.contains_coord(target_coord)
                && rng.matches_sheet(target_sheet_low, sheet_order_lower)
            {
                out.insert(dep.clone());
            }
        }

        if let Some((sr0, sc0, sr1, sc1)) = spill_bounds {
            let area = (sr1 - sr0 + 1) as u64 * (sc1 - sc0 + 1) as u64;
            if area <= 256 {
                for r in sr0..=sr1 {
                    for c in sc0..=sc1 {
                        let k = (Arc::clone(&target_arc), CellCoord { row: r, col: c });
                        if let Some(deps) = self.reverse_points.get(&k) {
                            deps.for_each(|d| {
                                out.insert(d.clone());
                            });
                        }
                    }
                }
            } else {
                for ((s, c), deps) in &self.reverse_points {
                    if s.as_ref() == target_sheet_low
                        && c.row >= sr0
                        && c.row <= sr1
                        && c.col >= sc0
                        && c.col <= sc1
                    {
                        deps.for_each(|d| {
                            out.insert(d.clone());
                        });
                    }
                }
            }

            if let Some(watchers) = self.sheet_range_watchers.get(target_sheet_low) {
                for (rng, dep) in watchers {
                    if rng.min_row <= sr1
                        && rng.max_row >= sr0
                        && rng.min_col <= sc1
                        && rng.max_col >= sc0
                    {
                        out.insert(dep.clone());
                    }
                }
            }
            for (rng, dep) in &self.range_watchers_3d {
                if rng.min_row <= sr1
                    && rng.max_row >= sr0
                    && rng.min_col <= sc1
                    && rng.max_col >= sc0
                    && rng.matches_sheet(target_sheet_low, sheet_order_lower)
                {
                    out.insert(dep.clone());
                }
            }
        }

        if let Some(origin) = spill_origin {
            let sp_key = (target_arc, origin);
            if let Some(deps) = self.reverse_spill_origins.get(&sp_key) {
                out.extend(deps.iter().cloned());
            }
        }

        out
    }

    /// Collects all formula cells whose range, 3D-range, or point dependencies intersect any
    /// row in `rows` on `sheet_lower` (used when AutoFilter or manual row hiding toggles visibility).
    pub fn collect_row_visibility_dependents(
        &self,
        sheet_lower: &str,
        rows: &[u32],
        sheet_order_lower: &[String],
    ) -> BTreeSet<CellKey> {
        let mut out = BTreeSet::new();
        if rows.is_empty() {
            return out;
        }
        let row_set: BTreeSet<u32> = rows.iter().copied().collect();
        for ((s, coord), deps) in &self.reverse_points {
            if s.as_ref() == sheet_lower && row_set.contains(&coord.row) {
                deps.for_each(|d| {
                    out.insert(d.clone());
                });
            }
        }
        if let Some(watchers) = self.sheet_range_watchers.get(sheet_lower) {
            for (rng, dep) in watchers {
                if rows.iter().any(|&r| r >= rng.min_row && r <= rng.max_row) {
                    out.insert(dep.clone());
                }
            }
        }
        for (rng, dep) in &self.range_watchers_3d {
            if rng.matches_sheet(sheet_lower, sheet_order_lower)
                && rows.iter().any(|&r| r >= rng.min_row && r <= rng.max_row)
            {
                out.insert(dep.clone());
            }
        }
        out
    }

    /// Collects all formula cells intersecting an inclusive row interval `[start_row..=end_row]`
    /// without allocating per-row vectors (O(watched ranges + point deps)).
    pub fn collect_row_visibility_range_dependents(
        &self,
        sheet_lower: &str,
        start_row: u32,
        end_row: u32,
        sheet_order_lower: &[String],
    ) -> BTreeSet<CellKey> {
        let mut out = BTreeSet::new();
        let (s0, s1) = (start_row.min(end_row), start_row.max(end_row));
        for ((s, coord), deps) in &self.reverse_points {
            if s.as_ref() == sheet_lower && coord.row >= s0 && coord.row <= s1 {
                deps.for_each(|d| {
                    out.insert(d.clone());
                });
            }
        }
        if let Some(watchers) = self.sheet_range_watchers.get(sheet_lower) {
            for (rng, dep) in watchers {
                if rng.min_row <= s1 && rng.max_row >= s0 {
                    out.insert(dep.clone());
                }
            }
        }
        for (rng, dep) in &self.range_watchers_3d {
            if rng.matches_sheet(sheet_lower, sheet_order_lower)
                && rng.min_row <= s1
                && rng.max_row >= s0
            {
                out.insert(dep.clone());
            }
        }
        out
    }
}

/// Auditing rectangle tuple: `(canonical_sheet_name, r0, c0, r1, c1, has_error)`.
pub type AuditRect = (String, u32, u16, u32, u16, bool);

fn resolve_sheet_indices_for_audit(
    target: &SheetRefTarget,
    current_sheet_idx: usize,
    wb: &Workbook,
) -> Vec<usize> {
    match target {
        SheetRefTarget::Current => vec![current_sheet_idx],
        SheetRefTarget::Sheet(s) => wb.sheet_index(s).into_iter().collect(),
        SheetRefTarget::SheetRange(a, b) => match (wb.sheet_index(a), wb.sheet_index(b)) {
            (Some(ia), Some(ib)) => {
                let (lo, hi) = if ia <= ib { (ia, ib) } else { (ib, ia) };
                (lo..=hi).collect()
            }
            _ => Vec::new(),
        },
        SheetRefTarget::External { .. } => Vec::new(),
    }
}

fn clip_rect_for_audit(
    wb: &Workbook,
    s_idx: usize,
    min_row: u32,
    max_row: u32,
    min_col: u16,
    max_col: u16,
) -> (u32, u16, u32, u16) {
    let used = wb.sheet_by_index(s_idx).used_range();
    let is_full_col = (min_row == 0 && max_row == MAX_ROWS - 1)
        || (max_row == MAX_ROWS - 1 && ((max_row - min_row + 1) as usize) > MAX_ARRAY_CELLS);
    let is_full_row = (min_col == 0 && max_col == MAX_COLS - 1)
        || (max_col == MAX_COLS - 1 && (max_col - min_col + 1) > 1024);

    let (r0, r1) = if is_full_col {
        match used {
            Some((_, (ur1, _))) => (min_row, ur1.max(min_row)),
            None => (min_row, min_row),
        }
    } else {
        (min_row, max_row)
    };
    let (c0, c1) = if is_full_row {
        match used {
            Some((_, (_, uc1))) => (min_col, uc1.max(min_col)),
            None => (min_col, min_col),
        }
    } else {
        (min_col, max_col)
    };
    (r0, c0, r1, c1)
}

fn range_has_error(wb: &Workbook, s_idx: usize, r0: u32, c0: u16, r1: u32, c1: u16) -> bool {
    let ws = wb.sheet_by_index(s_idx);
    ws.visit_range_non_empty(r0, r1, c0, c1, |_coord, rec| {
        if matches!(rec.value, StoredValue::Error(_)) {
            ControlFlow::Break(())
        } else {
            ControlFlow::Continue(())
        }
    })
    .is_break()
}

fn expand_name_precedents(
    name: &str,
    lookup_sheet_idx: usize,
    wb: &Workbook,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
    rects: &mut BTreeSet<(usize, u32, u16, u32, u16)>,
) {
    let lookup_sheet = wb.sheet_by_index(lookup_sheet_idx).name();
    let Some(dn) = wb.lookup_defined_name(name, lookup_sheet) else {
        if let Some((t_sheet_idx, tbl)) = wb.find_table_by_name(name) {
            if let Some((r0, r1)) = tbl.data_row_range() {
                rects.insert((t_sheet_idx, r0, tbl.range.0.col, r1, tbl.range.1.col));
            }
        }
        return;
    };
    let scope_key = dn.scope.as_deref().map(str::to_lowercase);
    let visit_key = (scope_key.clone(), dn.name.to_lowercase());
    if !visited_names.insert(visit_key) {
        return;
    }
    let Ok(dn_expr) = super::parser::parse_defined_name_formula(&dn.formula_or_ref) else {
        return;
    };
    let eval_sheet_idx = dn
        .scope
        .as_deref()
        .and_then(|sc| wb.sheet_index(sc))
        .unwrap_or(lookup_sheet_idx);
    let fresh_locals: BTreeSet<String> = BTreeSet::new();
    collect_precedent_rects(
        &dn_expr,
        eval_sheet_idx,
        None,
        wb,
        visited_names,
        &fresh_locals,
        rects,
    );
}

fn collect_precedent_rects(
    expr: &Expr,
    current_sheet_idx: usize,
    origin_coord: Option<CellCoord>,
    wb: &Workbook,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
    bound_locals: &BTreeSet<String>,
    rects: &mut BTreeSet<(usize, u32, u16, u32, u16)>,
) {
    let current_sheet_low = wb.sheet_by_index(current_sheet_idx).name().to_lowercase();
    match expr {
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) => {}
        Expr::Name(ident) => {
            if !bound_locals.contains(&ident.to_lowercase()) {
                expand_name_precedents(ident, current_sheet_idx, wb, visited_names, rects);
            }
        }
        Expr::ScopedName { sheet, name } => {
            if let SheetRefTarget::Sheet(s) = sheet {
                if let Some(s_idx) = wb.sheet_index(s) {
                    if let Some(dn) = wb.lookup_defined_name(name, wb.sheet_by_index(s_idx).name())
                    {
                        let scope_key = dn.scope.as_deref().map(str::to_lowercase);
                        let visit_key = (scope_key, dn.name.to_lowercase());
                        if visited_names.insert(visit_key) {
                            if let Ok(dn_expr) =
                                super::parser::parse_defined_name_formula(&dn.formula_or_ref)
                            {
                                let fresh_locals: BTreeSet<String> = BTreeSet::new();
                                collect_precedent_rects(
                                    &dn_expr,
                                    s_idx,
                                    None,
                                    wb,
                                    visited_names,
                                    &fresh_locals,
                                    rects,
                                );
                            }
                        }
                    }
                }
            }
        }
        Expr::ArrayLit(rows) => {
            for row in rows {
                for elem in row {
                    collect_precedent_rects(
                        elem,
                        current_sheet_idx,
                        origin_coord,
                        wb,
                        visited_names,
                        bound_locals,
                        rects,
                    );
                }
            }
        }
        Expr::CellRef { sheet, coord } => {
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                rects.insert((s_idx, coord.row, coord.col, coord.row, coord.col));
            }
        }
        Expr::RangeRef { sheet, start, end } => {
            let min_r = start.row.min(end.row);
            let max_r = start.row.max(end.row);
            let min_c = start.col.min(end.col);
            let max_c = start.col.max(end.col);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                let (r0, c0, r1, c1) = clip_rect_for_audit(wb, s_idx, min_r, max_r, min_c, max_c);
                rects.insert((s_idx, r0, c0, r1, c1));
            }
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            ..
        } => {
            let min_c = (*start_col).min(*end_col);
            let max_c = (*start_col).max(*end_col);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                let (r0, c0, r1, c1) =
                    clip_rect_for_audit(wb, s_idx, 0, MAX_ROWS - 1, min_c, max_c);
                rects.insert((s_idx, r0, c0, r1, c1));
            }
        }
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            ..
        } => {
            let min_r = (*start_row).min(*end_row);
            let max_r = (*start_row).max(*end_row);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                let (r0, c0, r1, c1) =
                    clip_rect_for_audit(wb, s_idx, min_r, max_r, 0, MAX_COLS - 1);
                rects.insert((s_idx, r0, c0, r1, c1));
            }
        }
        Expr::R1C1Ref { sheet, coord } => {
            let oc = origin_coord.unwrap_or(CellCoord { row: 0, col: 0 });
            let (r, c) = coord.resolve(oc.row, oc.col);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                rects.insert((s_idx, r, c, r, c));
            }
        }
        Expr::R1C1Range { sheet, start, end } => {
            let oc = origin_coord.unwrap_or(CellCoord { row: 0, col: 0 });
            let (r_a, c_a) = start.resolve(oc.row, oc.col);
            let (r_b, c_b) = end.resolve(oc.row, oc.col);
            let min_r = r_a.min(r_b);
            let max_r = r_a.max(r_b);
            let min_c = c_a.min(c_b);
            let max_c = c_a.max(c_b);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                let (r0, c0, r1, c1) = clip_rect_for_audit(wb, s_idx, min_r, max_r, min_c, max_c);
                rects.insert((s_idx, r0, c0, r1, c1));
            }
        }
        Expr::R1C1ColRange { sheet, start, end } => {
            let oc = origin_coord.unwrap_or(CellCoord { row: 0, col: 0 });
            let c_a = start.resolve(oc.col as u32, MAX_COLS as u32) as u16;
            let c_b = end.resolve(oc.col as u32, MAX_COLS as u32) as u16;
            let min_c = c_a.min(c_b);
            let max_c = c_a.max(c_b);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                let (r0, c0, r1, c1) =
                    clip_rect_for_audit(wb, s_idx, 0, MAX_ROWS - 1, min_c, max_c);
                rects.insert((s_idx, r0, c0, r1, c1));
            }
        }
        Expr::R1C1RowRange { sheet, start, end } => {
            let oc = origin_coord.unwrap_or(CellCoord { row: 0, col: 0 });
            let r_a = start.resolve(oc.row, MAX_ROWS);
            let r_b = end.resolve(oc.row, MAX_ROWS);
            let min_r = r_a.min(r_b);
            let max_r = r_a.max(r_b);
            for s_idx in resolve_sheet_indices_for_audit(sheet, current_sheet_idx, wb) {
                let (r0, c0, r1, c1) =
                    clip_rect_for_audit(wb, s_idx, min_r, max_r, 0, MAX_COLS - 1);
                rects.insert((s_idx, r0, c0, r1, c1));
            }
        }
        Expr::StructuredRef { sheet, table, spec } => {
            if let Ok(area) = resolve_structured_ref_area(
                sheet,
                table.as_deref(),
                spec,
                current_sheet_idx,
                origin_coord,
                wb,
            ) {
                rects.insert((
                    area.sheet_indices[0],
                    area.min_row,
                    area.min_col,
                    area.max_row,
                    area.max_col,
                ));
            }
        }
        Expr::Unary { expr, .. } => {
            collect_precedent_rects(
                expr,
                current_sheet_idx,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                rects,
            );
        }
        Expr::Postfix { op, expr } => {
            if *op == PostfixOp::SpillRange {
                if let Some((s_low, coord)) = resolve_static_spill_cell(
                    expr,
                    &current_sheet_low,
                    origin_coord,
                    Some(wb),
                    bound_locals,
                    0,
                ) {
                    if let Some(s_idx) = wb.sheet_index(&s_low) {
                        if let Some((r0, c0, r1, c1)) = wb.sheet_by_index(s_idx).spill_bounds(coord)
                        {
                            rects.insert((s_idx, r0, c0, r1, c1));
                            return;
                        }
                    }
                }
            }
            collect_precedent_rects(
                expr,
                current_sheet_idx,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                rects,
            );
        }
        Expr::Paren(expr) => {
            collect_precedent_rects(
                expr,
                current_sheet_idx,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                rects,
            );
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            collect_precedent_rects(
                left,
                current_sheet_idx,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                rects,
            );
            collect_precedent_rects(
                right,
                current_sheet_idx,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                rects,
            );
        }
        Expr::Union(items) => {
            for item in items {
                collect_precedent_rects(
                    item,
                    current_sheet_idx,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    rects,
                );
            }
        }
        Expr::Call { name, args } => {
            if name == "LET" && args.len() >= 3 && args.len() % 2 == 1 {
                let mut local_scope = bound_locals.clone();
                let pair_count = (args.len() - 1) / 2;
                for i in 0..pair_count {
                    let name_opt = args[i * 2].as_ref();
                    let val_opt = args[i * 2 + 1].as_ref();
                    let bound_name = match name_opt {
                        Some(Expr::Name(n)) => Some(n.to_lowercase()),
                        _ => None,
                    };
                    if let (Some(bn), Some(val_expr)) = (&bound_name, val_opt) {
                        if is_lambda_expr(val_expr) {
                            local_scope.insert(bn.clone());
                        }
                        collect_precedent_rects(
                            val_expr,
                            current_sheet_idx,
                            origin_coord,
                            wb,
                            visited_names,
                            &local_scope,
                            rects,
                        );
                        local_scope.insert(bn.clone());
                    } else {
                        if let Some(ne) = name_opt {
                            collect_precedent_rects(
                                ne,
                                current_sheet_idx,
                                origin_coord,
                                wb,
                                visited_names,
                                &local_scope,
                                rects,
                            );
                        }
                        if let Some(ve) = val_opt {
                            collect_precedent_rects(
                                ve,
                                current_sheet_idx,
                                origin_coord,
                                wb,
                                visited_names,
                                &local_scope,
                                rects,
                            );
                        }
                    }
                }
                if let Some(body) = args.last().and_then(|o| o.as_ref()) {
                    collect_precedent_rects(
                        body,
                        current_sheet_idx,
                        origin_coord,
                        wb,
                        visited_names,
                        &local_scope,
                        rects,
                    );
                }
                return;
            }
            if name == "LAMBDA" && !args.is_empty() {
                let mut local_scope = bound_locals.clone();
                for param in &args[..args.len() - 1] {
                    if let Some(Expr::Name(p)) = param.as_ref() {
                        local_scope.insert(p.to_lowercase());
                    }
                }
                if let Some(body) = args.last().and_then(|o| o.as_ref()) {
                    collect_precedent_rects(
                        body,
                        current_sheet_idx,
                        origin_coord,
                        wb,
                        visited_names,
                        &local_scope,
                        rects,
                    );
                }
                return;
            }
            if !is_builtin_function(name) && !bound_locals.contains(&name.to_lowercase()) {
                expand_name_precedents(name, current_sheet_idx, wb, visited_names, rects);
            }
            for arg in args.iter().flatten() {
                collect_precedent_rects(
                    arg,
                    current_sheet_idx,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    rects,
                );
            }
        }
        Expr::DynamicCall { callee, args } => {
            collect_precedent_rects(
                callee,
                current_sheet_idx,
                origin_coord,
                wb,
                visited_names,
                bound_locals,
                rects,
            );
            for arg in args.iter().flatten() {
                collect_precedent_rects(
                    arg,
                    current_sheet_idx,
                    origin_coord,
                    wb,
                    visited_names,
                    bound_locals,
                    rects,
                );
            }
        }
    }
}

/// Returns bounded precedent rectangles `(sheet_name, r0, c0, r1, c1, has_error)` for `(sheet, row, col)`.
pub fn trace_precedents(
    wb: &Workbook,
    sheet: &str,
    row: u32,
    col: u16,
) -> Result<Vec<AuditRect>, GridError> {
    let coord = CellCoord::new(row, col)?;
    let s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let ws = wb.sheet_by_index(s_idx);
    let Some(formula_str) = ws.get_record(coord).and_then(|r| r.formula.as_deref()) else {
        return Ok(Vec::new());
    };
    let Ok(expr) = parse_formula(formula_str) else {
        return Ok(Vec::new());
    };

    let mut visited_names = BTreeSet::new();
    let bound_locals = BTreeSet::new();
    let mut rects = BTreeSet::new();
    collect_precedent_rects(
        &expr,
        s_idx,
        Some(coord),
        wb,
        &mut visited_names,
        &bound_locals,
        &mut rects,
    );

    let mut sorted: Vec<(usize, u32, u16, u32, u16)> = rects.into_iter().collect();
    sorted.sort_unstable();
    Ok(sorted
        .into_iter()
        .map(|(si, r0, c0, r1, c1)| {
            let err = range_has_error(wb, si, r0, c0, r1, c1);
            (
                wb.sheet_by_index(si).name().to_string(),
                r0,
                c0,
                r1,
                c1,
                err,
            )
        })
        .collect())
}

fn deps_depends_on_target(
    deps: &CellDeps,
    target_sheet_arc: &Arc<str>,
    target_coord: CellCoord,
    spill_bounds: Option<(u32, u16, u32, u16)>,
    spill_origin: Option<CellCoord>,
    sheet_order_lower: &[String],
) -> bool {
    let target_sheet_low = target_sheet_arc.as_ref();
    let target_key = (Arc::clone(target_sheet_arc), target_coord);
    if deps.points.contains(&target_key) {
        return true;
    }
    if deps.ranges.iter().any(|r| {
        r.contains_coord(target_coord) && r.matches_sheet(target_sheet_low, sheet_order_lower)
    }) {
        return true;
    }
    if let Some((sr0, sc0, sr1, sc1)) = spill_bounds {
        if deps.points.iter().any(|(s, c)| {
            s.as_ref() == target_sheet_low
                && c.row >= sr0
                && c.row <= sr1
                && c.col >= sc0
                && c.col <= sc1
        }) {
            return true;
        }
        if deps.ranges.iter().any(|r| {
            r.min_row <= sr1
                && r.max_row >= sr0
                && r.min_col <= sc1
                && r.max_col >= sc0
                && r.matches_sheet(target_sheet_low, sheet_order_lower)
        }) {
            return true;
        }
    }
    if let Some(origin) = spill_origin {
        if deps
            .spill_origins
            .contains(&(Arc::clone(target_sheet_arc), origin))
        {
            return true;
        }
    }
    false
}

/// Returns dependent formula cells `(sheet_name, r, c, r, c, has_error)` referencing `(sheet, row, col)`.
pub fn trace_dependents(
    wb: &Workbook,
    sheet: &str,
    row: u32,
    col: u16,
) -> Result<Vec<AuditRect>, GridError> {
    let target_coord = CellCoord::new(row, col)?;
    let target_s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let target_ws = wb.sheet_by_index(target_s_idx);
    let target_sheet_arc: Arc<str> = Arc::from(target_ws.name().to_lowercase());
    let target_sheet_low = target_sheet_arc.as_ref();
    let spill_bounds = target_ws.spill_bounds(target_coord);
    let spill_origin = target_ws
        .spill_origin_for(target_coord)
        .filter(|&o| o != target_coord);

    let sheet_order_lower: Vec<String> = wb
        .sheet_names()
        .into_iter()
        .map(str::to_lowercase)
        .collect();
    let fstate = wb.formula_state();

    let mut candidate_keys: BTreeSet<CellKey> = fstate.dep_graph.collect_direct_dependents(
        target_sheet_low,
        target_coord,
        spill_bounds,
        spill_origin,
        &sheet_order_lower,
    );

    // Also re-check any formulas whose dependencies are dirty/unsynced (e.g. Manual calc mode)
    let mut unsynced: BTreeSet<CellKey> = fstate.needs_dep_sync.clone();
    if fstate.dirty_all {
        for (si, s_low) in sheet_order_lower.iter().enumerate() {
            let s_arc: Arc<str> = Arc::from(s_low.as_str());
            for (coord, rec) in wb.sheet_by_index(si).iter_non_empty() {
                if rec.formula.is_some() {
                    unsynced.insert((Arc::clone(&s_arc), coord));
                }
            }
        }
    } else {
        for s_low in &fstate.dirty_sheets {
            for dep_key in fstate.dep_graph.formulas_referencing_sheet(s_low) {
                unsynced.insert(dep_key);
            }
            if let Some(si) = wb.sheet_index(s_low) {
                let s_arc: Arc<str> = Arc::from(s_low.as_str());
                for (coord, rec) in wb.sheet_by_index(si).iter_non_empty() {
                    if rec.formula.is_some() {
                        unsynced.insert((Arc::clone(&s_arc), coord));
                    }
                }
            }
        }
        for name_low in &fstate.dirty_names {
            for dep_key in fstate.dep_graph.formulas_referencing_name(name_low) {
                unsynced.insert(dep_key);
            }
        }
        for tbl_low in &fstate.dirty_tables {
            for dep_key in fstate.dep_graph.formulas_referencing_table(tbl_low) {
                unsynced.insert(dep_key);
            }
        }
    }

    for u_key in &unsynced {
        candidate_keys.remove(u_key);
        let Some(si) = wb.sheet_index(&u_key.0) else {
            continue;
        };
        let Some(formula_str) = wb
            .sheet_by_index(si)
            .get_record(u_key.1)
            .and_then(|r| r.formula.as_deref())
        else {
            continue;
        };
        let Ok(expr) = parse_formula(formula_str) else {
            continue;
        };
        let deps = extract_deps_with_sheet_arc(&expr, &u_key.0, Some(u_key.1), Some(wb));
        if deps_depends_on_target(
            &deps,
            &target_sheet_arc,
            target_coord,
            spill_bounds,
            spill_origin,
            &sheet_order_lower,
        ) {
            candidate_keys.insert(u_key.clone());
        }
    }

    let mut out_items: Vec<(usize, u32, u16, bool)> = Vec::new();
    for (s_low, coord) in candidate_keys {
        let Some(si) = wb.sheet_index(&s_low) else {
            continue;
        };
        let Some(rec) = wb.sheet_by_index(si).get_record(coord) else {
            continue;
        };
        if rec.formula.is_none() {
            continue;
        }
        let has_error = matches!(rec.value, StoredValue::Error(_));
        out_items.push((si, coord.row, coord.col, has_error));
    }

    out_items.sort_unstable();
    Ok(out_items
        .into_iter()
        .map(|(si, r, c, err)| {
            let name = wb.sheet_by_index(si).name().to_string();
            (name, r, c, r, c, err)
        })
        .collect())
}
