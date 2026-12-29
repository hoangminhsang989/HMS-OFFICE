use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::ControlFlow;
use std::sync::Arc;
use std::time::Instant;

use rayon::prelude::*;

use crate::format::format_general_number;
use crate::grid::cell::format_bool;
use crate::grid::ranges_overlap;
use crate::grid::{
    col_to_letters, CellCoord, CellValue, DefinedName, ExcelError, GridError, Workbook,
};
use crate::vba::{compile_vba_project, eval_compiled_vba_udf_opts, CompiledVbaProject};
use crate::{MAX_COLS, MAX_ROWS};

use super::ast::{
    BinaryOp, Expr, PostfixOp, R1C1Axis, R1C1Coord, RefCoord, SheetRefTarget, StructuredRefSection,
    StructuredRefSpec, UnaryOp,
};
use super::dag::{extract_deps_with_sheet_arc, CellDeps, CellKey, DependencyGraph, EvalLevel};
use super::functions::{dispatch_function, is_builtin_function};
use super::parser::{format_structured_ref, parse_defined_name_formula, parse_formula};

pub const MAX_ARRAY_CELLS: usize = 262_144;
pub const MAX_EVAL_RECURSION: usize = 64;
const MAX_SPILL_WAVES: usize = 64;

/// Workbook-owned incremental DAG, dirty set, circular ref tracking, spill watchers, and pass counts.
#[derive(Debug, Default, Clone)]
pub struct FormulaEngineState {
    pub dep_graph: DependencyGraph,
    pub dirty_cells: BTreeSet<CellKey>,
    pub needs_dep_sync: BTreeSet<CellKey>,
    pub dirty_sheets: BTreeSet<String>,
    pub dirty_names: BTreeSet<String>,
    pub dirty_tables: BTreeSet<String>,
    pub dirty_pivots: bool,
    pub dirty_all: bool,
    pub circular_cells: BTreeSet<CellKey>,
    pub circular_downstream_cells: BTreeSet<CellKey>,
    pub compile_rejected_structured_refs: BTreeSet<CellKey>,
    pub last_eval_counts: BTreeMap<CellKey, usize>,
    pub spill_watchers: BTreeMap<CellKey, BTreeSet<CellKey>>,
    origin_watched_blockers: BTreeMap<CellKey, Vec<CellKey>>,
    sheet_arc_cache: BTreeMap<String, Arc<str>>,
    pub in_data_table_eval: bool,
}

impl FormulaEngineState {
    pub fn intern_sheet(&mut self, sheet_name: &str) -> Arc<str> {
        if let Some(arc) = self.sheet_arc_cache.get(sheet_name) {
            return Arc::clone(arc);
        }
        let lower = sheet_name.to_lowercase();
        let arc = if let Some(existing) = self.sheet_arc_cache.get(&lower) {
            Arc::clone(existing)
        } else {
            let created: Arc<str> = Arc::from(lower.as_str());
            self.sheet_arc_cache.insert(lower, Arc::clone(&created));
            created
        };
        self.sheet_arc_cache
            .insert(sheet_name.to_string(), Arc::clone(&arc));
        arc
    }

    pub fn mark_cell_dirty_arc(&mut self, sheet_arc: &Arc<str>, coord: CellCoord) {
        let key = (Arc::clone(sheet_arc), coord);
        self.dirty_cells.insert(key.clone());
        self.needs_dep_sync.insert(key);
    }

    pub fn mark_cell_dirty(&mut self, sheet_name: &str, coord: CellCoord) {
        let sheet_arc = self.intern_sheet(sheet_name);
        self.mark_cell_dirty_arc(&sheet_arc, coord);
    }

    pub fn mark_defined_name_dirty(&mut self, name: &str) {
        self.dirty_names.insert(name.to_lowercase());
    }

    pub fn mark_table_dirty(&mut self, table_name: &str) {
        self.dirty_tables.insert(table_name.to_lowercase());
    }

    pub fn mark_pivots_dirty(&mut self) {
        self.dirty_pivots = true;
    }

    pub fn mark_row_visibility_dirty(
        &mut self,
        sheet_name: &str,
        rows: &[u32],
        sheet_order_lower: &[String],
    ) {
        if rows.is_empty() {
            return;
        }
        let sheet_low = sheet_name.to_lowercase();
        let deps =
            self.dep_graph
                .collect_row_visibility_dependents(&sheet_low, rows, sheet_order_lower);
        for dep in deps {
            self.dirty_cells.insert(dep);
        }
        for vkey in self.dep_graph.volatile_keys() {
            self.dirty_cells.insert(vkey);
        }
    }

    pub fn mark_row_visibility_range_dirty(
        &mut self,
        sheet_name: &str,
        start_row: u32,
        end_row: u32,
        sheet_order_lower: &[String],
    ) {
        let sheet_low = sheet_name.to_lowercase();
        let deps = self.dep_graph.collect_row_visibility_range_dependents(
            &sheet_low,
            start_row,
            end_row,
            sheet_order_lower,
        );
        for dep in deps {
            self.dirty_cells.insert(dep);
        }
        for vkey in self.dep_graph.volatile_keys() {
            self.dirty_cells.insert(vkey);
        }
    }

    pub fn mark_sheet_added(&mut self, sheet_name: &str) {
        self.dirty_sheets.insert(sheet_name.to_lowercase());
    }

    pub fn mark_sheet_removed(&mut self, sheet_name: &str) {
        let low = sheet_name.to_lowercase();
        self.dep_graph.remove_sheet(&low);
        self.circular_cells.retain(|(s, _)| s.as_ref() != low);
        self.circular_downstream_cells
            .retain(|(s, _)| s.as_ref() != low);
        self.dirty_cells.retain(|(s, _)| s.as_ref() != low);
        self.needs_dep_sync.retain(|(s, _)| s.as_ref() != low);
        let removed_origins: Vec<CellKey> = self
            .origin_watched_blockers
            .keys()
            .filter(|(s, _)| s.as_ref() == low)
            .cloned()
            .collect();
        for origin in removed_origins {
            self.clear_spill_blockers(&origin);
        }
        self.spill_watchers.retain(|(s, _), _| s.as_ref() != low);
        self.dirty_sheets.insert(low);
    }

    pub fn mark_sheet_renamed(&mut self, old_name: &str, new_name: &str) {
        let old_low = old_name.to_lowercase();
        let new_low = new_name.to_lowercase();
        self.dep_graph.remove_sheet(&old_low);
        self.circular_cells.retain(|(s, _)| s.as_ref() != old_low);
        self.circular_downstream_cells
            .retain(|(s, _)| s.as_ref() != old_low);
        self.dirty_cells.retain(|(s, _)| s.as_ref() != old_low);
        self.needs_dep_sync.retain(|(s, _)| s.as_ref() != old_low);
        let renamed_origins: Vec<CellKey> = self
            .origin_watched_blockers
            .keys()
            .filter(|(s, _)| s.as_ref() == old_low)
            .cloned()
            .collect();
        for origin in renamed_origins {
            self.clear_spill_blockers(&origin);
        }
        self.spill_watchers
            .retain(|(s, _), _| s.as_ref() != old_low);
        self.dirty_sheets.insert(old_low);
        self.dirty_sheets.insert(new_low);
    }

    pub fn mark_all_dirty(&mut self) {
        self.dirty_all = true;
    }

    pub fn set_spill_blockers(&mut self, origin: CellKey, blockers: Vec<CellKey>) {
        self.clear_spill_blockers(&origin);
        if blockers.is_empty() {
            return;
        }
        for b in &blockers {
            self.spill_watchers
                .entry(b.clone())
                .or_default()
                .insert(origin.clone());
        }
        self.origin_watched_blockers.insert(origin, blockers);
    }

    pub fn clear_spill_blockers(&mut self, origin: &CellKey) {
        let Some(old) = self.origin_watched_blockers.remove(origin) else {
            return;
        };
        for b in old {
            if let Some(set) = self.spill_watchers.get_mut(&b) {
                set.remove(origin);
                if set.is_empty() {
                    self.spill_watchers.remove(&b);
                }
            }
        }
    }

    pub fn wake_spill_watchers_at(&self, key: &CellKey) -> Vec<CellKey> {
        self.spill_watchers
            .get(key)
            .map(|set| set.iter().cloned().collect())
            .unwrap_or_default()
    }

    pub fn wake_spill_watchers_in_rect(&mut self, sheet_low: &str, tl: CellCoord, br: CellCoord) {
        if self.spill_watchers.is_empty() {
            return;
        }
        let origins: Vec<CellKey> = self
            .spill_watchers
            .iter()
            .filter(|((s, c), _)| {
                s.as_ref() == sheet_low
                    && c.row >= tl.row
                    && c.row <= br.row
                    && c.col >= tl.col
                    && c.col <= br.col
            })
            .flat_map(|(_, origins)| origins.iter().cloned())
            .collect();
        for origin in origins {
            self.dirty_cells.insert(origin);
        }
    }

    /// Parses `formula_str` and updates dependency DAG edges for `(sheet_name, coord)`
    /// without marking the cell dirty or triggering evaluation (preserves OOXML cached `<v>`).
    pub fn sync_cell_deps(&mut self, sheet_name: &str, coord: CellCoord, formula_str: &str) {
        self.sync_cell_deps_with_wb(sheet_name, coord, formula_str, None);
    }

    pub fn sync_cell_deps_with_wb(
        &mut self,
        sheet_name: &str,
        coord: CellCoord,
        formula_str: &str,
        wb: Option<&Workbook>,
    ) {
        let sheet_arc = self.intern_sheet(sheet_name);
        let key = (Arc::clone(&sheet_arc), coord);
        match parse_formula(formula_str) {
            Ok(expr) => {
                let deps = extract_deps_with_sheet_arc(&expr, &sheet_arc, Some(coord), wb);
                self.dep_graph.set_deps(key, deps);
            }
            Err(_) => {
                self.dep_graph.clear_deps(&key);
            }
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CompileScopedNameBinding {
    Workbook,
    SheetLocal,
    Table,
    Unresolved,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetArea {
    pub sheet_indices: Vec<usize>,
    pub missing_sheet_key: Option<String>,
    pub min_row: u32,
    pub max_row: u32,
    pub min_col: u16,
    pub max_col: u16,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RefValue {
    pub areas: Vec<SheetArea>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct LambdaValue {
    pub params: Vec<String>,
    pub body: Expr,
    pub captured_locals: BTreeMap<String, EvalValue>,
    pub captured_omitted: BTreeSet<String>,
    pub self_name: Option<String>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum EvalValue {
    /// P49-T06 (`EXCEL.EXE 20468` `ATP_ArgCoerce` `0x00eb19c4`, `0x00eb1a94`):
    /// first-class `xltypeMissing` (`0x0080`) value bound by omitted `LET`/`LAMBDA` parameters
    /// and preserved through `(...)`, `IF`, `CHOOSE`, `IFS`, `SWITCH`, `LET`, `LAMBDA`.
    Missing,
    Scalar(CellValue),
    Ref(RefValue),
    Array(Vec<Vec<CellValue>>),
    /// Lifted array of cell/range references produced by array-lifted `INDIRECT` or `OFFSET`.
    /// At top level or in general value expressions, each `Ok(RefValue)` element dereferences to
    /// `#VALUE!` while preserving element errors (`#REF!`, etc.); reference-aware consumers (`SUM`,
    /// `AVERAGE`, `MIN`, `MAX`, `PRODUCT`, `STDEV*`, `N`, `T`, `SUBTOTAL`, `*IF*`, `ROWS`,
    /// `COLUMNS`) inspect the underlying `RefValue` items directly.
    RefArray {
        rows: usize,
        cols: usize,
        items: Vec<Result<RefValue, ExcelError>>,
    },
    Lambda(Box<LambdaValue>),
}

pub(crate) fn ref_array_to_error_grid(
    rows: usize,
    cols: usize,
    items: &[Result<RefValue, ExcelError>],
) -> Vec<Vec<CellValue>> {
    let mut grid = Vec::with_capacity(rows);
    for r in 0..rows {
        let mut row = Vec::with_capacity(cols);
        for c in 0..cols {
            let cell = match items.get(r * cols + c) {
                Some(Ok(_)) => CellValue::Error(ExcelError::Value),
                Some(Err(e)) => CellValue::Error(*e),
                None => CellValue::Error(ExcelError::Value),
            };
            row.push(cell);
        }
        grid.push(row);
    }
    grid
}

pub type CellCoordSet = BTreeSet<(usize, CellCoord)>;
pub type SharedCellCoordReadLog = Arc<std::sync::Mutex<CellCoordSet>>;

pub struct EvalContext<'a> {
    pub wb: &'a Workbook,
    pub origin_sheet_idx: usize,
    pub origin_coord: CellCoord,
    pub locals: BTreeMap<String, EvalValue>,
    pub omitted_locals: BTreeSet<String>,
    pub active_names: BTreeSet<(Option<String>, String)>,
    pub current_defined_name_key: Option<(Option<String>, String)>,
    pub recursion_depth: usize,
    pub override_cell: Option<(usize, CellCoord, CellValue)>,
    pub compiled_vba: Option<&'a CompiledVbaProject>,
    pub self_cycle_tracker: Option<(usize, CellCoord, Arc<std::sync::atomic::AtomicBool>)>,
    pub scc_members: Option<Arc<CellCoordSet>>,
    pub active_circular_cells: Option<Arc<CellCoordSet>>,
    pub downstream_cycle_abort: Option<Arc<std::sync::atomic::AtomicBool>>,
    pub scc_peer_reads: Option<SharedCellCoordReadLog>,
}

impl<'a> EvalContext<'a> {
    pub fn new(wb: &'a Workbook, origin_sheet_idx: usize, origin_coord: CellCoord) -> Self {
        Self::with_compiled_vba(wb, origin_sheet_idx, origin_coord, None)
    }

    pub fn with_compiled_vba(
        wb: &'a Workbook,
        origin_sheet_idx: usize,
        origin_coord: CellCoord,
        compiled_vba: Option<&'a CompiledVbaProject>,
    ) -> Self {
        Self {
            wb,
            origin_sheet_idx,
            origin_coord,
            locals: BTreeMap::new(),
            omitted_locals: BTreeSet::new(),
            active_names: BTreeSet::new(),
            current_defined_name_key: None,
            recursion_depth: 0,
            override_cell: None,
            compiled_vba,
            self_cycle_tracker: None,
            scc_members: None,
            active_circular_cells: None,
            downstream_cycle_abort: None,
            scc_peer_reads: None,
        }
    }

    #[inline]
    pub fn enable_self_cycle_guard(&mut self) {
        if !self.wb.iterate() {
            self.self_cycle_tracker = Some((
                self.origin_sheet_idx,
                self.origin_coord,
                Arc::new(std::sync::atomic::AtomicBool::new(false)),
            ));
            self.downstream_cycle_abort = Some(Arc::new(std::sync::atomic::AtomicBool::new(false)));
        }
    }

    #[inline]
    pub fn self_cycle_triggered(&self) -> bool {
        self.self_cycle_tracker
            .as_ref()
            .is_some_and(|(_, _, flag)| flag.load(std::sync::atomic::Ordering::Relaxed))
    }

    #[inline]
    pub fn downstream_cycle_aborted(&self) -> bool {
        self.downstream_cycle_abort
            .as_ref()
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
    }

    #[inline]
    pub fn is_scc_peer(&self, sheet_idx: usize, coord: CellCoord) -> bool {
        self.scc_members
            .as_ref()
            .is_some_and(|m| m.contains(&(sheet_idx, coord)))
    }

    #[inline]
    pub fn check_area_self_cycle(&self, sheet_idx: usize, r0: u32, r1: u32, c0: u16, c1: u16) {
        if self.override_cell.is_none() {
            if let Some((ts, tc, ref flag)) = self.self_cycle_tracker {
                if ts == sheet_idx && tc.row >= r0 && tc.row <= r1 && tc.col >= c0 && tc.col <= c1 {
                    flag.store(true, std::sync::atomic::Ordering::Relaxed);
                    if let Some(ref reads) = self.scc_peer_reads {
                        if let Ok(mut g) = reads.lock() {
                            g.insert((ts, tc));
                        }
                    }
                }
                if let Some(ref scc) = self.scc_members {
                    if let Some(ref reads) = self.scc_peer_reads {
                        let mut matched: Vec<(usize, CellCoord)> = Vec::new();
                        for &(ms, mc) in scc.iter() {
                            if ms == sheet_idx
                                && mc.row >= r0
                                && mc.row <= r1
                                && mc.col >= c0
                                && mc.col <= c1
                            {
                                matched.push((ms, mc));
                            }
                        }
                        if !matched.is_empty() {
                            if let Ok(mut g) = reads.lock() {
                                for m in matched {
                                    g.insert(m);
                                }
                            }
                        }
                    } else if scc.iter().any(|&(ms, mc)| {
                        ms == sheet_idx
                            && mc.row >= r0
                            && mc.row <= r1
                            && mc.col >= c0
                            && mc.col <= c1
                    }) {
                        flag.store(true, std::sync::atomic::Ordering::Relaxed);
                    }
                }
                if let Some(ref active_cyc) = self.active_circular_cells {
                    if active_cyc.iter().any(|&(cs, cc)| {
                        cs == sheet_idx
                            && cc.row >= r0
                            && cc.row <= r1
                            && cc.col >= c0
                            && cc.col <= c1
                    }) {
                        if let Some(ref dflag) = self.downstream_cycle_abort {
                            dflag.store(true, std::sync::atomic::Ordering::Relaxed);
                        }
                    }
                }
            } else if let (Some(ref scc), Some(ref reads)) =
                (&self.scc_members, &self.scc_peer_reads)
            {
                let mut matched: Vec<(usize, CellCoord)> = Vec::new();
                for &(ms, mc) in scc.iter() {
                    if ms == sheet_idx
                        && mc.row >= r0
                        && mc.row <= r1
                        && mc.col >= c0
                        && mc.col <= c1
                    {
                        matched.push((ms, mc));
                    }
                }
                if !matched.is_empty() {
                    if let Ok(mut g) = reads.lock() {
                        for m in matched {
                            g.insert(m);
                        }
                    }
                }
            }
        }
    }

    #[inline]
    pub fn is_arg_omitted(&self, arg: Option<&Expr>) -> bool {
        match arg {
            None => true,
            Some(Expr::Name(ident)) => self.omitted_locals.contains(&ident.to_lowercase()),
            Some(Expr::Paren(inner)) => self.is_arg_omitted(Some(inner)),
            _ => false,
        }
    }

    #[inline]
    pub fn get_cell_value(&self, sheet_idx: usize, row: u32, col: u16) -> CellValue {
        if let Some((os, oc, ref ov)) = self.override_cell {
            if os == sheet_idx && oc.row == row && oc.col == col {
                return ov.clone();
            }
        }
        if let Some((ts, tc, ref flag)) = self.self_cycle_tracker {
            let coord = CellCoord { row, col };
            if ts == sheet_idx && tc == coord {
                flag.store(true, std::sync::atomic::Ordering::Relaxed);
                if let Some(ref reads) = self.scc_peer_reads {
                    if let Ok(mut g) = reads.lock() {
                        g.insert((sheet_idx, coord));
                    }
                }
                return CellValue::Number(0.0);
            }
            if self.is_scc_peer(sheet_idx, coord) {
                if let Some(ref reads) = self.scc_peer_reads {
                    if let Ok(mut g) = reads.lock() {
                        g.insert((sheet_idx, coord));
                    }
                } else {
                    flag.store(true, std::sync::atomic::Ordering::Relaxed);
                    return CellValue::Number(0.0);
                }
            }
            if let Some(ref active_cyc) = self.active_circular_cells {
                if active_cyc.contains(&(sheet_idx, coord)) {
                    if let Some(ref dflag) = self.downstream_cycle_abort {
                        dflag.store(true, std::sync::atomic::Ordering::Relaxed);
                    }
                }
            }
        } else if let Some(ref reads) = self.scc_peer_reads {
            let coord = CellCoord { row, col };
            if self.is_scc_peer(sheet_idx, coord) {
                if let Ok(mut g) = reads.lock() {
                    g.insert((sheet_idx, coord));
                }
            }
        }
        self.wb.get_cell_value_by_index(sheet_idx, row, col)
    }

    #[inline]
    pub fn date_1904(&self) -> bool {
        self.wb.options().date_1904
    }
}

enum TopLevelResult {
    Scalar(CellValue),
    Array(Vec<Vec<CellValue>>),
}

enum ScalarOrArray {
    Scalar(CellValue),
    Array(Vec<Vec<CellValue>>),
}

enum SyncParseItem {
    ClearOnly,
    ParseErr { s_idx: usize },
    Parsed { expr: Expr, deps: Box<CellDeps> },
}

fn expr_is_parallel_safe(
    expr: &Expr,
    wb: &Workbook,
    current_sheet_lower: &str,
    visited_names: &mut BTreeSet<(Option<String>, String)>,
) -> bool {
    match expr {
        Expr::Number(_)
        | Expr::Text(_)
        | Expr::Bool(_)
        | Expr::Error(_)
        | Expr::CellRef { .. }
        | Expr::RangeRef { .. }
        | Expr::ColRange { .. }
        | Expr::RowRange { .. }
        | Expr::R1C1Ref { .. }
        | Expr::R1C1Range { .. }
        | Expr::R1C1ColRange { .. }
        | Expr::R1C1RowRange { .. }
        | Expr::StructuredRef { .. } => true,
        Expr::Name(ident) => {
            if let Some(dn) = wb.lookup_defined_name(ident, current_sheet_lower) {
                let scope_key = dn.scope.as_deref().map(str::to_lowercase);
                let visit_key = (scope_key.clone(), dn.name.to_lowercase());
                if visited_names.insert(visit_key) {
                    if let Ok(dn_expr) = parse_defined_name_formula(&dn.formula_or_ref) {
                        let next_sheet = scope_key.as_deref().unwrap_or(current_sheet_lower);
                        return expr_is_parallel_safe(&dn_expr, wb, next_sheet, visited_names);
                    }
                }
            }
            true
        }
        Expr::ScopedName { sheet, name } => {
            let target_sheet = match sheet {
                SheetRefTarget::Current => current_sheet_lower.to_string(),
                SheetRefTarget::Sheet(s) => s.to_lowercase(),
                SheetRefTarget::SheetRange(_, _) | SheetRefTarget::External { .. } => return true,
            };
            if wb.sheet_index(&target_sheet).is_none() {
                return true;
            }
            if let Some(dn) = wb.lookup_defined_name(name, &target_sheet) {
                let scope_key = dn.scope.as_deref().map(str::to_lowercase);
                let visit_key = (scope_key.clone(), dn.name.to_lowercase());
                if visited_names.insert(visit_key) {
                    if let Ok(dn_expr) = parse_defined_name_formula(&dn.formula_or_ref) {
                        let next_sheet = scope_key.as_deref().unwrap_or(&target_sheet);
                        return expr_is_parallel_safe(&dn_expr, wb, next_sheet, visited_names);
                    }
                }
            }
            true
        }
        Expr::ArrayLit(rows) => rows.iter().all(|row| {
            row.iter()
                .all(|e| expr_is_parallel_safe(e, wb, current_sheet_lower, visited_names))
        }),
        Expr::Unary { expr: inner, .. }
        | Expr::Postfix { expr: inner, .. }
        | Expr::Paren(inner) => {
            expr_is_parallel_safe(inner, wb, current_sheet_lower, visited_names)
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            expr_is_parallel_safe(left, wb, current_sheet_lower, visited_names)
                && expr_is_parallel_safe(right, wb, current_sheet_lower, visited_names)
        }
        Expr::Union(items) => items
            .iter()
            .all(|e| expr_is_parallel_safe(e, wb, current_sheet_lower, visited_names)),
        Expr::DynamicCall { callee, args } => {
            expr_is_parallel_safe(callee, wb, current_sheet_lower, visited_names)
                && args
                    .iter()
                    .flatten()
                    .all(|a| expr_is_parallel_safe(a, wb, current_sheet_lower, visited_names))
        }
        Expr::Call { name, args } => {
            if name.eq_ignore_ascii_case("WEBSERVICE") {
                return false;
            }
            if !is_builtin_function(name) {
                if wb.has_xll_udf(name) {
                    if !wb.is_xll_thread_safe(name) {
                        return false;
                    }
                } else if !wb.has_vba_udf(name) {
                    if let Some(dn) = wb.lookup_defined_name(name, current_sheet_lower) {
                        let scope_key = dn.scope.as_deref().map(str::to_lowercase);
                        let visit_key = (scope_key.clone(), dn.name.to_lowercase());
                        if visited_names.insert(visit_key) {
                            if let Ok(dn_expr) = parse_defined_name_formula(&dn.formula_or_ref) {
                                let next_sheet =
                                    scope_key.as_deref().unwrap_or(current_sheet_lower);
                                if !expr_is_parallel_safe(&dn_expr, wb, next_sheet, visited_names) {
                                    return false;
                                }
                            }
                        }
                    }
                }
            }
            args.iter()
                .flatten()
                .all(|a| expr_is_parallel_safe(a, wb, current_sheet_lower, visited_names))
        }
    }
}

/// Incrementally recalculates all dirty formulas and their downstream dependents in deterministic
/// topological level order, managing parallel Rayon evaluation, dynamic spills, and cycles.
pub fn eval_workbook_dirty(wb: &mut Workbook) {
    let recalc_start = Instant::now();
    let sheet_names_lower: Vec<String> = wb
        .sheet_names()
        .into_iter()
        .map(|s| s.to_lowercase())
        .collect();

    let parallel_enabled = wb.is_parallel_recalc_enabled();
    let par_threshold = wb.parallel_recalc_threshold();

    let mut state = std::mem::take(wb.formula_state_mut());
    state.last_eval_counts.clear();

    let was_dirty_all = state.dirty_all;
    if state.dirty_all {
        for (s_idx, s_low) in sheet_names_lower.iter().enumerate() {
            let s_arc = state.intern_sheet(s_low);
            let ws = wb.sheet_by_index(s_idx);
            let formula_coords: Vec<CellCoord> = ws
                .iter_non_empty()
                .filter_map(|(coord, rec)| rec.formula.as_ref().map(|_| coord))
                .collect();
            for coord in formula_coords {
                let key = (Arc::clone(&s_arc), coord);
                state.dirty_cells.insert(key.clone());
                state.needs_dep_sync.insert(key);
            }
        }
        state.dirty_all = false;
    }

    let had_sheet_or_name_changes = !state.dirty_sheets.is_empty()
        || !state.dirty_names.is_empty()
        || !state.dirty_tables.is_empty();

    // Propagate sheet-level add/rename/delete invalidations
    if !state.dirty_sheets.is_empty() {
        let changed_sheets: Vec<String> = std::mem::take(&mut state.dirty_sheets)
            .into_iter()
            .collect();
        for s_low in &changed_sheets {
            for dep_key in state.dep_graph.formulas_referencing_sheet(s_low) {
                state.dirty_cells.insert(dep_key.clone());
                state.needs_dep_sync.insert(dep_key);
            }
            if let Some(s_idx) = wb.sheet_index(s_low) {
                let s_arc = state.intern_sheet(s_low);
                let ws = wb.sheet_by_index(s_idx);
                let formula_coords: Vec<CellCoord> = ws
                    .iter_non_empty()
                    .filter_map(|(coord, rec)| rec.formula.as_ref().map(|_| coord))
                    .collect();
                for coord in formula_coords {
                    let key = (Arc::clone(&s_arc), coord);
                    state.dirty_cells.insert(key.clone());
                    state.needs_dep_sync.insert(key);
                }
            }
        }
    }

    // Propagate Defined Name add/update/delete invalidations
    if !state.dirty_names.is_empty() {
        let changed_names: Vec<String> =
            std::mem::take(&mut state.dirty_names).into_iter().collect();
        for name_low in &changed_names {
            for dep_key in state.dep_graph.formulas_referencing_name(name_low) {
                state.dirty_cells.insert(dep_key.clone());
                state.needs_dep_sync.insert(dep_key);
            }
        }
    }

    // Propagate Excel Table create/resize/totals/rename/delete invalidations
    if !state.dirty_tables.is_empty() {
        let changed_tables: Vec<String> = std::mem::take(&mut state.dirty_tables)
            .into_iter()
            .collect();
        for tbl_low in &changed_tables {
            for dep_key in state.dep_graph.formulas_referencing_table(tbl_low) {
                state.dirty_cells.insert(dep_key.clone());
                state.needs_dep_sync.insert(dep_key);
            }
        }
    }

    // Propagate PivotTable / PivotCache / Slicer invalidations to GETPIVOTDATA dependents
    if state.dirty_pivots {
        state.dirty_pivots = false;
        for dep_key in state.dep_graph.pivot_formula_keys() {
            state.dirty_cells.insert(dep_key.clone());
            state.needs_dep_sync.insert(dep_key);
        }
    }

    let has_volatile = state.dep_graph.has_volatile();
    if state.dirty_cells.is_empty()
        && state.needs_dep_sync.is_empty()
        && !(had_sheet_or_name_changes && has_volatile)
    {
        *wb.formula_state_mut() = state;
        wb.record_recalc_metrics(recalc_start.elapsed().as_secs_f64() * 1000.0, 1, 0);
        return;
    }

    let mut pending_roots: BTreeSet<CellKey> = std::mem::take(&mut state.dirty_cells);
    if !state.spill_watchers.is_empty() {
        for root in pending_roots.iter().cloned().collect::<Vec<_>>() {
            for watcher in state.wake_spill_watchers_at(&root) {
                pending_roots.insert(watcher);
            }
        }
    }

    // Update AST dependencies for cells whose formula text or named precedents may have changed
    let mut sync_keys: Vec<CellKey> = std::mem::take(&mut state.needs_dep_sync)
        .into_iter()
        .collect();
    let mut parsed_asts: BTreeMap<CellKey, Result<Expr, ExcelError>> = BTreeMap::new();

    if !sync_keys.is_empty() {
        sync_keys.sort_unstable();
        let sync_cell = |key: &CellKey| -> SyncParseItem {
            let Some(s_idx) = wb.sheet_index(&key.0) else {
                return SyncParseItem::ClearOnly;
            };
            let formula_opt = wb
                .sheet_by_index(s_idx)
                .get_record(key.1)
                .and_then(|r| r.formula.as_deref());
            match formula_opt {
                Some(formula_str) => match parse_formula(formula_str) {
                    Ok(expr) => {
                        let deps =
                            extract_deps_with_sheet_arc(&expr, &key.0, Some(key.1), Some(wb));
                        SyncParseItem::Parsed {
                            expr,
                            deps: Box::new(deps),
                        }
                    }
                    Err(_) => SyncParseItem::ParseErr { s_idx },
                },
                None => SyncParseItem::ClearOnly,
            }
        };

        let sync_items: Vec<SyncParseItem> = if parallel_enabled && sync_keys.len() >= par_threshold
        {
            sync_keys.par_iter().map(sync_cell).collect()
        } else {
            sync_keys.iter().map(sync_cell).collect()
        };

        for (key, item) in sync_keys.into_iter().zip(sync_items) {
            if !state.spill_watchers.is_empty() {
                for watcher in state.wake_spill_watchers_at(&key) {
                    pending_roots.insert(watcher);
                }
            }
            match item {
                SyncParseItem::Parsed { expr, deps } => {
                    state.dep_graph.set_deps(key.clone(), *deps);
                    parsed_asts.insert(key, Ok(expr));
                }
                SyncParseItem::ParseErr { s_idx } => {
                    state.dep_graph.clear_deps(&key);
                    state.circular_cells.remove(&key);
                    state.circular_downstream_cells.remove(&key);
                    state.clear_spill_blockers(&key);
                    let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(key.1);
                    for g in cleared {
                        pending_roots.insert((Arc::clone(&key.0), g));
                    }
                    parsed_asts.insert(key, Err(ExcelError::Value));
                }
                SyncParseItem::ClearOnly => {
                    state.dep_graph.clear_deps(&key);
                    state.circular_cells.remove(&key);
                    state.circular_downstream_cells.remove(&key);
                    state.compile_rejected_structured_refs.remove(&key);
                    state.clear_spill_blockers(&key);
                    if let Some(s_idx) = wb.sheet_index(&key.0) {
                        let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(key.1);
                        for g in cleared {
                            pending_roots.insert((Arc::clone(&key.0), g));
                        }
                    }
                }
            }
        }
    }

    if !state.compile_rejected_structured_refs.is_empty() {
        let mut resolved: Vec<CellKey> = Vec::new();
        for key in &state.compile_rejected_structured_refs {
            let Some(s_idx) = wb.sheet_index(&key.0) else {
                resolved.push(key.clone());
                continue;
            };
            let Some(formula_str) = wb
                .sheet_by_index(s_idx)
                .get_record(key.1)
                .and_then(|r| r.formula.as_deref())
            else {
                resolved.push(key.clone());
                continue;
            };
            match parse_formula(formula_str) {
                Ok(expr) if validate_structured_refs_exist(&expr, wb, s_idx, key.1) => {
                    resolved.push(key.clone());
                }
                _ => {
                    parsed_asts.insert(key.clone(), Err(ExcelError::Value));
                }
            }
        }
        for key in resolved {
            state.compile_rejected_structured_refs.remove(&key);
        }
    }

    // Pre-compile workbook VBA project ONCE per recalc pass and share immutably across threads
    let compiled_vba: Option<CompiledVbaProject> = wb
        .vba_project_info()
        .and_then(|proj| compile_vba_project(proj).ok());

    let mut eval_cell_count = 0usize;
    let mut used_threads = 1usize;

    // Phase 1: converge all non-volatile static/spill waves first so volatile cells
    // (`INDIRECT`, `OFFSET`, etc.) observe up-to-date targets regardless of coordinate order.
    let volatile_set: BTreeSet<CellKey> = state.dep_graph.volatile_keys().into_iter().collect();
    let mut deferred_parsed_volatile: Vec<CellKey> = Vec::new();
    for vkey in &volatile_set {
        if parsed_asts.contains_key(vkey) {
            deferred_parsed_volatile.push(vkey.clone());
        }
        pending_roots.remove(vkey);
    }

    let wctx = WaveEvalCtx {
        parsed_asts: &parsed_asts,
        compiled_vba: compiled_vba.as_ref(),
    };

    // P54-T01: When `wb.iterate()` is enabled and the workbook has volatile cells (`INDIRECT`,
    // `OFFSET`, etc.), unify static + volatile affected cells (including previously-identified
    // iterative cycles) into ONE workbook-wide `eval_runtime_iterative_scc_group` pass so static
    // cycles and volatile cycles advance in a single `(CompareStringW(sheet_name), row, col)`
    // outer loop with one shared `MaxChange` convergence gate.
    if wb.iterate() && !volatile_set.is_empty() {
        for vkey in &volatile_set {
            for watcher in state.wake_spill_watchers_at(vkey) {
                pending_roots.insert(watcher);
            }
            pending_roots.insert(vkey.clone());
        }
        for key in deferred_parsed_volatile {
            pending_roots.insert(key);
        }
        for ckey in state.circular_cells.iter().cloned().collect::<Vec<_>>() {
            pending_roots.insert(ckey);
        }
        let mut wave = 0usize;
        while !pending_roots.is_empty() && wave < MAX_SPILL_WAVES {
            wave += 1;
            let mut current_roots = std::mem::take(&mut pending_roots);
            if wave > 1 && !state.spill_watchers.is_empty() {
                let woken: Vec<CellKey> = current_roots
                    .iter()
                    .flat_map(|r| state.wake_spill_watchers_at(r))
                    .collect();
                current_roots.extend(woken);
            }
            let mut affected = state
                .dep_graph
                .affected_formulas(&current_roots, &sheet_names_lower);
            if wave == 1 {
                for key in parsed_asts.keys() {
                    affected.insert(key.clone());
                }
            }
            let (wave_count, wave_threads) = eval_wave_levels(
                wb,
                &mut state,
                &affected,
                &sheet_names_lower,
                &wctx,
                &mut pending_roots,
                wave == 1,
            );
            eval_cell_count += wave_count;
            used_threads = used_threads.max(wave_threads);
        }

        *wb.formula_state_mut() = state;
        wb.record_recalc_metrics(
            recalc_start.elapsed().as_secs_f64() * 1000.0,
            used_threads,
            eval_cell_count,
        );
        return;
    }

    if wb.iterate() {
        for ckey in state.circular_cells.iter().cloned().collect::<Vec<_>>() {
            pending_roots.insert(ckey);
        }
    }

    let mut wave = 0usize;
    while !pending_roots.is_empty() && wave < MAX_SPILL_WAVES {
        wave += 1;
        let mut current_roots = std::mem::take(&mut pending_roots);
        if wave > 1 && !state.spill_watchers.is_empty() {
            let woken: Vec<CellKey> = current_roots
                .iter()
                .flat_map(|r| state.wake_spill_watchers_at(r))
                .collect();
            current_roots.extend(woken);
        }

        let mut affected = if wave == 1
            && was_dirty_all
            && volatile_set.is_empty()
            && parsed_asts.len() == state.dep_graph.len()
        {
            state.dep_graph.non_volatile_formula_set()
        } else {
            let mut aff = state
                .dep_graph
                .affected_formulas(&current_roots, &sheet_names_lower);
            if wave == 1 {
                for key in parsed_asts.keys() {
                    if !volatile_set.contains(key) {
                        aff.insert(key.clone());
                    }
                }
            }
            // Defer volatile cells (and cells downstream of them, which Phase 2 will update)
            aff.retain(|k| !volatile_set.contains(k));
            aff
        };

        if wave == 1 && !volatile_set.is_empty() {
            affected.retain(|k| !volatile_set.contains(k));
        }

        let (wave_count, wave_threads) = eval_wave_levels(
            wb,
            &mut state,
            &affected,
            &sheet_names_lower,
            &wctx,
            &mut pending_roots,
            false,
        );
        eval_cell_count += wave_count;
        used_threads = used_threads.max(wave_threads);
    }

    // Phase 2: evaluate volatile cells once (after all non-volatile targets converged)
    // and propagate their downstream dependents/spills without re-seeding volatile cells.
    if !volatile_set.is_empty() {
        let mut vol_roots: BTreeSet<CellKey> = BTreeSet::new();
        for vkey in &volatile_set {
            for watcher in state.wake_spill_watchers_at(vkey) {
                vol_roots.insert(watcher);
            }
            vol_roots.insert(vkey.clone());
        }
        for key in deferred_parsed_volatile {
            vol_roots.insert(key);
        }

        let mut v_wave = 0usize;
        while !vol_roots.is_empty() && v_wave < MAX_SPILL_WAVES {
            v_wave += 1;
            let mut current_roots = std::mem::take(&mut vol_roots);
            if v_wave > 1 && !state.spill_watchers.is_empty() {
                let woken: Vec<CellKey> = current_roots
                    .iter()
                    .flat_map(|r| state.wake_spill_watchers_at(r))
                    .collect();
                current_roots.extend(woken);
            }
            let affected = state
                .dep_graph
                .affected_formulas(&current_roots, &sheet_names_lower);
            // P51-T01 & P52-T01: Volatile waves resolve dynamic `INDIRECT`/`OFFSET` cross-cell
            // reads through the runtime SCC solver in BOTH non-iterative (`!wb.iterate()`, abort +
            // preserve cached values) AND iterative (`wb.iterate()`, Tarjan SCC topological order +
            // row-major `max_iters`/`max_delta` convergence loop) modes.
            let use_dynamic_scc = affected.iter().any(|k| volatile_set.contains(k));
            let (wave_count, wave_threads) = eval_wave_levels(
                wb,
                &mut state,
                &affected,
                &sheet_names_lower,
                &wctx,
                &mut vol_roots,
                use_dynamic_scc,
            );
            eval_cell_count += wave_count;
            used_threads = used_threads.max(wave_threads);
        }
    }

    *wb.formula_state_mut() = state;
    wb.record_recalc_metrics(
        recalc_start.elapsed().as_secs_f64() * 1000.0,
        used_threads,
        eval_cell_count,
    );
}

#[inline]
fn cell_value_iter_delta(prev: &CellValue, next: &CellValue) -> (f64, bool) {
    match (prev, next) {
        (CellValue::Number(a), CellValue::Number(b)) => {
            if !a.is_finite() || !b.is_finite() {
                let same = (a.is_nan() && b.is_nan()) || (*a == *b);
                (0.0, !same)
            } else {
                ((*a - *b).abs(), false)
            }
        }
        (CellValue::Empty, CellValue::Number(b)) => (b.abs(), false),
        (CellValue::Number(a), CellValue::Empty) => (a.abs(), false),
        _ if prev == next => (0.0, false),
        _ => (0.0, true),
    }
}

/// P49-T03: Excel 16's formula compiler validates every `Expr::StructuredRef` table and column
/// against workbook tables at formula-entry time, rejecting missing tables (`Table49[Col1]`,
/// `NoSuch[Col]`) and missing columns (`Sales[MissingCol]`) as compile-time syntax errors.
pub(crate) fn validate_structured_refs_exist(
    expr: &Expr,
    wb: &Workbook,
    origin_sheet_idx: usize,
    origin_coord: CellCoord,
) -> bool {
    match expr {
        Expr::StructuredRef { sheet, table, spec } => {
            let tbl = match table {
                Some(tname) => {
                    // P50-T02 & P60-T06A: Excel 16 resolves named tables workbook-globally even
                    // when sheet-qualified (`Sheet2!Sales50[Amount]` compiles and resolves
                    // `Sales50`; missing sheet yields runtime `#REF!`; 3D sheet range yields
                    // runtime `#NAME?`), EXCEPT when an unresolved compiled name slot already
                    // shadows `tname`, which blocks `Table[Col]` compilation with syntax reject.
                    if wb.has_unresolved_name_slot(tname) {
                        return false;
                    }
                    let Some((_si, tbl)) = wb.find_table_by_name(tname) else {
                        return false;
                    };
                    tbl
                }
                None => {
                    if !matches!(sheet, SheetRefTarget::Current) {
                        return false;
                    }
                    let Some(tbl) = wb
                        .sheet_by_index(origin_sheet_idx)
                        .table_at(origin_coord.row, origin_coord.col)
                    else {
                        return false;
                    };
                    tbl
                }
            };
            if let Some(ref c1) = spec.col_start {
                if tbl.column_index(c1).is_none() {
                    return false;
                }
            }
            if let Some(ref c2) = spec.col_end {
                if tbl.column_index(c2).is_none() {
                    return false;
                }
            }
            true
        }
        Expr::Paren(inner)
        | Expr::Unary { expr: inner, .. }
        | Expr::Postfix { expr: inner, .. } => {
            validate_structured_refs_exist(inner, wb, origin_sheet_idx, origin_coord)
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            validate_structured_refs_exist(left, wb, origin_sheet_idx, origin_coord)
                && validate_structured_refs_exist(right, wb, origin_sheet_idx, origin_coord)
        }
        Expr::Union(items) => items
            .iter()
            .all(|e| validate_structured_refs_exist(e, wb, origin_sheet_idx, origin_coord)),
        Expr::Call { args, .. } => args
            .iter()
            .flatten()
            .all(|e| validate_structured_refs_exist(e, wb, origin_sheet_idx, origin_coord)),
        Expr::DynamicCall { callee, args } => {
            validate_structured_refs_exist(callee, wb, origin_sheet_idx, origin_coord)
                && args
                    .iter()
                    .flatten()
                    .all(|e| validate_structured_refs_exist(e, wb, origin_sheet_idx, origin_coord))
        }
        Expr::ArrayLit(rows) => rows
            .iter()
            .flatten()
            .all(|e| validate_structured_refs_exist(e, wb, origin_sheet_idx, origin_coord)),
        _ => true,
    }
}

struct CellEvalOutcome {
    result: TopLevelResult,
    self_cycle: bool,
    downstream_cycle: bool,
    scc_reads: CellCoordSet,
}

#[derive(Default)]
struct CycleEvalScope {
    scc_members: Option<Arc<CellCoordSet>>,
    active_circular: Option<Arc<CellCoordSet>>,
    track_scc_reads: bool,
}

fn eval_cell_readonly(
    wb: &Workbook,
    s_idx: usize,
    key: &CellKey,
    parsed_asts: &BTreeMap<CellKey, Result<Expr, ExcelError>>,
    compiled_vba: Option<&CompiledVbaProject>,
    cycle_scope: CycleEvalScope,
) -> Option<CellEvalOutcome> {
    let run_expr = |expr: &Expr| -> CellEvalOutcome {
        let mut ctx = EvalContext::with_compiled_vba(wb, s_idx, key.1, compiled_vba);
        ctx.enable_self_cycle_guard();
        ctx.scc_members = cycle_scope.scc_members;
        ctx.active_circular_cells = cycle_scope.active_circular;
        let peer_reads = if cycle_scope.track_scc_reads {
            let arc = Arc::new(std::sync::Mutex::new(BTreeSet::new()));
            ctx.scc_peer_reads = Some(Arc::clone(&arc));
            Some(arc)
        } else {
            None
        };
        let res = eval_top_level(expr, &ctx);
        let reads = peer_reads
            .and_then(|arc| arc.lock().ok().map(|g| g.clone()))
            .unwrap_or_default();
        CellEvalOutcome {
            result: res,
            self_cycle: ctx.self_cycle_triggered(),
            downstream_cycle: ctx.downstream_cycle_aborted(),
            scc_reads: reads,
        }
    };
    if let Some(cached) = parsed_asts.get(key) {
        return Some(match cached {
            Ok(expr) => run_expr(expr),
            Err(e) => CellEvalOutcome {
                result: TopLevelResult::Scalar(CellValue::Error(*e)),
                self_cycle: false,
                downstream_cycle: false,
                scc_reads: BTreeSet::new(),
            },
        });
    }
    let formula_str = wb
        .sheet_by_index(s_idx)
        .get_record(key.1)
        .and_then(|r| r.formula.as_deref())?;
    Some(match parse_formula(formula_str) {
        Ok(expr) => run_expr(&expr),
        Err(_) => CellEvalOutcome {
            result: TopLevelResult::Scalar(CellValue::Error(ExcelError::Value)),
            self_cycle: false,
            downstream_cycle: false,
            scc_reads: BTreeSet::new(),
        },
    })
}

struct WaveEvalCtx<'a> {
    parsed_asts: &'a BTreeMap<CellKey, Result<Expr, ExcelError>>,
    compiled_vba: Option<&'a CompiledVbaProject>,
}

/// Linear-time `O(N + E)` iterative Tarjan SCC decomposition.
/// Returns SCCs in dependency-first topological order (`caller -> dep` edges mean `dep`'s SCC
/// appears before `caller`'s SCC).
fn compute_tarjan_sccs_topo(adj: &[Vec<usize>]) -> Vec<Vec<usize>> {
    let n = adj.len();
    let mut index = vec![usize::MAX; n];
    let mut lowlink = vec![0usize; n];
    let mut on_stack = vec![false; n];
    let mut tarjan_stack: Vec<usize> = Vec::new();
    let mut call_stack: Vec<(usize, usize)> = Vec::new();
    let mut next_index = 0usize;
    let mut sccs: Vec<Vec<usize>> = Vec::new();

    for start in 0..n {
        if index[start] != usize::MAX {
            continue;
        }
        index[start] = next_index;
        lowlink[start] = next_index;
        next_index += 1;
        tarjan_stack.push(start);
        on_stack[start] = true;
        call_stack.push((start, 0));

        while let Some((v, ei)) = call_stack.last_mut() {
            let v_node = *v;
            if *ei < adj[v_node].len() {
                let w = adj[v_node][*ei];
                *ei += 1;
                if index[w] == usize::MAX {
                    index[w] = next_index;
                    lowlink[w] = next_index;
                    next_index += 1;
                    tarjan_stack.push(w);
                    on_stack[w] = true;
                    call_stack.push((w, 0));
                } else if on_stack[w] && index[w] < lowlink[v_node] {
                    lowlink[v_node] = index[w];
                }
            } else {
                call_stack.pop();
                if lowlink[v_node] == index[v_node] {
                    let mut comp: Vec<usize> = Vec::new();
                    while let Some(w) = tarjan_stack.pop() {
                        on_stack[w] = false;
                        comp.push(w);
                        if w == v_node {
                            break;
                        }
                    }
                    sccs.push(comp);
                }
                if let Some((parent, _)) = call_stack.last() {
                    let p = *parent;
                    if lowlink[v_node] < lowlink[p] {
                        lowlink[p] = lowlink[v_node];
                    }
                }
            }
        }
    }
    sccs
}

/// Linear-time `O(N + E)` iterative Tarjan SCC cycle-membership detector.
/// Returns `in_cycle[i] == true` iff node `i` belongs to a directed cycle (self-loop or SCC >= 2).
fn compute_in_cycle_linear(adj: &[Vec<usize>]) -> Vec<bool> {
    let mut in_cycle = vec![false; adj.len()];
    for (v, edges) in adj.iter().enumerate() {
        if edges.contains(&v) {
            in_cycle[v] = true;
        }
    }
    for comp in compute_tarjan_sccs_topo(adj) {
        if comp.len() >= 2 {
            for node in comp {
                in_cycle[node] = true;
            }
        }
    }
    in_cycle
}

/// P52-T01 & P53-T01: Evaluates an iterative (`wb.iterate() == true`) wave containing cyclic
/// static or runtime-volatile (`INDIRECT`/`OFFSET`) dependencies using Excel 16's workbook-wide
/// iteration engine:
/// 1. Sorts valid cells by workbook tab order `(sheet_idx, row, col)` (NOT alphabetical sheet name).
/// 2. Probes runtime peer reads to identify true cycles (`compute_in_cycle_linear`) and all cells
///    downstream of any cycle (`dep_cyc`).
/// 3. Evaluates purely acyclic non-cycle-dependent cells (`!dep_cyc`) ONCE in topological order first.
/// 4. Runs ONE workbook-wide outer loop (`0..max_iters`) over all `dep_cyc` cells sorted by
///    Excel's case-insensitive Word-Sort worksheet name (`CompareStringW`) then `(row, col)`,
///    breaking only when global `iter_max_diff <= max_delta` across the full wave.
fn eval_runtime_iterative_scc_group(
    wb: &mut Workbook,
    state: &mut FormulaEngineState,
    keys: Vec<CellKey>,
    wctx: &WaveEvalCtx<'_>,
    pending_roots: &mut BTreeSet<CellKey>,
) -> usize {
    let mut valid_keys: Vec<(CellKey, usize)> = Vec::with_capacity(keys.len());
    for key in keys {
        state.circular_cells.remove(&key);
        state.circular_downstream_cells.remove(&key);
        if let Some(s_idx) = wb.sheet_index(&key.0) {
            valid_keys.push((key, s_idx));
        }
    }
    valid_keys.sort_by(|(ka, sa), (kb, sb)| {
        crate::win_locale::compare_sheet_names_excel(&ka.0, &kb.0)
            .then_with(|| sa.cmp(sb))
            .then_with(|| ka.1.row.cmp(&kb.1.row))
            .then_with(|| ka.1.col.cmp(&kb.1.col))
    });
    valid_keys.dedup_by(|a, b| a.1 == b.1 && a.0 .1 == b.0 .1);
    let mut coord_to_idx: BTreeMap<(usize, CellCoord), usize> = BTreeMap::new();
    for (idx, (key, s_idx)) in valid_keys.iter().enumerate() {
        coord_to_idx.insert((*s_idx, key.1), idx);
    }
    let n = valid_keys.len();
    if n == 0 {
        return 0;
    }
    let scc_set: Arc<CellCoordSet> = Arc::new(coord_to_idx.keys().copied().collect());
    let mut adj: Vec<Vec<usize>> = vec![Vec::new(); n];
    for (i, (key, s_idx)) in valid_keys.iter().enumerate() {
        if let Some(out) = eval_cell_readonly(
            wb,
            *s_idx,
            key,
            wctx.parsed_asts,
            wctx.compiled_vba,
            CycleEvalScope {
                scc_members: Some(Arc::clone(&scc_set)),
                active_circular: None,
                track_scc_reads: true,
            },
        ) {
            let mut edges: Vec<usize> = Vec::new();
            for peer in &out.scc_reads {
                if let Some(&j) = coord_to_idx.get(peer) {
                    if !edges.contains(&j) {
                        edges.push(j);
                    }
                }
            }
            adj[i] = edges;
        }
    }

    let in_cycle = compute_in_cycle_linear(&adj);
    for (i, &c) in in_cycle.iter().enumerate() {
        if c {
            state.circular_cells.insert(valid_keys[i].0.clone());
        }
    }
    let mut rev: Vec<Vec<usize>> = vec![Vec::new(); n];
    for (u, edges) in adj.iter().enumerate() {
        for &v in edges {
            rev[v].push(u);
        }
    }
    let mut dep_cyc = in_cycle;
    let mut queue: std::collections::VecDeque<usize> = std::collections::VecDeque::new();
    for (i, &c) in dep_cyc.iter().enumerate() {
        if c {
            queue.push_back(i);
        }
    }
    while let Some(v) = queue.pop_front() {
        for &caller in &rev[v] {
            if !dep_cyc[caller] {
                dep_cyc[caller] = true;
                queue.push_back(caller);
            }
        }
    }

    let mut eval_count = 0usize;
    for comp in compute_tarjan_sccs_topo(&adj) {
        if comp.len() == 1 && !dep_cyc[comp[0]] {
            let (ref key, s_idx) = valid_keys[comp[0]];
            if let Some(outcome) = eval_cell_readonly(
                wb,
                s_idx,
                key,
                wctx.parsed_asts,
                wctx.compiled_vba,
                CycleEvalScope::default(),
            ) {
                apply_top_level_result(wb, state, s_idx, key, outcome.result, pending_roots);
                *state.last_eval_counts.entry(key.clone()).or_insert(0) += 1;
                eval_count += 1;
            }
        }
    }

    let iter_indices: Vec<usize> = (0..n).filter(|&i| dep_cyc[i]).collect();
    if !iter_indices.is_empty() {
        let max_iters = wb.iterate_count().max(1);
        let max_delta = wb.iterate_delta();
        for _iter in 0..max_iters {
            let mut iter_max_diff = 0.0_f64;
            let mut variant_changed = false;
            for &idx in &iter_indices {
                let (ref key, s_idx) = valid_keys[idx];
                let prev_val = wb.get_cell_value_by_index(s_idx, key.1.row, key.1.col);
                if let Some(outcome) = eval_cell_readonly(
                    wb,
                    s_idx,
                    key,
                    wctx.parsed_asts,
                    wctx.compiled_vba,
                    CycleEvalScope::default(),
                ) {
                    apply_top_level_result(wb, state, s_idx, key, outcome.result, pending_roots);
                    *state.last_eval_counts.entry(key.clone()).or_insert(0) += 1;
                    eval_count += 1;
                    let new_val = wb.get_cell_value_by_index(s_idx, key.1.row, key.1.col);
                    let (diff, vchg) = cell_value_iter_delta(&prev_val, &new_val);
                    if !diff.is_finite() {
                        variant_changed = true;
                    } else if diff > iter_max_diff {
                        iter_max_diff = diff;
                    }
                    if vchg {
                        variant_changed = true;
                    }
                }
            }
            if !variant_changed && iter_max_diff <= max_delta {
                break;
            }
        }
    }
    eval_count
}

/// P49-T01/T02, P50-T01 & P51-T01 (`EXCEL.EXE 20468` `0x0054f632`,
/// `ev_5a9cb2255ba8ed664d8999f7ba85a0877b26c824e9a6df8a837cf2071f29d5bc`):
/// Evaluates a candidate static SCC or non-iterative volatile group by probing actual runtime
/// peer reads, finding true directed cycles + cells reaching a cycle in `O(N + E)` time,
/// aborting cyclic/downstream-of-cycle nodes (preserving cached values, `Empty -> 0.0`), and
/// evaluating non-cyclic nodes in reverse-edge topological order (dependencies first).
fn eval_runtime_scc_group(
    wb: &mut Workbook,
    state: &mut FormulaEngineState,
    mut keys: Vec<CellKey>,
    wctx: &WaveEvalCtx<'_>,
    active_aborted: &mut CellCoordSet,
    pending_roots: &mut BTreeSet<CellKey>,
) -> usize {
    keys.sort();
    let mut valid_keys: Vec<(CellKey, usize)> = Vec::with_capacity(keys.len());
    let mut coord_to_idx: BTreeMap<(usize, CellCoord), usize> = BTreeMap::new();
    for key in keys {
        state.circular_cells.remove(&key);
        state.circular_downstream_cells.remove(&key);
        if let Some(s_idx) = wb.sheet_index(&key.0) {
            active_aborted.remove(&(s_idx, key.1));
            let idx = valid_keys.len();
            coord_to_idx.insert((s_idx, key.1), idx);
            valid_keys.push((key, s_idx));
        }
    }
    let n = valid_keys.len();
    if n == 0 {
        return 0;
    }
    let scc_set: Arc<CellCoordSet> = Arc::new(coord_to_idx.keys().copied().collect());
    let ext_aborted: Option<Arc<CellCoordSet>> = if active_aborted.is_empty() {
        None
    } else {
        Some(Arc::new(active_aborted.clone()))
    };

    let mut probe_outcomes: Vec<Option<CellEvalOutcome>> = Vec::with_capacity(n);
    let mut adj: Vec<Vec<usize>> = vec![Vec::new(); n];
    let mut rev_adj: Vec<Vec<usize>> = vec![Vec::new(); n];
    let mut ext_down: Vec<bool> = vec![false; n];
    for (i, (key, s_idx)) in valid_keys.iter().enumerate() {
        let out_opt = eval_cell_readonly(
            wb,
            *s_idx,
            key,
            wctx.parsed_asts,
            wctx.compiled_vba,
            CycleEvalScope {
                scc_members: Some(Arc::clone(&scc_set)),
                active_circular: ext_aborted.clone(),
                track_scc_reads: true,
            },
        );
        if let Some(ref out) = out_opt {
            ext_down[i] = out.downstream_cycle;
            let mut edges: Vec<usize> = Vec::new();
            if out.self_cycle {
                edges.push(i);
            }
            for peer in &out.scc_reads {
                if let Some(&j) = coord_to_idx.get(peer) {
                    if !edges.contains(&j) {
                        edges.push(j);
                    }
                }
            }
            for &dep in &edges {
                rev_adj[dep].push(i);
            }
            adj[i] = edges;
        }
        probe_outcomes.push(out_opt);
    }

    let in_cycle = compute_in_cycle_linear(&adj);
    let mut reaches_abort = vec![false; n];
    let mut abort_queue: Vec<usize> = Vec::new();
    for (i, (&cyc, &down)) in in_cycle.iter().zip(ext_down.iter()).enumerate() {
        if cyc || down {
            reaches_abort[i] = true;
            abort_queue.push(i);
        }
    }
    while let Some(cur) = abort_queue.pop() {
        for &caller in &rev_adj[cur] {
            if !reaches_abort[caller] {
                reaches_abort[caller] = true;
                abort_queue.push(caller);
            }
        }
    }

    let mut eval_count = 0usize;
    // 1. Apply runtime-cyclic and cycle-reaching members first.
    for (i, (key, s_idx)) in valid_keys.iter().enumerate() {
        if !reaches_abort[i] || probe_outcomes[i].is_none() {
            continue;
        }
        if in_cycle[i] {
            state.circular_cells.insert(key.clone());
        } else {
            state.circular_downstream_cells.insert(key.clone());
        }
        active_aborted.insert((*s_idx, key.1));
        if wb.get_cell_value_by_index(*s_idx, key.1.row, key.1.col) == CellValue::Empty {
            apply_top_level_result(
                wb,
                state,
                *s_idx,
                key,
                TopLevelResult::Scalar(CellValue::Number(0.0)),
                pending_roots,
            );
        }
        *state.last_eval_counts.entry(key.clone()).or_insert(0) += 1;
        eval_count += 1;
    }

    // 2. Apply non-cyclic members in reverse-edge topological order (dependencies first).
    let mut dependents: Vec<Vec<usize>> = vec![Vec::new(); n];
    let mut indeg = vec![0usize; n];
    let mut ready: BTreeSet<usize> = BTreeSet::new();
    for (i, deps) in adj.iter().enumerate() {
        if reaches_abort[i] {
            continue;
        }
        let mut deg = 0usize;
        for &dep in deps {
            if !reaches_abort[dep] {
                dependents[dep].push(i);
                deg += 1;
            }
        }
        indeg[i] = deg;
        if deg == 0 {
            ready.insert(i);
        }
    }
    while let Some(i) = ready.pop_first() {
        let (ref key, s_idx) = valid_keys[i];
        if probe_outcomes[i].is_none() {
            for &nxt in &dependents[i] {
                indeg[nxt] = indeg[nxt].saturating_sub(1);
                if indeg[nxt] == 0 {
                    ready.insert(nxt);
                }
            }
            continue;
        }
        let outcome = if adj[i].is_empty() {
            probe_outcomes[i].take()
        } else {
            let cur_aborted = if active_aborted.is_empty() {
                None
            } else {
                Some(Arc::new(active_aborted.clone()))
            };
            eval_cell_readonly(
                wb,
                s_idx,
                key,
                wctx.parsed_asts,
                wctx.compiled_vba,
                CycleEvalScope {
                    scc_members: None,
                    active_circular: cur_aborted,
                    track_scc_reads: false,
                },
            )
        };
        if let Some(out) = outcome {
            if out.self_cycle {
                state.circular_cells.insert(key.clone());
                active_aborted.insert((s_idx, key.1));
                if wb.get_cell_value_by_index(s_idx, key.1.row, key.1.col) == CellValue::Empty {
                    apply_top_level_result(
                        wb,
                        state,
                        s_idx,
                        key,
                        TopLevelResult::Scalar(CellValue::Number(0.0)),
                        pending_roots,
                    );
                }
            } else if out.downstream_cycle {
                state.circular_downstream_cells.insert(key.clone());
                active_aborted.insert((s_idx, key.1));
                if wb.get_cell_value_by_index(s_idx, key.1.row, key.1.col) == CellValue::Empty {
                    apply_top_level_result(
                        wb,
                        state,
                        s_idx,
                        key,
                        TopLevelResult::Scalar(CellValue::Number(0.0)),
                        pending_roots,
                    );
                }
            } else {
                apply_top_level_result(wb, state, s_idx, key, out.result, pending_roots);
            }
            *state.last_eval_counts.entry(key.clone()).or_insert(0) += 1;
            eval_count += 1;
        }
        for &nxt in &dependents[i] {
            indeg[nxt] = indeg[nxt].saturating_sub(1);
            if indeg[nxt] == 0 {
                ready.insert(nxt);
            }
        }
    }

    eval_count
}

fn eval_wave_levels(
    wb: &mut Workbook,
    state: &mut FormulaEngineState,
    affected: &BTreeSet<CellKey>,
    sheet_names_lower: &[String],
    wctx: &WaveEvalCtx<'_>,
    pending_roots: &mut BTreeSet<CellKey>,
    dynamic_volatile_pass: bool,
) -> (usize, usize) {
    if affected.is_empty() {
        return (0, 1);
    }

    let mut active_aborted: CellCoordSet = if !wb.iterate() {
        state
            .circular_cells
            .iter()
            .chain(state.circular_downstream_cells.iter())
            .filter_map(|k| wb.sheet_index(&k.0).map(|si| (si, k.1)))
            .collect()
    } else {
        BTreeSet::new()
    };

    if dynamic_volatile_pass {
        let count = if wb.iterate() {
            eval_runtime_iterative_scc_group(
                wb,
                state,
                affected.iter().cloned().collect(),
                wctx,
                pending_roots,
            )
        } else {
            eval_runtime_scc_group(
                wb,
                state,
                affected.iter().cloned().collect(),
                wctx,
                &mut active_aborted,
                pending_roots,
            )
        };
        return (count, 1);
    }

    let levels: Vec<EvalLevel> = state
        .dep_graph
        .eval_levels_from(affected, sheet_names_lower);
    let parallel_enabled = wb.is_parallel_recalc_enabled();
    let par_threshold = wb.parallel_recalc_threshold();
    let has_seq_calls = wb.has_non_thread_safe_xll()
        || (parallel_enabled
            && levels
                .iter()
                .any(|l| l.acyclic_cells.len() >= par_threshold)
            && wb.has_webservice_formulas());

    let mut eval_count = 0usize;
    let mut used_threads = 1usize;

    // P53-T01: When `wb.iterate()` is enabled and the static DAG contains any cycle group,
    // evaluate purely upstream levels before the first cycle level normally, then hand all
    // remaining levels (cycles + downstream cells) to `eval_runtime_iterative_scc_group` so
    // static coupled cycles, multi-sheet order, and global `MaxChange` match Excel 16's single
    // workbook-wide `(sheet_idx, row, col)` iteration loop.
    let first_static_cycle_level = if wb.iterate() {
        levels.iter().position(|l| !l.cycle_groups.is_empty())
    } else {
        None
    };

    for (level_idx, level) in levels.into_iter().enumerate() {
        if first_static_cycle_level == Some(level_idx) {
            let mut remaining: Vec<CellKey> = Vec::new();
            for scc in level.cycle_groups {
                remaining.extend(scc);
            }
            remaining.extend(level.acyclic_cells);
            let rest_levels = state
                .dep_graph
                .eval_levels_from(affected, sheet_names_lower);
            for later in rest_levels.into_iter().skip(level_idx + 1) {
                for scc in later.cycle_groups {
                    remaining.extend(scc);
                }
                remaining.extend(later.acyclic_cells);
            }
            eval_count +=
                eval_runtime_iterative_scc_group(wb, state, remaining, wctx, pending_roots);
            return (eval_count, used_threads);
        }
        for scc in level.cycle_groups {
            eval_count +=
                eval_runtime_scc_group(wb, state, scc, wctx, &mut active_aborted, pending_roots);
        }

        if level.acyclic_cells.is_empty() {
            continue;
        }

        for key in &level.acyclic_cells {
            state.circular_cells.remove(key);
            state.circular_downstream_cells.remove(key);
            if let Some(s_idx) = wb.sheet_index(&key.0) {
                active_aborted.remove(&(s_idx, key.1));
            }
        }

        let cell_count = level.acyclic_cells.len();
        let mut sheet_indices: Vec<Option<usize>> = Vec::with_capacity(cell_count);
        let mut par_indices: Vec<usize> = Vec::with_capacity(cell_count);
        let mut seq_indices: Vec<usize> = Vec::new();
        let mut visited_names: BTreeSet<(Option<String>, String)> = BTreeSet::new();

        for (orig_idx, key) in level.acyclic_cells.iter().enumerate() {
            let Some(s_idx) = wb.sheet_index(&key.0) else {
                sheet_indices.push(None);
                continue;
            };
            sheet_indices.push(Some(s_idx));

            let is_par_safe = if !has_seq_calls {
                true
            } else if let Some(Ok(expr)) = wctx.parsed_asts.get(key) {
                visited_names.clear();
                expr_is_parallel_safe(expr, wb, key.0.as_ref(), &mut visited_names)
            } else if let Some(formula_str) = wb
                .sheet_by_index(s_idx)
                .get_record(key.1)
                .and_then(|r| r.formula.as_deref())
            {
                match parse_formula(formula_str) {
                    Ok(expr) => {
                        visited_names.clear();
                        expr_is_parallel_safe(&expr, wb, key.0.as_ref(), &mut visited_names)
                    }
                    Err(_) => true,
                }
            } else {
                true
            };

            if is_par_safe {
                par_indices.push(orig_idx);
            } else {
                seq_indices.push(orig_idx);
            }
        }

        let mut ordered_results: Vec<Option<CellEvalOutcome>> = Vec::with_capacity(cell_count);
        ordered_results.resize_with(cell_count, || None);
        let active_arc: Option<Arc<CellCoordSet>> = if !wb.iterate() && !active_aborted.is_empty() {
            Some(Arc::new(active_aborted.clone()))
        } else {
            None
        };

        {
            let wb_ref: &Workbook = wb;
            let par_results: Vec<(usize, Option<CellEvalOutcome>)> =
                if parallel_enabled && par_indices.len() >= par_threshold {
                    used_threads = used_threads.max(rayon::current_num_threads().max(1));
                    par_indices
                        .par_iter()
                        .map(|&orig_idx| {
                            let Some(s_idx) = sheet_indices[orig_idx] else {
                                return (orig_idx, None);
                            };
                            let key = &level.acyclic_cells[orig_idx];
                            (
                                orig_idx,
                                eval_cell_readonly(
                                    wb_ref,
                                    s_idx,
                                    key,
                                    wctx.parsed_asts,
                                    wctx.compiled_vba,
                                    CycleEvalScope {
                                        scc_members: None,
                                        active_circular: active_arc.clone(),
                                        track_scc_reads: false,
                                    },
                                ),
                            )
                        })
                        .collect()
                } else {
                    par_indices
                        .iter()
                        .map(|&orig_idx| {
                            let Some(s_idx) = sheet_indices[orig_idx] else {
                                return (orig_idx, None);
                            };
                            let key = &level.acyclic_cells[orig_idx];
                            (
                                orig_idx,
                                eval_cell_readonly(
                                    wb_ref,
                                    s_idx,
                                    key,
                                    wctx.parsed_asts,
                                    wctx.compiled_vba,
                                    CycleEvalScope {
                                        scc_members: None,
                                        active_circular: active_arc.clone(),
                                        track_scc_reads: false,
                                    },
                                ),
                            )
                        })
                        .collect()
                };

            for (orig_idx, res_opt) in par_results {
                ordered_results[orig_idx] = res_opt;
            }

            // Non-thread-safe XLL UDFs always execute deterministically on the caller thread
            for &orig_idx in &seq_indices {
                let Some(s_idx) = sheet_indices[orig_idx] else {
                    continue;
                };
                let key = &level.acyclic_cells[orig_idx];
                ordered_results[orig_idx] = eval_cell_readonly(
                    wb_ref,
                    s_idx,
                    key,
                    wctx.parsed_asts,
                    wctx.compiled_vba,
                    CycleEvalScope {
                        scc_members: None,
                        active_circular: active_arc.clone(),
                        track_scc_reads: false,
                    },
                );
            }
        }

        for ((key, s_idx_opt), res_opt) in level
            .acyclic_cells
            .into_iter()
            .zip(sheet_indices)
            .zip(ordered_results)
        {
            let (Some(s_idx), Some(out)) = (s_idx_opt, res_opt) else {
                continue;
            };
            if out.self_cycle {
                state.circular_cells.insert(key.clone());
                active_aborted.insert((s_idx, key.1));
                if wb.get_cell_value_by_index(s_idx, key.1.row, key.1.col) == CellValue::Empty {
                    apply_top_level_result(
                        wb,
                        state,
                        s_idx,
                        &key,
                        TopLevelResult::Scalar(CellValue::Number(0.0)),
                        pending_roots,
                    );
                }
            } else if out.downstream_cycle {
                state.circular_downstream_cells.insert(key.clone());
                active_aborted.insert((s_idx, key.1));
                if wb.get_cell_value_by_index(s_idx, key.1.row, key.1.col) == CellValue::Empty {
                    apply_top_level_result(
                        wb,
                        state,
                        s_idx,
                        &key,
                        TopLevelResult::Scalar(CellValue::Number(0.0)),
                        pending_roots,
                    );
                }
            } else {
                apply_top_level_result(wb, state, s_idx, &key, out.result, pending_roots);
            }
            *state.last_eval_counts.entry(key).or_insert(0) += 1;
            eval_count += 1;
        }
    }

    (eval_count, used_threads)
}

/// Excel 16 (`0x0054f632`, `ev_5a9cb2255ba8ed664d8999f7ba85a0877b26c824e9a6df8a837cf2071f29d5bc`):
/// When a formula is entered via `set_cell_input` in `CalcMode::Manual`, Excel initializes the
/// newly-entered formula cell's cached value to `0.0` and evaluates ONLY that single cell once
/// against current cached workbook values (without triggering a full recalc or non-iterative
/// circular-reference abort). Any subsequent `recalculate()` / `CalculateFull()` preserves this
/// cached value if a non-iterative runtime cycle is hit.
pub(crate) fn eval_single_formula_on_manual_entry(
    wb: &mut Workbook,
    sheet: &str,
    coord: CellCoord,
) {
    let Some(s_idx) = wb.sheet_index(sheet) else {
        return;
    };
    let Some(formula_str) = wb
        .sheet_by_index(s_idx)
        .get_record(coord)
        .and_then(|r| r.formula.as_deref())
        .map(str::to_string)
    else {
        return;
    };
    wb.set_formula_evaluated_value(s_idx, coord, CellValue::Number(0.0));
    let compiled_vba: Option<CompiledVbaProject> = wb
        .vba_project_info()
        .and_then(|proj| compile_vba_project(proj).ok());
    let eval_res = match parse_formula(&formula_str) {
        Ok(expr) if validate_structured_refs_exist(&expr, wb, s_idx, coord) => {
            let ctx = EvalContext::with_compiled_vba(wb, s_idx, coord, compiled_vba.as_ref());
            eval_top_level(&expr, &ctx)
        }
        _ => TopLevelResult::Scalar(CellValue::Error(ExcelError::Value)),
    };
    let key = super::dag::make_cell_key(sheet, coord);
    let mut state = std::mem::take(wb.formula_state_mut());
    let mut scratch_roots: BTreeSet<CellKey> = BTreeSet::new();
    apply_top_level_result(wb, &mut state, s_idx, &key, eval_res, &mut scratch_roots);
    *wb.formula_state_mut() = state;
}

fn apply_top_level_result(
    wb: &mut Workbook,
    state: &mut FormulaEngineState,
    s_idx: usize,
    key: &CellKey,
    res: TopLevelResult,
    pending_roots: &mut BTreeSet<CellKey>,
) {
    let origin = key.1;
    let sheet_low = &key.0;
    let res = match wb
        .sheet_by_index(s_idx)
        .get_record(origin)
        .and_then(|rec| rec.array.get())
    {
        Some((rows, cols)) => fit_to_block(res, rows as usize, cols as usize),
        None => res,
    };

    match res {
        TopLevelResult::Scalar(val) => {
            let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(origin);
            for g in cleared {
                pending_roots.insert((sheet_low.clone(), g));
            }
            state.clear_spill_blockers(key);
            let stored_val = match val {
                CellValue::Empty => CellValue::Number(0.0),
                other => other,
            };
            wb.set_formula_evaluated_value(s_idx, origin, stored_val);
        }
        TopLevelResult::Array(rows) => {
            if rows.is_empty() || rows[0].is_empty() {
                let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(origin);
                for g in cleared {
                    pending_roots.insert((sheet_low.clone(), g));
                }
                state.clear_spill_blockers(key);
                wb.set_formula_evaluated_value(s_idx, origin, CellValue::Error(ExcelError::Value));
                return;
            }
            let r_cnt = rows.len();
            let c_cnt = rows[0].len();

            if r_cnt == 1 && c_cnt == 1 {
                let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(origin);
                for g in cleared {
                    pending_roots.insert((sheet_low.clone(), g));
                }
                state.clear_spill_blockers(key);
                wb.sheet_by_index_mut(s_idx)
                    .set_spill_origin_dims(origin, 1, 1);
                let val = match &rows[0][0] {
                    CellValue::Empty => CellValue::Number(0.0),
                    other => other.clone(),
                };
                wb.set_formula_evaluated_value(s_idx, origin, val);
                return;
            }

            if (origin.row as u64) + (r_cnt as u64) > (MAX_ROWS as u64)
                || (origin.col as u64) + (c_cnt as u64) > (MAX_COLS as u64)
            {
                let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(origin);
                for g in cleared {
                    pending_roots.insert((sheet_low.clone(), g));
                }
                state.clear_spill_blockers(key);
                wb.set_formula_evaluated_value(s_idx, origin, CellValue::Error(ExcelError::Spill));
                return;
            }

            let end_coord = CellCoord {
                row: origin.row + (r_cnt as u32) - 1,
                col: origin.col + (c_cnt as u16) - 1,
            };

            let blockers = {
                let ws = wb.sheet_by_index(s_idx);
                let mut found: Vec<CellKey> = Vec::new();
                let own = ws
                    .get_record(origin)
                    .is_some_and(|rec| rec.array.get().is_some());
                for &(m_tl, m_br) in ws.merged_ranges() {
                    if ranges_overlap((origin, end_coord), (m_tl, m_br)) {
                        found.push((sheet_low.clone(), m_tl));
                        let ov_coord = CellCoord {
                            row: origin.row.max(m_tl.row),
                            col: origin.col.max(m_tl.col),
                        };
                        if ov_coord != m_tl {
                            found.push((sheet_low.clone(), ov_coord));
                        }
                    }
                }
                let _ = ws.visit_range_non_empty(
                    origin.row,
                    end_coord.row,
                    origin.col,
                    end_coord.col,
                    |coord, _rec| {
                        if !own
                            && coord != origin
                            && ws.spill_targets().get(&coord) != Some(&origin)
                        {
                            found.push((sheet_low.clone(), coord));
                            if let Some(&other_origin) = ws.spill_targets().get(&coord) {
                                found.push((sheet_low.clone(), other_origin));
                            }
                        }
                        ControlFlow::<()>::Continue(())
                    },
                );
                found
            };

            if !blockers.is_empty() {
                let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_for_origin(origin);
                for g in cleared {
                    pending_roots.insert((Arc::clone(sheet_low), g));
                }
                state.set_spill_blockers(key.clone(), blockers);
                wb.set_formula_evaluated_value(s_idx, origin, CellValue::Error(ExcelError::Spill));
                return;
            }

            state.clear_spill_blockers(key);
            let cleared = wb.sheet_by_index_mut(s_idx).clear_spill_outside_rect(
                origin,
                r_cnt as u32,
                c_cnt as u16,
            );
            for g in cleared {
                pending_roots.insert((Arc::clone(sheet_low), g));
            }

            let origin_val = match &rows[0][0] {
                CellValue::Empty => CellValue::Number(0.0),
                other => other.clone(),
            };
            wb.set_formula_evaluated_value(s_idx, origin, origin_val);
            wb.sheet_by_index_mut(s_idx)
                .set_spill_origin_dims(origin, r_cnt as u32, c_cnt as u16);

            for (dr, row_vals) in rows.iter().enumerate() {
                for (dc, cell_val) in row_vals.iter().enumerate() {
                    if dr == 0 && dc == 0 {
                        continue;
                    }
                    let ghost = CellCoord {
                        row: origin.row + (dr as u32),
                        col: origin.col + (dc as u16),
                    };
                    let norm_val = match cell_val {
                        CellValue::Empty => CellValue::Number(0.0),
                        other => other.clone(),
                    };
                    let new_stored = wb.value_to_stored(norm_val);
                    let changed = wb.sheet_by_index(s_idx).get_record(ghost).map(|r| &r.value)
                        != Some(&new_stored);
                    if changed {
                        pending_roots.insert((Arc::clone(sheet_low), ghost));
                    }
                    wb.sheet_by_index_mut(s_idx)
                        .set_spill_ghost_value(origin, ghost, new_stored);
                }
            }
        }
    }
}

/// The result of an array formula in the cells it was entered in: a single value, row or column
/// is repeated, what does not fit is left out and cells without a value show `#N/A`.
fn fit_to_block(res: TopLevelResult, rows: usize, cols: usize) -> TopLevelResult {
    let grid = match res {
        TopLevelResult::Scalar(CellValue::Error(ExcelError::Spill)) => return res,
        TopLevelResult::Scalar(v) => vec![vec![v]],
        TopLevelResult::Array(grid) => grid,
    };
    let (r_cnt, c_cnt) = (grid.len(), grid.first().map_or(0, Vec::len));
    let at = |i: usize, count: usize| if count == 1 { 0 } else { i };
    TopLevelResult::Array(
        (0..rows)
            .map(|r| {
                (0..cols)
                    .map(|c| {
                        grid.get(at(r, r_cnt))
                            .and_then(|row| row.get(at(c, c_cnt)))
                            .cloned()
                            .unwrap_or(CellValue::Error(ExcelError::Na))
                    })
                    .collect()
            })
            .collect(),
    )
}

fn eval_root_expr(expr: &Expr, ctx: &EvalContext<'_>) -> EvalValue {
    if let Expr::Binary {
        op: op @ (BinaryOp::Add | BinaryOp::Sub),
        left,
        right,
    } = expr
    {
        let lv = upgrade_missing_ref_multi(left, eval_expr(left, ctx), ctx);
        if let EvalValue::Scalar(ref ls) = lv {
            if let Err(e) = coerce_to_number_in_epoch(ls, ctx.date_1904()) {
                let rv = upgrade_missing_ref_multi(right, eval_expr(right, ctx), ctx);
                if matches!(rv, EvalValue::Scalar(_)) {
                    return EvalValue::Scalar(CellValue::Error(e));
                }
                return eval_binary_vals_with_final(*op, lv, rv, ctx, true);
            }
        }
        let rv = upgrade_missing_ref_multi(right, eval_expr(right, ctx), ctx);
        return eval_binary_vals_with_final(*op, lv, rv, ctx, true);
    }
    eval_expr(expr, ctx)
}

fn upgrade_missing_ref_multi(expr: &Expr, val: EvalValue, ctx: &EvalContext<'_>) -> EvalValue {
    if val == EvalValue::Scalar(CellValue::Error(ExcelError::Ref)) {
        if let Some((r0, r1, c0, c1)) = missing_single_sheet_ref_bounds(expr, ctx) {
            if r1 > r0 || c1 > c0 {
                let rows = (r1 - r0 + 1) as u64;
                let cols = (c1 - c0 + 1) as u64;
                if rows.saturating_mul(cols) <= 65_536 {
                    return EvalValue::Array(vec![
                        vec![
                            CellValue::Error(ExcelError::Ref);
                            cols as usize
                        ];
                        rows as usize
                    ]);
                }
            }
        }
    }
    val
}

fn ref_has_full_spill_axis(val: &EvalValue) -> (bool, bool) {
    if let EvalValue::Ref(r) = val {
        if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 {
            let a = &r.areas[0];
            return (
                (a.max_row - a.min_row + 1) == MAX_ROWS,
                (a.max_col - a.min_col + 1) == MAX_COLS,
            );
        }
    }
    (false, false)
}

/// Checks whether an elementwise top-level `Array` expression inherited an unclipped full-sheet
/// `MAX_ROWS` or `MAX_COLS` axis (which `clipped_area_bounds` clipped to `used_range`), so a
/// formula placed at `origin.row > 0` or `origin.col > 0` (e.g. `=LET(u1,B2,v1,C2,u1*2+v1+47)`
/// at `D17`) yields `#SPILL!` identically to Excel 16 without allocating `1,048,576` cells.
fn expr_has_full_spill_axis(expr: &Expr, ctx: &EvalContext<'_>) -> (bool, bool) {
    let local_axes = BTreeMap::new();
    expr_has_full_spill_axis_inner(expr, ctx, &local_axes)
}

fn expr_has_full_spill_axis_inner(
    expr: &Expr,
    ctx: &EvalContext<'_>,
    local_axes: &BTreeMap<String, (bool, bool)>,
) -> (bool, bool) {
    match expr {
        Expr::Paren(inner)
        | Expr::Unary {
            op: UnaryOp::Plus | UnaryOp::Minus,
            expr: inner,
        }
        | Expr::Postfix {
            op: PostfixOp::Percent,
            expr: inner,
        } => expr_has_full_spill_axis_inner(inner, ctx, local_axes),
        Expr::Binary { left, right, .. } => {
            let (lr, lc) = expr_has_full_spill_axis_inner(left, ctx, local_axes);
            let (rr, rc) = expr_has_full_spill_axis_inner(right, ctx, local_axes);
            (lr || rr, lc || rc)
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => {
            if matches!(sheet, SheetRefTarget::Current) && !*abs_start && !*abs_end {
                let lhs_name = crate::grid::col_to_letters(*start_col).to_ascii_lowercase();
                if ctx.locals.contains_key(&lhs_name) {
                    let rhs_name = crate::grid::col_to_letters(*end_col).to_ascii_lowercase();
                    return ref_has_full_spill_axis(&eval_range_vals(
                        eval_expr(&Expr::Name(lhs_name), ctx),
                        eval_expr(&Expr::Name(rhs_name), ctx),
                    ));
                }
            }
            (true, false)
        }
        Expr::RowRange { .. } | Expr::R1C1RowRange { .. } => (false, true),
        Expr::R1C1ColRange { .. } => (true, false),
        Expr::RangeRef { start, end, .. } => (
            start.row.abs_diff(end.row) + 1 == MAX_ROWS,
            start.col.abs_diff(end.col) + 1 == MAX_COLS,
        ),
        Expr::R1C1Range { start, end, .. } => {
            let (r0, c0) = start.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            let (r1, c1) = end.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            (
                r0.abs_diff(r1) + 1 == MAX_ROWS,
                c0.abs_diff(c1) + 1 == MAX_COLS,
            )
        }
        Expr::Name(ident) => {
            let low = ident.to_lowercase();
            if let Some(&axes) = local_axes.get(&low) {
                return axes;
            }
            if let Some(val) = ctx.locals.get(&low) {
                return ref_has_full_spill_axis(val);
            }
            (false, false)
        }
        Expr::Call { name, args } if name == "LET" && args.len() >= 3 && args.len() % 2 == 1 => {
            if ctx.recursion_depth >= MAX_EVAL_RECURSION {
                return (false, false);
            }
            let mut locals = ctx.locals.clone();
            let mut omitted_locals = ctx.omitted_locals.clone();
            let mut next_axes = local_axes.clone();
            let pair_count = (args.len() - 1) / 2;
            for i in 0..pair_count {
                let Some(Expr::Name(p_name)) = args[i * 2].as_ref() else {
                    return (false, false);
                };
                let step_ctx = EvalContext {
                    wb: ctx.wb,
                    origin_sheet_idx: ctx.origin_sheet_idx,
                    origin_coord: ctx.origin_coord,
                    locals: locals.clone(),
                    omitted_locals: omitted_locals.clone(),
                    active_names: ctx.active_names.clone(),
                    current_defined_name_key: ctx.current_defined_name_key.clone(),
                    recursion_depth: ctx.recursion_depth + 1,
                    override_cell: ctx.override_cell.clone(),
                    compiled_vba: ctx.compiled_vba,
                    self_cycle_tracker: ctx.self_cycle_tracker.clone(),
                    scc_members: ctx.scc_members.clone(),
                    active_circular_cells: ctx.active_circular_cells.clone(),
                    downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
                    scc_peer_reads: ctx.scc_peer_reads.clone(),
                };
                let (val, expr_axes) = match args[i * 2 + 1].as_ref() {
                    Some(v_expr) => (
                        eval_expr(v_expr, &step_ctx),
                        expr_has_full_spill_axis_inner(v_expr, &step_ctx, &next_axes),
                    ),
                    None => (EvalValue::Missing, (false, false)),
                };
                let ref_axes = ref_has_full_spill_axis(&val);
                let key = p_name.to_lowercase();
                if matches!(val, EvalValue::Missing) {
                    omitted_locals.insert(key.clone());
                } else {
                    omitted_locals.remove(&key);
                }
                locals.insert(key.clone(), val);
                next_axes.insert(key, (expr_axes.0 || ref_axes.0, expr_axes.1 || ref_axes.1));
            }
            let Some(body) = args[args.len() - 1].as_ref() else {
                return (false, false);
            };
            let body_ctx = EvalContext {
                wb: ctx.wb,
                origin_sheet_idx: ctx.origin_sheet_idx,
                origin_coord: ctx.origin_coord,
                locals,
                omitted_locals,
                active_names: ctx.active_names.clone(),
                current_defined_name_key: ctx.current_defined_name_key.clone(),
                recursion_depth: ctx.recursion_depth + 1,
                override_cell: ctx.override_cell.clone(),
                compiled_vba: ctx.compiled_vba,
                self_cycle_tracker: ctx.self_cycle_tracker.clone(),
                scc_members: ctx.scc_members.clone(),
                active_circular_cells: ctx.active_circular_cells.clone(),
                downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
                scc_peer_reads: ctx.scc_peer_reads.clone(),
            };
            expr_has_full_spill_axis_inner(body, &body_ctx, &next_axes)
        }
        _ => (false, false),
    }
}

fn eval_top_level(expr: &Expr, ctx: &EvalContext<'_>) -> TopLevelResult {
    let root_val = eval_root_expr(expr, ctx);
    match root_val {
        EvalValue::Missing => TopLevelResult::Scalar(CellValue::Empty),
        EvalValue::Scalar(v) => {
            if v == CellValue::Error(ExcelError::Ref) {
                // P54-T09: Top-level missing single-sheet multi-cell ranges (`=NoSheet54!A1:B2`,
                // `=WbBadRange54`, `=IF(TRUE,NoSheet54!A1:B2,A1)`, `=INDEX(NoSheet54!A1:B2,1,0)`)
                // spill a `rows x cols` grid of `#REF!` matching Excel 16.
                if let Some((r0, r1, c0, c1)) = missing_single_sheet_ref_bounds(expr, ctx) {
                    if r1 > r0 || c1 > c0 {
                        let r_span = (r1 - r0 + 1) as u64;
                        let c_span = (c1 - c0 + 1) as u64;
                        if (ctx.origin_coord.row as u64) + r_span > (MAX_ROWS as u64)
                            || (ctx.origin_coord.col as u64) + c_span > (MAX_COLS as u64)
                        {
                            return TopLevelResult::Scalar(CellValue::Error(ExcelError::Spill));
                        }
                        if r_span.saturating_mul(c_span) <= 1_048_576 {
                            return TopLevelResult::Array(vec![
                                vec![
                                    CellValue::Error(
                                        ExcelError::Ref
                                    );
                                    c_span as usize
                                ];
                                r_span as usize
                            ]);
                        }
                    }
                }
            }
            if v == CellValue::Error(ExcelError::Num)
                && (ctx.origin_coord.row > 0 || ctx.origin_coord.col > 0)
            {
                let (full_r, full_c) = expr_has_full_spill_axis(expr, ctx);
                if (full_r && ctx.origin_coord.row > 0) || (full_c && ctx.origin_coord.col > 0) {
                    return TopLevelResult::Scalar(CellValue::Error(ExcelError::Spill));
                }
            }
            TopLevelResult::Scalar(v)
        }
        EvalValue::Array(rows) => {
            if ctx.origin_coord.row > 0 || ctx.origin_coord.col > 0 {
                let (full_r, full_c) = expr_has_full_spill_axis(expr, ctx);
                if (full_r && ctx.origin_coord.row > 0) || (full_c && ctx.origin_coord.col > 0) {
                    return TopLevelResult::Scalar(CellValue::Error(ExcelError::Spill));
                }
            }
            TopLevelResult::Array(rows)
        }
        EvalValue::RefArray { rows, cols, items } => {
            let grid = ref_array_to_error_grid(rows, cols, &items);
            if rows == 1 && cols == 1 {
                TopLevelResult::Scalar(
                    grid.into_iter()
                        .next()
                        .and_then(|r| r.into_iter().next())
                        .unwrap_or(CellValue::Error(ExcelError::Value)),
                )
            } else {
                TopLevelResult::Array(grid)
            }
        }
        EvalValue::Lambda(_) => TopLevelResult::Scalar(CellValue::Error(ExcelError::Calc)),
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return TopLevelResult::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if r.areas.len() != 1 {
                return TopLevelResult::Scalar(CellValue::Error(ExcelError::Value));
            }
            let area = &r.areas[0];
            if area.sheet_indices.is_empty() {
                if area.min_row == area.max_row && area.min_col == area.max_col {
                    return TopLevelResult::Scalar(CellValue::Error(ExcelError::Ref));
                }
                let r_span = (area.max_row - area.min_row + 1) as u64;
                let c_span = (area.max_col - area.min_col + 1) as u64;
                if (ctx.origin_coord.row as u64) + r_span > (MAX_ROWS as u64)
                    || (ctx.origin_coord.col as u64) + c_span > (MAX_COLS as u64)
                {
                    return TopLevelResult::Scalar(CellValue::Error(ExcelError::Spill));
                }
                return match materialize_sheet_area(area, ctx) {
                    Ok(rows) => TopLevelResult::Array(rows),
                    Err(e) => TopLevelResult::Scalar(CellValue::Error(e)),
                };
            }
            if area.min_row == area.max_row && area.min_col == area.max_col {
                return TopLevelResult::Scalar(ctx.get_cell_value(
                    area.sheet_indices[0],
                    area.min_row,
                    area.min_col,
                ));
            }
            let r_span = (area.max_row - area.min_row + 1) as u64;
            let c_span = (area.max_col - area.min_col + 1) as u64;
            if (ctx.origin_coord.row as u64) + r_span > (MAX_ROWS as u64)
                || (ctx.origin_coord.col as u64) + c_span > (MAX_COLS as u64)
            {
                return TopLevelResult::Scalar(CellValue::Error(ExcelError::Spill));
            }
            match materialize_sheet_area(area, ctx) {
                Ok(rows) => TopLevelResult::Array(rows),
                Err(e) => TopLevelResult::Scalar(CellValue::Error(e)),
            }
        }
    }
}

fn collect_compile_scoped_name_bindings_rec(
    expr: &Expr,
    wb: &Workbook,
    out: &mut BTreeMap<(String, String), CompileScopedNameBinding>,
) {
    match expr {
        Expr::ScopedName {
            sheet: SheetRefTarget::Sheet(s_name),
            name,
        } => {
            if wb.sheet_index(s_name).is_some() {
                // P55-T12, P56-T11, P57-T07, P58-T09 & P59-T07B: Excel binds every `Sheet!Name`
                // token at formula/name compile time to whichever exists right now (`SheetLocal` >
                // `Workbook` > `Table`), unless an unresolved workbook Name Table placeholder slot
                // for `name` was already registered by an earlier formula before the table existed
                // (in which case it stays `Unresolved` -> `#NAME?`).
                let binding = if wb.get_defined_name(name, Some(s_name)).is_some() {
                    CompileScopedNameBinding::SheetLocal
                } else if wb.get_defined_name(name, None).is_some() {
                    CompileScopedNameBinding::Workbook
                } else if !wb.has_unresolved_name_slot(name)
                    && wb.find_table_by_name(name).is_some()
                {
                    CompileScopedNameBinding::Table
                } else {
                    CompileScopedNameBinding::Unresolved
                };
                out.insert((s_name.to_lowercase(), name.to_lowercase()), binding);
            }
        }
        Expr::Unary { expr: inner, .. }
        | Expr::Postfix { expr: inner, .. }
        | Expr::Paren(inner) => collect_compile_scoped_name_bindings_rec(inner, wb, out),
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            collect_compile_scoped_name_bindings_rec(left, wb, out);
            collect_compile_scoped_name_bindings_rec(right, wb, out);
        }
        Expr::Union(items) => {
            for item in items {
                collect_compile_scoped_name_bindings_rec(item, wb, out);
            }
        }
        Expr::ArrayLit(rows) => {
            for row in rows {
                for elem in row {
                    collect_compile_scoped_name_bindings_rec(elem, wb, out);
                }
            }
        }
        Expr::Call { args, .. } => {
            for arg in args.iter().flatten() {
                collect_compile_scoped_name_bindings_rec(arg, wb, out);
            }
        }
        Expr::DynamicCall { callee, args } => {
            collect_compile_scoped_name_bindings_rec(callee, wb, out);
            for arg in args.iter().flatten() {
                collect_compile_scoped_name_bindings_rec(arg, wb, out);
            }
        }
        _ => {}
    }
}

pub(crate) fn collect_compile_scoped_name_bindings(
    expr: &Expr,
    wb: &Workbook,
) -> BTreeMap<(String, String), CompileScopedNameBinding> {
    let mut out = BTreeMap::new();
    collect_compile_scoped_name_bindings_rec(expr, wb, &mut out);
    out
}

fn collect_unresolved_name_tokens_rec(
    expr: &Expr,
    origin_sheet: Option<&str>,
    wb: &Workbook,
    out: &mut Vec<String>,
) {
    match expr {
        Expr::Name(name) => {
            let has_dn = match origin_sheet {
                Some(s) => wb.lookup_defined_name(name, s).is_some(),
                None => wb.get_defined_name(name, None).is_some(),
            };
            if !has_dn && wb.find_table_by_name(name).is_none() {
                out.push(name.to_lowercase());
            }
        }
        Expr::ScopedName {
            sheet: SheetRefTarget::Sheet(s_name),
            name,
        } => {
            if wb.sheet_index(s_name).is_some()
                && wb.lookup_defined_name(name, s_name).is_none()
                && wb.find_table_by_name(name).is_none()
            {
                out.push(name.to_lowercase());
            }
        }
        Expr::Unary { expr: inner, .. }
        | Expr::Postfix { expr: inner, .. }
        | Expr::Paren(inner) => collect_unresolved_name_tokens_rec(inner, origin_sheet, wb, out),
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            collect_unresolved_name_tokens_rec(left, origin_sheet, wb, out);
            collect_unresolved_name_tokens_rec(right, origin_sheet, wb, out);
        }
        Expr::Union(items) => {
            for item in items {
                collect_unresolved_name_tokens_rec(item, origin_sheet, wb, out);
            }
        }
        Expr::ArrayLit(rows) => {
            for row in rows {
                for elem in row {
                    collect_unresolved_name_tokens_rec(elem, origin_sheet, wb, out);
                }
            }
        }
        Expr::Call { args, .. } => {
            for arg in args.iter().flatten() {
                collect_unresolved_name_tokens_rec(arg, origin_sheet, wb, out);
            }
        }
        Expr::DynamicCall { callee, args } => {
            collect_unresolved_name_tokens_rec(callee, origin_sheet, wb, out);
            for arg in args.iter().flatten() {
                collect_unresolved_name_tokens_rec(arg, origin_sheet, wb, out);
            }
        }
        _ => {}
    }
}

pub(crate) fn collect_unresolved_name_tokens(
    expr: &Expr,
    origin_sheet: Option<&str>,
    wb: &Workbook,
) -> Vec<String> {
    let mut out = Vec::new();
    collect_unresolved_name_tokens_rec(expr, origin_sheet, wb, &mut out);
    out
}

fn resolve_bare_table_ref(name: &str, ctx: &EvalContext<'_>) -> Option<EvalValue> {
    let (t_sheet_idx, tbl) = ctx.wb.find_table_by_name(name)?;
    let Some((r0, r1)) = tbl.data_row_range() else {
        return Some(EvalValue::Scalar(CellValue::Error(ExcelError::Ref)));
    };
    Some(EvalValue::Ref(RefValue {
        areas: vec![SheetArea {
            sheet_indices: vec![t_sheet_idx],
            missing_sheet_key: None,
            min_row: r0,
            max_row: r1,
            min_col: tbl.range.0.col,
            max_col: tbl.range.1.col,
        }],
    }))
}

fn eval_scoped_name(sheet: &SheetRefTarget, name: &str, ctx: &EvalContext<'_>) -> EvalValue {
    match sheet {
        SheetRefTarget::Current => eval_defined_name(name, None, ctx),
        SheetRefTarget::Sheet(s_name) => match ctx.wb.sheet_index(s_name) {
            Some(s_idx) => {
                // P55-T12, P56-T11 & P57-T07: Honor the compile-time binding captured when this
                // cell formula OR enclosing `DefinedName` formula was compiled.
                let compile_binding = match ctx.current_defined_name_key.as_ref() {
                    Some(dn_key) => ctx
                        .wb
                        .compile_name_scoped_name_binding(dn_key, s_name, name),
                    None => ctx.wb.compile_cell_scoped_name_binding(
                        ctx.origin_sheet_idx,
                        ctx.origin_coord,
                        s_name,
                        name,
                    ),
                };
                if let Some(binding) = compile_binding {
                    return match binding {
                        CompileScopedNameBinding::Workbook => {
                            match ctx.wb.get_defined_name(name, None) {
                                Some(dn) => eval_defined_name_entry(dn, s_idx, ctx),
                                None => EvalValue::Scalar(CellValue::Error(ExcelError::Name)),
                            }
                        }
                        CompileScopedNameBinding::SheetLocal => {
                            let canonical = ctx.wb.sheet_by_index(s_idx).name();
                            match ctx.wb.get_defined_name(name, Some(canonical)) {
                                Some(dn) => eval_defined_name_entry(dn, s_idx, ctx),
                                None => EvalValue::Scalar(CellValue::Error(ExcelError::Name)),
                            }
                        }
                        CompileScopedNameBinding::Table => resolve_bare_table_ref(name, ctx)
                            .unwrap_or(EvalValue::Scalar(CellValue::Error(ExcelError::Name))),
                        CompileScopedNameBinding::Unresolved => {
                            EvalValue::Scalar(CellValue::Error(ExcelError::Name))
                        }
                    };
                }
                eval_defined_name(name, Some(s_idx), ctx)
            }
            // P53-T08: Direct missing-sheet scoped name or bare table ref (`=NoSheet!Ledger53`,
            // `=NoSheet!WbName53`) yields `#NAME?` in Excel 16 (while `NoSheet!A1`,
            // `NoSheet!Ledger53[Col]`, and `INDIRECT("NoSheet!Ledger53")` keep `#REF!`).
            None => EvalValue::Scalar(CellValue::Error(ExcelError::Name)),
        },
        SheetRefTarget::SheetRange(_, _) => EvalValue::Scalar(CellValue::Error(ExcelError::Name)),
        SheetRefTarget::External { .. } => EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
    }
}

fn eval_union_vals<I: IntoIterator<Item = EvalValue>>(vals: I) -> EvalValue {
    let mut areas: Vec<SheetArea> = Vec::new();
    for val in vals {
        match val {
            EvalValue::Ref(r) => areas.extend(r.areas),
            EvalValue::Scalar(CellValue::Error(e)) => {
                return EvalValue::Scalar(CellValue::Error(e));
            }
            EvalValue::Missing
            | EvalValue::Scalar(_)
            | EvalValue::Array(_)
            | EvalValue::RefArray { .. }
            | EvalValue::Lambda(_) => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
        }
    }
    if let Some(first) = areas.first() {
        if first.sheet_indices.is_empty() {
            // P56-T04: Distinct missing-sheet refs `(NoSuch56!A1, NoSuchOther56!B2)` belong to
            // different `ixti` slots so their union fails with `#VALUE!`, while same-sheet
            // `(NoSuch56!A1, NoSuch56!B2)` forms a valid 2-area union.
            if areas.iter().any(|a| {
                !a.sheet_indices.is_empty()
                    || a.missing_sheet_key.is_none()
                    || a.missing_sheet_key != first.missing_sheet_key
            }) {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
        } else if first.sheet_indices.len() != 1 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        } else {
            let s0 = first.sheet_indices[0];
            if areas
                .iter()
                .any(|a| a.sheet_indices.len() != 1 || a.sheet_indices[0] != s0)
            {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
        }
    }
    EvalValue::Ref(RefValue { areas })
}

fn eval_intersect_vals(lhs: EvalValue, rhs: EvalValue) -> EvalValue {
    let left_ref = match lhs {
        EvalValue::Ref(r) => r,
        EvalValue::Scalar(CellValue::Error(e)) => {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        EvalValue::Missing
        | EvalValue::Scalar(_)
        | EvalValue::Array(_)
        | EvalValue::RefArray { .. }
        | EvalValue::Lambda(_) => {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
    };
    let right_ref = match rhs {
        EvalValue::Ref(r) => r,
        EvalValue::Scalar(CellValue::Error(e)) => {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        EvalValue::Missing
        | EvalValue::Scalar(_)
        | EvalValue::Array(_)
        | EvalValue::RefArray { .. }
        | EvalValue::Lambda(_) => {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
    };
    if left_ref.areas.iter().any(|a| a.sheet_indices.len() > 1)
        || right_ref.areas.iter().any(|a| a.sheet_indices.len() > 1)
    {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut intersected = Vec::new();
    let mut any_common_sheet = false;
    for a in &left_ref.areas {
        for b in &right_ref.areas {
            let (same_sheet, common_sheets, missing_key) =
                if a.sheet_indices.is_empty() && b.sheet_indices.is_empty() {
                    if a.missing_sheet_key.is_some() && a.missing_sheet_key == b.missing_sheet_key {
                        (true, Vec::new(), a.missing_sheet_key.clone())
                    } else {
                        (false, Vec::new(), None)
                    }
                } else {
                    let cs: Vec<usize> = a
                        .sheet_indices
                        .iter()
                        .copied()
                        .filter(|s| b.sheet_indices.contains(s))
                        .collect();
                    (!cs.is_empty(), cs, None)
                };
            if same_sheet {
                any_common_sheet = true;
                let r0 = a.min_row.max(b.min_row);
                let r1 = a.max_row.min(b.max_row);
                let c0 = a.min_col.max(b.min_col);
                let c1 = a.max_col.min(b.max_col);
                if r0 <= r1 && c0 <= c1 {
                    intersected.push(SheetArea {
                        sheet_indices: common_sheets,
                        missing_sheet_key: missing_key,
                        min_row: r0,
                        max_row: r1,
                        min_col: c0,
                        max_col: c1,
                    });
                }
            }
        }
    }
    if !any_common_sheet {
        EvalValue::Scalar(CellValue::Error(ExcelError::Value))
    } else if intersected.is_empty() {
        EvalValue::Scalar(CellValue::Error(ExcelError::Null))
    } else {
        EvalValue::Ref(RefValue { areas: intersected })
    }
}

fn eval_unary_arith(op: UnaryOp, val: EvalValue, ctx: &EvalContext<'_>) -> EvalValue {
    let date_1904 = ctx.date_1904();
    match eval_to_scalar_or_array(val, ctx) {
        Ok(ScalarOrArray::Scalar(v)) => EvalValue::Scalar(eval_unary_cell(op, &v, date_1904)),
        Ok(ScalarOrArray::Array(rows)) => {
            let out = rows
                .into_iter()
                .map(|row| {
                    row.iter()
                        .map(|v| eval_unary_cell(op, v, date_1904))
                        .collect()
                })
                .collect();
            EvalValue::Array(out)
        }
        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
    }
}

fn eval_percent_val(val: EvalValue, ctx: &EvalContext<'_>) -> EvalValue {
    let date_1904 = ctx.date_1904();
    match eval_to_scalar_or_array(val, ctx) {
        Ok(ScalarOrArray::Scalar(v)) => EvalValue::Scalar(eval_percent_cell(&v, date_1904)),
        Ok(ScalarOrArray::Array(rows)) => {
            let out = rows
                .into_iter()
                .map(|row| {
                    row.iter()
                        .map(|v| eval_percent_cell(v, date_1904))
                        .collect()
                })
                .collect();
            EvalValue::Array(out)
        }
        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
    }
}

fn eval_binary_vals(
    op: BinaryOp,
    lhs_val: EvalValue,
    rhs_val: EvalValue,
    ctx: &EvalContext<'_>,
) -> EvalValue {
    eval_binary_vals_with_final(op, lhs_val, rhs_val, ctx, false)
}

fn eval_binary_vals_with_final(
    op: BinaryOp,
    lhs_val: EvalValue,
    rhs_val: EvalValue,
    ctx: &EvalContext<'_>,
    is_final_op: bool,
) -> EvalValue {
    let lhs = match eval_to_scalar_or_array(lhs_val, ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let rhs = match eval_to_scalar_or_array(rhs_val, ctx) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    eval_binary_broadcast_with_final(op, lhs, rhs, is_final_op, ctx.date_1904())
}

fn eval_call_expr(name: &str, args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if is_builtin_function(name) {
        return dispatch_function(name, args, ctx);
    }
    if let Some(val) = ctx.locals.get(&name.to_lowercase()) {
        return match val {
            EvalValue::Lambda(lam) => invoke_lambda(lam, args, ctx),
            EvalValue::Scalar(CellValue::Error(e)) => EvalValue::Scalar(CellValue::Error(*e)),
            _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        };
    }
    if ctx.wb.has_xll_udf(name) {
        let eval_args: Vec<Option<EvalValue>> = args
            .iter()
            .map(|o| o.as_ref().map(|e| eval_expr(e, ctx)))
            .collect();
        return ctx.wb.invoke_xll_udf_from_eval(name, &eval_args, ctx);
    }
    if ctx.wb.has_vba_udf(name) {
        let vba_args: Vec<Option<EvalValue>> = args
            .iter()
            .map(|o| {
                o.as_ref().map(|e| {
                    let raw = eval_expr(e, ctx);
                    resolve_eval_value_for_api(raw, ctx)
                })
            })
            .collect();
        let res = if let Some(compiled) = ctx.compiled_vba {
            eval_compiled_vba_udf_opts(compiled, name, &vba_args)
        } else {
            ctx.wb.eval_vba_function_opts(name, &vba_args)
        };
        return match res {
            Ok(v) => v,
            Err(_) => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        };
    }
    match eval_defined_name(name, None, ctx) {
        EvalValue::Lambda(lam) => invoke_lambda(&lam, args, ctx),
        EvalValue::Scalar(CellValue::Error(e)) => EvalValue::Scalar(CellValue::Error(e)),
        _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}

pub fn eval_expr(expr: &Expr, ctx: &EvalContext<'_>) -> EvalValue {
    match expr {
        Expr::Number(n) => EvalValue::Scalar(CellValue::Number(*n)),
        Expr::Text(s) => EvalValue::Scalar(CellValue::Text(
            super::excel_formula_xll_calc::excel_escape_raw_str(s),
        )),
        Expr::Bool(b) => EvalValue::Scalar(CellValue::Bool(*b)),
        Expr::Error(e) => EvalValue::Scalar(CellValue::Error(*e)),
        Expr::Name(ident) => {
            if let Some(val) = ctx.locals.get(&ident.to_lowercase()) {
                return val.clone();
            }
            eval_defined_name(ident, None, ctx)
        }
        Expr::ScopedName { sheet, name } => eval_scoped_name(sheet, name, ctx),
        Expr::ArrayLit(rows) => {
            if rows.is_empty() || rows[0].is_empty() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let expected_cols = rows[0].len();
            let mut out = Vec::with_capacity(rows.len());
            for row in rows {
                if row.len() != expected_cols {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                let mut out_row = Vec::with_capacity(expected_cols);
                for elem in row {
                    out_row.push(eval_to_scalar(elem, ctx));
                }
                out.push(out_row);
            }
            EvalValue::Array(out)
        }

        Expr::CellRef { sheet, coord } => {
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                let c = CellCoord {
                    row: coord.row,
                    col: coord.col,
                };
                return match ctx.wb.lookup_external_cell(workbook, sheet, c) {
                    Ok(v) => EvalValue::Scalar(v),
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                };
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: coord.row,
                    max_row: coord.row,
                    min_col: coord.col,
                    max_col: coord.col,
                }],
            })
        }
        Expr::RangeRef { sheet, start, end } => {
            let r0 = start.row.min(end.row);
            let r1 = start.row.max(end.row);
            let c0 = start.col.min(end.col);
            let c1 = start.col.max(end.col);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                return eval_external_range_grid(workbook, sheet, r0, r1, c0, c1, ctx);
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: r0,
                    max_row: r1,
                    min_col: c0,
                    max_col: c1,
                }],
            })
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => {
            // P34-T03 + P35-T02: Unquoted bare `a:b` / `xfd:a` inside `LET` binds local variables
            // ONLY when the LHS identifier is bound in `ctx.locals`; when only RHS is bound
            // (`LET(b,B5,ROWS(a:b))`), Excel evaluates whole-column `A:B`.
            if matches!(sheet, SheetRefTarget::Current) && !*abs_start && !*abs_end {
                let lhs_name = crate::grid::col_to_letters(*start_col).to_ascii_lowercase();
                if ctx.locals.contains_key(&lhs_name) {
                    let rhs_name = crate::grid::col_to_letters(*end_col).to_ascii_lowercase();
                    let lv = eval_expr(&Expr::Name(lhs_name), ctx);
                    let rv = eval_expr(&Expr::Name(rhs_name), ctx);
                    return eval_range_vals(lv, rv);
                }
            }
            let c0 = (*start_col).min(*end_col);
            let c1 = (*start_col).max(*end_col);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                return match ctx.wb.lookup_external_sheet_bounds(workbook, sheet) {
                    Ok((max_r, _)) => {
                        eval_external_range_grid(workbook, sheet, 0, max_r, c0, c1, ctx)
                    }
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                };
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: 0,
                    max_row: MAX_ROWS - 1,
                    min_col: c0,
                    max_col: c1,
                }],
            })
        }
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            ..
        } => {
            let r0 = (*start_row).min(*end_row);
            let r1 = (*start_row).max(*end_row);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                return match ctx.wb.lookup_external_sheet_bounds(workbook, sheet) {
                    Ok((_, max_c)) => {
                        eval_external_range_grid(workbook, sheet, r0, r1, 0, max_c, ctx)
                    }
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                };
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: r0,
                    max_row: r1,
                    min_col: 0,
                    max_col: MAX_COLS - 1,
                }],
            })
        }
        Expr::R1C1Ref { sheet, coord } => {
            let (row, col) = coord.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                let c = CellCoord { row, col };
                return match ctx.wb.lookup_external_cell(workbook, sheet, c) {
                    Ok(v) => EvalValue::Scalar(v),
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                };
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: row,
                    max_row: row,
                    min_col: col,
                    max_col: col,
                }],
            })
        }
        Expr::R1C1Range { sheet, start, end } => {
            let (sr, sc) = start.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            let (er, ec) = end.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            let r0 = sr.min(er);
            let r1 = sr.max(er);
            let c0 = sc.min(ec);
            let c1 = sc.max(ec);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                return eval_external_range_grid(workbook, sheet, r0, r1, c0, c1, ctx);
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: r0,
                    max_row: r1,
                    min_col: c0,
                    max_col: c1,
                }],
            })
        }
        Expr::R1C1ColRange { sheet, start, end } => {
            let sc = start.resolve(ctx.origin_coord.col as u32, MAX_COLS as u32) as u16;
            let ec = end.resolve(ctx.origin_coord.col as u32, MAX_COLS as u32) as u16;
            let c0 = sc.min(ec);
            let c1 = sc.max(ec);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                return match ctx.wb.lookup_external_sheet_bounds(workbook, sheet) {
                    Ok((max_r, _)) => {
                        eval_external_range_grid(workbook, sheet, 0, max_r, c0, c1, ctx)
                    }
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                };
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: 0,
                    max_row: MAX_ROWS - 1,
                    min_col: c0,
                    max_col: c1,
                }],
            })
        }
        Expr::R1C1RowRange { sheet, start, end } => {
            let sr = start.resolve(ctx.origin_coord.row, MAX_ROWS);
            let er = end.resolve(ctx.origin_coord.row, MAX_ROWS);
            let r0 = sr.min(er);
            let r1 = sr.max(er);
            if let SheetRefTarget::External { workbook, sheet } = sheet {
                return match ctx.wb.lookup_external_sheet_bounds(workbook, sheet) {
                    Ok((_, max_c)) => {
                        eval_external_range_grid(workbook, sheet, r0, r1, 0, max_c, ctx)
                    }
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                };
            }
            let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
                Some(si) => (si, None),
                None => match sheet {
                    SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
                    SheetRefTarget::SheetRange(_, _) => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
                    }
                    _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                },
            };
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices,
                    missing_sheet_key,
                    min_row: r0,
                    max_row: r1,
                    min_col: 0,
                    max_col: MAX_COLS - 1,
                }],
            })
        }
        Expr::StructuredRef { sheet, table, spec } => {
            eval_structured_ref(sheet, table.as_deref(), spec, ctx)
        }
        Expr::Union(items) => eval_union_vals(items.iter().map(|item| eval_expr(item, ctx))),
        Expr::Intersect(lhs, rhs) => eval_intersect_vals(eval_expr(lhs, ctx), eval_expr(rhs, ctx)),
        Expr::Range(lhs, rhs) => eval_range_vals(eval_expr(lhs, ctx), eval_expr(rhs, ctx)),
        Expr::Unary { op, expr } => match op {
            UnaryOp::ImplicitIntersect => eval_implicit_intersect_val(eval_expr(expr, ctx), ctx),
            UnaryOp::Plus => match eval_expr(expr, ctx) {
                v @ (EvalValue::Ref(_) | EvalValue::RefArray { .. }) => {
                    match eval_to_scalar_or_array(v, ctx) {
                        Ok(ScalarOrArray::Scalar(s)) => EvalValue::Scalar(s),
                        Ok(ScalarOrArray::Array(a)) => EvalValue::Array(a),
                        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                    }
                }
                other => other,
            },
            UnaryOp::Minus => eval_unary_arith(UnaryOp::Minus, eval_expr(expr, ctx), ctx),
        },
        Expr::Paren(inner) => eval_expr(inner, ctx),
        Expr::Postfix { op, expr } => match op {
            PostfixOp::Percent => eval_percent_val(eval_expr(expr, ctx), ctx),
            PostfixOp::SpillRange => {
                // P35-T02: When bare `a:b#` has `a` bound in `LET`, `#` binds to RHS `b`
                // (`a:(b#)`), while unbound LHS (`LET(b,AA17,ROWS(a:b#))`) or `(a:b)#` keeps `#REF!`.
                if let Expr::ColRange {
                    sheet: SheetRefTarget::Current,
                    start_col,
                    end_col,
                    abs_start: false,
                    abs_end: false,
                } = expr.as_ref()
                {
                    let lhs_name = crate::grid::col_to_letters(*start_col).to_ascii_lowercase();
                    if ctx.locals.contains_key(&lhs_name) {
                        let rhs_name = crate::grid::col_to_letters(*end_col).to_ascii_lowercase();
                        let lv = eval_expr(&Expr::Name(lhs_name), ctx);
                        let rv = eval_spill_range_val(eval_expr(&Expr::Name(rhs_name), ctx), ctx);
                        return eval_range_vals(lv, rv);
                    }
                }
                eval_spill_range_val(eval_expr(expr, ctx), ctx)
            }
        },
        Expr::Binary { op, left, right } => {
            let lv = upgrade_missing_ref_multi(left, eval_expr(left, ctx), ctx);
            if matches!(
                op,
                BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div | BinaryOp::Power
            ) {
                if let EvalValue::Scalar(ref ls) = lv {
                    if let Err(e) = coerce_to_number_in_epoch(ls, ctx.date_1904()) {
                        let rv = upgrade_missing_ref_multi(right, eval_expr(right, ctx), ctx);
                        if matches!(rv, EvalValue::Scalar(_)) {
                            return EvalValue::Scalar(CellValue::Error(e));
                        }
                        return eval_binary_vals(*op, lv, rv, ctx);
                    }
                }
            }
            let rv = upgrade_missing_ref_multi(right, eval_expr(right, ctx), ctx);
            eval_binary_vals(*op, lv, rv, ctx)
        }
        Expr::Call { name, args } => eval_call_expr(name, args, ctx),
        Expr::DynamicCall { callee, args } => match eval_expr(callee, ctx) {
            EvalValue::Lambda(lam) => invoke_lambda(&lam, args, ctx),
            EvalValue::Scalar(CellValue::Error(e)) => EvalValue::Scalar(CellValue::Error(e)),
            _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        },
    }
}

pub fn invoke_lambda(
    lam: &LambdaValue,
    arg_exprs: &[Option<Expr>],
    caller_ctx: &EvalContext<'_>,
) -> EvalValue {
    if caller_ctx.recursion_depth >= MAX_EVAL_RECURSION {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    if arg_exprs.len() > lam.params.len() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut locals = lam.captured_locals.clone();
    let mut omitted_locals = lam.captured_omitted.clone();
    if let Some(ref sname) = lam.self_name {
        locals.insert(sname.clone(), EvalValue::Lambda(Box::new(lam.clone())));
        omitted_locals.remove(sname);
    }
    for (idx, param_name) in lam.params.iter().enumerate() {
        let key = param_name.to_lowercase();
        let arg_opt = arg_exprs.get(idx).and_then(|o| o.as_ref());
        match arg_opt {
            Some(expr) => {
                let val = eval_expr(expr, caller_ctx);
                if matches!(val, EvalValue::Missing) {
                    omitted_locals.insert(key.clone());
                } else {
                    omitted_locals.remove(&key);
                }
                locals.insert(key, val);
            }
            None => {
                locals.insert(key.clone(), EvalValue::Missing);
                omitted_locals.insert(key);
            }
        }
    }
    let child_ctx = EvalContext {
        wb: caller_ctx.wb,
        origin_sheet_idx: caller_ctx.origin_sheet_idx,
        origin_coord: caller_ctx.origin_coord,
        locals,
        omitted_locals,
        active_names: caller_ctx.active_names.clone(),
        current_defined_name_key: caller_ctx.current_defined_name_key.clone(),
        recursion_depth: caller_ctx.recursion_depth + 1,
        override_cell: caller_ctx.override_cell.clone(),
        compiled_vba: caller_ctx.compiled_vba,
        self_cycle_tracker: caller_ctx.self_cycle_tracker.clone(),
        scc_members: caller_ctx.scc_members.clone(),
        active_circular_cells: caller_ctx.active_circular_cells.clone(),
        downstream_cycle_abort: caller_ctx.downstream_cycle_abort.clone(),
        scc_peer_reads: caller_ctx.scc_peer_reads.clone(),
    };
    eval_expr(&lam.body, &child_ctx)
}

pub fn invoke_lambda_values(
    lam: &LambdaValue,
    arg_vals: &[EvalValue],
    caller_ctx: &EvalContext<'_>,
) -> EvalValue {
    if caller_ctx.recursion_depth >= MAX_EVAL_RECURSION {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    if arg_vals.len() > lam.params.len() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let mut locals = lam.captured_locals.clone();
    let mut omitted_locals = lam.captured_omitted.clone();
    if let Some(ref sname) = lam.self_name {
        locals.insert(sname.clone(), EvalValue::Lambda(Box::new(lam.clone())));
        omitted_locals.remove(sname);
    }
    for (idx, param_name) in lam.params.iter().enumerate() {
        let key = param_name.to_lowercase();
        if let Some(val) = arg_vals.get(idx) {
            if matches!(val, EvalValue::Missing) {
                omitted_locals.insert(key.clone());
            } else {
                omitted_locals.remove(&key);
            }
            locals.insert(key, val.clone());
        } else {
            locals.insert(key.clone(), EvalValue::Missing);
            omitted_locals.insert(key);
        }
    }
    let child_ctx = EvalContext {
        wb: caller_ctx.wb,
        origin_sheet_idx: caller_ctx.origin_sheet_idx,
        origin_coord: caller_ctx.origin_coord,
        locals,
        omitted_locals,
        active_names: caller_ctx.active_names.clone(),
        current_defined_name_key: caller_ctx.current_defined_name_key.clone(),
        recursion_depth: caller_ctx.recursion_depth + 1,
        override_cell: caller_ctx.override_cell.clone(),
        compiled_vba: caller_ctx.compiled_vba,
        self_cycle_tracker: caller_ctx.self_cycle_tracker.clone(),
        scc_members: caller_ctx.scc_members.clone(),
        active_circular_cells: caller_ctx.active_circular_cells.clone(),
        downstream_cycle_abort: caller_ctx.downstream_cycle_abort.clone(),
        scc_peer_reads: caller_ctx.scc_peer_reads.clone(),
    };
    eval_expr(&lam.body, &child_ctx)
}

fn eval_defined_name_entry(
    dn: &DefinedName,
    fallback_sheet_idx: usize,
    ctx: &EvalContext<'_>,
) -> EvalValue {
    let scope_key = dn.scope.as_deref().map(str::to_lowercase);
    let cycle_key = (scope_key, dn.name.to_lowercase());
    if ctx.active_names.contains(&cycle_key) {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
    }
    if ctx.recursion_depth >= MAX_EVAL_RECURSION {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let Ok(dn_expr) = super::parser::parse_defined_name_formula(&dn.formula_or_ref) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
    };
    let target_sheet_idx = match dn.scope.as_deref() {
        Some(sc) => match ctx.wb.sheet_index(sc) {
            Some(idx) => idx,
            None => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
        },
        None => fallback_sheet_idx,
    };
    let mut next_active = ctx.active_names.clone();
    next_active.insert(cycle_key.clone());
    let child_ctx = EvalContext {
        wb: ctx.wb,
        origin_sheet_idx: target_sheet_idx,
        origin_coord: ctx.origin_coord,
        locals: BTreeMap::new(),
        omitted_locals: BTreeSet::new(),
        active_names: next_active,
        current_defined_name_key: Some(cycle_key),
        recursion_depth: ctx.recursion_depth + 1,
        override_cell: ctx.override_cell.clone(),
        compiled_vba: ctx.compiled_vba,
        self_cycle_tracker: ctx.self_cycle_tracker.clone(),
        scc_members: ctx.scc_members.clone(),
        active_circular_cells: ctx.active_circular_cells.clone(),
        downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
        scc_peer_reads: ctx.scc_peer_reads.clone(),
    };
    eval_expr(&dn_expr, &child_ctx)
}

pub(crate) fn eval_defined_name(
    name: &str,
    explicit_sheet: Option<usize>,
    ctx: &EvalContext<'_>,
) -> EvalValue {
    let dn_opt = match explicit_sheet {
        Some(si) => {
            // P54-T08: Existing-sheet qualified lookup (`=Sheet1!WbName54`, `=Zeta54!WbName54`,
            // `=_Beta54!Shadow54`) checks that sheet's local defined names first and falls back
            // to workbook-scoped defined names (while missing-sheet `NoSheet!Name` returns `#NAME?`
            // in `eval_scoped_name`).
            let s_name = ctx.wb.sheet_by_index(si).name();
            ctx.wb.lookup_defined_name(name, s_name)
        }
        None => {
            let active_name = ctx.wb.sheet_by_index(ctx.origin_sheet_idx).name();
            ctx.wb.lookup_defined_name(name, active_name)
        }
    };
    let Some(dn) = dn_opt else {
        // P52-T02 & P59-T07B: Bare table names (`=SUM(Ledger52)`, `=SUM(Sheet2!Rates52)`) resolve
        // to the table's `#Data` range globally across the workbook when no defined name matches
        // AND no earlier unresolved workbook Name Table placeholder slot already claimed `name`.
        if !ctx.wb.has_unresolved_name_slot(name) {
            if let Some((t_sheet_idx, tbl)) = ctx.wb.find_table_by_name(name) {
                let Some((r0, r1)) = tbl.data_row_range() else {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
                };
                return EvalValue::Ref(RefValue {
                    areas: vec![SheetArea {
                        sheet_indices: vec![t_sheet_idx],
                        missing_sheet_key: None,
                        min_row: r0,
                        max_row: r1,
                        min_col: tbl.range.0.col,
                        max_col: tbl.range.1.col,
                    }],
                });
            }
        }
        return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
    };
    eval_defined_name_entry(dn, explicit_sheet.unwrap_or(ctx.origin_sheet_idx), ctx)
}

pub(crate) fn eval_spill_range(expr: &Expr, ctx: &EvalContext<'_>) -> EvalValue {
    eval_spill_range_val(eval_expr(expr, ctx), ctx)
}

fn eval_spill_range_val(val: EvalValue, ctx: &EvalContext<'_>) -> EvalValue {
    match val {
        EvalValue::Ref(r) => {
            if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            let area = &r.areas[0];
            if area.min_row != area.max_row || area.min_col != area.max_col {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            let s_idx = area.sheet_indices[0];
            let origin = CellCoord {
                row: area.min_row,
                col: area.min_col,
            };
            let ws = ctx.wb.sheet_by_index(s_idx);
            if let Some((r0, c0, r1, c1)) = ws.spill_bounds(origin) {
                EvalValue::Ref(RefValue {
                    areas: vec![SheetArea {
                        sheet_indices: vec![s_idx],
                        missing_sheet_key: None,
                        min_row: r0,
                        max_row: r1,
                        min_col: c0,
                        max_col: c1,
                    }],
                })
            } else if ws
                .get_record(origin)
                .is_some_and(|rec| rec.formula.is_some())
            {
                EvalValue::Ref(RefValue {
                    areas: vec![SheetArea {
                        sheet_indices: vec![s_idx],
                        missing_sheet_key: None,
                        min_row: origin.row,
                        max_row: origin.row,
                        min_col: origin.col,
                        max_col: origin.col,
                    }],
                })
            } else {
                EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
            }
        }
        EvalValue::RefArray { rows, cols, items } => {
            let mapped = items
                .into_iter()
                .map(|item| match item {
                    Ok(rv) => match eval_spill_range_val(EvalValue::Ref(rv), ctx) {
                        EvalValue::Ref(out_rv) => Ok(out_rv),
                        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
                        _ => Err(ExcelError::Ref),
                    },
                    Err(e) => Err(e),
                })
                .collect();
            EvalValue::RefArray {
                rows,
                cols,
                items: mapped,
            }
        }
        EvalValue::Scalar(CellValue::Error(e)) => EvalValue::Scalar(CellValue::Error(e)),
        EvalValue::Missing | EvalValue::Scalar(_) | EvalValue::Array(_) | EvalValue::Lambda(_) => {
            EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
        }
    }
}

/// Evaluates the general binary `:` (`ptgRange`) operator on arbitrary reference expressions,
/// returning the normalized single-sheet bounding-box `SheetArea` covering both operands.
fn eval_range_vals(lhs: EvalValue, rhs: EvalValue) -> EvalValue {
    match (lhs, rhs) {
        (EvalValue::Scalar(CellValue::Error(e)), _) => EvalValue::Scalar(CellValue::Error(e)),
        (_, EvalValue::Scalar(CellValue::Error(e))) => EvalValue::Scalar(CellValue::Error(e)),
        (EvalValue::Ref(r1), EvalValue::Ref(r2)) => {
            if r1.areas.is_empty() || r2.areas.is_empty() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if r1.areas[0].sheet_indices.is_empty() {
                // P57-T04C (`EXCEL.EXE 20468` `ptgRange` `:`): a range whose operands share the
                // same missing single sheet (`NoSuch!A1:NoSuch!B2`,
                // `INDEX(NoSuch!A1:D4,1,1):INDEX(NoSuch!A1:D4,3,2)`) yields `#REF!` (`ISREF=FALSE`),
                // whereas different missing sheets or mixed missing/existing sheets yield `#VALUE!`.
                let Some(ref mk) = r1.areas[0].missing_sheet_key else {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                };
                if r1.areas.iter().chain(r2.areas.iter()).any(|a| {
                    !a.sheet_indices.is_empty()
                        || a.missing_sheet_key.as_deref() != Some(mk.as_str())
                }) {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if r1.areas.iter().any(|a| a.sheet_indices.len() != 1)
                || r2.areas.iter().any(|a| a.sheet_indices.len() != 1)
            {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let s_idx = r1.areas[0].sheet_indices[0];
            if r1.areas.iter().any(|a| a.sheet_indices[0] != s_idx)
                || r2.areas.iter().any(|a| a.sheet_indices[0] != s_idx)
            {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let (out_sheets, out_missing_key): (Vec<usize>, Option<String>) = (vec![s_idx], None);
            let mut min_row = u32::MAX;
            let mut max_row = 0u32;
            let mut min_col = u16::MAX;
            let mut max_col = 0u16;
            for a in r1.areas.iter().chain(r2.areas.iter()) {
                min_row = min_row.min(a.min_row);
                max_row = max_row.max(a.max_row);
                min_col = min_col.min(a.min_col);
                max_col = max_col.max(a.max_col);
            }
            EvalValue::Ref(RefValue {
                areas: vec![SheetArea {
                    sheet_indices: out_sheets,
                    missing_sheet_key: out_missing_key,
                    min_row,
                    max_row,
                    min_col,
                    max_col,
                }],
            })
        }
        _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
    }
}

pub fn eval_implicit_intersect(expr: &Expr, ctx: &EvalContext<'_>) -> EvalValue {
    eval_implicit_intersect_val(eval_expr(expr, ctx), ctx)
}

fn eval_implicit_intersect_val(val: EvalValue, ctx: &EvalContext<'_>) -> EvalValue {
    match val {
        EvalValue::Missing => EvalValue::Scalar(CellValue::Empty),
        EvalValue::Scalar(v) => EvalValue::Scalar(v),
        EvalValue::Lambda(_) => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        EvalValue::RefArray { items, .. } => match items.into_iter().next() {
            Some(Ok(rv)) => EvalValue::Ref(rv),
            Some(Err(e)) => EvalValue::Scalar(CellValue::Error(e)),
            None => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
        },
        EvalValue::Array(arr) => {
            if arr.is_empty() || arr[0].is_empty() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            EvalValue::Scalar(arr[0][0].clone())
        }
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if r.areas.len() != 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let area = &r.areas[0];
            if area.min_row == area.max_row && area.min_col == area.max_col {
                return EvalValue::Ref(r);
            }
            if area.sheet_indices.is_empty() {
                // P55-T04: Implicit intersection `@NoSheet!A1:B2` on a multi-cell missing-sheet
                // cross-sheet reference returns `#VALUE!` matching Excel 16.
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let s_idx = area.sheet_indices[0];
            if s_idx == ctx.origin_sheet_idx {
                if area.min_col == area.max_col
                    && ctx.origin_coord.row >= area.min_row
                    && ctx.origin_coord.row <= area.max_row
                {
                    return EvalValue::Ref(RefValue {
                        areas: vec![SheetArea {
                            sheet_indices: vec![s_idx],
                            missing_sheet_key: None,
                            min_row: ctx.origin_coord.row,
                            max_row: ctx.origin_coord.row,
                            min_col: area.min_col,
                            max_col: area.min_col,
                        }],
                    });
                }
                if area.min_row == area.max_row
                    && ctx.origin_coord.col >= area.min_col
                    && ctx.origin_coord.col <= area.max_col
                {
                    return EvalValue::Ref(RefValue {
                        areas: vec![SheetArea {
                            sheet_indices: vec![s_idx],
                            missing_sheet_key: None,
                            min_row: area.min_row,
                            max_row: area.min_row,
                            min_col: ctx.origin_coord.col,
                            max_col: ctx.origin_coord.col,
                        }],
                    });
                }
            }
            EvalValue::Scalar(CellValue::Error(ExcelError::Value))
        }
    }
}

/// Exact Excel 16 single-missing-sheet reference metadata (`NoSuchA!1:2`, `NoSuchA!A:B`,
/// `NoSuchA!A1:B3`): Excel parses a single unknown sheet into a `ptgArea3d` with valid row/col
/// coordinates so structural queries (`ROWS`, `COLUMNS`, `ROW`, `COLUMN`, `AREAS`, `ISREF`)
/// succeed while value dereferences return `#REF!` and `SHEET`/`SHEETS` return `#N/A`.
pub(crate) fn missing_single_sheet_ref_bounds(
    expr: &Expr,
    ctx: &EvalContext<'_>,
) -> Option<(u32, u32, u16, u16)> {
    missing_single_sheet_ref_bounds_depth(expr, ctx, 0)
}

fn missing_single_sheet_ref_bounds_depth(
    expr: &Expr,
    ctx: &EvalContext<'_>,
    depth: usize,
) -> Option<(u32, u32, u16, u16)> {
    if depth >= 32 {
        return None;
    }
    match expr {
        Expr::Paren(inner) => missing_single_sheet_ref_bounds_depth(inner, ctx, depth + 1),
        // P54-T09 (`EXCEL.EXE 20468` `0x01481bc6`, `rgfn 0x02cc9abc`,
        // `ev_2f6b921b3aa3cb1aeacd2fda7c51c706465aff1717549b5f3e2ae5ea29ba3903`,
        // `ev_6dbcdd2388334e623ff53542954e2dd17e03ee84b5cecf612eef9092f61816d`):
        // Follow workbook/sheet-scoped defined names (`WbBadSheet54`, `WbBadRange54`,
        // `Sheet1!WbBadSheet54`) and `IF(...)` branches to preserve missing-sheet ref bounds.
        Expr::Name(ident) => {
            if ctx.locals.contains_key(&ident.to_lowercase()) {
                return None;
            }
            let active_name = ctx.wb.sheet_by_index(ctx.origin_sheet_idx).name();
            let dn = ctx.wb.lookup_defined_name(ident, active_name)?;
            let dn_expr = super::parser::parse_defined_name_formula(&dn.formula_or_ref).ok()?;
            missing_single_sheet_ref_bounds_depth(&dn_expr, ctx, depth + 1)
        }
        Expr::ScopedName { sheet, name } => {
            let s_idx = match sheet {
                SheetRefTarget::Current => ctx.origin_sheet_idx,
                SheetRefTarget::Sheet(s_name) => ctx.wb.sheet_index(s_name)?,
                SheetRefTarget::SheetRange(_, _) | SheetRefTarget::External { .. } => return None,
            };
            let s_name = ctx.wb.sheet_by_index(s_idx).name();
            let dn = ctx.wb.lookup_defined_name(name, s_name)?;
            let dn_expr = super::parser::parse_defined_name_formula(&dn.formula_or_ref).ok()?;
            missing_single_sheet_ref_bounds_depth(&dn_expr, ctx, depth + 1)
        }
        Expr::Call { name, args }
            if name.eq_ignore_ascii_case("IF") && (2..=3).contains(&args.len()) =>
        {
            let cond_expr = args[0].as_ref()?;
            let cond_val = eval_to_scalar(cond_expr, ctx);
            let cond = coerce_to_bool(&cond_val).ok()?;
            let branch = if cond {
                args[1].as_ref()?
            } else {
                args.get(2).and_then(|o| o.as_ref())?
            };
            missing_single_sheet_ref_bounds_depth(branch, ctx, depth + 1)
        }
        Expr::CellRef {
            sheet: s @ SheetRefTarget::Sheet(_),
            coord,
        } if resolve_sheet_indices(s, ctx).is_none() => {
            Some((coord.row, coord.row, coord.col, coord.col))
        }
        Expr::RangeRef {
            sheet: s @ SheetRefTarget::Sheet(_),
            start,
            end,
        } if resolve_sheet_indices(s, ctx).is_none() => Some((
            start.row.min(end.row),
            start.row.max(end.row),
            start.col.min(end.col),
            start.col.max(end.col),
        )),
        Expr::ColRange {
            sheet: s @ SheetRefTarget::Sheet(_),
            start_col,
            end_col,
            ..
        } if resolve_sheet_indices(s, ctx).is_none() => Some((
            0,
            MAX_ROWS - 1,
            (*start_col).min(*end_col),
            (*start_col).max(*end_col),
        )),
        Expr::RowRange {
            sheet: s @ SheetRefTarget::Sheet(_),
            start_row,
            end_row,
            ..
        } if resolve_sheet_indices(s, ctx).is_none() => Some((
            (*start_row).min(*end_row),
            (*start_row).max(*end_row),
            0,
            MAX_COLS - 1,
        )),
        Expr::R1C1Ref {
            sheet: s @ SheetRefTarget::Sheet(_),
            coord,
        } if resolve_sheet_indices(s, ctx).is_none() => {
            let (r, c) = coord.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            Some((r, r, c, c))
        }
        Expr::R1C1Range {
            sheet: s @ SheetRefTarget::Sheet(_),
            start,
            end,
        } if resolve_sheet_indices(s, ctx).is_none() => {
            let (sr, sc) = start.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            let (er, ec) = end.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
            Some((sr.min(er), sr.max(er), sc.min(ec), sc.max(ec)))
        }
        Expr::R1C1ColRange {
            sheet: s @ SheetRefTarget::Sheet(_),
            start,
            end,
        } if resolve_sheet_indices(s, ctx).is_none() => {
            let sc = start.resolve(ctx.origin_coord.col as u32, MAX_COLS as u32) as u16;
            let ec = end.resolve(ctx.origin_coord.col as u32, MAX_COLS as u32) as u16;
            Some((0, MAX_ROWS - 1, sc.min(ec), sc.max(ec)))
        }
        Expr::R1C1RowRange {
            sheet: s @ SheetRefTarget::Sheet(_),
            start,
            end,
        } if resolve_sheet_indices(s, ctx).is_none() => {
            let sr = start.resolve(ctx.origin_coord.row, MAX_ROWS);
            let er = end.resolve(ctx.origin_coord.row, MAX_ROWS);
            Some((sr.min(er), sr.max(er), 0, MAX_COLS - 1))
        }
        Expr::Call { name, args }
            if name.eq_ignore_ascii_case("INDEX") && (2..=3).contains(&args.len()) =>
        {
            let base = args[0].as_ref()?;
            let (r0, r1, c0, c1) = missing_single_sheet_ref_bounds_depth(base, ctx, depth + 1)?;
            let rows = (r1 - r0 + 1) as i64;
            let cols = (c1 - c0 + 1) as i64;
            let rn = match args[1].as_ref() {
                Some(e) => coerce_to_number_in_epoch(&eval_to_scalar(e, ctx), ctx.date_1904())
                    .ok()?
                    .trunc() as i64,
                None => 0,
            };
            let cn = if args.len() == 3 {
                match args[2].as_ref() {
                    Some(e) => coerce_to_number_in_epoch(&eval_to_scalar(e, ctx), ctx.date_1904())
                        .ok()?
                        .trunc() as i64,
                    None => 0,
                }
            } else if rows == 1 && cols > 1 {
                return if rn == 0 {
                    Some((r0, r1, c0, c1))
                } else if rn >= 1 && rn <= cols {
                    let c = c0 + (rn - 1) as u16;
                    Some((r0, r0, c, c))
                } else {
                    None
                };
            } else {
                0
            };
            if rn < 0 || cn < 0 || rn > rows || cn > cols {
                return None;
            }
            let (nr0, nr1) = if rn == 0 {
                (r0, r1)
            } else {
                let r = r0 + (rn - 1) as u32;
                (r, r)
            };
            let (nc0, nc1) = if cn == 0 {
                (c0, c1)
            } else {
                let c = c0 + (cn - 1) as u16;
                (c, c)
            };
            Some((nr0, nr1, nc0, nc1))
        }
        _ => None,
    }
}

pub(crate) fn eval_value_to_scalar(val: EvalValue, ctx: &EvalContext<'_>) -> CellValue {
    match val {
        EvalValue::Missing => CellValue::Empty,
        EvalValue::Scalar(v) => v,
        EvalValue::Ref(r) => ref_to_scalar(&r, ctx),
        EvalValue::Array(arr) => {
            if arr.len() == 1 && arr[0].len() == 1 {
                arr[0][0].clone()
            } else {
                CellValue::Error(ExcelError::Value)
            }
        }
        EvalValue::RefArray { rows, cols, items } => {
            if rows == 1 && cols == 1 {
                match items.into_iter().next() {
                    Some(Ok(_)) => CellValue::Error(ExcelError::Value),
                    Some(Err(e)) => CellValue::Error(e),
                    None => CellValue::Error(ExcelError::Value),
                }
            } else {
                CellValue::Error(ExcelError::Value)
            }
        }
        EvalValue::Lambda(_) => CellValue::Error(ExcelError::Value),
    }
}

pub fn eval_to_scalar(expr: &Expr, ctx: &EvalContext<'_>) -> CellValue {
    eval_value_to_scalar(eval_expr(expr, ctx), ctx)
}

/// P49-T06 & P49-T07: Evaluates a required ATP scalar argument strictly left-to-right, returning
/// `Err(ExcelError::Na)` on explicit omitted comma `None` or runtime `EvalValue::Missing`
/// (`xltypeMissing` propagated through `(...)`, `IF`, `LET`, `LAMBDA`).
#[inline]
pub(crate) fn eval_atp_req_scalar(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<CellValue, ExcelError> {
    let expr = arg.ok_or(ExcelError::Na)?;
    let ev = eval_expr(expr, ctx);
    if matches!(ev, EvalValue::Missing) {
        return Err(ExcelError::Na);
    }
    Ok(eval_value_to_scalar(ev, ctx))
}

/// P50-T05: Evaluates an optional argument, treating both syntactic comma omission (`None`)
/// and runtime `EvalValue::Missing` (`xltypeMissing` propagated through `LET`/`LAMBDA`/`IF`)
/// identically as omitted (`None`).
#[inline]
pub(crate) fn eval_opt_arg(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Option<EvalValue> {
    let expr = arg?;
    let ev = eval_expr(expr, ctx);
    if matches!(ev, EvalValue::Missing) {
        return None;
    }
    Some(ev)
}

#[inline]
pub(crate) fn eval_opt_arg_scalar(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Option<CellValue> {
    eval_opt_arg(arg, ctx).map(|ev| eval_value_to_scalar(ev, ctx))
}

#[inline]
pub(crate) fn is_open_ended_col_area(area: &SheetArea) -> bool {
    (area.min_row == 0 && area.max_row == MAX_ROWS - 1)
        || (area.max_row == MAX_ROWS - 1
            && ((area.max_row - area.min_row + 1) as usize) > MAX_ARRAY_CELLS)
}

#[inline]
pub(crate) fn is_open_ended_row_area(area: &SheetArea) -> bool {
    (area.min_col == 0 && area.max_col == MAX_COLS - 1)
        || (area.max_col == MAX_COLS - 1 && (area.max_col - area.min_col + 1) > 1024)
}

pub fn clipped_area_bounds(area: &SheetArea, wb: &Workbook) -> (u32, u32, u16, u16) {
    let s_idx = area.sheet_indices[0];
    let used = wb.sheet_by_index(s_idx).used_range();

    let is_full_col = is_open_ended_col_area(area);
    let is_full_row = is_open_ended_row_area(area);

    let (r0, r1) = if is_full_col {
        match used {
            Some((_, (ur1, _))) => (area.min_row, ur1.max(area.min_row)),
            None => (area.min_row, area.min_row),
        }
    } else {
        (area.min_row, area.max_row)
    };

    let (c0, c1) = if is_full_row {
        match used {
            Some((_, (_, uc1))) => (area.min_col, uc1.max(area.min_col)),
            None => (area.min_col, area.min_col),
        }
    } else {
        (area.min_col, area.max_col)
    };

    (r0, r1, c0, c1)
}

pub fn materialize_sheet_area_bounds(
    s_idx: usize,
    r0: u32,
    r1: u32,
    c0: u16,
    c1: u16,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<CellValue>>, ExcelError> {
    let ws = ctx.wb.sheet_by_index(s_idx);
    let rows = (r1 - r0 + 1) as usize;
    let cols = (c1 - c0 + 1) as usize;
    if (rows as u64) * (cols as u64) > MAX_ARRAY_CELLS as u64 {
        return Err(ExcelError::Num);
    }

    let mut grid = vec![vec![CellValue::Empty; cols]; rows];
    ctx.check_area_self_cycle(s_idx, r0, r1, c0, c1);
    let self_hit = ctx
        .self_cycle_tracker
        .as_ref()
        .and_then(|(ts, tc, _)| (ctx.override_cell.is_none() && *ts == s_idx).then_some(*tc));
    let _ = ws.visit_range_non_empty(r0, r1, c0, c1, |coord, rec| {
        if self_hit == Some(coord) {
            return ControlFlow::<()>::Continue(());
        }
        let dr = (coord.row - r0) as usize;
        let dc = (coord.col - c0) as usize;
        grid[dr][dc] = ctx.wb.resolve_value(&rec.value);
        ControlFlow::<()>::Continue(())
    });
    if let Some((os, oc, ref ov)) = ctx.override_cell {
        if os == s_idx && oc.row >= r0 && oc.row <= r1 && oc.col >= c0 && oc.col <= c1 {
            grid[(oc.row - r0) as usize][(oc.col - c0) as usize] = ov.clone();
        }
    }
    Ok(grid)
}

pub fn materialize_sheet_area(
    area: &SheetArea,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<CellValue>>, ExcelError> {
    if area.sheet_indices.is_empty() {
        let rows = (area.max_row - area.min_row + 1) as u64;
        let cols = (area.max_col - area.min_col + 1) as u64;
        if rows.saturating_mul(cols) > MAX_ARRAY_CELLS as u64 {
            return Err(ExcelError::Num);
        }
        return Ok(vec![
            vec![CellValue::Error(ExcelError::Ref); cols as usize];
            rows as usize
        ]);
    }
    if area.sheet_indices.len() != 1 {
        return Err(ExcelError::Ref);
    }
    let s_idx = area.sheet_indices[0];
    let (r0, r1, c0, c1) = clipped_area_bounds(area, ctx.wb);
    materialize_sheet_area_bounds(s_idx, r0, r1, c0, c1, ctx)
}

pub fn eval_to_array_grid(
    val: EvalValue,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<CellValue>>, ExcelError> {
    match val {
        EvalValue::Missing => Ok(vec![vec![CellValue::Empty]]),
        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
        EvalValue::Scalar(v) => Ok(vec![vec![v]]),
        EvalValue::Lambda(_) => Err(ExcelError::Value),
        EvalValue::RefArray { rows, cols, items } => {
            if rows == 0 || cols == 0 {
                Err(ExcelError::Value)
            } else {
                Ok(ref_array_to_error_grid(rows, cols, &items))
            }
        }
        EvalValue::Array(rows) => {
            if rows.is_empty() || rows[0].is_empty() {
                Err(ExcelError::Value)
            } else {
                Ok(rows)
            }
        }
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return Err(ExcelError::Ref);
            }
            if r.areas.len() != 1 {
                return Err(ExcelError::Value);
            }
            let area = &r.areas[0];
            if area.sheet_indices.is_empty() {
                if area.min_row == area.max_row && area.min_col == area.max_col {
                    return Err(ExcelError::Ref);
                }
                return materialize_sheet_area(area, ctx);
            }
            if area.min_row == area.max_row && area.min_col == area.max_col {
                return Ok(vec![vec![ctx.get_cell_value(
                    area.sheet_indices[0],
                    area.min_row,
                    area.min_col,
                )]]);
            }
            materialize_sheet_area(area, ctx)
        }
    }
}

fn eval_to_scalar_or_array(
    val: EvalValue,
    ctx: &EvalContext<'_>,
) -> Result<ScalarOrArray, ExcelError> {
    match val {
        EvalValue::Missing => Ok(ScalarOrArray::Scalar(CellValue::Empty)),
        EvalValue::Scalar(v) => Ok(ScalarOrArray::Scalar(v)),
        EvalValue::Lambda(_) => Err(ExcelError::Value),
        EvalValue::RefArray { rows, cols, items } => {
            if rows == 0 || cols == 0 {
                Err(ExcelError::Value)
            } else {
                Ok(ScalarOrArray::Array(ref_array_to_error_grid(
                    rows, cols, &items,
                )))
            }
        }
        EvalValue::Array(rows) => {
            if rows.is_empty() || rows[0].is_empty() {
                Err(ExcelError::Value)
            } else {
                Ok(ScalarOrArray::Array(rows))
            }
        }
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return Err(ExcelError::Ref);
            }
            if r.areas.len() != 1 {
                return Err(ExcelError::Value);
            }
            let area = &r.areas[0];
            if area.sheet_indices.is_empty() {
                if area.min_row == area.max_row && area.min_col == area.max_col {
                    return Ok(ScalarOrArray::Scalar(CellValue::Error(ExcelError::Ref)));
                }
                return Ok(ScalarOrArray::Array(materialize_sheet_area(area, ctx)?));
            }
            if area.min_row == area.max_row && area.min_col == area.max_col {
                return Ok(ScalarOrArray::Scalar(ctx.get_cell_value(
                    area.sheet_indices[0],
                    area.min_row,
                    area.min_col,
                )));
            }
            Ok(ScalarOrArray::Array(materialize_sheet_area(area, ctx)?))
        }
    }
}

fn eval_unary_cell(op: UnaryOp, val: &CellValue, date_1904: bool) -> CellValue {
    match coerce_to_number_in_epoch(val, date_1904) {
        Ok(n) => {
            let res = match op {
                UnaryOp::Plus => n,
                UnaryOp::Minus => super::excel_formula_xll_calc::excel_unary_negate_f64(n),
                UnaryOp::ImplicitIntersect => return CellValue::Error(ExcelError::Value),
            };
            CellValue::Number(if res == 0.0 { 0.0 } else { res })
        }
        Err(e) => CellValue::Error(e),
    }
}

fn eval_percent_cell(val: &CellValue, date_1904: bool) -> CellValue {
    match coerce_to_number_in_epoch(val, date_1904) {
        Ok(n) => match super::excel_formula_xll_calc::excel_div_f64(n, 100.0) {
            Ok(res) => CellValue::Number(res),
            Err(e) => CellValue::Error(map_calc_err(e)),
        },
        Err(e) => CellValue::Error(e),
    }
}

fn eval_binary_checked_with_final(
    op: BinaryOp,
    lhs: &CellValue,
    rhs: &CellValue,
    is_final_op: bool,
    date_1904: bool,
) -> CellValue {
    if let CellValue::Error(e) = lhs {
        return CellValue::Error(*e);
    }
    // P74-T09: Excel evaluates arithmetic coercion left-to-right across scalars, cell references,
    // and broadcast arrays (`=A1+A11` with `A1="text"`, `A11=#DIV/0!` -> `#VALUE!`, not `#DIV/0!`).
    if matches!(
        op,
        BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div | BinaryOp::Power
    ) {
        if let Err(e) = coerce_to_number_in_epoch(lhs, date_1904) {
            return CellValue::Error(e);
        }
    }
    if let CellValue::Error(e) = rhs {
        return CellValue::Error(*e);
    }
    eval_binary_with_final(op, lhs, rhs, is_final_op, date_1904)
}

fn eval_binary_broadcast_with_final(
    op: BinaryOp,
    lhs: ScalarOrArray,
    rhs: ScalarOrArray,
    is_final_op: bool,
    date_1904: bool,
) -> EvalValue {
    match (lhs, rhs) {
        (ScalarOrArray::Scalar(l), ScalarOrArray::Scalar(r)) => EvalValue::Scalar(
            eval_binary_checked_with_final(op, &l, &r, is_final_op, date_1904),
        ),
        (ScalarOrArray::Scalar(l), ScalarOrArray::Array(r_rows)) => {
            let out = r_rows
                .into_iter()
                .map(|row| {
                    row.iter()
                        .map(|r| eval_binary_checked_with_final(op, &l, r, is_final_op, date_1904))
                        .collect()
                })
                .collect();
            EvalValue::Array(out)
        }
        (ScalarOrArray::Array(l_rows), ScalarOrArray::Scalar(r)) => {
            let out = l_rows
                .into_iter()
                .map(|row| {
                    row.iter()
                        .map(|l| eval_binary_checked_with_final(op, l, &r, is_final_op, date_1904))
                        .collect()
                })
                .collect();
            EvalValue::Array(out)
        }
        (ScalarOrArray::Array(l_rows), ScalarOrArray::Array(r_rows)) => {
            let r1 = l_rows.len();
            let c1 = l_rows.first().map_or(0, Vec::len);
            let r2 = r_rows.len();
            let c2 = r_rows.first().map_or(0, Vec::len);
            if r1 == 0 || c1 == 0 || r2 == 0 || c2 == 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            let out_r = r1.max(r2);
            let out_c = c1.max(c2);
            if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
            }

            let mut out = Vec::with_capacity(out_r);
            for r in 0..out_r {
                let mut row_out = Vec::with_capacity(out_c);
                for c in 0..out_c {
                    let lv = broadcast_grid_cell(&l_rows, r, c);
                    let rv = broadcast_grid_cell(&r_rows, r, c);
                    row_out.push(eval_binary_checked_with_final(
                        op,
                        lv,
                        rv,
                        is_final_op,
                        date_1904,
                    ));
                }
                out.push(row_out);
            }
            EvalValue::Array(out)
        }
    }
}

const NA_BROADCAST_CELL: CellValue = CellValue::Error(ExcelError::Na);

#[inline]
pub(crate) fn broadcast_grid_cell(grid: &[Vec<CellValue>], r: usize, c: usize) -> &CellValue {
    let gr = grid.len();
    let gc = grid.first().map_or(0, Vec::len);
    let ri = if gr == 1 {
        0
    } else if r < gr {
        r
    } else {
        return &NA_BROADCAST_CELL;
    };
    let ci = if gc == 1 {
        0
    } else if c < gc {
        c
    } else {
        return &NA_BROADCAST_CELL;
    };
    &grid[ri][ci]
}

fn ref_to_scalar(r: &RefValue, ctx: &EvalContext<'_>) -> CellValue {
    if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
        return CellValue::Error(ExcelError::Ref);
    }
    if r.areas.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let area = &r.areas[0];
    if area.sheet_indices.is_empty() {
        return if area.min_row == area.max_row && area.min_col == area.max_col {
            CellValue::Error(ExcelError::Ref)
        } else {
            CellValue::Error(ExcelError::Value)
        };
    }
    let s_idx = area.sheet_indices[0];
    if area.min_row == area.max_row && area.min_col == area.max_col {
        return ctx.get_cell_value(s_idx, area.min_row, area.min_col);
    }
    if s_idx == ctx.origin_sheet_idx {
        if area.min_col == area.max_col
            && ctx.origin_coord.row >= area.min_row
            && ctx.origin_coord.row <= area.max_row
        {
            return ctx.get_cell_value(s_idx, ctx.origin_coord.row, area.min_col);
        }
        if area.min_row == area.max_row
            && ctx.origin_coord.col >= area.min_col
            && ctx.origin_coord.col <= area.max_col
        {
            return ctx.get_cell_value(s_idx, area.min_row, ctx.origin_coord.col);
        }
    }
    CellValue::Error(ExcelError::Value)
}

fn eval_external_range_grid(
    workbook: &str,
    sheet: &str,
    r0: u32,
    r1: u32,
    c0: u16,
    c1: u16,
    ctx: &EvalContext<'_>,
) -> EvalValue {
    let rows = (r1 - r0 + 1) as usize;
    let cols = (c1 - c0 + 1) as usize;
    if (rows as u64) * (cols as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut grid = Vec::with_capacity(rows);
    for r in r0..=r1 {
        let mut row_vec = Vec::with_capacity(cols);
        for c in c0..=c1 {
            match ctx
                .wb
                .lookup_external_cell(workbook, sheet, CellCoord { row: r, col: c })
            {
                Ok(v) => row_vec.push(v),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            }
        }
        grid.push(row_vec);
    }
    if rows == 1 && cols == 1 {
        let cell = grid
            .into_iter()
            .next()
            .and_then(|r| r.into_iter().next())
            .unwrap_or(CellValue::Empty);
        EvalValue::Scalar(cell)
    } else {
        EvalValue::Array(grid)
    }
}

fn resolve_sheet_indices(target: &SheetRefTarget, ctx: &EvalContext<'_>) -> Option<Vec<usize>> {
    match target {
        SheetRefTarget::Current => Some(vec![ctx.origin_sheet_idx]),
        SheetRefTarget::Sheet(name) => ctx.wb.sheet_index(name).map(|idx| vec![idx]),
        SheetRefTarget::SheetRange(a, b) => {
            let ia = ctx.wb.sheet_index(a)?;
            let ib = ctx.wb.sheet_index(b)?;
            let (lo, hi) = if ia <= ib { (ia, ib) } else { (ib, ia) };
            Some((lo..=hi).collect())
        }
        SheetRefTarget::External { .. } => None,
    }
}

/// Resolves an `Expr::StructuredRef` to a concrete single-sheet `SheetArea`.
pub(crate) fn resolve_structured_ref_area(
    sheet: &SheetRefTarget,
    table: Option<&str>,
    spec: &StructuredRefSpec,
    origin_sheet_idx: usize,
    origin_coord: Option<CellCoord>,
    wb: &Workbook,
) -> Result<SheetArea, ExcelError> {
    let (t_sheet_idx, tbl) = match table {
        Some(tname) => {
            let Some((si, tbl)) = wb.find_table_by_name(tname) else {
                return Err(ExcelError::Name);
            };
            match sheet {
                SheetRefTarget::Current => {}
                SheetRefTarget::Sheet(s) => {
                    // P50-T02: Excel 16 resolves named tables workbook-globally when the
                    // qualifying sheet exists (even if the table lives on another sheet);
                    // only a nonexistent sheet returns `#REF!`.
                    if wb.sheet_index(s).is_none() {
                        return Err(ExcelError::Ref);
                    }
                }
                SheetRefTarget::SheetRange(_, _) => {
                    return Err(ExcelError::Name);
                }
                SheetRefTarget::External { .. } => {
                    return Err(ExcelError::Ref);
                }
            }
            (si, tbl)
        }
        None => {
            if !matches!(sheet, SheetRefTarget::Current) {
                return Err(ExcelError::Ref);
            }
            let coord = origin_coord.ok_or(ExcelError::Ref)?;
            let tbl = wb
                .sheet_by_index(origin_sheet_idx)
                .table_at(coord.row, coord.col)
                .ok_or(ExcelError::Ref)?;
            (origin_sheet_idx, tbl)
        }
    };

    let (min_row, max_row) = if spec.sections.contains(&StructuredRefSection::ThisRow) {
        let coord = origin_coord.ok_or(ExcelError::Value)?;
        if t_sheet_idx != origin_sheet_idx {
            return Err(ExcelError::Value);
        }
        let (d0, d1) = tbl.data_row_range().ok_or(ExcelError::Value)?;
        if coord.row < d0 || coord.row > d1 {
            return Err(ExcelError::Value);
        }
        (coord.row, coord.row)
    } else {
        match spec.sections.as_slice() {
            [StructuredRefSection::All] => (tbl.range.0.row, tbl.range.1.row),
            [StructuredRefSection::Data] => tbl.data_row_range().ok_or(ExcelError::Ref)?,
            [StructuredRefSection::Headers] => {
                let hr = tbl.header_row().ok_or(ExcelError::Ref)?;
                (hr, hr)
            }
            [StructuredRefSection::Totals] => {
                let tr = tbl.totals_row().ok_or(ExcelError::Ref)?;
                (tr, tr)
            }
            [StructuredRefSection::Headers, StructuredRefSection::Data]
            | [StructuredRefSection::Data, StructuredRefSection::Headers] => {
                let hr = tbl.header_row().ok_or(ExcelError::Ref)?;
                let max_r = tbl.data_row_range().map_or(hr, |(_, d1)| d1);
                (hr, max_r)
            }
            [StructuredRefSection::Data, StructuredRefSection::Totals]
            | [StructuredRefSection::Totals, StructuredRefSection::Data] => {
                let tr = tbl.totals_row().ok_or(ExcelError::Ref)?;
                let min_r = tbl.data_row_range().map_or(tr, |(d0, _)| d0);
                (min_r, tr)
            }
            _ => return Err(ExcelError::Ref),
        }
    };

    let (min_col, max_col) = match (&spec.col_start, &spec.col_end) {
        (None, None) => (tbl.range.0.col, tbl.range.1.col),
        (Some(c1), None) => {
            let idx = tbl.column_index(c1).ok_or(ExcelError::Ref)?;
            let col = tbl.range.0.col + idx as u16;
            (col, col)
        }
        (Some(c1), Some(c2)) => {
            let i1 = tbl.column_index(c1).ok_or(ExcelError::Ref)?;
            let i2 = tbl.column_index(c2).ok_or(ExcelError::Ref)?;
            let lo = tbl.range.0.col + i1.min(i2) as u16;
            let hi = tbl.range.0.col + i1.max(i2) as u16;
            (lo, hi)
        }
        (None, Some(_)) => return Err(ExcelError::Ref),
    };

    Ok(SheetArea {
        sheet_indices: vec![t_sheet_idx],
        missing_sheet_key: None,
        min_row,
        max_row,
        min_col,
        max_col,
    })
}

fn eval_structured_ref(
    sheet: &SheetRefTarget,
    table: Option<&str>,
    spec: &StructuredRefSpec,
    ctx: &EvalContext<'_>,
) -> EvalValue {
    match resolve_structured_ref_area(
        sheet,
        table,
        spec,
        ctx.origin_sheet_idx,
        Some(ctx.origin_coord),
        ctx.wb,
    ) {
        Ok(area) => EvalValue::Ref(RefValue { areas: vec![area] }),
        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
    }
}

fn map_calc_err(e: super::excel_formula_xll_calc::CalcError) -> ExcelError {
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

fn eval_binary_with_final(
    op: BinaryOp,
    lhs: &CellValue,
    rhs: &CellValue,
    is_final_op: bool,
    date_1904: bool,
) -> CellValue {
    match op {
        BinaryOp::Concat => match (coerce_to_text(lhs), coerce_to_text(rhs)) {
            (Ok(a), Ok(b)) => {
                let mut units = super::excel_formula_xll_calc::excel_str_to_utf16(&a);
                units.extend(super::excel_formula_xll_calc::excel_str_to_utf16(&b));
                if units.len() > 32_767 {
                    units.truncate(32_767);
                }
                CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&units))
            }
            (Err(e), _) | (_, Err(e)) => CellValue::Error(e),
        },
        BinaryOp::Eq | BinaryOp::Ne | BinaryOp::Lt | BinaryOp::Le | BinaryOp::Gt | BinaryOp::Ge => {
            match excel_compare(lhs, rhs) {
                Ok(ord) => {
                    let b = match op {
                        BinaryOp::Eq => ord == Ordering::Equal,
                        BinaryOp::Ne => ord != Ordering::Equal,
                        BinaryOp::Lt => ord == Ordering::Less,
                        BinaryOp::Le => ord != Ordering::Greater,
                        BinaryOp::Gt => ord == Ordering::Greater,
                        BinaryOp::Ge => ord != Ordering::Less,
                        BinaryOp::Concat
                        | BinaryOp::Add
                        | BinaryOp::Sub
                        | BinaryOp::Mul
                        | BinaryOp::Div
                        | BinaryOp::Power => return CellValue::Error(ExcelError::Value),
                    };
                    CellValue::Bool(b)
                }
                Err(e) => CellValue::Error(e),
            }
        }
        BinaryOp::Add | BinaryOp::Sub | BinaryOp::Mul | BinaryOp::Div | BinaryOp::Power => {
            let a = match coerce_to_number_in_epoch(lhs, date_1904) {
                Ok(v) => v,
                Err(e) => return CellValue::Error(e),
            };
            let b = match coerce_to_number_in_epoch(rhs, date_1904) {
                Ok(v) => v,
                Err(e) => return CellValue::Error(e),
            };
            let res = match op {
                BinaryOp::Add => {
                    match super::excel_formula_xll_calc::excel_add_sub_kb78113(
                        a,
                        b,
                        false,
                        is_final_op,
                    ) {
                        Ok(v) => v,
                        Err(e) => return CellValue::Error(map_calc_err(e)),
                    }
                }
                BinaryOp::Sub => {
                    match super::excel_formula_xll_calc::excel_add_sub_kb78113(
                        a,
                        b,
                        true,
                        is_final_op,
                    ) {
                        Ok(v) => v,
                        Err(e) => return CellValue::Error(map_calc_err(e)),
                    }
                }
                BinaryOp::Mul => match super::excel_formula_xll_calc::excel_mul_f64(a, b) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(map_calc_err(e)),
                },
                BinaryOp::Div => match super::excel_formula_xll_calc::excel_div_f64(a, b) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(map_calc_err(e)),
                },
                BinaryOp::Power => {
                    return match super::excel_formula_xll_calc::excel_power(a, b) {
                        Ok(v) => CellValue::Number(v),
                        Err(e) => CellValue::Error(map_calc_err(e)),
                    };
                }
                BinaryOp::Concat
                | BinaryOp::Eq
                | BinaryOp::Ne
                | BinaryOp::Lt
                | BinaryOp::Le
                | BinaryOp::Gt
                | BinaryOp::Ge => return CellValue::Error(ExcelError::Value),
            };
            if !res.is_finite() {
                CellValue::Error(ExcelError::Num)
            } else {
                CellValue::Number(if res == 0.0 { 0.0 } else { res })
            }
        }
    }
}

pub fn coerce_to_number(v: &CellValue) -> Result<f64, ExcelError> {
    coerce_to_number_in_epoch(v, false)
}

pub fn coerce_to_number_in_epoch(v: &CellValue, date_1904: bool) -> Result<f64, ExcelError> {
    match v {
        CellValue::Empty => Ok(0.0),
        CellValue::Number(n) => Ok(if *n == 0.0 { 0.0 } else { *n }),
        CellValue::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
        CellValue::Text(s) => {
            if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(s) {
                Ok(if n == 0.0 { 0.0 } else { n })
            } else if let Some((full, _, _)) =
                super::functions_db_info::parse_datetime_text_f64(s, date_1904)?
            {
                Ok(if full == 0.0 { 0.0 } else { full })
            } else {
                Err(ExcelError::Value)
            }
        }
        CellValue::Error(e) => Err(*e),
    }
}

pub fn coerce_to_bool(v: &CellValue) -> Result<bool, ExcelError> {
    match v {
        CellValue::Empty => Ok(false),
        CellValue::Bool(b) => Ok(*b),
        CellValue::Number(n) => Ok(*n != 0.0),
        CellValue::Text(s) => {
            // Exact EXCEL.EXE `0x00b1ffb4`: no whitespace trimming for logical text coercion.
            if s.eq_ignore_ascii_case("TRUE") {
                Ok(true)
            } else if s.eq_ignore_ascii_case("FALSE") {
                Ok(false)
            } else {
                Err(ExcelError::Value)
            }
        }
        CellValue::Error(e) => Err(*e),
    }
}

pub fn coerce_to_text(v: &CellValue) -> Result<String, ExcelError> {
    match v {
        CellValue::Empty => Ok(String::new()),
        CellValue::Text(s) => Ok(s.clone()),
        CellValue::Number(n) => {
            Ok(super::excel_formula_xll_calc::excel_format_number_to_text_15(*n))
        }
        CellValue::Bool(b) => Ok(format_bool(*b).to_string()),
        CellValue::Error(e) => Err(*e),
    }
}

pub fn excel_compare(lhs: &CellValue, rhs: &CellValue) -> Result<Ordering, ExcelError> {
    match (lhs, rhs) {
        (CellValue::Error(e), _) | (_, CellValue::Error(e)) => Err(*e),
        (CellValue::Empty, CellValue::Empty) => Ok(Ordering::Equal),
        (CellValue::Empty, CellValue::Number(n)) => {
            Ok(0.0f64.partial_cmp(n).unwrap_or(Ordering::Equal))
        }
        (CellValue::Empty, CellValue::Text(s)) => Ok("".cmp(s.as_str())),
        (CellValue::Empty, CellValue::Bool(b)) => Ok(false.cmp(b)),
        (CellValue::Number(n), CellValue::Empty) => {
            Ok(n.partial_cmp(&0.0).unwrap_or(Ordering::Equal))
        }
        (CellValue::Text(s), CellValue::Empty) => Ok(s.as_str().cmp("")),
        (CellValue::Bool(b), CellValue::Empty) => Ok(b.cmp(&false)),
        (CellValue::Number(a), CellValue::Number(b)) => {
            Ok(super::excel_formula_xll_calc::excel_compare_f64(*a, *b))
        }
        (CellValue::Text(a), CellValue::Text(b)) => {
            Ok(super::excel_formula_xll_calc::excel_compare_text_ci_excel_order(a, b))
        }
        (CellValue::Bool(a), CellValue::Bool(b)) => Ok(a.cmp(b)),
        (a, b) => Ok(type_rank(a).cmp(&type_rank(b))),
    }
}

fn type_rank(v: &CellValue) -> u8 {
    match v {
        CellValue::Number(_) => 0,
        CellValue::Text(_) => 1,
        CellValue::Bool(_) => 2,
        CellValue::Empty | CellValue::Error(_) => 3,
    }
}

// ============================================================================
// Auditing Step Evaluator & Defined Name Live Preview
// ============================================================================

const MAX_EVAL_STEPS: usize = 256;

#[derive(Debug, Clone)]
enum StepTree {
    Evaluated { id: usize, val: EvalValue },
    Node { id: usize, kind: StepKind },
}

#[derive(Debug, Clone)]
enum StepKind {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ExcelError),
    Name(String),
    ScopedName {
        sheet: SheetRefTarget,
        name: String,
    },
    ArrayLit(Vec<Vec<StepTree>>),
    CellRef {
        sheet: SheetRefTarget,
        coord: RefCoord,
    },
    RangeRef {
        sheet: SheetRefTarget,
        start: RefCoord,
        end: RefCoord,
    },
    ColRange {
        sheet: SheetRefTarget,
        start_col: u16,
        end_col: u16,
        abs_start: bool,
        abs_end: bool,
    },
    RowRange {
        sheet: SheetRefTarget,
        start_row: u32,
        end_row: u32,
        abs_start: bool,
        abs_end: bool,
    },
    R1C1Ref {
        sheet: SheetRefTarget,
        coord: R1C1Coord,
    },
    R1C1Range {
        sheet: SheetRefTarget,
        start: R1C1Coord,
        end: R1C1Coord,
    },
    R1C1ColRange {
        sheet: SheetRefTarget,
        start: R1C1Axis,
        end: R1C1Axis,
    },
    R1C1RowRange {
        sheet: SheetRefTarget,
        start: R1C1Axis,
        end: R1C1Axis,
    },
    StructuredRef {
        sheet: SheetRefTarget,
        table: Option<String>,
        spec: StructuredRefSpec,
    },
    Unary {
        op: UnaryOp,
        expr: Box<StepTree>,
    },
    Postfix {
        op: PostfixOp,
        expr: Box<StepTree>,
    },
    Binary {
        op: BinaryOp,
        left: Box<StepTree>,
        right: Box<StepTree>,
    },
    Intersect(Box<StepTree>, Box<StepTree>),
    Range(Box<StepTree>, Box<StepTree>),
    Union(Vec<StepTree>),
    Call {
        name: String,
        args: Vec<Option<StepTree>>,
    },
    DynamicCall {
        callee: Box<StepTree>,
        args: Vec<Option<StepTree>>,
    },
}

impl StepTree {
    fn id(&self) -> usize {
        match self {
            StepTree::Evaluated { id, .. } | StepTree::Node { id, .. } => *id,
        }
    }
}

fn build_step_tree(expr: &Expr, next_id: &mut usize) -> StepTree {
    let id = *next_id;
    *next_id += 1;
    let kind = match expr {
        Expr::Number(n) => StepKind::Number(*n),
        Expr::Text(s) => StepKind::Text(s.clone()),
        Expr::Bool(b) => StepKind::Bool(*b),
        Expr::Error(e) => StepKind::Error(*e),
        Expr::Name(n) => StepKind::Name(n.clone()),
        Expr::ScopedName { sheet, name } => StepKind::ScopedName {
            sheet: sheet.clone(),
            name: name.clone(),
        },
        Expr::ArrayLit(rows) => StepKind::ArrayLit(
            rows.iter()
                .map(|r| r.iter().map(|e| build_step_tree(e, next_id)).collect())
                .collect(),
        ),
        Expr::CellRef { sheet, coord } => StepKind::CellRef {
            sheet: sheet.clone(),
            coord: *coord,
        },
        Expr::RangeRef { sheet, start, end } => StepKind::RangeRef {
            sheet: sheet.clone(),
            start: *start,
            end: *end,
        },
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => StepKind::ColRange {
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
        } => StepKind::RowRange {
            sheet: sheet.clone(),
            start_row: *start_row,
            end_row: *end_row,
            abs_start: *abs_start,
            abs_end: *abs_end,
        },
        Expr::R1C1Ref { sheet, coord } => StepKind::R1C1Ref {
            sheet: sheet.clone(),
            coord: *coord,
        },
        Expr::R1C1Range { sheet, start, end } => StepKind::R1C1Range {
            sheet: sheet.clone(),
            start: *start,
            end: *end,
        },
        Expr::R1C1ColRange { sheet, start, end } => StepKind::R1C1ColRange {
            sheet: sheet.clone(),
            start: *start,
            end: *end,
        },
        Expr::R1C1RowRange { sheet, start, end } => StepKind::R1C1RowRange {
            sheet: sheet.clone(),
            start: *start,
            end: *end,
        },
        Expr::StructuredRef { sheet, table, spec } => StepKind::StructuredRef {
            sheet: sheet.clone(),
            table: table.clone(),
            spec: spec.clone(),
        },
        Expr::Unary { op, expr } => StepKind::Unary {
            op: *op,
            expr: Box::new(build_step_tree(expr, next_id)),
        },
        Expr::Paren(inner) => return build_step_tree(inner, next_id),
        Expr::Postfix { op, expr } => StepKind::Postfix {
            op: *op,
            expr: Box::new(build_step_tree(expr, next_id)),
        },
        Expr::Binary { op, left, right } => StepKind::Binary {
            op: *op,
            left: Box::new(build_step_tree(left, next_id)),
            right: Box::new(build_step_tree(right, next_id)),
        },
        Expr::Intersect(l, r) => StepKind::Intersect(
            Box::new(build_step_tree(l, next_id)),
            Box::new(build_step_tree(r, next_id)),
        ),
        Expr::Range(l, r) => StepKind::Range(
            Box::new(build_step_tree(l, next_id)),
            Box::new(build_step_tree(r, next_id)),
        ),
        Expr::Union(items) => {
            StepKind::Union(items.iter().map(|e| build_step_tree(e, next_id)).collect())
        }
        Expr::Call { name, args } => StepKind::Call {
            name: name.clone(),
            args: args
                .iter()
                .map(|o| o.as_ref().map(|e| build_step_tree(e, next_id)))
                .collect(),
        },
        Expr::DynamicCall { callee, args } => StepKind::DynamicCall {
            callee: Box::new(build_step_tree(callee, next_id)),
            args: args
                .iter()
                .map(|o| o.as_ref().map(|e| build_step_tree(e, next_id)))
                .collect(),
        },
    };
    StepTree::Node { id, kind }
}

fn eval_sheet_area_ref(
    sheet: &SheetRefTarget,
    min_row: u32,
    max_row: u32,
    min_col: u16,
    max_col: u16,
    ctx: &EvalContext<'_>,
) -> EvalValue {
    let (sheet_indices, missing_sheet_key) = match resolve_sheet_indices(sheet, ctx) {
        Some(si) => (si, None),
        None => match sheet {
            SheetRefTarget::Sheet(s) => (Vec::new(), Some(s.to_lowercase())),
            SheetRefTarget::SheetRange(_, _) => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Name));
            }
            _ => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
        },
    };
    EvalValue::Ref(RefValue {
        areas: vec![SheetArea {
            sheet_indices,
            missing_sheet_key,
            min_row,
            max_row,
            min_col,
            max_col,
        }],
    })
}

fn step_tree_to_eval_expr(tree: &StepTree, extra_locals: &mut BTreeMap<String, EvalValue>) -> Expr {
    match tree {
        StepTree::Evaluated { id, val } => {
            let key = format!("\x01step_{id}");
            extra_locals.insert(key.clone(), val.clone());
            Expr::Name(key)
        }
        StepTree::Node { kind, .. } => match kind {
            StepKind::Number(n) => Expr::Number(*n),
            StepKind::Text(s) => Expr::Text(s.clone()),
            StepKind::Bool(b) => Expr::Bool(*b),
            StepKind::Error(e) => Expr::Error(*e),
            StepKind::Name(n) => Expr::Name(n.clone()),
            StepKind::ScopedName { sheet, name } => Expr::ScopedName {
                sheet: sheet.clone(),
                name: name.clone(),
            },
            StepKind::ArrayLit(rows) => Expr::ArrayLit(
                rows.iter()
                    .map(|r| {
                        r.iter()
                            .map(|t| step_tree_to_eval_expr(t, extra_locals))
                            .collect()
                    })
                    .collect(),
            ),
            StepKind::CellRef { sheet, coord } => Expr::CellRef {
                sheet: sheet.clone(),
                coord: *coord,
            },
            StepKind::RangeRef { sheet, start, end } => Expr::RangeRef {
                sheet: sheet.clone(),
                start: *start,
                end: *end,
            },
            StepKind::ColRange {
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
            StepKind::RowRange {
                sheet,
                start_row,
                end_row,
                abs_start,
                abs_end,
            } => Expr::RowRange {
                sheet: sheet.clone(),
                start_row: *start_row,
                end_row: *end_row,
                abs_start: *abs_start,
                abs_end: *abs_end,
            },
            StepKind::R1C1Ref { sheet, coord } => Expr::R1C1Ref {
                sheet: sheet.clone(),
                coord: *coord,
            },
            StepKind::R1C1Range { sheet, start, end } => Expr::R1C1Range {
                sheet: sheet.clone(),
                start: *start,
                end: *end,
            },
            StepKind::R1C1ColRange { sheet, start, end } => Expr::R1C1ColRange {
                sheet: sheet.clone(),
                start: *start,
                end: *end,
            },
            StepKind::R1C1RowRange { sheet, start, end } => Expr::R1C1RowRange {
                sheet: sheet.clone(),
                start: *start,
                end: *end,
            },
            StepKind::StructuredRef { sheet, table, spec } => Expr::StructuredRef {
                sheet: sheet.clone(),
                table: table.clone(),
                spec: spec.clone(),
            },
            StepKind::Unary { op, expr } => Expr::Unary {
                op: *op,
                expr: Box::new(step_tree_to_eval_expr(expr, extra_locals)),
            },
            StepKind::Postfix { op, expr } => Expr::Postfix {
                op: *op,
                expr: Box::new(step_tree_to_eval_expr(expr, extra_locals)),
            },
            StepKind::Binary { op, left, right } => Expr::Binary {
                op: *op,
                left: Box::new(step_tree_to_eval_expr(left, extra_locals)),
                right: Box::new(step_tree_to_eval_expr(right, extra_locals)),
            },
            StepKind::Intersect(l, r) => Expr::Intersect(
                Box::new(step_tree_to_eval_expr(l, extra_locals)),
                Box::new(step_tree_to_eval_expr(r, extra_locals)),
            ),
            StepKind::Range(l, r) => Expr::Range(
                Box::new(step_tree_to_eval_expr(l, extra_locals)),
                Box::new(step_tree_to_eval_expr(r, extra_locals)),
            ),
            StepKind::Union(items) => Expr::Union(
                items
                    .iter()
                    .map(|t| step_tree_to_eval_expr(t, extra_locals))
                    .collect(),
            ),
            StepKind::Call { name, args } => Expr::Call {
                name: name.clone(),
                args: args
                    .iter()
                    .map(|o| o.as_ref().map(|t| step_tree_to_eval_expr(t, extra_locals)))
                    .collect(),
            },
            StepKind::DynamicCall { callee, args } => Expr::DynamicCall {
                callee: Box::new(step_tree_to_eval_expr(callee, extra_locals)),
                args: args
                    .iter()
                    .map(|o| o.as_ref().map(|t| step_tree_to_eval_expr(t, extra_locals)))
                    .collect(),
            },
        },
    }
}

fn eval_step_tree(tree: &StepTree, ctx: &EvalContext<'_>) -> EvalValue {
    match tree {
        StepTree::Evaluated { val, .. } => val.clone(),
        StepTree::Node { kind, .. } => match kind {
            StepKind::Number(n) => EvalValue::Scalar(CellValue::Number(*n)),
            StepKind::Text(s) => EvalValue::Scalar(CellValue::Text(
                super::excel_formula_xll_calc::excel_escape_raw_str(s),
            )),
            StepKind::Bool(b) => EvalValue::Scalar(CellValue::Bool(*b)),
            StepKind::Error(e) => EvalValue::Scalar(CellValue::Error(*e)),
            StepKind::Name(ident) => {
                if let Some(val) = ctx.locals.get(&ident.to_lowercase()) {
                    return val.clone();
                }
                eval_defined_name(ident, None, ctx)
            }
            StepKind::ScopedName { sheet, name } => eval_scoped_name(sheet, name, ctx),
            StepKind::ArrayLit(rows) => {
                if rows.is_empty() || rows[0].is_empty() {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                let expected_cols = rows[0].len();
                let mut out = Vec::with_capacity(rows.len());
                for row in rows {
                    if row.len() != expected_cols {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    let mut out_row = Vec::with_capacity(expected_cols);
                    for elem in row {
                        let ev = eval_step_tree(elem, ctx);
                        out_row.push(eval_value_to_scalar(ev, ctx));
                    }
                    out.push(out_row);
                }
                EvalValue::Array(out)
            }
            StepKind::CellRef { sheet, coord } => {
                eval_sheet_area_ref(sheet, coord.row, coord.row, coord.col, coord.col, ctx)
            }
            StepKind::RangeRef { sheet, start, end } => eval_sheet_area_ref(
                sheet,
                start.row.min(end.row),
                start.row.max(end.row),
                start.col.min(end.col),
                start.col.max(end.col),
                ctx,
            ),
            StepKind::ColRange {
                sheet,
                start_col,
                end_col,
                abs_start,
                abs_end,
            } => {
                if matches!(sheet, SheetRefTarget::Current) && !*abs_start && !*abs_end {
                    let lhs_name = crate::grid::col_to_letters(*start_col).to_ascii_lowercase();
                    if ctx.locals.contains_key(&lhs_name) {
                        let rhs_name = crate::grid::col_to_letters(*end_col).to_ascii_lowercase();
                        let lv = eval_expr(&Expr::Name(lhs_name), ctx);
                        let rv = eval_expr(&Expr::Name(rhs_name), ctx);
                        return eval_range_vals(lv, rv);
                    }
                }
                eval_sheet_area_ref(
                    sheet,
                    0,
                    MAX_ROWS - 1,
                    (*start_col).min(*end_col),
                    (*start_col).max(*end_col),
                    ctx,
                )
            }
            StepKind::RowRange {
                sheet,
                start_row,
                end_row,
                ..
            } => eval_sheet_area_ref(
                sheet,
                (*start_row).min(*end_row),
                (*start_row).max(*end_row),
                0,
                MAX_COLS - 1,
                ctx,
            ),
            StepKind::R1C1Ref { sheet, coord } => {
                let (r, c) = coord.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
                eval_sheet_area_ref(sheet, r, r, c, c, ctx)
            }
            StepKind::R1C1Range { sheet, start, end } => {
                let (sr, sc) = start.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
                let (er, ec) = end.resolve(ctx.origin_coord.row, ctx.origin_coord.col);
                eval_sheet_area_ref(sheet, sr.min(er), sr.max(er), sc.min(ec), sc.max(ec), ctx)
            }
            StepKind::R1C1ColRange { sheet, start, end } => {
                let sc = start.resolve(ctx.origin_coord.col as u32, MAX_COLS as u32) as u16;
                let ec = end.resolve(ctx.origin_coord.col as u32, MAX_COLS as u32) as u16;
                eval_sheet_area_ref(sheet, 0, MAX_ROWS - 1, sc.min(ec), sc.max(ec), ctx)
            }
            StepKind::R1C1RowRange { sheet, start, end } => {
                let sr = start.resolve(ctx.origin_coord.row, MAX_ROWS);
                let er = end.resolve(ctx.origin_coord.row, MAX_ROWS);
                eval_sheet_area_ref(sheet, sr.min(er), sr.max(er), 0, MAX_COLS - 1, ctx)
            }
            StepKind::StructuredRef { sheet, table, spec } => {
                eval_structured_ref(sheet, table.as_deref(), spec, ctx)
            }
            StepKind::Unary { op, expr } => match op {
                UnaryOp::ImplicitIntersect => {
                    eval_implicit_intersect_val(eval_step_tree(expr, ctx), ctx)
                }
                UnaryOp::Plus => match eval_step_tree(expr, ctx) {
                    v @ (EvalValue::Ref(_) | EvalValue::RefArray { .. }) => {
                        match eval_to_scalar_or_array(v, ctx) {
                            Ok(ScalarOrArray::Scalar(s)) => EvalValue::Scalar(s),
                            Ok(ScalarOrArray::Array(a)) => EvalValue::Array(a),
                            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                        }
                    }
                    other => other,
                },
                UnaryOp::Minus => eval_unary_arith(UnaryOp::Minus, eval_step_tree(expr, ctx), ctx),
            },
            StepKind::Postfix { op, expr } => match op {
                PostfixOp::Percent => eval_percent_val(eval_step_tree(expr, ctx), ctx),
                PostfixOp::SpillRange => {
                    if let StepTree::Node {
                        kind:
                            StepKind::ColRange {
                                sheet: SheetRefTarget::Current,
                                start_col,
                                end_col,
                                abs_start: false,
                                abs_end: false,
                            },
                        ..
                    } = expr.as_ref()
                    {
                        let lhs_name = crate::grid::col_to_letters(*start_col).to_ascii_lowercase();
                        if ctx.locals.contains_key(&lhs_name) {
                            let rhs_name =
                                crate::grid::col_to_letters(*end_col).to_ascii_lowercase();
                            let lv = eval_expr(&Expr::Name(lhs_name), ctx);
                            let rv =
                                eval_spill_range_val(eval_expr(&Expr::Name(rhs_name), ctx), ctx);
                            return eval_range_vals(lv, rv);
                        }
                    }
                    eval_spill_range_val(eval_step_tree(expr, ctx), ctx)
                }
            },
            StepKind::Binary { op, left, right } => eval_binary_vals(
                *op,
                eval_step_tree(left, ctx),
                eval_step_tree(right, ctx),
                ctx,
            ),
            StepKind::Intersect(l, r) => {
                eval_intersect_vals(eval_step_tree(l, ctx), eval_step_tree(r, ctx))
            }
            StepKind::Range(l, r) => {
                eval_range_vals(eval_step_tree(l, ctx), eval_step_tree(r, ctx))
            }
            StepKind::Union(items) => eval_union_vals(items.iter().map(|t| eval_step_tree(t, ctx))),
            StepKind::Call { name, args } => {
                let mut extra_locals = BTreeMap::new();
                let expr_args: Vec<Option<Expr>> = args
                    .iter()
                    .map(|o| {
                        o.as_ref()
                            .map(|t| step_tree_to_eval_expr(t, &mut extra_locals))
                    })
                    .collect();
                if extra_locals.is_empty() {
                    eval_call_expr(name, &expr_args, ctx)
                } else {
                    let mut locals = ctx.locals.clone();
                    locals.extend(extra_locals);
                    let step_ctx = EvalContext {
                        wb: ctx.wb,
                        origin_sheet_idx: ctx.origin_sheet_idx,
                        origin_coord: ctx.origin_coord,
                        locals,
                        omitted_locals: ctx.omitted_locals.clone(),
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
                    eval_call_expr(name, &expr_args, &step_ctx)
                }
            }
            StepKind::DynamicCall { callee, args } => {
                let mut extra_locals = BTreeMap::new();
                let callee_expr = step_tree_to_eval_expr(callee, &mut extra_locals);
                let expr_args: Vec<Option<Expr>> = args
                    .iter()
                    .map(|o| {
                        o.as_ref()
                            .map(|t| step_tree_to_eval_expr(t, &mut extra_locals))
                    })
                    .collect();
                let mut locals = ctx.locals.clone();
                locals.extend(extra_locals);
                let step_ctx = EvalContext {
                    wb: ctx.wb,
                    origin_sheet_idx: ctx.origin_sheet_idx,
                    origin_coord: ctx.origin_coord,
                    locals,
                    omitted_locals: ctx.omitted_locals.clone(),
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
                match eval_expr(&callee_expr, &step_ctx) {
                    EvalValue::Lambda(lam) => invoke_lambda(&lam, &expr_args, &step_ctx),
                    EvalValue::Scalar(CellValue::Error(e)) => {
                        EvalValue::Scalar(CellValue::Error(e))
                    }
                    _ => EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
                }
            }
        },
    }
}

fn is_ref_preserving_arg(name: &str, idx: usize) -> bool {
    match name {
        // Functions whose Ref semantics differ from scalar literals on their ref arguments
        "ROW" | "COLUMN" | "ROWS" | "COLUMNS" | "ISFORMULA" | "ISBLANK" | "ISREF" | "HYPERLINK"
        | "ANCHORARRAY" | "FORMULATEXT" | "SHEET" | "SHEETS" | "PHONETIC" | "SUM" | "AVERAGE"
        | "COUNT" | "COUNTA" | "COUNTBLANK" | "MIN" | "MAX" | "ISNUMBER" | "ISTEXT"
        | "ISLOGICAL" | "ISNONTEXT" | "TYPE" | "N" | "PRODUCT" | "SUMSQ" | "AVEDEV" | "DEVSQ"
        | "GEOMEAN" | "HARMEAN" | "MEDIAN" | "MODE" | "MODE.SNGL" | "MODE.MULT" | "STDEV"
        | "STDEV.S" | "STDEV.P" | "STDEVP" | "STDEVA" | "STDEVPA" | "VAR" | "VAR.S" | "VAR.P"
        | "VARP" | "VARA" | "VARPA" | "AVERAGEA" | "MINA" | "MAXA" | "GCD" | "LCM"
        | "MULTINOMIAL" => true,
        "CELL" => idx == 1,
        "GETPIVOTDATA" => idx == 1,
        "OFFSET" | "INDEX" => idx == 0,
        "SUBTOTAL" => idx >= 1,
        "AGGREGATE" => idx >= 2,
        "SUMIF" | "AVERAGEIF" => idx == 0 || idx == 2,
        "COUNTIF" => idx == 0,
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => idx == 0 || idx % 2 == 1,
        "COUNTIFS" => idx.is_multiple_of(2),
        "DCOUNT" | "DCOUNTA" | "DSUM" | "DAVERAGE" | "DMIN" | "DMAX" | "DPRODUCT" | "DSTDEV"
        | "DSTDEVP" | "DVAR" | "DVARP" | "DGET" => idx == 0 || idx == 2,
        "XLOOKUP" | "XMATCH" | "LOOKUP" => idx == 1 || idx == 2,
        "VLOOKUP" | "HLOOKUP" | "MATCH" => idx == 1,
        _ => false,
    }
}

fn is_atomic_higher_order_call(name: &str) -> bool {
    matches!(
        name,
        "LET" | "LAMBDA" | "MAP" | "REDUCE" | "SCAN" | "BYROW" | "BYCOL" | "MAKEARRAY"
    )
}

fn eval_step_subtree(tree: &StepTree, ctx: &EvalContext<'_>, keep_ref: bool) -> EvalValue {
    let raw_val = eval_step_tree(tree, ctx);
    if keep_ref {
        return raw_val;
    }
    match raw_val {
        EvalValue::Ref(ref r) => {
            if r.areas.len() == 1
                && r.areas[0].sheet_indices.len() == 1
                && r.areas[0].min_row == r.areas[0].max_row
                && r.areas[0].min_col == r.areas[0].max_col
            {
                EvalValue::Scalar(ref_to_scalar(r, ctx))
            } else if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 {
                match materialize_sheet_area(&r.areas[0], ctx) {
                    Ok(rows) => EvalValue::Array(rows),
                    Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                }
            } else {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            }
        }
        other => other,
    }
}

/// Returns `(node_id, keep_ref_result)` for the next subexpression to evaluate.
fn next_reducible_node(
    tree: &StepTree,
    ctx: &EvalContext<'_>,
    in_ref_arg: bool,
    in_cell_ref_meta: bool,
    is_root: bool,
) -> Option<(usize, bool)> {
    match tree {
        StepTree::Evaluated { id, val } => {
            if !in_ref_arg && !in_cell_ref_meta && matches!(val, EvalValue::Ref(_)) {
                Some((*id, false))
            } else {
                None
            }
        }
        StepTree::Node { id, kind } => match kind {
            StepKind::Number(_)
            | StepKind::Text(_)
            | StepKind::Bool(_)
            | StepKind::Error(_)
            | StepKind::ArrayLit(_) => {
                if is_root {
                    Some((*id, false))
                } else {
                    None
                }
            }
            StepKind::CellRef { .. } | StepKind::R1C1Ref { .. } => {
                if in_cell_ref_meta {
                    None
                } else {
                    Some((*id, false))
                }
            }
            StepKind::RangeRef { .. }
            | StepKind::ColRange { .. }
            | StepKind::RowRange { .. }
            | StepKind::R1C1Range { .. }
            | StepKind::R1C1ColRange { .. }
            | StepKind::R1C1RowRange { .. }
            | StepKind::StructuredRef { .. } => {
                if in_ref_arg || in_cell_ref_meta {
                    None
                } else {
                    Some((*id, false))
                }
            }
            StepKind::Name(_) | StepKind::ScopedName { .. } => {
                Some((*id, in_ref_arg || in_cell_ref_meta))
            }
            StepKind::Unary { op, expr } => match op {
                UnaryOp::ImplicitIntersect => {
                    if let Some(found) = next_reducible_node(expr, ctx, true, true, false) {
                        return Some(found);
                    }
                    Some((*id, in_ref_arg || in_cell_ref_meta))
                }
                UnaryOp::Plus | UnaryOp::Minus => {
                    if let Some(found) = next_reducible_node(expr, ctx, false, false, false) {
                        return Some(found);
                    }
                    Some((*id, false))
                }
            },
            StepKind::Postfix { op, expr } => match op {
                PostfixOp::SpillRange => {
                    if in_ref_arg || in_cell_ref_meta {
                        None
                    } else {
                        if let Some(found) = next_reducible_node(expr, ctx, true, true, false) {
                            return Some(found);
                        }
                        Some((*id, false))
                    }
                }
                PostfixOp::Percent => {
                    if let Some(found) = next_reducible_node(expr, ctx, false, false, false) {
                        return Some(found);
                    }
                    Some((*id, false))
                }
            },
            StepKind::Binary { left, right, .. } => {
                if let Some(found) = next_reducible_node(left, ctx, false, false, false) {
                    return Some(found);
                }
                if let Some(found) = next_reducible_node(right, ctx, false, false, false) {
                    return Some(found);
                }
                Some((*id, false))
            }
            StepKind::Intersect(l, r) | StepKind::Range(l, r) => {
                if in_ref_arg || in_cell_ref_meta {
                    None
                } else {
                    if let Some(found) = next_reducible_node(l, ctx, true, true, false) {
                        return Some(found);
                    }
                    if let Some(found) = next_reducible_node(r, ctx, true, true, false) {
                        return Some(found);
                    }
                    Some((*id, in_ref_arg || in_cell_ref_meta))
                }
            }
            StepKind::Union(items) => {
                if in_ref_arg || in_cell_ref_meta {
                    None
                } else {
                    for item in items {
                        if let Some(found) = next_reducible_node(item, ctx, true, true, false) {
                            return Some(found);
                        }
                    }
                    Some((*id, in_ref_arg || in_cell_ref_meta))
                }
            }
            StepKind::DynamicCall { .. } => Some((*id, in_ref_arg || in_cell_ref_meta)),
            StepKind::Call { name, args } => {
                if is_atomic_higher_order_call(name) {
                    return Some((*id, in_ref_arg || in_cell_ref_meta));
                }
                if name == "IF" && args.len() >= 2 {
                    if let Some(cond) = args[0].as_ref() {
                        if let Some(found) = next_reducible_node(cond, ctx, false, false, false) {
                            return Some(found);
                        }
                        let cond_val = eval_value_to_scalar(eval_step_tree(cond, ctx), ctx);
                        if let Ok(branch_true) = coerce_to_bool(&cond_val) {
                            let target_branch = if branch_true {
                                args.get(1).and_then(|o| o.as_ref())
                            } else {
                                args.get(2).and_then(|o| o.as_ref())
                            };
                            if let Some(b_expr) = target_branch {
                                if let Some(found) = next_reducible_node(
                                    b_expr,
                                    ctx,
                                    in_ref_arg,
                                    in_cell_ref_meta,
                                    false,
                                ) {
                                    return Some(found);
                                }
                            }
                        }
                    }
                    return Some((*id, in_ref_arg || in_cell_ref_meta));
                }
                if (name == "IFERROR" || name == "IFNA") && args.len() == 2 {
                    if let Some(primary) = args[0].as_ref() {
                        if let Some(found) = next_reducible_node(primary, ctx, false, false, false)
                        {
                            return Some(found);
                        }
                        let p_val = eval_step_subtree(primary, ctx, false);
                        let is_err = match &p_val {
                            EvalValue::Scalar(CellValue::Error(e)) => {
                                name == "IFERROR" || *e == ExcelError::Na
                            }
                            EvalValue::Array(rows) => rows.iter().flatten().any(|cv| match cv {
                                CellValue::Error(e) => name == "IFERROR" || *e == ExcelError::Na,
                                _ => false,
                            }),
                            _ => false,
                        };
                        if is_err {
                            if let Some(fb) = args[1].as_ref() {
                                if let Some(found) = next_reducible_node(
                                    fb,
                                    ctx,
                                    in_ref_arg,
                                    in_cell_ref_meta,
                                    false,
                                ) {
                                    return Some(found);
                                }
                            }
                        }
                    }
                    return Some((*id, in_ref_arg || in_cell_ref_meta));
                }
                if name == "CHOOSE" && args.len() >= 2 {
                    if let Some(idx_node) = args[0].as_ref() {
                        if let Some(found) = next_reducible_node(idx_node, ctx, false, false, false)
                        {
                            return Some(found);
                        }
                        let idx_val = eval_value_to_scalar(eval_step_tree(idx_node, ctx), ctx);
                        if let Ok(n) = coerce_to_number_in_epoch(&idx_val, ctx.date_1904()) {
                            let k = n.trunc() as isize;
                            if k >= 1 && (k as usize) < args.len() {
                                if let Some(chosen) = args[k as usize].as_ref() {
                                    if let Some(found) = next_reducible_node(
                                        chosen,
                                        ctx,
                                        in_ref_arg,
                                        in_cell_ref_meta,
                                        false,
                                    ) {
                                        return Some(found);
                                    }
                                }
                            }
                        }
                    }
                    return Some((*id, in_ref_arg || in_cell_ref_meta));
                }
                for (idx, arg_opt) in args.iter().enumerate() {
                    if let Some(arg) = arg_opt.as_ref() {
                        let ref_arg = if name == "OFFSET" { idx == 0 } else { true };
                        let meta = is_ref_preserving_arg(name, idx);
                        if let Some(found) = next_reducible_node(arg, ctx, ref_arg, meta, false) {
                            return Some(found);
                        }
                    }
                }
                Some((*id, in_ref_arg || in_cell_ref_meta))
            }
        },
    }
}

fn find_step_subtree(tree: &StepTree, target_id: usize) -> Option<&StepTree> {
    if tree.id() == target_id {
        return Some(tree);
    }
    let StepTree::Node { kind, .. } = tree else {
        return None;
    };
    match kind {
        StepKind::Number(_)
        | StepKind::Text(_)
        | StepKind::Bool(_)
        | StepKind::Error(_)
        | StepKind::Name(_)
        | StepKind::ScopedName { .. }
        | StepKind::CellRef { .. }
        | StepKind::RangeRef { .. }
        | StepKind::ColRange { .. }
        | StepKind::RowRange { .. }
        | StepKind::R1C1Ref { .. }
        | StepKind::R1C1Range { .. }
        | StepKind::R1C1ColRange { .. }
        | StepKind::R1C1RowRange { .. }
        | StepKind::StructuredRef { .. } => None,
        StepKind::ArrayLit(rows) => rows
            .iter()
            .flatten()
            .find_map(|e| find_step_subtree(e, target_id)),
        StepKind::Unary { expr, .. } | StepKind::Postfix { expr, .. } => {
            find_step_subtree(expr, target_id)
        }
        StepKind::Binary { left, right, .. }
        | StepKind::Intersect(left, right)
        | StepKind::Range(left, right) => {
            find_step_subtree(left, target_id).or_else(|| find_step_subtree(right, target_id))
        }
        StepKind::Union(items) => items.iter().find_map(|e| find_step_subtree(e, target_id)),
        StepKind::Call { args, .. } => args
            .iter()
            .flatten()
            .find_map(|e| find_step_subtree(e, target_id)),
        StepKind::DynamicCall { callee, args } => {
            find_step_subtree(callee, target_id).or_else(|| {
                args.iter()
                    .flatten()
                    .find_map(|e| find_step_subtree(e, target_id))
            })
        }
    }
}

fn replace_step_subtree(tree: &mut StepTree, target_id: usize, val: EvalValue) -> bool {
    if tree.id() == target_id {
        *tree = StepTree::Evaluated { id: target_id, val };
        return true;
    }
    let StepTree::Node { kind, .. } = tree else {
        return false;
    };
    match kind {
        StepKind::Number(_)
        | StepKind::Text(_)
        | StepKind::Bool(_)
        | StepKind::Error(_)
        | StepKind::Name(_)
        | StepKind::ScopedName { .. }
        | StepKind::CellRef { .. }
        | StepKind::RangeRef { .. }
        | StepKind::ColRange { .. }
        | StepKind::RowRange { .. }
        | StepKind::R1C1Ref { .. }
        | StepKind::R1C1Range { .. }
        | StepKind::R1C1ColRange { .. }
        | StepKind::R1C1RowRange { .. }
        | StepKind::StructuredRef { .. } => false,
        StepKind::ArrayLit(rows) => rows
            .iter_mut()
            .flatten()
            .any(|e| replace_step_subtree(e, target_id, val.clone())),
        StepKind::Unary { expr, .. } | StepKind::Postfix { expr, .. } => {
            replace_step_subtree(expr, target_id, val)
        }
        StepKind::Binary { left, right, .. }
        | StepKind::Intersect(left, right)
        | StepKind::Range(left, right) => {
            replace_step_subtree(left, target_id, val.clone())
                || replace_step_subtree(right, target_id, val)
        }
        StepKind::Union(items) => items
            .iter_mut()
            .any(|e| replace_step_subtree(e, target_id, val.clone())),
        StepKind::Call { args, .. } => args
            .iter_mut()
            .flatten()
            .any(|e| replace_step_subtree(e, target_id, val.clone())),
        StepKind::DynamicCall { callee, args } => {
            replace_step_subtree(callee, target_id, val.clone())
                || args
                    .iter_mut()
                    .flatten()
                    .any(|e| replace_step_subtree(e, target_id, val.clone()))
        }
    }
}

fn needs_sheet_quoting(name: &str) -> bool {
    let Some(first) = name.chars().next() else {
        return true;
    };
    if first.is_ascii_digit() {
        return true;
    }
    if !name
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.')
    {
        return true;
    }
    super::parser::parse_a1_ref(name).is_some()
}

pub(crate) fn format_sheet_target_prefix(target: &SheetRefTarget) -> String {
    match target {
        SheetRefTarget::Current => String::new(),
        SheetRefTarget::Sheet(s) => {
            if needs_sheet_quoting(s) {
                format!("'{}'!", s.replace('\'', "''"))
            } else {
                format!("{s}!")
            }
        }
        SheetRefTarget::SheetRange(a, b) => {
            let joined = format!("{a}:{b}");
            if needs_sheet_quoting(a) || needs_sheet_quoting(b) {
                format!("'{}'!", joined.replace('\'', "''"))
            } else {
                format!("{joined}!")
            }
        }
        SheetRefTarget::External { workbook, sheet } => {
            format!("'[{workbook}]{}'!", sheet.replace('\'', "''"))
        }
    }
}

pub(crate) fn format_ref_coord_str(c: RefCoord) -> String {
    let cp = if c.abs_col { "$" } else { "" };
    let rp = if c.abs_row { "$" } else { "" };
    format!("{cp}{}{rp}{}", col_to_letters(c.col), c.row + 1)
}

pub(crate) fn format_r1c1_axis_str(tag: char, axis: R1C1Axis) -> String {
    match axis {
        R1C1Axis::Abs(idx) => format!("{tag}{}", idx + 1),
        R1C1Axis::Rel(0) => format!("{tag}"),
        R1C1Axis::Rel(delta) => format!("{tag}[{delta}]"),
    }
}

pub(crate) fn format_r1c1_coord_str(c: R1C1Coord) -> String {
    format!(
        "{}{}",
        format_r1c1_axis_str('R', c.row),
        format_r1c1_axis_str('C', c.col)
    )
}

fn format_cell_value_formula_lit(cv: &CellValue) -> String {
    match cv {
        CellValue::Empty => "0".to_string(),
        CellValue::Number(n) => format_general_number(*n),
        CellValue::Text(s) => format!("\"{}\"", s.replace('"', "\"\"")),
        CellValue::Bool(b) => format_bool(*b).to_string(),
        CellValue::Error(e) => e.as_str().to_string(),
    }
}

fn format_sheet_area_str(area: &SheetArea, wb: &Workbook, origin_sheet_idx: usize) -> String {
    let prefix = match area.sheet_indices.as_slice() {
        [idx] if *idx == origin_sheet_idx => String::new(),
        [idx] => format_sheet_target_prefix(&SheetRefTarget::Sheet(
            wb.sheet_by_index(*idx).name().to_string(),
        )),
        [first, .., last] => format_sheet_target_prefix(&SheetRefTarget::SheetRange(
            wb.sheet_by_index(*first).name().to_string(),
            wb.sheet_by_index(*last).name().to_string(),
        )),
        [] => return "#REF!".to_string(),
    };
    let tl = format!("{}{}", col_to_letters(area.min_col), area.min_row + 1);
    if area.min_row == area.max_row && area.min_col == area.max_col {
        format!("{prefix}{tl}")
    } else {
        let br = format!("{}{}", col_to_letters(area.max_col), area.max_row + 1);
        format!("{prefix}{tl}:{br}")
    }
}

fn format_eval_value_step(val: &EvalValue, wb: &Workbook, origin_sheet_idx: usize) -> String {
    match val {
        EvalValue::Scalar(cv) => format_cell_value_formula_lit(cv),
        EvalValue::Array(rows) => {
            if rows.len() == 1 && rows[0].len() == 1 {
                return format_cell_value_formula_lit(&rows[0][0]);
            }
            let mut out = String::from("{");
            let max_r = rows.len().min(4);
            for (r_i, row) in rows.iter().take(max_r).enumerate() {
                if r_i > 0 {
                    out.push(';');
                }
                let max_c = row.len().min(4);
                for (c_i, cell) in row.iter().take(max_c).enumerate() {
                    if c_i > 0 {
                        out.push(',');
                    }
                    out.push_str(&format_cell_value_formula_lit(cell));
                }
                if row.len() > max_c {
                    out.push_str(",...");
                }
            }
            if rows.len() > max_r {
                out.push_str(";...");
            }
            out.push('}');
            out
        }
        EvalValue::Ref(r) => {
            if r.areas.is_empty() {
                "#REF!".to_string()
            } else if r.areas.len() == 1 {
                format_sheet_area_str(&r.areas[0], wb, origin_sheet_idx)
            } else {
                let parts: Vec<String> = r
                    .areas
                    .iter()
                    .map(|a| format_sheet_area_str(a, wb, origin_sheet_idx))
                    .collect();
                format!("({})", parts.join(","))
            }
        }
        EvalValue::RefArray { rows, cols, .. } => format!("{{#VALUE!({rows}x{cols})}}"),
        EvalValue::Lambda(_) => "#CALC!".to_string(),
        EvalValue::Missing => String::new(),
    }
}

fn step_node_prec(tree: &StepTree) -> u8 {
    match tree {
        StepTree::Evaluated { val, .. } => match val {
            EvalValue::Scalar(CellValue::Number(n)) if *n < 0.0 => 75,
            _ => 100,
        },
        StepTree::Node { kind, .. } => match kind {
            StepKind::Binary { op, .. } => match op {
                BinaryOp::Eq
                | BinaryOp::Ne
                | BinaryOp::Lt
                | BinaryOp::Le
                | BinaryOp::Gt
                | BinaryOp::Ge => 10,
                BinaryOp::Concat => 20,
                BinaryOp::Add | BinaryOp::Sub => 30,
                BinaryOp::Mul | BinaryOp::Div => 40,
                BinaryOp::Power => 50,
            },
            StepKind::Postfix { op, .. } => match op {
                PostfixOp::Percent => 65,
                PostfixOp::SpillRange => 95,
            },
            StepKind::Unary { .. } => 75,
            StepKind::Intersect(_, _) => 85,
            StepKind::Range(_, _) => 95,
            StepKind::DynamicCall { .. } => 96,
            _ => 100,
        },
    }
}

fn render_step_node(
    tree: &StepTree,
    min_prec: u8,
    wb: &Workbook,
    origin_sheet_idx: usize,
    target_id: usize,
    out: &mut String,
    span_out: &mut Option<(usize, usize)>,
) {
    let prec = step_node_prec(tree);
    let need_parens = prec < min_prec;
    if need_parens {
        out.push('(');
    }
    let is_target = tree.id() == target_id;
    let byte_start = out.len();

    match tree {
        StepTree::Evaluated { val, .. } => {
            out.push_str(&format_eval_value_step(val, wb, origin_sheet_idx));
        }
        StepTree::Node { kind, .. } => match kind {
            StepKind::Number(n) => out.push_str(&format_general_number(*n)),
            StepKind::Text(s) => {
                out.push('"');
                out.push_str(&s.replace('"', "\"\""));
                out.push('"');
            }
            StepKind::Bool(b) => out.push_str(format_bool(*b)),
            StepKind::Error(e) => out.push_str(e.as_str()),
            StepKind::Name(n) => out.push_str(n),
            StepKind::ScopedName { sheet, name } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(name);
            }
            StepKind::ArrayLit(rows) => {
                out.push('{');
                for (ri, row) in rows.iter().enumerate() {
                    if ri > 0 {
                        out.push(';');
                    }
                    for (ci, elem) in row.iter().enumerate() {
                        if ci > 0 {
                            out.push(',');
                        }
                        render_step_node(elem, 0, wb, origin_sheet_idx, target_id, out, span_out);
                    }
                }
                out.push('}');
            }
            StepKind::CellRef { sheet, coord } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(&format_ref_coord_str(*coord));
            }
            StepKind::RangeRef { sheet, start, end } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(&format_ref_coord_str(*start));
                out.push(':');
                out.push_str(&format_ref_coord_str(*end));
            }
            StepKind::ColRange {
                sheet,
                start_col,
                end_col,
                abs_start,
                abs_end,
            } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                if *abs_start {
                    out.push('$');
                }
                out.push_str(&col_to_letters(*start_col));
                out.push(':');
                if *abs_end {
                    out.push('$');
                }
                out.push_str(&col_to_letters(*end_col));
            }
            StepKind::RowRange {
                sheet,
                start_row,
                end_row,
                abs_start,
                abs_end,
            } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                if *abs_start {
                    out.push('$');
                }
                out.push_str(&(*start_row + 1).to_string());
                out.push(':');
                if *abs_end {
                    out.push('$');
                }
                out.push_str(&(*end_row + 1).to_string());
            }
            StepKind::R1C1Ref { sheet, coord } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(&format_r1c1_coord_str(*coord));
            }
            StepKind::R1C1Range { sheet, start, end } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(&format_r1c1_coord_str(*start));
                out.push(':');
                out.push_str(&format_r1c1_coord_str(*end));
            }
            StepKind::R1C1ColRange { sheet, start, end } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(&format_r1c1_axis_str('C', *start));
                if start != end {
                    out.push(':');
                    out.push_str(&format_r1c1_axis_str('C', *end));
                }
            }
            StepKind::R1C1RowRange { sheet, start, end } => {
                out.push_str(&format_sheet_target_prefix(sheet));
                out.push_str(&format_r1c1_axis_str('R', *start));
                if start != end {
                    out.push(':');
                    out.push_str(&format_r1c1_axis_str('R', *end));
                }
            }
            StepKind::StructuredRef { sheet, table, spec } => {
                out.push_str(&format_structured_ref(sheet, table.as_deref(), spec));
            }
            StepKind::Unary { op, expr } => {
                let sym = match op {
                    UnaryOp::Plus => "+",
                    UnaryOp::Minus => "-",
                    UnaryOp::ImplicitIntersect => "@",
                };
                out.push_str(sym);
                render_step_node(expr, 75, wb, origin_sheet_idx, target_id, out, span_out);
            }
            StepKind::Postfix { op, expr } => {
                let (child_prec, sym) = match op {
                    PostfixOp::Percent => (65, "%"),
                    PostfixOp::SpillRange => (95, "#"),
                };
                render_step_node(
                    expr,
                    child_prec,
                    wb,
                    origin_sheet_idx,
                    target_id,
                    out,
                    span_out,
                );
                out.push_str(sym);
            }
            StepKind::Binary { op, left, right } => {
                let (sym, l_prec, r_prec) = match op {
                    BinaryOp::Eq => ("=", 10, 11),
                    BinaryOp::Ne => ("<>", 10, 11),
                    BinaryOp::Lt => ("<", 10, 11),
                    BinaryOp::Le => ("<=", 10, 11),
                    BinaryOp::Gt => (">", 10, 11),
                    BinaryOp::Ge => (">=", 10, 11),
                    BinaryOp::Concat => ("&", 20, 20),
                    BinaryOp::Add => ("+", 30, 30),
                    BinaryOp::Sub => ("-", 30, 31),
                    BinaryOp::Mul => ("*", 40, 40),
                    BinaryOp::Div => ("/", 40, 41),
                    BinaryOp::Power => ("^", 50, 51),
                };
                render_step_node(left, l_prec, wb, origin_sheet_idx, target_id, out, span_out);
                out.push_str(sym);
                render_step_node(
                    right,
                    r_prec,
                    wb,
                    origin_sheet_idx,
                    target_id,
                    out,
                    span_out,
                );
            }
            StepKind::Intersect(l, r) => {
                render_step_node(l, 85, wb, origin_sheet_idx, target_id, out, span_out);
                out.push(' ');
                render_step_node(r, 86, wb, origin_sheet_idx, target_id, out, span_out);
            }
            StepKind::Range(l, r) => {
                render_step_node(l, 95, wb, origin_sheet_idx, target_id, out, span_out);
                out.push(':');
                render_step_node(r, 96, wb, origin_sheet_idx, target_id, out, span_out);
            }
            StepKind::Union(items) => {
                out.push('(');
                for (i, item) in items.iter().enumerate() {
                    if i > 0 {
                        out.push(',');
                    }
                    render_step_node(item, 0, wb, origin_sheet_idx, target_id, out, span_out);
                }
                out.push(')');
            }
            StepKind::Call { name, args } => {
                out.push_str(name);
                out.push('(');
                for (i, arg_opt) in args.iter().enumerate() {
                    if i > 0 {
                        out.push(',');
                    }
                    if let Some(arg) = arg_opt {
                        render_step_node(arg, 0, wb, origin_sheet_idx, target_id, out, span_out);
                    }
                }
                out.push(')');
            }
            StepKind::DynamicCall { callee, args } => {
                render_step_node(callee, 96, wb, origin_sheet_idx, target_id, out, span_out);
                out.push('(');
                for (i, arg_opt) in args.iter().enumerate() {
                    if i > 0 {
                        out.push(',');
                    }
                    if let Some(arg) = arg_opt {
                        render_step_node(arg, 0, wb, origin_sheet_idx, target_id, out, span_out);
                    }
                }
                out.push(')');
            }
        },
    }

    let byte_end = out.len();
    if is_target {
        *span_out = Some((byte_start, byte_end));
    }
    if need_parens {
        out.push(')');
    }
}

/// Evaluates a formula cell step-by-step, returning `(display_formula, ul_start, ul_end, step_preview)`.
/// Indices `ul_start` and `ul_end` are UTF-8 character offsets into `display_formula`.
pub fn evaluate_formula_steps(
    wb: &Workbook,
    sheet: &str,
    row: u32,
    col: u16,
) -> Result<Vec<(String, usize, usize, String)>, GridError> {
    let coord = CellCoord::new(row, col)?;
    let s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let Some(formula_str) = wb
        .sheet_by_index(s_idx)
        .get_record(coord)
        .and_then(|r| r.formula.clone())
    else {
        return Ok(Vec::new());
    };
    let Ok(expr) = parse_formula(&formula_str) else {
        return Ok(vec![(formula_str, 0, 0, "#VALUE!".to_string())]);
    };
    let key = super::dag::make_cell_key(wb.sheet_by_index(s_idx).name(), coord);
    if wb
        .formula_state()
        .compile_rejected_structured_refs
        .contains(&key)
        && !validate_structured_refs_exist(&expr, wb, s_idx, coord)
    {
        return Ok(vec![(formula_str, 0, 0, "#VALUE!".to_string())]);
    }

    let ctx = EvalContext::new(wb, s_idx, coord);
    let mut next_id = 0usize;
    let mut tree = build_step_tree(&expr, &mut next_id);
    let mut steps: Vec<(String, usize, usize, String)> = Vec::new();

    for _ in 0..MAX_EVAL_STEPS {
        let Some((target_id, keep_ref)) = next_reducible_node(&tree, &ctx, false, false, true)
        else {
            break;
        };

        let mut display = String::from("=");
        let mut span: Option<(usize, usize)> = None;
        render_step_node(&tree, 0, wb, s_idx, target_id, &mut display, &mut span);
        let (b_start, b_end) = span.unwrap_or((0, 0));
        let ul_start = display[..b_start].chars().count();
        let ul_end = ul_start + display[b_start..b_end].chars().count();

        let Some(sub) = find_step_subtree(&tree, target_id) else {
            break;
        };
        let val = eval_step_subtree(sub, &ctx, keep_ref);
        let preview = format_eval_value_step(&val, wb, s_idx);
        steps.push((display, ul_start, ul_end, preview));

        if !replace_step_subtree(&mut tree, target_id, val) {
            break;
        }
    }

    let final_val = eval_step_subtree(&tree, &ctx, false);
    let final_str = format_eval_value_step(&final_val, wb, s_idx);
    steps.push((final_str.clone(), 0, 0, final_str));
    Ok(steps)
}

/// Evaluates a Defined Name in context and returns a concise display string for Name Manager.
pub fn eval_defined_name_preview(
    wb: &Workbook,
    name: &str,
    scope: Option<&str>,
    active_sheet: &str,
) -> String {
    let target_sheet = scope.unwrap_or(active_sheet);
    let Some(s_idx) = wb.sheet_index(target_sheet) else {
        return "#REF!".to_string();
    };
    let Some(dn) = wb.get_defined_name(name, scope) else {
        return "#NAME?".to_string();
    };
    let ctx = EvalContext::new(wb, s_idx, CellCoord { row: 0, col: 0 });
    let raw_val = eval_defined_name_entry(dn, s_idx, &ctx);
    let resolved = match raw_val {
        EvalValue::Ref(ref r) => {
            if r.areas.len() == 1 && r.areas[0].sheet_indices.len() <= 1 {
                if r.areas[0].min_row == r.areas[0].max_row
                    && r.areas[0].min_col == r.areas[0].max_col
                {
                    EvalValue::Scalar(ref_to_scalar(r, &ctx))
                } else {
                    match materialize_sheet_area(&r.areas[0], &ctx) {
                        Ok(rows) => EvalValue::Array(rows),
                        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                    }
                }
            } else {
                raw_val
            }
        }
        other => other,
    };
    format_eval_value_step(&resolved, wb, s_idx)
}

fn resolve_eval_value_for_api(raw_val: EvalValue, ctx: &EvalContext<'_>) -> EvalValue {
    match raw_val {
        EvalValue::Ref(ref r) => {
            if r.areas.len() == 1 && r.areas[0].sheet_indices.len() <= 1 {
                if r.areas[0].min_row == r.areas[0].max_row
                    && r.areas[0].min_col == r.areas[0].max_col
                {
                    EvalValue::Scalar(ref_to_scalar(r, ctx))
                } else {
                    match materialize_sheet_area(&r.areas[0], ctx) {
                        Ok(rows) => EvalValue::Array(rows),
                        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                    }
                }
            } else {
                EvalValue::Scalar(CellValue::Error(ExcelError::Value))
            }
        }
        other => other,
    }
}

/// Evaluates an arbitrary Excel formula expression string against `wb` in the context of `sheet`.
pub fn evaluate_formula_expression(wb: &Workbook, sheet: &str, expr_str: &str) -> EvalValue {
    let Some(s_idx) = wb.sheet_index(sheet) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    };
    let parsed = crate::formula::parse_formula(expr_str)
        .or_else(|_| crate::formula::parse_defined_name_formula(expr_str));
    let Ok(ast) = parsed else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let ctx = EvalContext::new(wb, s_idx, CellCoord { row: 0, col: 0 });
    let raw = eval_root_expr(&ast, &ctx);
    resolve_eval_value_for_api(raw, &ctx)
}

/// Invokes a worksheet function directly with pre-built `Option<Expr>` arguments against `wb`.
pub fn eval_worksheet_function_call(
    wb: &Workbook,
    sheet: &str,
    func_name: &str,
    args: &[Option<Expr>],
) -> EvalValue {
    let Some(s_idx) = wb.sheet_index(sheet) else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    };
    let ctx = EvalContext::new(wb, s_idx, CellCoord { row: 0, col: 0 });
    let raw = eval_call_expr(func_name, args, &ctx);
    resolve_eval_value_for_api(raw, &ctx)
}
