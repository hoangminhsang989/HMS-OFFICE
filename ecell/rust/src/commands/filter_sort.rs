use std::cmp::Ordering;
use std::collections::{HashMap, HashSet};
use std::ops::ControlFlow;

use crate::formula::shift_formula;
use crate::grid::filter_sort::{
    compare_sort_samples, detect_current_region, AutoFilterState, FilterColumnRule,
    SortEvalContext, SortKey, SortSpec,
};
use crate::grid::{
    ranges_overlap, resolve_parent_style, CellComment, CellCoord, CellHyperlink, CellRecord,
    GridError, SheetPermission, Workbook,
};
use crate::{MAX_COLS, MAX_ROWS};

use super::macro_rec::{MacroAction, MacroActionKind};
use super::Command;

#[derive(Debug, Clone)]
enum FilterTarget {
    Sheet,
    Table(u32, String),
}

fn resolve_toggle_target(
    wb: &Workbook,
    sheet: &str,
    range: Option<(CellCoord, CellCoord)>,
    enable: Option<bool>,
    table_name: Option<&str>,
) -> Result<(FilterTarget, Option<(CellCoord, CellCoord)>), GridError> {
    let ws = wb.sheet(sheet)?;

    if let Some(tname) = table_name {
        let tbl = ws
            .table_by_name(tname)
            .ok_or_else(|| GridError::TableNotFound(tname.to_string()))?;
        if tbl.header_row_count == 0 {
            return Err(GridError::InvalidAutoFilterRange(format!(
                "table '{}' has no header row",
                tbl.name
            )));
        }
        let target_range = tbl.default_filter_range().ok_or_else(|| {
            GridError::InvalidAutoFilterRange(format!(
                "table '{}' cannot support AutoFilter",
                tbl.name
            ))
        })?;
        return Ok((
            FilterTarget::Table(tbl.id, tbl.name.clone()),
            Some(target_range),
        ));
    }

    if let Some((a, b)) = range {
        let tl = CellCoord {
            row: a.row.min(b.row),
            col: a.col.min(b.col),
        };
        let br = CellCoord {
            row: a.row.max(b.row),
            col: a.col.max(b.col),
        };

        // Check if inside or overlapping any table
        let mut overlapping_tables = Vec::new();
        for tbl in ws.tables() {
            if ranges_overlap((tl, br), tbl.range) {
                overlapping_tables.push(tbl);
            }
        }
        if overlapping_tables.len() == 1 {
            let tbl = overlapping_tables[0];
            let fully_contained = tl.row >= tbl.range.0.row
                && br.row <= tbl.range.1.row
                && tl.col >= tbl.range.0.col
                && br.col <= tbl.range.1.col;
            if fully_contained
                && (tl == br
                    || (tl, br) == tbl.range
                    || Some((tl, br)) == tbl.default_filter_range())
            {
                if tbl.header_row_count == 0 {
                    return Err(GridError::InvalidAutoFilterRange(format!(
                        "table '{}' has no header row",
                        tbl.name
                    )));
                }
                let tr = tbl.default_filter_range();
                return Ok((FilterTarget::Table(tbl.id, tbl.name.clone()), tr));
            }
            return Err(GridError::InvalidAutoFilterRange(format!(
                "sheet AutoFilter range cannot overlap existing table '{}'",
                tbl.name
            )));
        } else if overlapping_tables.len() > 1 {
            return Err(GridError::InvalidAutoFilterRange(
                "sheet AutoFilter range cannot overlap existing tables".to_string(),
            ));
        }

        if tl == br {
            if ws.auto_filter().is_some() && enable != Some(true) {
                return Ok((FilterTarget::Sheet, None));
            }
            let region = detect_current_region(ws, tl).ok_or_else(|| {
                GridError::InvalidAutoFilterRange(
                    "cannot enable AutoFilter on an empty cell with no adjacent data".to_string(),
                )
            })?;
            for tbl in ws.tables() {
                if ranges_overlap(region, tbl.range) {
                    return Err(GridError::InvalidAutoFilterRange(format!(
                        "detected AutoFilter region overlaps existing table '{}'",
                        tbl.name
                    )));
                }
            }
            return Ok((FilterTarget::Sheet, Some(region)));
        }

        return Ok((FilterTarget::Sheet, Some((tl, br))));
    }

    // range == None
    if ws.auto_filter().is_some() && enable != Some(true) {
        return Ok((FilterTarget::Sheet, None));
    }
    let region = detect_current_region(ws, CellCoord { row: 0, col: 0 }).ok_or_else(|| {
        GridError::InvalidAutoFilterRange("no range provided and A1 region is empty".to_string())
    })?;
    for tbl in ws.tables() {
        if ranges_overlap(region, tbl.range) {
            return Err(GridError::InvalidAutoFilterRange(format!(
                "detected AutoFilter region overlaps existing table '{}'",
                tbl.name
            )));
        }
    }
    Ok((FilterTarget::Sheet, Some(region)))
}

type HiddenRowSets = (HashSet<u32>, HashSet<u32>);

fn capture_and_recompute_filter_hidden(
    wb: &mut Workbook,
    canonical: &str,
) -> Result<(Vec<u32>, HiddenRowSets), GridError> {
    let changed = wb.recompute_sheet_filter_hidden_rows(canonical)?;
    let ws = wb.sheet(canonical)?;
    let next_hidden = (
        ws.manual_hidden_rows().clone(),
        ws.filter_hidden_rows().clone(),
    );
    Ok((changed, next_hidden))
}

fn restore_filter_snapshot(
    wb: &mut Workbook,
    canonical: &str,
    sheet_af: Option<&Option<AutoFilterState>>,
    table_af: Option<&(u32, Option<AutoFilterState>)>,
    hidden: Option<&(HashSet<u32>, HashSet<u32>)>,
    dirty_rows: &[u32],
    affected_table: Option<&str>,
) -> Result<(), GridError> {
    {
        let ws = wb.sheet_mut(canonical)?;
        if let Some(af_opt) = sheet_af {
            ws.set_auto_filter(af_opt.clone());
        }
        if let Some((tid, af_opt)) = table_af {
            if let Some(tbl) = ws.tables_mut().iter_mut().find(|t| t.id == *tid) {
                tbl.auto_filter = af_opt.clone();
            }
        }
        if let Some((manual, filtered)) = hidden {
            ws.restore_hidden_row_sets(manual.clone(), filtered.clone());
        }
    }
    wb.mark_row_visibility_dirty(canonical, dirty_rows);
    if let Some(tname) = affected_table {
        wb.formula_state_mut().mark_table_dirty(tname);
    }
    Ok(())
}

/// Toggles AutoFilter on a worksheet range (`CurrentRegion` or explicit bounds) or Excel Table.
#[derive(Debug, Clone)]
pub struct ToggleAutoFilterCommand {
    sheet: String,
    range: Option<(CellCoord, CellCoord)>,
    enable: Option<bool>,
    table_name: Option<String>,
    prev_sheet_af: Option<Option<AutoFilterState>>,
    next_sheet_af: Option<Option<AutoFilterState>>,
    prev_table_af: Option<(u32, Option<AutoFilterState>)>,
    next_table_af: Option<(u32, Option<AutoFilterState>)>,
    prev_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    next_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    dirty_rows: Vec<u32>,
    affected_table: Option<String>,
    executed_once: bool,
}

impl ToggleAutoFilterCommand {
    pub fn new(
        sheet: impl Into<String>,
        range: Option<(CellCoord, CellCoord)>,
        enable: Option<bool>,
        table_name: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            range,
            enable,
            table_name,
            prev_sheet_af: None,
            next_sheet_af: None,
            prev_table_af: None,
            next_table_af: None,
            prev_hidden: None,
            next_hidden: None,
            dirty_rows: Vec::new(),
            affected_table: None,
            executed_once: false,
        }
    }
}

impl Command for ToggleAutoFilterCommand {
    fn label(&self) -> &str {
        "Toggle AutoFilter"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            return restore_filter_snapshot(
                wb,
                &canonical,
                self.next_sheet_af.as_ref(),
                self.next_table_af.as_ref(),
                self.next_hidden.as_ref(),
                &self.dirty_rows,
                self.affected_table.as_deref(),
            );
        }

        let (target, resolved_range) = resolve_toggle_target(
            wb,
            &canonical,
            self.range,
            self.enable,
            self.table_name.as_deref(),
        )?;

        let prev_hidden = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.manual_hidden_rows().clone(),
                ws.filter_hidden_rows().clone(),
            )
        };
        self.prev_hidden = Some(prev_hidden);

        match target {
            FilterTarget::Sheet => {
                let prev_af = wb.sheet(&canonical)?.auto_filter().cloned();
                let next_af = match self.enable {
                    Some(true) => {
                        let (tl, br) = resolved_range.ok_or_else(|| {
                            GridError::InvalidAutoFilterRange(
                                "cannot resolve range for AutoFilter".to_string(),
                            )
                        })?;
                        if prev_af.as_ref().is_some_and(|p| p.range == (tl, br)) {
                            prev_af.clone()
                        } else {
                            Some(AutoFilterState::new(tl, br))
                        }
                    }
                    Some(false) => None,
                    None => {
                        if prev_af.is_some() {
                            None
                        } else {
                            let (tl, br) = resolved_range.ok_or_else(|| {
                                GridError::InvalidAutoFilterRange(
                                    "cannot resolve range for AutoFilter".to_string(),
                                )
                            })?;
                            Some(AutoFilterState::new(tl, br))
                        }
                    }
                };
                wb.sheet_mut(&canonical)?.set_auto_filter(next_af.clone());
                self.prev_sheet_af = Some(prev_af);
                self.next_sheet_af = Some(next_af);
            }
            FilterTarget::Table(tid, tname) => {
                let prev_af = wb
                    .sheet(&canonical)?
                    .tables()
                    .iter()
                    .find(|t| t.id == tid)
                    .and_then(|t| t.auto_filter.clone());
                let next_af = match self.enable {
                    Some(true) => {
                        if let Some(existing) = prev_af.clone() {
                            Some(existing)
                        } else {
                            let (tl, br) = resolved_range.ok_or_else(|| {
                                GridError::InvalidAutoFilterRange(
                                    "cannot resolve table AutoFilter range".to_string(),
                                )
                            })?;
                            Some(AutoFilterState::new(tl, br))
                        }
                    }
                    Some(false) => None,
                    None => {
                        if prev_af.is_some() {
                            None
                        } else {
                            let (tl, br) = resolved_range.ok_or_else(|| {
                                GridError::InvalidAutoFilterRange(
                                    "cannot resolve table AutoFilter range".to_string(),
                                )
                            })?;
                            Some(AutoFilterState::new(tl, br))
                        }
                    }
                };
                if let Some(tbl) = wb
                    .sheet_mut(&canonical)?
                    .tables_mut()
                    .iter_mut()
                    .find(|t| t.id == tid)
                {
                    tbl.auto_filter = next_af.clone();
                }
                self.prev_table_af = Some((tid, prev_af));
                self.next_table_af = Some((tid, next_af));
                self.affected_table = Some(tname);
            }
        }

        let (changed_rows, next_hidden) = capture_and_recompute_filter_hidden(wb, &canonical)?;
        if let Some(ref tname) = self.affected_table {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        self.dirty_rows = changed_rows;
        self.next_hidden = Some(next_hidden);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        restore_filter_snapshot(
            wb,
            &canonical,
            self.prev_sheet_af.as_ref(),
            self.prev_table_af.as_ref(),
            self.prev_hidden.as_ref(),
            &self.dirty_rows,
            self.affected_table.as_deref(),
        )
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let resolved_range = self
            .next_sheet_af
            .as_ref()
            .and_then(|o| o.as_ref().map(|af| af.range))
            .or_else(|| {
                self.next_table_af
                    .as_ref()
                    .and_then(|(_, o)| o.as_ref().map(|af| af.range))
            })
            .or(self.range);
        vec![MacroAction::new(
            MacroActionKind::ToggleAutoFilter {
                sheet: canonical.clone(),
                range: resolved_range,
                enable: self.enable.or_else(|| {
                    Some(
                        self.next_sheet_af.as_ref().is_some_and(Option::is_some)
                            || self
                                .next_table_af
                                .as_ref()
                                .is_some_and(|(_, o)| o.is_some()),
                    )
                }),
                table_name: self
                    .affected_table
                    .clone()
                    .or_else(|| self.table_name.clone()),
            },
            Some(canonical),
            None,
            "Toggle AutoFilter",
        )]
    }
}

/// Applies or clears a single column filter rule (`colId`) on a worksheet or table AutoFilter.
#[derive(Debug, Clone)]
pub struct ApplyColumnFilterCommand {
    sheet: String,
    table_name: Option<String>,
    col_id: u16,
    rule: Option<FilterColumnRule>,
    prev_sheet_af: Option<Option<AutoFilterState>>,
    next_sheet_af: Option<Option<AutoFilterState>>,
    prev_table_af: Option<(u32, Option<AutoFilterState>)>,
    next_table_af: Option<(u32, Option<AutoFilterState>)>,
    prev_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    next_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    dirty_rows: Vec<u32>,
    affected_table: Option<String>,
    executed_once: bool,
}

impl ApplyColumnFilterCommand {
    pub fn new(
        sheet: impl Into<String>,
        table_name: Option<String>,
        col_id: u16,
        rule: Option<FilterColumnRule>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            table_name,
            col_id,
            rule,
            prev_sheet_af: None,
            next_sheet_af: None,
            prev_table_af: None,
            next_table_af: None,
            prev_hidden: None,
            next_hidden: None,
            dirty_rows: Vec::new(),
            affected_table: None,
            executed_once: false,
        }
    }
}

impl Command for ApplyColumnFilterCommand {
    fn label(&self) -> &str {
        if self.rule.is_some() {
            "Apply Column Filter"
        } else {
            "Clear Column Filter"
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::AutoFilter)?;
        if self.executed_once {
            return restore_filter_snapshot(
                wb,
                &canonical,
                self.next_sheet_af.as_ref(),
                self.next_table_af.as_ref(),
                self.next_hidden.as_ref(),
                &self.dirty_rows,
                self.affected_table.as_deref(),
            );
        }

        let prev_hidden = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.manual_hidden_rows().clone(),
                ws.filter_hidden_rows().clone(),
            )
        };
        self.prev_hidden = Some(prev_hidden);

        if let Some(ref tname) = self.table_name {
            let (tid, canon_tname, mut af, default_range, has_hdr) = {
                let ws = wb.sheet(&canonical)?;
                let tbl = ws
                    .table_by_name(tname)
                    .ok_or_else(|| GridError::TableNotFound(tname.clone()))?;
                (
                    tbl.id,
                    tbl.name.clone(),
                    tbl.auto_filter.clone(),
                    tbl.default_filter_range(),
                    tbl.header_row_count > 0,
                )
            };
            if !has_hdr {
                return Err(GridError::InvalidAutoFilterRange(format!(
                    "table '{canon_tname}' has no header row"
                )));
            }
            let prev_af = af.clone();
            let mut next_af = match af.take() {
                Some(existing) => existing,
                None => {
                    let (tl, br) = default_range.ok_or_else(|| {
                        GridError::InvalidAutoFilterRange(format!(
                            "table '{canon_tname}' has no filterable range"
                        ))
                    })?;
                    AutoFilterState::new(tl, br)
                }
            };
            if self.col_id >= next_af.col_count() {
                return Err(GridError::InvalidAutoFilterColumn(format!(
                    "colId {} out of range (columns={})",
                    self.col_id,
                    next_af.col_count()
                )));
            }
            match &self.rule {
                Some(r) => {
                    next_af.columns.insert(self.col_id, r.clone());
                }
                None => {
                    next_af.columns.remove(&self.col_id);
                }
            }
            if let Some(tbl) = wb
                .sheet_mut(&canonical)?
                .tables_mut()
                .iter_mut()
                .find(|t| t.id == tid)
            {
                tbl.auto_filter = Some(next_af.clone());
            }
            self.prev_table_af = Some((tid, prev_af));
            self.next_table_af = Some((tid, Some(next_af)));
            self.affected_table = Some(canon_tname);
        } else {
            let prev_af = wb.sheet(&canonical)?.auto_filter().cloned();
            let mut next_af = prev_af.clone().ok_or_else(|| {
                GridError::InvalidAutoFilterRange(format!(
                    "sheet '{canonical}' has no active AutoFilter"
                ))
            })?;
            if self.col_id >= next_af.col_count() {
                return Err(GridError::InvalidAutoFilterColumn(format!(
                    "colId {} out of range (columns={})",
                    self.col_id,
                    next_af.col_count()
                )));
            }
            match &self.rule {
                Some(r) => {
                    next_af.columns.insert(self.col_id, r.clone());
                }
                None => {
                    next_af.columns.remove(&self.col_id);
                }
            }
            wb.sheet_mut(&canonical)?
                .set_auto_filter(Some(next_af.clone()));
            self.prev_sheet_af = Some(prev_af);
            self.next_sheet_af = Some(Some(next_af));
        }

        let (changed_rows, next_hidden) = capture_and_recompute_filter_hidden(wb, &canonical)?;
        if let Some(ref tname) = self.affected_table {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        self.dirty_rows = changed_rows;
        self.next_hidden = Some(next_hidden);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::AutoFilter)?;
        restore_filter_snapshot(
            wb,
            &canonical,
            self.prev_sheet_af.as_ref(),
            self.prev_table_af.as_ref(),
            self.prev_hidden.as_ref(),
            &self.dirty_rows,
            self.affected_table.as_deref(),
        )
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let tname = self
            .affected_table
            .clone()
            .or_else(|| self.table_name.clone());
        let range = wb.sheet(&canonical).ok().and_then(|ws| {
            if let Some(ref tbl) = tname {
                ws.table_by_name(tbl).map(|t| t.range)
            } else {
                ws.auto_filter().map(|af| af.range)
            }
        });
        let rule_json = self
            .rule
            .as_ref()
            .and_then(|r| serde_json::to_string(r).ok());
        vec![MacroAction::new(
            MacroActionKind::ApplyColumnFilter {
                sheet: canonical.clone(),
                table_name: tname,
                range,
                col_id: self.col_id,
                rule_json,
            },
            Some(canonical),
            None,
            "Apply Column Filter",
        )]
    }
}

/// Clears all active column filter criteria (keeping AutoFilter dropdowns enabled) and restores
/// only `filter_hidden_rows` (preserving `manual_hidden_rows`).
#[derive(Debug, Clone)]
pub struct ClearAutoFilterCommand {
    sheet: String,
    table_name: Option<String>,
    prev_sheet_af: Option<Option<AutoFilterState>>,
    next_sheet_af: Option<Option<AutoFilterState>>,
    prev_table_af: Option<(u32, Option<AutoFilterState>)>,
    next_table_af: Option<(u32, Option<AutoFilterState>)>,
    prev_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    next_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    dirty_rows: Vec<u32>,
    affected_table: Option<String>,
    executed_once: bool,
}

impl ClearAutoFilterCommand {
    pub fn new(sheet: impl Into<String>, table_name: Option<String>) -> Self {
        Self {
            sheet: sheet.into(),
            table_name,
            prev_sheet_af: None,
            next_sheet_af: None,
            prev_table_af: None,
            next_table_af: None,
            prev_hidden: None,
            next_hidden: None,
            dirty_rows: Vec::new(),
            affected_table: None,
            executed_once: false,
        }
    }
}

impl Command for ClearAutoFilterCommand {
    fn label(&self) -> &str {
        "Clear AutoFilter"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::AutoFilter)?;
        if self.executed_once {
            return restore_filter_snapshot(
                wb,
                &canonical,
                self.next_sheet_af.as_ref(),
                self.next_table_af.as_ref(),
                self.next_hidden.as_ref(),
                &self.dirty_rows,
                self.affected_table.as_deref(),
            );
        }

        let prev_hidden = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.manual_hidden_rows().clone(),
                ws.filter_hidden_rows().clone(),
            )
        };
        self.prev_hidden = Some(prev_hidden);

        if let Some(ref tname) = self.table_name {
            let (tid, canon_tname, prev_af) = {
                let ws = wb.sheet(&canonical)?;
                let tbl = ws
                    .table_by_name(tname)
                    .ok_or_else(|| GridError::TableNotFound(tname.clone()))?;
                (tbl.id, tbl.name.clone(), tbl.auto_filter.clone())
            };
            let next_af = prev_af.clone().map(|mut af| {
                af.columns.clear();
                af
            });
            if let Some(tbl) = wb
                .sheet_mut(&canonical)?
                .tables_mut()
                .iter_mut()
                .find(|t| t.id == tid)
            {
                tbl.auto_filter = next_af.clone();
            }
            self.prev_table_af = Some((tid, prev_af));
            self.next_table_af = Some((tid, next_af));
            self.affected_table = Some(canon_tname);
        } else {
            let prev_af = wb.sheet(&canonical)?.auto_filter().cloned();
            let next_af = prev_af.clone().map(|mut af| {
                af.columns.clear();
                af
            });
            wb.sheet_mut(&canonical)?.set_auto_filter(next_af.clone());
            self.prev_sheet_af = Some(prev_af);
            self.next_sheet_af = Some(next_af);
        }

        let (changed_rows, next_hidden) = capture_and_recompute_filter_hidden(wb, &canonical)?;
        if let Some(ref tname) = self.affected_table {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        self.dirty_rows = changed_rows;
        self.next_hidden = Some(next_hidden);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::AutoFilter)?;
        restore_filter_snapshot(
            wb,
            &canonical,
            self.prev_sheet_af.as_ref(),
            self.prev_table_af.as_ref(),
            self.prev_hidden.as_ref(),
            &self.dirty_rows,
            self.affected_table.as_deref(),
        )
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::ClearAutoFilter {
                sheet: canonical.clone(),
                table_name: self
                    .affected_table
                    .clone()
                    .or_else(|| self.table_name.clone()),
            },
            Some(canonical),
            None,
            "Clear AutoFilter",
        )]
    }
}

/// Re-evaluates active AutoFilter rules on `sheet` (or `table_name`) against current cell values.
#[derive(Debug, Clone)]
pub struct ReapplyAutoFilterCommand {
    sheet: String,
    table_name: Option<String>,
    prev_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    next_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    dirty_rows: Vec<u32>,
    affected_table: Option<String>,
    executed_once: bool,
}

impl ReapplyAutoFilterCommand {
    pub fn new(sheet: impl Into<String>, table_name: Option<String>) -> Self {
        Self {
            sheet: sheet.into(),
            table_name,
            prev_hidden: None,
            next_hidden: None,
            dirty_rows: Vec::new(),
            affected_table: None,
            executed_once: false,
        }
    }
}

impl Command for ReapplyAutoFilterCommand {
    fn label(&self) -> &str {
        "Reapply AutoFilter"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::AutoFilter)?;
        if self.executed_once {
            return restore_filter_snapshot(
                wb,
                &canonical,
                None,
                None,
                self.next_hidden.as_ref(),
                &self.dirty_rows,
                self.affected_table.as_deref(),
            );
        }

        if let Some(ref tname) = self.table_name {
            let ws = wb.sheet(&canonical)?;
            let tbl = ws
                .table_by_name(tname)
                .ok_or_else(|| GridError::TableNotFound(tname.clone()))?;
            if tbl.auto_filter.is_none() {
                return Err(GridError::InvalidAutoFilterRange(format!(
                    "table '{}' has no active AutoFilter",
                    tbl.name
                )));
            }
            self.affected_table = Some(tbl.name.clone());
        } else if wb.sheet(&canonical)?.auto_filter().is_none() {
            return Err(GridError::InvalidAutoFilterRange(format!(
                "sheet '{canonical}' has no active AutoFilter"
            )));
        }

        let prev_hidden = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.manual_hidden_rows().clone(),
                ws.filter_hidden_rows().clone(),
            )
        };
        self.prev_hidden = Some(prev_hidden);

        let (changed_rows, next_hidden) = capture_and_recompute_filter_hidden(wb, &canonical)?;
        if let Some(ref tname) = self.affected_table {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        self.dirty_rows = changed_rows;
        self.next_hidden = Some(next_hidden);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::AutoFilter)?;
        restore_filter_snapshot(
            wb,
            &canonical,
            None,
            None,
            self.prev_hidden.as_ref(),
            &self.dirty_rows,
            self.affected_table.as_deref(),
        )
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::ReapplyAutoFilter {
                sheet: canonical.clone(),
                table_name: self
                    .affected_table
                    .clone()
                    .or_else(|| self.table_name.clone()),
            },
            Some(canonical),
            None,
            "Reapply AutoFilter",
        )]
    }
}

/// Multi-column sort command preserving values, shifted formulas, effective styles, comments,
/// and hyperlinks, guarding against merged cells, and re-evaluating active AutoFilters & formulas.
#[derive(Debug, Clone)]
pub struct SortRangeCommand {
    sheet: String,
    spec: SortSpec,
    record_changes: Vec<(CellCoord, Option<CellRecord>, Option<CellRecord>)>,
    override_changes: Vec<(CellCoord, bool, bool)>,
    comment_changes: Vec<(CellCoord, Option<CellComment>, Option<CellComment>)>,
    hyperlink_changes: Vec<(CellCoord, Option<CellHyperlink>, Option<CellHyperlink>)>,
    prev_sheet_af: Option<Option<AutoFilterState>>,
    next_sheet_af: Option<Option<AutoFilterState>>,
    prev_table_af: Option<(u32, Option<AutoFilterState>)>,
    next_table_af: Option<(u32, Option<AutoFilterState>)>,
    prev_sheet_sort: Option<Option<SortSpec>>,
    next_sheet_sort: Option<Option<SortSpec>>,
    prev_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    next_hidden: Option<(HashSet<u32>, HashSet<u32>)>,
    dirty_coords: Vec<CellCoord>,
    dirty_rows: Vec<u32>,
    affected_tables: Vec<String>,
    executed_once: bool,
}

impl SortRangeCommand {
    pub fn new(sheet: impl Into<String>, spec: SortSpec) -> Self {
        Self {
            sheet: sheet.into(),
            spec,
            record_changes: Vec::new(),
            override_changes: Vec::new(),
            comment_changes: Vec::new(),
            hyperlink_changes: Vec::new(),
            prev_sheet_af: None,
            next_sheet_af: None,
            prev_table_af: None,
            next_table_af: None,
            prev_sheet_sort: None,
            next_sheet_sort: None,
            prev_hidden: None,
            next_hidden: None,
            dirty_coords: Vec::new(),
            dirty_rows: Vec::new(),
            affected_tables: Vec::new(),
            executed_once: false,
        }
    }

    fn apply_replay(
        &self,
        wb: &mut Workbook,
        canonical: &str,
        forward: bool,
    ) -> Result<(), GridError> {
        {
            let ws = wb.sheet_mut(canonical)?;
            if forward {
                for &(coord, _, ref next_rec) in &self.record_changes {
                    ws.set_record(coord, next_rec.clone());
                }
                for &(coord, _, next_ovr) in &self.override_changes {
                    ws.set_default_style_override(coord, next_ovr);
                }
                for &(coord, _, ref next_cmt) in &self.comment_changes {
                    ws.set_comment(coord, next_cmt.clone());
                }
                for &(coord, _, ref next_hl) in &self.hyperlink_changes {
                    ws.set_hyperlink(coord, next_hl.clone());
                }
            } else {
                for &(coord, ref old_rec, _) in self.record_changes.iter().rev() {
                    ws.set_record(coord, old_rec.clone());
                }
                for &(coord, old_ovr, _) in self.override_changes.iter().rev() {
                    ws.set_default_style_override(coord, old_ovr);
                }
                for &(coord, ref old_cmt, _) in self.comment_changes.iter().rev() {
                    ws.set_comment(coord, old_cmt.clone());
                }
                for &(coord, ref old_hl, _) in self.hyperlink_changes.iter().rev() {
                    ws.set_hyperlink(coord, old_hl.clone());
                }
            }
            if let Some(ss_opt) = if forward {
                self.next_sheet_sort.as_ref()
            } else {
                self.prev_sheet_sort.as_ref()
            } {
                ws.set_sort_state(ss_opt.clone());
            }
        }

        restore_filter_snapshot(
            wb,
            canonical,
            if forward {
                self.next_sheet_af.as_ref()
            } else {
                self.prev_sheet_af.as_ref()
            },
            if forward {
                self.next_table_af.as_ref()
            } else {
                self.prev_table_af.as_ref()
            },
            if forward {
                self.next_hidden.as_ref()
            } else {
                self.prev_hidden.as_ref()
            },
            &self.dirty_rows,
            None,
        )?;

        for &coord in &self.dirty_coords {
            wb.mark_cell_dirty(canonical, coord);
            wb.mark_spill_blockers_in_rect(canonical, coord, coord)?;
        }
        for tname in &self.affected_tables {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        Ok(())
    }
}

impl Command for SortRangeCommand {
    fn label(&self) -> &str {
        "Sort Range"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::Sort)?;
        if self.executed_once {
            return self.apply_replay(wb, &canonical, true);
        }

        let tl = CellCoord::new(
            self.spec.range.0.row.min(self.spec.range.1.row),
            self.spec.range.0.col.min(self.spec.range.1.col),
        )?;
        let mut br = CellCoord::new(
            self.spec.range.0.row.max(self.spec.range.1.row),
            self.spec.range.0.col.max(self.spec.range.1.col),
        )?;
        let data_tl = if self.spec.has_header && tl.row < br.row {
            CellCoord {
                row: tl.row + 1,
                col: tl.col,
            }
        } else {
            tl
        };
        if !self.spec.has_header || tl.row < br.row {
            wb.ensure_range_editable(&canonical, data_tl, br)?;
            wb.sheet(&canonical)?.ensure_no_arrays(data_tl, br)?;
        }

        if self.spec.keys.is_empty() {
            return Err(GridError::InvalidSortSpec(
                "sort requires at least one sort key".to_string(),
            ));
        }
        let col_count = br.col - tl.col + 1;
        for k in &self.spec.keys {
            if k.col_offset >= col_count {
                return Err(GridError::InvalidSortSpec(format!(
                    "sort key col_offset {} out of range (columns={col_count})",
                    k.col_offset
                )));
            }
        }

        // Check table containment / totals-row clipping
        let mut matched_table: Option<(u32, String)> = None;
        {
            let ws = wb.sheet(&canonical)?;
            for tbl in ws.tables() {
                if ranges_overlap((tl, br), tbl.range) {
                    let contained = tl.row >= tbl.range.0.row
                        && br.row <= tbl.range.1.row
                        && tl.col >= tbl.range.0.col
                        && br.col <= tbl.range.1.col;
                    if !contained {
                        return Err(GridError::TableOverlap {
                            existing: (tbl.range.0.as_tuple(), tbl.range.1.as_tuple()),
                            requested: (tl.as_tuple(), br.as_tuple()),
                        });
                    }
                    if tbl.totals_row() == Some(br.row) && br.row > tl.row {
                        br.row -= 1;
                    }
                    matched_table = Some((tbl.id, tbl.name.clone()));
                }
            }
        }

        let data_r0 = if self.spec.has_header {
            tl.row.saturating_add(1)
        } else {
            tl.row
        };
        let data_r1 = br.row;

        // Guard against merged range intersections
        {
            let ws = wb.sheet(&canonical)?;
            for &(m_tl, m_br) in ws.merged_ranges() {
                if ranges_overlap((m_tl, m_br), (tl, br)) {
                    let inside_full = m_tl.row >= tl.row
                        && m_br.row <= br.row
                        && m_tl.col >= tl.col
                        && m_br.col <= br.col;
                    if !inside_full || m_br.row >= data_r0 {
                        return Err(GridError::MergeOverlap {
                            existing: (m_tl.as_tuple(), m_br.as_tuple()),
                            requested: (tl.as_tuple(), br.as_tuple()),
                        });
                    }
                }
            }
        }

        // Clip massive full-row/col selection to used_range if needed
        let sheet_used = wb.sheet(&canonical)?.used_range();
        let eff_r1 = if data_r1 == MAX_ROWS - 1 {
            match sheet_used {
                Some((_, (ur1, _))) => ur1.min(data_r1),
                None => return Ok(()),
            }
        } else {
            data_r1
        };
        let eff_c1 = if br.col == MAX_COLS - 1 {
            match sheet_used {
                Some((_, (_, uc1))) => {
                    if uc1 < tl.col {
                        return Ok(());
                    }
                    uc1.min(br.col).max(tl.col)
                }
                None => return Ok(()),
            }
        } else {
            br.col
        };
        if eff_r1 < data_r0 || eff_c1 < tl.col {
            return Ok(());
        }

        let resolved_keys: Vec<SortKey> = self
            .spec
            .keys
            .iter()
            .map(|k| {
                let mut cloned = k.clone();
                cloned.case_sensitive |= self.spec.case_sensitive;
                cloned
            })
            .collect();

        let mut normalized_spec = self.spec.clone();
        normalized_spec.range = (
            CellCoord {
                row: data_r0.min(eff_r1),
                col: tl.col,
            },
            CellCoord {
                row: eff_r1,
                col: eff_c1,
            },
        );
        normalized_spec.keys = resolved_keys.clone();

        if data_r0 < eff_r1 {
            let n_rows = (eff_r1 - data_r0 + 1) as usize;
            let mut perm: Vec<usize> = (0..n_rows).collect();
            {
                let ws = wb.sheet(&canonical)?;
                let ctx = SortEvalContext {
                    styles: wb.styles(),
                    sst: wb.shared_strings(),
                    date_1904: wb.date_1904(),
                };
                perm.sort_by(|&ia, &ib| {
                    let ra = data_r0 + ia as u32;
                    let rb = data_r0 + ib as u32;
                    for key in &resolved_keys {
                        let abs_col = tl.col + key.col_offset;
                        let ord = compare_sort_samples(ws, ra, rb, abs_col, key, &ctx);
                        if ord != Ordering::Equal {
                            return ord;
                        }
                    }
                    Ordering::Equal
                });
            }

            // Determine all coordinates needing permutation (sparse-safe!)
            let mut moved_rows: HashSet<u32> = HashSet::new();
            for (dest_idx, &src_idx) in perm.iter().enumerate() {
                if dest_idx != src_idx {
                    moved_rows.insert(data_r0 + dest_idx as u32);
                    moved_rows.insert(data_r0 + src_idx as u32);
                }
            }

            if !moved_rows.is_empty() {
                // Clear any spill ghosts/origins overlapping moved rows inside the sort rect
                let mut active_cols_by_row: HashMap<u32, HashSet<u16>> = HashMap::new();
                let mut spill_detaches: Vec<CellCoord> = Vec::new();
                {
                    let ws = wb.sheet(&canonical)?;
                    let _ = ws.visit_range_records(data_r0, eff_r1, tl.col, eff_c1, |coord, _| {
                        if moved_rows.contains(&coord.row) {
                            active_cols_by_row
                                .entry(coord.row)
                                .or_default()
                                .insert(coord.col);
                        }
                        if ws.is_spill_ghost(coord) {
                            spill_detaches.push(coord);
                        }
                        ControlFlow::<()>::Continue(())
                    });
                    for coord in ws.iter_default_style_overrides(data_r0, tl.col, eff_r1, eff_c1) {
                        if moved_rows.contains(&coord.row) {
                            active_cols_by_row
                                .entry(coord.row)
                                .or_default()
                                .insert(coord.col);
                        }
                    }
                    for &coord in ws.comments().keys() {
                        if coord.row >= data_r0
                            && coord.row <= eff_r1
                            && coord.col >= tl.col
                            && coord.col <= eff_c1
                            && moved_rows.contains(&coord.row)
                        {
                            active_cols_by_row
                                .entry(coord.row)
                                .or_default()
                                .insert(coord.col);
                        }
                    }
                    for &coord in ws.hyperlinks().keys() {
                        if coord.row >= data_r0
                            && coord.row <= eff_r1
                            && coord.col >= tl.col
                            && coord.col <= eff_c1
                            && moved_rows.contains(&coord.row)
                        {
                            active_cols_by_row
                                .entry(coord.row)
                                .or_default()
                                .insert(coord.col);
                        }
                    }
                }
                for ghost in spill_detaches {
                    wb.detach_spill_ghost_for_edit(&canonical, ghost, true)?;
                }

                // Collect active columns across src/dest pairs & row_style deltas
                struct SrcRowData {
                    records: HashMap<u16, Option<CellRecord>>,
                    eff_styles: HashMap<u16, u32>,
                    comments: HashMap<u16, Option<CellComment>>,
                    hyperlinks: HashMap<u16, Option<CellHyperlink>>,
                }

                let mut per_row_cols: HashMap<u32, Vec<u16>> = HashMap::new();
                {
                    let ws = wb.sheet(&canonical)?;
                    for (dest_idx, &src_idx) in perm.iter().enumerate() {
                        if dest_idx == src_idx {
                            continue;
                        }
                        let dest_r = data_r0 + dest_idx as u32;
                        let src_r = data_r0 + src_idx as u32;
                        let row_style_differs = ws.get_row_style_override(src_r)?
                            != ws.get_row_style_override(dest_r)?;
                        if row_style_differs {
                            let cols: Vec<u16> = (tl.col..=eff_c1).collect();
                            per_row_cols.insert(dest_r, cols);
                        } else {
                            let mut col_set = HashSet::new();
                            if let Some(s) = active_cols_by_row.get(&src_r) {
                                col_set.extend(s.iter().copied());
                            }
                            if let Some(d) = active_cols_by_row.get(&dest_r) {
                                col_set.extend(d.iter().copied());
                            }
                            let mut cols: Vec<u16> = col_set.into_iter().collect();
                            cols.sort_unstable();
                            if !cols.is_empty() {
                                per_row_cols.insert(dest_r, cols);
                            }
                        }
                    }
                }

                let mut src_snapshots: HashMap<u32, SrcRowData> = HashMap::new();
                {
                    let ws = wb.sheet(&canonical)?;
                    for (&dest_r, cols) in &per_row_cols {
                        let dest_idx = (dest_r - data_r0) as usize;
                        let src_r = data_r0 + perm[dest_idx] as u32;
                        let mut data = SrcRowData {
                            records: HashMap::new(),
                            eff_styles: HashMap::new(),
                            comments: HashMap::new(),
                            hyperlinks: HashMap::new(),
                        };
                        for &c in cols {
                            let sc = CellCoord { row: src_r, col: c };
                            data.records.insert(c, ws.get_record(sc).cloned());
                            data.eff_styles.insert(c, ws.effective_style_id(sc));
                            data.comments.insert(c, ws.get_comment(sc).cloned());
                            data.hyperlinks.insert(c, ws.get_hyperlink(sc).cloned());
                        }
                        src_snapshots.insert(dest_r, data);
                    }
                }

                let mut rec_changes = Vec::new();
                let mut ovr_changes = Vec::new();
                let mut cmt_changes = Vec::new();
                let mut hl_changes = Vec::new();
                let mut dirty_coords = Vec::new();

                {
                    let ws = wb.sheet_mut(&canonical)?;
                    let def_sid = ws.default_style_id();
                    let mut sorted_dests: Vec<u32> = per_row_cols.keys().copied().collect();
                    sorted_dests.sort_unstable();

                    for dest_r in sorted_dests {
                        let dest_idx = (dest_r - data_r0) as usize;
                        let src_r = data_r0 + perm[dest_idx] as u32;
                        let dr = dest_r as i32 - src_r as i32;
                        let cols = &per_row_cols[&dest_r];
                        let snap = &src_snapshots[&dest_r];
                        let dest_row_style = ws.get_row_style_override(dest_r)?;

                        for &c in cols {
                            let dc = CellCoord {
                                row: dest_r,
                                col: c,
                            };
                            let old_rec = ws.get_record(dc).cloned();
                            let old_ovr = ws.has_default_style_override(dc);
                            let old_cmt = ws.get_comment(dc).cloned();
                            let old_hl = ws.get_hyperlink(dc).cloned();

                            let src_eff_sid = snap.eff_styles[&c];
                            let dest_col_style = ws.get_col_style_override(c)?;
                            let dest_parent_sid =
                                resolve_parent_style(dest_row_style, dest_col_style, def_sid);
                            let (new_raw_sid, new_ovr) = if src_eff_sid == dest_parent_sid {
                                (0, false)
                            } else if src_eff_sid == 0 {
                                (0, true)
                            } else {
                                (src_eff_sid, false)
                            };

                            let new_rec = match &snap.records[&c] {
                                Some(sr) if sr.has_content() || new_raw_sid != 0 => {
                                    let mut nr = sr.clone();
                                    nr.style_id = new_raw_sid;
                                    if let Some(ref f_str) = nr.formula {
                                        if dr != 0 {
                                            nr.formula = Some(shift_formula(f_str, dr, 0));
                                        }
                                    }
                                    Some(nr)
                                }
                                _ if new_raw_sid != 0 => {
                                    Some(CellRecord::empty_with_style(new_raw_sid))
                                }
                                _ => None,
                            };

                            let new_cmt = snap.comments[&c].clone();
                            let new_hl = snap.hyperlinks[&c].clone();

                            if new_rec != old_rec {
                                ws.set_record(dc, new_rec.clone());
                                rec_changes.push((dc, old_rec, new_rec));
                            }
                            if new_ovr != old_ovr {
                                ws.set_default_style_override(dc, new_ovr);
                                ovr_changes.push((dc, old_ovr, new_ovr));
                            }
                            if new_cmt != old_cmt {
                                ws.set_comment(dc, new_cmt.clone());
                                cmt_changes.push((dc, old_cmt, new_cmt));
                            }
                            if new_hl != old_hl {
                                ws.set_hyperlink(dc, new_hl.clone());
                                hl_changes.push((dc, old_hl, new_hl));
                            }
                            dirty_coords.push(dc);
                        }
                    }
                }

                self.record_changes = rec_changes;
                self.override_changes = ovr_changes;
                self.comment_changes = cmt_changes;
                self.hyperlink_changes = hl_changes;
                self.dirty_coords = dirty_coords;
            }
        }

        // Update sortState on table AutoFilter, sheet AutoFilter, or sheet sortState
        let prev_hidden = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.manual_hidden_rows().clone(),
                ws.filter_hidden_rows().clone(),
            )
        };
        self.prev_hidden = Some(prev_hidden);

        if let Some((tid, tname)) = matched_table.clone() {
            let prev_af = wb
                .sheet(&canonical)?
                .tables()
                .iter()
                .find(|t| t.id == tid)
                .and_then(|t| t.auto_filter.clone());
            if let Some(mut next_af) = prev_af.clone() {
                next_af.sort_state = Some(normalized_spec);
                if let Some(tbl) = wb
                    .sheet_mut(&canonical)?
                    .tables_mut()
                    .iter_mut()
                    .find(|t| t.id == tid)
                {
                    tbl.auto_filter = Some(next_af.clone());
                }
                self.prev_table_af = Some((tid, prev_af));
                self.next_table_af = Some((tid, Some(next_af)));
            } else {
                let prev_ss = wb.sheet(&canonical)?.sort_state().cloned();
                wb.sheet_mut(&canonical)?
                    .set_sort_state(Some(normalized_spec.clone()));
                self.prev_sheet_sort = Some(prev_ss);
                self.next_sheet_sort = Some(Some(normalized_spec));
            }
            self.affected_tables.push(tname);
        } else {
            let prev_af = wb.sheet(&canonical)?.auto_filter().cloned();
            if let Some(mut next_af) = prev_af.clone() {
                if ranges_overlap((tl, br), next_af.range) {
                    next_af.sort_state = Some(normalized_spec);
                    wb.sheet_mut(&canonical)?
                        .set_auto_filter(Some(next_af.clone()));
                    self.prev_sheet_af = Some(prev_af);
                    self.next_sheet_af = Some(Some(next_af));
                } else {
                    let prev_ss = wb.sheet(&canonical)?.sort_state().cloned();
                    wb.sheet_mut(&canonical)?
                        .set_sort_state(Some(normalized_spec.clone()));
                    self.prev_sheet_sort = Some(prev_ss);
                    self.next_sheet_sort = Some(Some(normalized_spec));
                }
            } else {
                let prev_ss = wb.sheet(&canonical)?.sort_state().cloned();
                wb.sheet_mut(&canonical)?
                    .set_sort_state(Some(normalized_spec.clone()));
                self.prev_sheet_sort = Some(prev_ss);
                self.next_sheet_sort = Some(Some(normalized_spec));
            }
        }

        for &coord in &self.dirty_coords {
            wb.mark_cell_dirty(&canonical, coord);
            wb.mark_spill_blockers_in_rect(&canonical, coord, coord)?;
        }
        let (changed_rows, next_hidden) = capture_and_recompute_filter_hidden(wb, &canonical)?;
        for tname in &self.affected_tables {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        self.dirty_rows = changed_rows;
        self.next_hidden = Some(next_hidden);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::Sort)?;
        for &(coord, _, _) in &self.record_changes {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        for &(coord, _, _) in &self.override_changes {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        for &(coord, _, _) in &self.comment_changes {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        for &(coord, _, _) in &self.hyperlink_changes {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        self.apply_replay(wb, &canonical, false)
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let tl = CellCoord {
            row: self.spec.range.0.row.min(self.spec.range.1.row),
            col: self.spec.range.0.col.min(self.spec.range.1.col),
        };
        let br = CellCoord {
            row: self.spec.range.0.row.max(self.spec.range.1.row),
            col: self.spec.range.0.col.max(self.spec.range.1.col),
        };
        let keys = self
            .spec
            .keys
            .iter()
            .map(|k| (k.col_offset, k.order.to_typelib_i32()))
            .collect();
        vec![MacroAction::new(
            MacroActionKind::SortRange {
                sheet: canonical.clone(),
                tl,
                br,
                has_header: self.spec.has_header,
                case_sensitive: self.spec.case_sensitive,
                keys,
            },
            Some(canonical),
            Some(format!("{}:{}", tl.to_a1(), br.to_a1())),
            format!("Sort {}:{}", tl.to_a1(), br.to_a1()),
        )]
    }
}
