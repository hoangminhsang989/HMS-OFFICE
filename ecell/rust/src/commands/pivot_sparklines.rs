use std::collections::{HashMap, HashSet};

use crate::grid::{
    disambiguate_header_names, extract_pivot_drilldown, ranges_overlap, refresh_pivot_cache,
    refresh_pivot_table, slicer_items_snapshot, AnchorKind, CellCoord, CellRecord, CellStyle,
    ExcelTable, GridError, PivotCache, PivotCacheValue, PivotCalculatedField, PivotCalculatedItem,
    PivotDataField, PivotFieldSpec, PivotReportLayout, PivotSlicer, PivotSlicerUpdate, PivotTable,
    PivotTableStyleInfo, PivotTableUpdate, PivotTimeline, PivotTimelineUpdate, SheetPermission,
    SlicerCrossFilterType, SlicerSort, SparklineGroup, SparklineGroupUpdate, StoredValue,
    TimelineGranularity, Workbook, Worksheet,
};

use super::macro_rec::{MacroAction, MacroActionKind};
use super::Command;

pub(super) type CellBackupChange = (String, CellCoord, Option<CellRecord>, Option<CellRecord>);

pub(super) fn snapshot_sheets_before(
    wb: &Workbook,
    sheets: &[String],
) -> HashMap<String, Worksheet> {
    let mut out = HashMap::new();
    for s in sheets {
        let low = s.to_lowercase();
        if out.contains_key(&low) {
            continue;
        }
        if let Ok(ws) = wb.sheet(s) {
            out.insert(low, ws.clone());
        }
    }
    out
}

pub(super) fn collect_cell_diffs_and_mark_dirty(
    wb: &mut Workbook,
    before: &HashMap<String, Worksheet>,
    touched: &[(String, CellCoord)],
) -> Vec<CellBackupChange> {
    let mut seen: HashSet<(String, CellCoord)> = HashSet::new();
    let mut changes = Vec::new();
    for (sheet, coord) in touched {
        let low = sheet.to_lowercase();
        if !seen.insert((low.clone(), *coord)) {
            continue;
        }
        let canonical = wb
            .sheet(sheet)
            .map(|ws| ws.name().to_string())
            .unwrap_or_else(|_| sheet.clone());
        let old_rec = before
            .get(&low)
            .and_then(|ws| ws.get_record(*coord).cloned());
        let next_rec = wb
            .sheet(&canonical)
            .ok()
            .and_then(|ws| ws.get_record(*coord).cloned());
        if old_rec != next_rec {
            changes.push((canonical.clone(), *coord, old_rec, next_rec));
            wb.mark_cell_dirty(&canonical, *coord);
        }
    }
    changes
}

pub(super) fn replay_pivot_cell_changes(
    wb: &mut Workbook,
    changes: &[CellBackupChange],
    forward: bool,
) -> Result<(), GridError> {
    let iter: Box<dyn Iterator<Item = &CellBackupChange>> = if forward {
        Box::new(changes.iter())
    } else {
        Box::new(changes.iter().rev())
    };
    for (sheet, coord, old_rec, next_rec) in iter {
        let rec = if forward { next_rec } else { old_rec };
        wb.sheet_mut(sheet)?.set_record(*coord, rec.clone());
        wb.mark_cell_dirty(sheet, *coord);
    }
    Ok(())
}

fn clear_pivot_footprint_cells(
    wb: &mut Workbook,
    sheet: &str,
    bounds: Option<(CellCoord, CellCoord)>,
) -> Vec<(String, CellCoord)> {
    let mut cleared = Vec::new();
    let Some((tl, br)) = bounds else {
        return cleared;
    };
    let Ok(ws) = wb.sheet_mut(sheet) else {
        return cleared;
    };
    let canonical = ws.name().to_string();
    for r in tl.row..=br.row {
        for c in tl.col..=br.col {
            let coord = CellCoord { row: r, col: c };
            if ws.table_at(r, c).is_some() {
                continue;
            }
            if ws.get_record(coord).is_some() {
                ws.set_record(coord, None);
                cleared.push((canonical.clone(), coord));
            }
        }
    }
    cleared
}

fn ensure_unique_pivot_name_on_sheet(
    wb: &Workbook,
    sheet: &str,
    name: &str,
    ignore_id: Option<u32>,
) -> Result<(), GridError> {
    let trimmed = name.trim();
    if trimmed.is_empty() {
        return Err(GridError::InvalidPivotTable(
            "PivotTable name must not be empty".to_string(),
        ));
    }
    let conflict = wb.pivot_tables().iter().any(|p| {
        Some(p.id) != ignore_id
            && p.sheet.eq_ignore_ascii_case(sheet)
            && p.name.eq_ignore_ascii_case(trimmed)
    });
    if conflict {
        return Err(GridError::InvalidPivotTable(format!(
            "duplicate PivotTable name '{trimmed}' on sheet '{sheet}'"
        )));
    }
    Ok(())
}

#[derive(Debug, Clone)]
enum PivotCreateSource {
    Range {
        sheet: String,
        start: CellCoord,
        end: CellCoord,
    },
    Table {
        table_name: String,
    },
    ExistingCache {
        cache_id: u32,
    },
    DataModel {
        model_table: String,
    },
}

/// Creates a PivotTable (and new PivotCache when created from a range or table) with undo/redo.
#[derive(Debug, Clone)]
pub struct CreatePivotTableCommand {
    source: PivotCreateSource,
    dest_sheet: String,
    dest_top_left: CellCoord,
    name: Option<String>,
    fields: Vec<PivotFieldSpec>,
    data_fields: Vec<PivotDataField>,
    calculated_fields: Vec<PivotCalculatedField>,
    calculated_items: Vec<PivotCalculatedItem>,
    style: Option<PivotTableStyleInfo>,
    row_grand_totals: Option<bool>,
    col_grand_totals: Option<bool>,
    compact_layout: Option<bool>,
    report_layout: Option<PivotReportLayout>,
    repeat_all_labels: Option<bool>,
    insert_blank_rows: Option<bool>,
    values_in_rows: Option<bool>,
    created_cache: Option<PivotCache>,
    created_pivot: Option<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl CreatePivotTableCommand {
    pub fn from_range(
        source_sheet: impl Into<String>,
        start: CellCoord,
        end: CellCoord,
        dest_sheet: impl Into<String>,
        dest_top_left: CellCoord,
    ) -> Self {
        Self {
            source: PivotCreateSource::Range {
                sheet: source_sheet.into(),
                start,
                end,
            },
            dest_sheet: dest_sheet.into(),
            dest_top_left,
            name: None,
            fields: Vec::new(),
            data_fields: Vec::new(),
            calculated_fields: Vec::new(),
            calculated_items: Vec::new(),
            style: None,
            row_grand_totals: None,
            col_grand_totals: None,
            compact_layout: None,
            report_layout: None,
            repeat_all_labels: None,
            insert_blank_rows: None,
            values_in_rows: None,
            created_cache: None,
            created_pivot: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn from_table(
        table_name: impl Into<String>,
        dest_sheet: impl Into<String>,
        dest_top_left: CellCoord,
    ) -> Self {
        Self {
            source: PivotCreateSource::Table {
                table_name: table_name.into(),
            },
            dest_sheet: dest_sheet.into(),
            dest_top_left,
            name: None,
            fields: Vec::new(),
            data_fields: Vec::new(),
            calculated_fields: Vec::new(),
            calculated_items: Vec::new(),
            style: None,
            row_grand_totals: None,
            col_grand_totals: None,
            compact_layout: None,
            report_layout: None,
            repeat_all_labels: None,
            insert_blank_rows: None,
            values_in_rows: None,
            created_cache: None,
            created_pivot: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn from_cache(
        cache_id: u32,
        dest_sheet: impl Into<String>,
        dest_top_left: CellCoord,
    ) -> Self {
        Self {
            source: PivotCreateSource::ExistingCache { cache_id },
            dest_sheet: dest_sheet.into(),
            dest_top_left,
            name: None,
            fields: Vec::new(),
            data_fields: Vec::new(),
            calculated_fields: Vec::new(),
            calculated_items: Vec::new(),
            style: None,
            row_grand_totals: None,
            col_grand_totals: None,
            compact_layout: None,
            report_layout: None,
            repeat_all_labels: None,
            insert_blank_rows: None,
            values_in_rows: None,
            created_cache: None,
            created_pivot: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn from_data_model(
        model_table: impl Into<String>,
        dest_sheet: impl Into<String>,
        dest_top_left: CellCoord,
    ) -> Self {
        Self {
            source: PivotCreateSource::DataModel {
                model_table: model_table.into(),
            },
            dest_sheet: dest_sheet.into(),
            dest_top_left,
            name: None,
            fields: Vec::new(),
            data_fields: Vec::new(),
            calculated_fields: Vec::new(),
            calculated_items: Vec::new(),
            style: None,
            row_grand_totals: None,
            col_grand_totals: None,
            compact_layout: None,
            report_layout: None,
            repeat_all_labels: None,
            insert_blank_rows: None,
            values_in_rows: None,
            created_cache: None,
            created_pivot: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn with_name(mut self, name: impl Into<String>) -> Self {
        self.name = Some(name.into());
        self
    }

    pub fn with_fields(mut self, fields: Vec<PivotFieldSpec>) -> Self {
        self.fields = fields;
        self
    }

    pub fn with_data_fields(mut self, data_fields: Vec<PivotDataField>) -> Self {
        self.data_fields = data_fields;
        self
    }

    pub fn with_calculated_fields(mut self, calc_fields: Vec<PivotCalculatedField>) -> Self {
        self.calculated_fields = calc_fields;
        self
    }

    pub fn with_calculated_items(mut self, calc_items: Vec<PivotCalculatedItem>) -> Self {
        self.calculated_items = calc_items;
        self
    }

    pub fn with_style(mut self, style: PivotTableStyleInfo) -> Self {
        self.style = Some(style);
        self
    }

    pub fn with_row_grand_totals(mut self, show: bool) -> Self {
        self.row_grand_totals = Some(show);
        self
    }

    pub fn with_col_grand_totals(mut self, show: bool) -> Self {
        self.col_grand_totals = Some(show);
        self
    }

    pub fn with_compact_layout(mut self, compact: bool) -> Self {
        self.compact_layout = Some(compact);
        self
    }

    pub fn with_report_layout(mut self, layout: PivotReportLayout) -> Self {
        self.report_layout = Some(layout);
        self.compact_layout = Some(layout == PivotReportLayout::Compact);
        self
    }

    pub fn with_repeat_all_labels(mut self, repeat: bool) -> Self {
        self.repeat_all_labels = Some(repeat);
        self
    }

    pub fn with_insert_blank_rows(mut self, insert: bool) -> Self {
        self.insert_blank_rows = Some(insert);
        self
    }

    pub fn with_values_in_rows(mut self, values_in_rows: bool) -> Self {
        self.values_in_rows = Some(values_in_rows);
        self
    }

    pub fn created_pivot_id(&self) -> Option<u32> {
        self.created_pivot.as_ref().map(|p| p.id)
    }

    pub fn created_cache_id(&self) -> Option<u32> {
        self.created_pivot.as_ref().map(|p| p.cache_id)
    }
}

impl Command for CreatePivotTableCommand {
    fn label(&self) -> &str {
        "Create PivotTable"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical_dest = wb.sheet(&self.dest_sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical_dest, SheetPermission::PivotTables)?;
        if self.executed_once {
            if let Some(cache) = &self.created_cache {
                wb.insert_pivot_cache_direct(cache.clone());
            }
            if let Some(pt) = &self.created_pivot {
                wb.insert_pivot_table_direct(pt.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }
        let pivot_name = match &self.name {
            Some(n) => {
                ensure_unique_pivot_name_on_sheet(wb, &canonical_dest, n, None)?;
                n.trim().to_string()
            }
            None => wb.next_default_pivot_name(),
        };

        let (created_cache, cache_id) = match &self.source {
            PivotCreateSource::Range { sheet, start, end } => {
                let src_sheet = wb.sheet(sheet)?.name().to_string();
                let tl = CellCoord {
                    row: start.row.min(end.row),
                    col: start.col.min(end.col),
                };
                let br = CellCoord {
                    row: start.row.max(end.row),
                    col: start.col.max(end.col),
                };
                if br.row <= tl.row {
                    return Err(GridError::InvalidPivotTable(
                        "source range must include header row and at least one data row"
                            .to_string(),
                    ));
                }
                let cid = wb.next_pivot_cache_id();
                let mut cache = PivotCache::new_range(cid, src_sheet, tl, br);
                refresh_pivot_cache(wb, &mut cache)?;
                (Some(cache), cid)
            }
            PivotCreateSource::Table { table_name } => {
                let (_, tbl) = wb
                    .find_table_by_name(table_name)
                    .ok_or_else(|| GridError::TableNotFound(table_name.clone()))?;
                let cid = wb.next_pivot_cache_id();
                let tname = tbl.name.clone();
                let mut cache = PivotCache::new_table(cid, tname);
                refresh_pivot_cache(wb, &mut cache)?;
                (Some(cache), cid)
            }
            PivotCreateSource::ExistingCache { cache_id } => {
                if wb.get_pivot_cache(*cache_id).is_none() {
                    return Err(GridError::PivotCacheNotFound(*cache_id));
                }
                (None, *cache_id)
            }
            PivotCreateSource::DataModel { model_table } => {
                let tbl = wb.data_model().table(model_table).ok_or_else(|| {
                    GridError::InvalidPivotTable(format!(
                        "Data Model table '{model_table}' not found"
                    ))
                })?;
                let tname = tbl.name.clone();
                let cid = wb.next_pivot_cache_id();
                let mut cache = PivotCache::new_data_model(cid, tname);
                refresh_pivot_cache(wb, &mut cache)?;
                (Some(cache), cid)
            }
        };

        let pid = wb.next_pivot_table_id();
        let mut pt = PivotTable::new(
            pid,
            pivot_name,
            cache_id,
            canonical_dest.clone(),
            self.dest_top_left,
        );
        pt.fields = self.fields.clone();
        pt.data_fields = self.data_fields.clone();
        pt.calculated_fields = self.calculated_fields.clone();
        pt.calculated_items = self.calculated_items.clone();
        if let Some(st) = &self.style {
            pt.style = st.clone();
        }
        if let Some(rg) = self.row_grand_totals {
            pt.row_grand_totals = rg;
        }
        if let Some(cg) = self.col_grand_totals {
            pt.col_grand_totals = cg;
        }
        if let Some(rl) = self.report_layout {
            pt.report_layout = rl;
            pt.compact_layout = rl == PivotReportLayout::Compact;
        } else if let Some(compact) = self.compact_layout {
            pt.compact_layout = compact;
            if compact {
                pt.report_layout = PivotReportLayout::Compact;
            }
        }
        if let Some(rep) = self.repeat_all_labels {
            pt.repeat_all_labels = rep;
        }
        if let Some(blank) = self.insert_blank_rows {
            pt.insert_blank_rows = blank;
        }
        if let Some(vir) = self.values_in_rows {
            pt.values_in_rows = vir;
        }
        pt.validate()?;

        let ws_before = snapshot_sheets_before(wb, &[canonical_dest]);
        if let Some(cache) = &created_cache {
            wb.insert_pivot_cache_direct(cache.clone());
        }
        wb.insert_pivot_table_direct(pt);

        let touched = match refresh_pivot_table(wb, pid, false) {
            Ok(t) => t,
            Err(e) => {
                let _ = wb.remove_pivot_table_direct(pid);
                if let Some(cache) = &created_cache {
                    let _ = wb.remove_pivot_cache_direct(cache.id);
                }
                return Err(e);
            }
        };

        self.cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
        self.created_cache = created_cache;
        self.created_pivot = wb.get_pivot_table(pid).cloned();
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(pt) = &self.created_pivot {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        if let Some(pt) = &self.created_pivot {
            let _ = wb.remove_pivot_table_direct(pt.id);
        }
        if let Some(cache) = &self.created_cache {
            let _ = wb.remove_pivot_cache_direct(cache.id);
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let sheet = self
            .created_pivot
            .as_ref()
            .map(|p| p.sheet.clone())
            .unwrap_or_else(|| {
                wb.sheet(&self.dest_sheet)
                    .map(|s| s.name().to_string())
                    .unwrap_or_else(|_| self.dest_sheet.clone())
            });
        let name = self
            .created_pivot
            .as_ref()
            .map(|p| p.name.clone())
            .or_else(|| self.name.clone())
            .unwrap_or_else(|| "PivotTable".to_string());
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "create".to_string(),
                detail: format!("{name} at {}", self.dest_top_left.to_a1()),
            },
            Some(sheet),
            Some(name.clone()),
            format!("Create PivotTable '{name}'"),
        )]
    }
}

#[derive(Debug, Clone)]
enum UpdatePivotMode {
    Patch(PivotTableUpdate),
    Replace(Box<PivotTable>),
}

/// Updates an existing PivotTable's fields, calculated fields, layout, style, or destination with undo/redo.
#[derive(Debug, Clone)]
pub struct UpdatePivotTableCommand {
    pivot_id: u32,
    mode: UpdatePivotMode,
    refresh_cache: bool,
    source: Option<PivotCreateSource>,
    prev_cache: Option<PivotCache>,
    next_cache: Option<PivotCache>,
    prev_pivot: Option<PivotTable>,
    next_pivot: Option<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl UpdatePivotTableCommand {
    pub fn patch(pivot_id: u32, update: PivotTableUpdate) -> Self {
        Self {
            pivot_id,
            mode: UpdatePivotMode::Patch(update),
            refresh_cache: false,
            source: None,
            prev_cache: None,
            next_cache: None,
            prev_pivot: None,
            next_pivot: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn replace(updated: PivotTable) -> Self {
        let pivot_id = updated.id;
        Self {
            pivot_id,
            mode: UpdatePivotMode::Replace(Box::new(updated)),
            refresh_cache: false,
            source: None,
            prev_cache: None,
            next_cache: None,
            prev_pivot: None,
            next_pivot: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    /// Takes the data from other cells from now on.
    pub fn with_range(
        mut self,
        sheet: impl Into<String>,
        start: CellCoord,
        end: CellCoord,
    ) -> Self {
        let sheet = sheet.into();
        self.source = Some(PivotCreateSource::Range { sheet, start, end });
        self.refresh_cache = true;
        self
    }

    /// Takes the data from a table from now on.
    pub fn with_table(mut self, table_name: impl Into<String>) -> Self {
        let table_name = table_name.into();
        self.source = Some(PivotCreateSource::Table { table_name });
        self.refresh_cache = true;
        self
    }

    pub fn with_refresh_cache(mut self, refresh: bool) -> Self {
        self.refresh_cache = refresh;
        self
    }
}

impl Command for UpdatePivotTableCommand {
    fn label(&self) -> &str {
        "Update PivotTable"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if self.executed_once {
            if let Some(ref p) = self.prev_pivot {
                wb.ensure_sheet_permission(&p.sheet, SheetPermission::PivotTables)?;
            }
            if let Some(ref p) = self.next_pivot {
                wb.ensure_sheet_permission(&p.sheet, SheetPermission::PivotTables)?;
            }
            if let Some(c) = &self.next_cache {
                wb.restore_pivot_cache_direct(c.clone());
            }
            if let Some(p) = &self.next_pivot {
                wb.restore_pivot_table_direct(p.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let prev_pivot = wb
            .get_pivot_table(self.pivot_id)
            .cloned()
            .ok_or(GridError::PivotTableNotFound(self.pivot_id))?;
        let mut candidate = match &self.mode {
            UpdatePivotMode::Patch(upd) => {
                let mut next = prev_pivot.clone();
                next.apply_update(upd);
                next
            }
            UpdatePivotMode::Replace(rep) => {
                let mut next = (**rep).clone();
                next.id = prev_pivot.id;
                next.cache_id = prev_pivot.cache_id;
                next
            }
        };
        candidate.sheet = wb.sheet(&candidate.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&prev_pivot.sheet, SheetPermission::PivotTables)?;
        wb.ensure_sheet_permission(&candidate.sheet, SheetPermission::PivotTables)?;
        ensure_unique_pivot_name_on_sheet(
            wb,
            &candidate.sheet,
            &candidate.name,
            Some(candidate.id),
        )?;
        candidate.validate()?;

        let sheet_changed = !candidate.sheet.eq_ignore_ascii_case(&prev_pivot.sheet);
        if sheet_changed {
            candidate.occupied_bounds = None;
        } else {
            candidate.occupied_bounds = prev_pivot.occupied_bounds;
        }

        let prev_cache = wb
            .get_pivot_cache(prev_pivot.cache_id)
            .cloned()
            .ok_or(GridError::PivotCacheNotFound(prev_pivot.cache_id))?;

        let mut affected_sheets = vec![prev_pivot.sheet.clone()];
        if sheet_changed {
            affected_sheets.push(candidate.sheet.clone());
        }
        let ws_before = snapshot_sheets_before(wb, &affected_sheets);

        if self.source.is_some() {
            let mut other = prev_cache.clone();
            match &self.source {
                Some(PivotCreateSource::Range { sheet, start, end }) => {
                    other.source_sheet = wb.sheet(sheet)?.name().to_string();
                    other.source_range = Some((*start, *end));
                    (other.source_table, other.source_model_table) = (None, None);
                }
                Some(PivotCreateSource::Table { table_name }) => {
                    other.source_table = Some(table_name.clone());
                    (other.source_range, other.source_model_table) = (None, None);
                }
                _ => {}
            }
            // Fields that the new source does not have go.
            refresh_pivot_cache(wb, &mut other)?;
            candidate
                .fields
                .retain(|f| other.field_index(&f.name).is_some());
            candidate
                .data_fields
                .retain(|d| other.field_index(&d.field_name).is_some());
            wb.restore_pivot_cache_direct(other);
        }
        wb.restore_pivot_table_direct(candidate);
        let mut touched = match refresh_pivot_table(wb, self.pivot_id, self.refresh_cache) {
            Ok(t) => t,
            Err(e) => {
                wb.restore_pivot_table_direct(prev_pivot);
                wb.restore_pivot_cache_direct(prev_cache);
                return Err(e);
            }
        };
        if sheet_changed {
            let cleared_old =
                clear_pivot_footprint_cells(wb, &prev_pivot.sheet, prev_pivot.occupied_bounds);
            touched.extend(cleared_old);
        }

        self.cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
        self.prev_pivot = Some(prev_pivot);
        self.next_pivot = wb.get_pivot_table(self.pivot_id).cloned();
        if self.refresh_cache {
            self.prev_cache = Some(prev_cache.clone());
            self.next_cache = wb.get_pivot_cache(prev_cache.id).cloned();
        }
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(ref p) = self.prev_pivot {
            wb.ensure_sheet_permission(&p.sheet, SheetPermission::PivotTables)?;
        }
        if let Some(ref p) = self.next_pivot {
            wb.ensure_sheet_permission(&p.sheet, SheetPermission::PivotTables)?;
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        if let Some(c) = &self.prev_cache {
            wb.restore_pivot_cache_direct(c.clone());
        }
        if let Some(p) = &self.prev_pivot {
            wb.restore_pivot_table_direct(p.clone());
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let pt = self
            .next_pivot
            .as_ref()
            .or_else(|| wb.get_pivot_table(self.pivot_id));
        let sheet = pt.map(|p| p.sheet.clone()).unwrap_or_default();
        let name = pt
            .map(|p| p.name.clone())
            .unwrap_or_else(|| format!("id={}", self.pivot_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "update".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name.clone()),
            format!("Update PivotTable '{name}'"),
        )]
    }
}

#[derive(Debug, Clone)]
enum RefreshTarget {
    Pivot(u32),
    Cache(u32),
}

/// Refreshes a single PivotTable or an entire PivotCache and all attached PivotTables.
#[derive(Debug, Clone)]
pub struct RefreshPivotTableCommand {
    target: RefreshTarget,
    prev_cache: Option<PivotCache>,
    next_cache: Option<PivotCache>,
    prev_tables: Vec<PivotTable>,
    next_tables: Vec<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl RefreshPivotTableCommand {
    pub fn new(pivot_id: u32) -> Self {
        Self::for_pivot(pivot_id)
    }

    pub fn for_pivot(pivot_id: u32) -> Self {
        Self {
            target: RefreshTarget::Pivot(pivot_id),
            prev_cache: None,
            next_cache: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn for_cache(cache_id: u32) -> Self {
        Self {
            target: RefreshTarget::Cache(cache_id),
            prev_cache: None,
            next_cache: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for RefreshPivotTableCommand {
    fn label(&self) -> &str {
        "Refresh PivotTable"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if self.executed_once {
            for pt in &self.next_tables {
                wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
            }
            if let Some(c) = &self.next_cache {
                wb.restore_pivot_cache_direct(c.clone());
            }
            for pt in &self.next_tables {
                wb.restore_pivot_table_direct(pt.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let (cache_id, target_pids) = match self.target {
            RefreshTarget::Pivot(pid) => {
                let pt = wb
                    .get_pivot_table(pid)
                    .ok_or(GridError::PivotTableNotFound(pid))?;
                wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
                (pt.cache_id, vec![pid])
            }
            RefreshTarget::Cache(cid) => {
                if wb.get_pivot_cache(cid).is_none() {
                    return Err(GridError::PivotCacheNotFound(cid));
                }
                let pids: Vec<u32> = wb
                    .pivot_tables()
                    .iter()
                    .filter(|p| p.cache_id == cid)
                    .map(|p| p.id)
                    .collect();
                for &pid in &pids {
                    if let Some(pt) = wb.get_pivot_table(pid) {
                        wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
                    }
                }
                (cid, pids)
            }
        };

        let prev_cache = wb
            .get_pivot_cache(cache_id)
            .cloned()
            .ok_or(GridError::PivotCacheNotFound(cache_id))?;
        let prev_tables: Vec<PivotTable> = target_pids
            .iter()
            .filter_map(|id| wb.get_pivot_table(*id).cloned())
            .collect();
        let sheets: Vec<String> = prev_tables.iter().map(|p| p.sheet.clone()).collect();
        let ws_before = snapshot_sheets_before(wb, &sheets);

        let mut next_cache = prev_cache.clone();
        refresh_pivot_cache(wb, &mut next_cache)?;
        wb.restore_pivot_cache_direct(next_cache);

        let mut all_touched = Vec::new();
        for &pid in &target_pids {
            match refresh_pivot_table(wb, pid, false) {
                Ok(t) => all_touched.extend(t),
                Err(e) => {
                    wb.restore_pivot_cache_direct(prev_cache);
                    for p in &prev_tables {
                        wb.restore_pivot_table_direct(p.clone());
                    }
                    let diffs = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &all_touched);
                    let _ = replay_pivot_cell_changes(wb, &diffs, false);
                    return Err(e);
                }
            }
        }

        self.cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &all_touched);
        self.prev_cache = Some(prev_cache);
        self.next_cache = wb.get_pivot_cache(cache_id).cloned();
        self.next_tables = target_pids
            .iter()
            .filter_map(|id| wb.get_pivot_table(*id).cloned())
            .collect();
        self.prev_tables = prev_tables;
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        for pt in &self.prev_tables {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        if let Some(c) = &self.prev_cache {
            wb.restore_pivot_cache_direct(c.clone());
        }
        for pt in &self.prev_tables {
            wb.restore_pivot_table_direct(pt.clone());
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let (sheet, detail) = match self.target {
            RefreshTarget::Pivot(pid) => {
                let pt = self
                    .next_tables
                    .iter()
                    .find(|p| p.id == pid)
                    .or_else(|| wb.get_pivot_table(pid));
                (
                    pt.map(|p| p.sheet.clone()).unwrap_or_default(),
                    pt.map(|p| p.name.clone())
                        .unwrap_or_else(|| format!("pivot_id={pid}")),
                )
            }
            RefreshTarget::Cache(cid) => (
                self.next_tables
                    .first()
                    .map(|p| p.sheet.clone())
                    .unwrap_or_default(),
                format!("cache_id={cid}"),
            ),
        };
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "refresh".to_string(),
                detail: detail.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(detail),
            "Refresh PivotTable",
        )]
    }
}

/// Deletes a PivotTable, clears its materialized footprint, and cleans up orphaned slicers/caches.
#[derive(Debug, Clone)]
pub struct DeletePivotTableCommand {
    pivot_id: u32,
    removed_pivot: Option<PivotTable>,
    removed_cache: Option<PivotCache>,
    prev_slicers: Vec<PivotSlicer>,
    next_slicers: Vec<PivotSlicer>,
    removed_slicers: Vec<PivotSlicer>,
    prev_timelines: Vec<PivotTimeline>,
    next_timelines: Vec<PivotTimeline>,
    removed_timelines: Vec<PivotTimeline>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl DeletePivotTableCommand {
    pub fn new(pivot_id: u32) -> Self {
        Self {
            pivot_id,
            removed_pivot: None,
            removed_cache: None,
            prev_slicers: Vec::new(),
            next_slicers: Vec::new(),
            removed_slicers: Vec::new(),
            prev_timelines: Vec::new(),
            next_timelines: Vec::new(),
            removed_timelines: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for DeletePivotTableCommand {
    fn label(&self) -> &str {
        "Delete PivotTable"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref pt) = self.removed_pivot {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        } else if let Some(pt) = wb.get_pivot_table(self.pivot_id) {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        }
        if self.executed_once {
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            if let Some(pt) = &self.removed_pivot {
                let _ = wb.remove_pivot_table_direct(pt.id);
            }
            for sl in &self.removed_slicers {
                let _ = wb.remove_pivot_slicer_direct(sl.id);
            }
            for sl in &self.next_slicers {
                wb.restore_pivot_slicer_direct(sl.clone());
            }
            for tl in &self.removed_timelines {
                let _ = wb.remove_pivot_timeline_direct(tl.id);
            }
            for tl in &self.next_timelines {
                wb.restore_pivot_timeline_direct(tl.clone());
            }
            if let Some(c) = &self.removed_cache {
                let _ = wb.remove_pivot_cache_direct(c.id);
            }
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let removed_pivot = wb.remove_pivot_table_direct(self.pivot_id)?;
        let ws_before = snapshot_sheets_before(wb, std::slice::from_ref(&removed_pivot.sheet));
        let cleared =
            clear_pivot_footprint_cells(wb, &removed_pivot.sheet, removed_pivot.occupied_bounds);
        self.cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &cleared);

        let cid = removed_pivot.cache_id;
        let remaining_cache_pivots: Vec<u32> = wb
            .pivot_tables()
            .iter()
            .filter(|p| p.cache_id == cid)
            .map(|p| p.id)
            .collect();

        let mut prev_slicers = Vec::new();
        let mut next_slicers = Vec::new();
        let mut removed_slicers = Vec::new();
        let slicer_ids: Vec<u32> = wb
            .pivot_slicers()
            .iter()
            .filter(|s| s.pivot_cache_id == cid)
            .map(|s| s.id)
            .collect();
        for sid in slicer_ids {
            if let Some(sl) = wb.get_pivot_slicer(sid).cloned() {
                if remaining_cache_pivots.is_empty() {
                    let removed = wb.remove_pivot_slicer_direct(sid)?;
                    removed_slicers.push(removed);
                } else if sl.target_pivot_ids.contains(&self.pivot_id) {
                    let mut updated = sl.clone();
                    updated.target_pivot_ids.retain(|&id| id != self.pivot_id);
                    if updated.target_pivot_ids.is_empty() {
                        let removed = wb.remove_pivot_slicer_direct(sid)?;
                        removed_slicers.push(removed);
                    } else {
                        prev_slicers.push(sl);
                        wb.restore_pivot_slicer_direct(updated.clone());
                        next_slicers.push(updated);
                    }
                }
            }
        }

        let mut prev_timelines = Vec::new();
        let mut next_timelines = Vec::new();
        let mut removed_timelines = Vec::new();
        let timeline_ids: Vec<u32> = wb
            .pivot_timelines()
            .iter()
            .filter(|t| t.pivot_cache_id == cid)
            .map(|t| t.id)
            .collect();
        for tid in timeline_ids {
            if let Some(tl) = wb.get_pivot_timeline(tid).cloned() {
                if remaining_cache_pivots.is_empty() {
                    let removed = wb.remove_pivot_timeline_direct(tid)?;
                    removed_timelines.push(removed);
                } else if tl.target_pivot_ids.contains(&self.pivot_id) {
                    let mut updated = tl.clone();
                    updated.target_pivot_ids.retain(|&id| id != self.pivot_id);
                    if updated.target_pivot_ids.is_empty() {
                        let removed = wb.remove_pivot_timeline_direct(tid)?;
                        removed_timelines.push(removed);
                    } else {
                        prev_timelines.push(tl);
                        wb.restore_pivot_timeline_direct(updated.clone());
                        next_timelines.push(updated);
                    }
                }
            }
        }

        let removed_cache = if remaining_cache_pivots.is_empty()
            && !wb.pivot_slicers().iter().any(|s| s.pivot_cache_id == cid)
            && !wb.pivot_timelines().iter().any(|t| t.pivot_cache_id == cid)
        {
            wb.remove_pivot_cache_direct(cid).ok()
        } else {
            None
        };

        self.removed_pivot = Some(removed_pivot);
        self.removed_cache = removed_cache;
        self.prev_slicers = prev_slicers;
        self.next_slicers = next_slicers;
        self.removed_slicers = removed_slicers;
        self.prev_timelines = prev_timelines;
        self.next_timelines = next_timelines;
        self.removed_timelines = removed_timelines;
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(ref pt) = self.removed_pivot {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        }
        for sl in &self.removed_slicers {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
        }
        for tl in &self.removed_timelines {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
        }
        if let Some(c) = &self.removed_cache {
            wb.restore_pivot_cache_direct(c.clone());
        }
        if let Some(pt) = &self.removed_pivot {
            wb.restore_pivot_table_direct(pt.clone());
        }
        for sl in &self.removed_slicers {
            wb.restore_pivot_slicer_direct(sl.clone());
        }
        for sl in &self.prev_slicers {
            wb.restore_pivot_slicer_direct(sl.clone());
        }
        for tl in &self.removed_timelines {
            wb.restore_pivot_timeline_direct(tl.clone());
        }
        for tl in &self.prev_timelines {
            wb.restore_pivot_timeline_direct(tl.clone());
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        let sheet = self
            .removed_pivot
            .as_ref()
            .map(|p| p.sheet.clone())
            .unwrap_or_default();
        let name = self
            .removed_pivot
            .as_ref()
            .map(|p| p.name.clone())
            .unwrap_or_else(|| format!("id={}", self.pivot_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "delete".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name.clone()),
            format!("Delete PivotTable '{name}'"),
        )]
    }
}

/// Creates a PivotSlicer bound to a PivotCache field and worksheet anchor with undo/redo.
#[derive(Debug, Clone)]
pub struct CreatePivotSlicerCommand {
    cache_id: u32,
    field_name: String,
    sheet: String,
    anchor: AnchorKind,
    name: Option<String>,
    caption: Option<String>,
    target_pivot_ids: Vec<u32>,
    cross_filter: SlicerCrossFilterType,
    sort_order: SlicerSort,
    style_name: Option<String>,
    column_count: u32,
    row_height_emu: u32,
    created_slicer: Option<PivotSlicer>,
    executed_once: bool,
}

impl CreatePivotSlicerCommand {
    pub fn new(
        cache_id: u32,
        field_name: impl Into<String>,
        sheet: impl Into<String>,
        anchor: AnchorKind,
    ) -> Self {
        Self {
            cache_id,
            field_name: field_name.into(),
            sheet: sheet.into(),
            anchor,
            name: None,
            caption: None,
            target_pivot_ids: Vec::new(),
            cross_filter: SlicerCrossFilterType::ShowItemsWithDataAtTop,
            sort_order: SlicerSort::DataSourceOrder,
            style_name: Some("SlicerStyleLight1".to_string()),
            column_count: 1,
            row_height_emu: 228_600,
            created_slicer: None,
            executed_once: false,
        }
    }

    pub fn with_name(mut self, name: impl Into<String>) -> Self {
        self.name = Some(name.into());
        self
    }

    pub fn with_caption(mut self, caption: impl Into<String>) -> Self {
        self.caption = Some(caption.into());
        self
    }

    pub fn with_target_pivots(mut self, pivot_ids: Vec<u32>) -> Self {
        self.target_pivot_ids = pivot_ids;
        self
    }

    pub fn with_cross_filter(mut self, cf: SlicerCrossFilterType) -> Self {
        self.cross_filter = cf;
        self
    }

    pub fn with_sort_order(mut self, sort: SlicerSort) -> Self {
        self.sort_order = sort;
        self
    }

    pub fn with_style_name(mut self, style: Option<String>) -> Self {
        self.style_name = style;
        self
    }

    pub fn with_column_count(mut self, cols: u32) -> Self {
        self.column_count = cols.max(1);
        self
    }

    pub fn with_row_height_emu(mut self, height_emu: u32) -> Self {
        self.row_height_emu = height_emu.max(1);
        self
    }

    pub fn created_slicer_id(&self) -> Option<u32> {
        self.created_slicer.as_ref().map(|s| s.id)
    }
}

impl Command for CreatePivotSlicerCommand {
    fn label(&self) -> &str {
        "Create Slicer"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::PivotTables)?;
        if self.executed_once {
            if let Some(sl) = &self.created_slicer {
                wb.insert_pivot_slicer_direct(sl.clone());
            }
            return Ok(());
        }

        let canonical_sheet = wb.sheet(&self.sheet)?.name().to_string();
        let cache = wb
            .get_pivot_cache(self.cache_id)
            .ok_or(GridError::PivotCacheNotFound(self.cache_id))?;
        let fi = cache.field_index(&self.field_name).ok_or_else(|| {
            GridError::InvalidPivotTable(format!(
                "slicer field '{}' not found in PivotCache {}",
                self.field_name, self.cache_id
            ))
        })?;
        if !cache.fields[fi].database_field {
            return Err(GridError::InvalidPivotTable(format!(
                "slicer cannot use calculated field '{}'",
                cache.fields[fi].name
            )));
        }
        let canonical_field = cache.fields[fi].name.clone();
        for &pid in &self.target_pivot_ids {
            let pt = wb
                .get_pivot_table(pid)
                .ok_or(GridError::PivotTableNotFound(pid))?;
            if pt.cache_id != self.cache_id {
                return Err(GridError::InvalidPivotTable(format!(
                    "PivotTable {pid} does not share PivotCache {}",
                    self.cache_id
                )));
            }
        }

        let id = wb.next_pivot_slicer_id();
        let name = match &self.name {
            Some(n) if !n.trim().is_empty() => n.trim().to_string(),
            _ => wb.next_default_slicer_name(),
        };
        let caption = self
            .caption
            .clone()
            .filter(|c| !c.trim().is_empty())
            .unwrap_or_else(|| canonical_field.clone());
        let cache_name = format!(
            "Slicer_{}_{}",
            canonical_field
                .chars()
                .map(|c| if c.is_ascii_alphanumeric() { c } else { '_' })
                .collect::<String>(),
            id
        );

        let slicer = PivotSlicer {
            id,
            name,
            caption,
            cache_name,
            pivot_cache_id: self.cache_id,
            field_name: canonical_field,
            target_pivot_ids: self.target_pivot_ids.clone(),
            selected_items: None,
            cross_filter: self.cross_filter,
            sort_order: self.sort_order,
            sheet: canonical_sheet,
            anchor: self.anchor.clone(),
            style_name: self.style_name.clone(),
            column_count: self.column_count.max(1),
            row_height_emu: self.row_height_emu.max(1),
        };
        slicer.validate()?;
        wb.insert_pivot_slicer_direct(slicer.clone());
        self.created_slicer = Some(slicer);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(sl) = &self.created_slicer {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
            let _ = wb.remove_pivot_slicer_direct(sl.id);
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = self
            .created_slicer
            .as_ref()
            .map(|s| s.sheet.clone())
            .unwrap_or_else(|| {
                wb.sheet(&self.sheet)
                    .map(|s| s.name().to_string())
                    .unwrap_or_else(|_| self.sheet.clone())
            });
        let name = self
            .created_slicer
            .as_ref()
            .map(|s| s.name.clone())
            .or_else(|| self.name.clone())
            .unwrap_or_else(|| self.field_name.clone());
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: canonical.clone(),
                op: "create_slicer".to_string(),
                detail: format!("{name} ({})", self.field_name),
            },
            Some(canonical),
            Some(name),
            format!("Create Slicer for '{}'", self.field_name),
        )]
    }
}

#[derive(Debug, Clone)]
enum SlicerSelectionOp {
    Toggle { item: String, multi_select: bool },
    Set(Option<HashSet<String>>),
    Clear,
}

/// Updates a PivotSlicer's selected items and cascades updates to linked PivotTables with undo/redo.
#[derive(Debug, Clone)]
pub struct ToggleSlicerSelectionCommand {
    slicer_id: u32,
    op: SlicerSelectionOp,
    prev_slicer: Option<PivotSlicer>,
    next_slicer: Option<PivotSlicer>,
    prev_tables: Vec<PivotTable>,
    next_tables: Vec<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl ToggleSlicerSelectionCommand {
    pub fn toggle(slicer_id: u32, item: impl Into<String>, multi_select: bool) -> Self {
        Self {
            slicer_id,
            op: SlicerSelectionOp::Toggle {
                item: item.into(),
                multi_select,
            },
            prev_slicer: None,
            next_slicer: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn set_selection(slicer_id: u32, selected_items: Option<Vec<String>>) -> Self {
        let mapped = selected_items.map(|v| v.into_iter().collect());
        Self {
            slicer_id,
            op: SlicerSelectionOp::Set(mapped),
            prev_slicer: None,
            next_slicer: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn clear(slicer_id: u32) -> Self {
        Self {
            slicer_id,
            op: SlicerSelectionOp::Clear,
            prev_slicer: None,
            next_slicer: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for ToggleSlicerSelectionCommand {
    fn label(&self) -> &str {
        "Toggle Slicer Filter"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(sl) = wb.get_pivot_slicer(self.slicer_id) {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
            let target_sheets: Vec<String> = wb
                .pivot_tables()
                .iter()
                .filter(|pt| sl.targets_pivot(pt))
                .map(|pt| pt.sheet.clone())
                .collect();
            for sh in target_sheets {
                wb.ensure_sheet_permission(&sh, SheetPermission::PivotTables)?;
            }
        }
        if self.executed_once {
            if let Some(sl) = &self.next_slicer {
                wb.restore_pivot_slicer_direct(sl.clone());
            }
            for pt in &self.next_tables {
                wb.restore_pivot_table_direct(pt.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let prev_slicer = wb
            .get_pivot_slicer(self.slicer_id)
            .cloned()
            .ok_or(GridError::PivotSlicerNotFound(self.slicer_id))?;
        let mut next_slicer = prev_slicer.clone();

        match &self.op {
            SlicerSelectionOp::Clear => {
                next_slicer.selected_items = None;
            }
            SlicerSelectionOp::Set(items) => {
                next_slicer.selected_items = items.clone();
            }
            SlicerSelectionOp::Toggle { item, multi_select } => {
                let all_items: Vec<String> = slicer_items_snapshot(wb, self.slicer_id)
                    .map(|items| items.into_iter().map(|it| it.value).collect())
                    .unwrap_or_default();
                let canonical_item = all_items
                    .iter()
                    .find(|v| v.eq_ignore_ascii_case(item))
                    .cloned()
                    .unwrap_or_else(|| item.clone());

                if *multi_select {
                    let mut set = match &prev_slicer.selected_items {
                        None => all_items.into_iter().collect::<HashSet<String>>(),
                        Some(existing) => existing.clone(),
                    };
                    if let Some(existing_key) = set
                        .iter()
                        .find(|v| v.eq_ignore_ascii_case(&canonical_item))
                        .cloned()
                    {
                        set.remove(&existing_key);
                    } else {
                        set.insert(canonical_item);
                    }
                    next_slicer.selected_items = if set.is_empty() { None } else { Some(set) };
                } else {
                    let mut set = HashSet::new();
                    set.insert(canonical_item);
                    next_slicer.selected_items = Some(set);
                }
            }
        }

        let target_pids: Vec<u32> = wb
            .pivot_tables()
            .iter()
            .filter(|pt| next_slicer.targets_pivot(pt))
            .map(|pt| pt.id)
            .collect();
        let prev_tables: Vec<PivotTable> = target_pids
            .iter()
            .filter_map(|id| wb.get_pivot_table(*id).cloned())
            .collect();
        let sheets: Vec<String> = prev_tables.iter().map(|p| p.sheet.clone()).collect();
        let ws_before = snapshot_sheets_before(wb, &sheets);

        wb.restore_pivot_slicer_direct(next_slicer.clone());
        let mut touched = Vec::new();
        for &pid in &target_pids {
            match refresh_pivot_table(wb, pid, false) {
                Ok(t) => touched.extend(t),
                Err(e) => {
                    wb.restore_pivot_slicer_direct(prev_slicer);
                    for p in &prev_tables {
                        wb.restore_pivot_table_direct(p.clone());
                    }
                    let diffs = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
                    let _ = replay_pivot_cell_changes(wb, &diffs, false);
                    return Err(e);
                }
            }
        }

        self.cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
        self.prev_slicer = Some(prev_slicer);
        self.next_slicer = Some(next_slicer);
        self.prev_tables = prev_tables;
        self.next_tables = target_pids
            .iter()
            .filter_map(|id| wb.get_pivot_table(*id).cloned())
            .collect();
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(sl) = &self.prev_slicer {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
        }
        for pt in &self.prev_tables {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        if let Some(sl) = &self.prev_slicer {
            wb.restore_pivot_slicer_direct(sl.clone());
        }
        for pt in &self.prev_tables {
            wb.restore_pivot_table_direct(pt.clone());
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let sl = self
            .next_slicer
            .as_ref()
            .or_else(|| wb.get_pivot_slicer(self.slicer_id));
        let sheet = sl.map(|s| s.sheet.clone()).unwrap_or_default();
        let name = sl
            .map(|s| s.name.clone())
            .unwrap_or_else(|| format!("id={}", self.slicer_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "filter_slicer".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name),
            "Update Slicer Filter",
        )]
    }
}

/// Deletes a PivotSlicer and refreshes linked PivotTables if the slicer had an active filter.
#[derive(Debug, Clone)]
pub struct DeletePivotSlicerCommand {
    slicer_id: u32,
    removed_slicer: Option<PivotSlicer>,
    prev_tables: Vec<PivotTable>,
    next_tables: Vec<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl DeletePivotSlicerCommand {
    pub fn new(slicer_id: u32) -> Self {
        Self {
            slicer_id,
            removed_slicer: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for DeletePivotSlicerCommand {
    fn label(&self) -> &str {
        "Delete Slicer"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref sl) = self.removed_slicer {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
        } else if let Some(sl) = wb.get_pivot_slicer(self.slicer_id) {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
            if sl.selected_items.is_some() {
                let target_sheets: Vec<String> = wb
                    .pivot_tables()
                    .iter()
                    .filter(|pt| sl.targets_pivot(pt))
                    .map(|pt| pt.sheet.clone())
                    .collect();
                for sh in target_sheets {
                    wb.ensure_sheet_permission(&sh, SheetPermission::PivotTables)?;
                }
            }
        }
        if self.executed_once {
            if let Some(sl) = &self.removed_slicer {
                let _ = wb.remove_pivot_slicer_direct(sl.id);
            }
            for pt in &self.next_tables {
                wb.restore_pivot_table_direct(pt.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let removed = wb.remove_pivot_slicer_direct(self.slicer_id)?;
        let mut prev_tables = Vec::new();
        let mut next_tables = Vec::new();
        let mut cell_changes = Vec::new();

        if removed.selected_items.is_some() {
            let target_pids: Vec<u32> = wb
                .pivot_tables()
                .iter()
                .filter(|pt| removed.targets_pivot(pt))
                .map(|pt| pt.id)
                .collect();
            prev_tables = target_pids
                .iter()
                .filter_map(|id| wb.get_pivot_table(*id).cloned())
                .collect();
            let sheets: Vec<String> = prev_tables.iter().map(|p| p.sheet.clone()).collect();
            let ws_before = snapshot_sheets_before(wb, &sheets);
            let mut touched = Vec::new();
            for &pid in &target_pids {
                match refresh_pivot_table(wb, pid, false) {
                    Ok(t) => touched.extend(t),
                    Err(e) => {
                        wb.restore_pivot_slicer_direct(removed);
                        for p in &prev_tables {
                            wb.restore_pivot_table_direct(p.clone());
                        }
                        let diffs = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
                        let _ = replay_pivot_cell_changes(wb, &diffs, false);
                        return Err(e);
                    }
                }
            }
            cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
            next_tables = target_pids
                .iter()
                .filter_map(|id| wb.get_pivot_table(*id).cloned())
                .collect();
        }

        self.removed_slicer = Some(removed);
        self.prev_tables = prev_tables;
        self.next_tables = next_tables;
        self.cell_changes = cell_changes;
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(sl) = &self.removed_slicer {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
        }
        for pt in &self.prev_tables {
            wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        if let Some(sl) = &self.removed_slicer {
            wb.restore_pivot_slicer_direct(sl.clone());
        }
        for pt in &self.prev_tables {
            wb.restore_pivot_table_direct(pt.clone());
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        let sheet = self
            .removed_slicer
            .as_ref()
            .map(|s| s.sheet.clone())
            .unwrap_or_default();
        let name = self
            .removed_slicer
            .as_ref()
            .map(|s| s.name.clone())
            .unwrap_or_else(|| format!("id={}", self.slicer_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "delete_slicer".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name),
            "Delete Slicer",
        )]
    }
}

#[derive(Debug, Clone)]
pub struct UpdatePivotSlicerCommand {
    slicer_id: u32,
    update: PivotSlicerUpdate,
    prev_slicer: Option<PivotSlicer>,
    next_slicer: Option<PivotSlicer>,
}

impl UpdatePivotSlicerCommand {
    pub fn new(slicer_id: u32, update: PivotSlicerUpdate) -> Self {
        Self {
            slicer_id,
            update,
            prev_slicer: None,
            next_slicer: None,
        }
    }
}

impl Command for UpdatePivotSlicerCommand {
    fn label(&self) -> &str {
        "Update Slicer"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(sl) = wb.get_pivot_slicer(self.slicer_id) {
            wb.ensure_sheet_permission(&sl.sheet, SheetPermission::PivotTables)?;
        }
        let next = if let Some(ref cached) = self.next_slicer {
            cached.clone()
        } else {
            let cur = wb
                .get_pivot_slicer(self.slicer_id)
                .ok_or(GridError::PivotSlicerNotFound(self.slicer_id))?
                .clone();
            let mut updated = cur.clone();
            self.update.apply(&mut updated)?;
            self.prev_slicer = Some(cur);
            self.next_slicer = Some(updated.clone());
            updated
        };
        wb.restore_pivot_slicer_direct(next);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref prev) = self.prev_slicer {
            wb.ensure_sheet_permission(&prev.sheet, SheetPermission::PivotTables)?;
            wb.restore_pivot_slicer_direct(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let sl = self
            .next_slicer
            .as_ref()
            .or_else(|| wb.get_pivot_slicer(self.slicer_id));
        let sheet = sl.map(|s| s.sheet.clone()).unwrap_or_default();
        let name = sl
            .map(|s| s.name.clone())
            .unwrap_or_else(|| format!("id={}", self.slicer_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "update_slicer".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name),
            "Update Slicer",
        )]
    }
}

/// Creates a PivotTimeline bound to a PivotCache date field and worksheet anchor with undo/redo.
#[derive(Debug, Clone)]
pub struct CreatePivotTimelineCommand {
    cache_id: u32,
    field_name: String,
    sheet: String,
    anchor: AnchorKind,
    name: Option<String>,
    caption: Option<String>,
    target_pivot_ids: Vec<u32>,
    granularity: TimelineGranularity,
    style_name: Option<String>,
    created_timeline: Option<PivotTimeline>,
    executed_once: bool,
}

impl CreatePivotTimelineCommand {
    pub fn new(
        cache_id: u32,
        field_name: impl Into<String>,
        sheet: impl Into<String>,
        anchor: AnchorKind,
    ) -> Self {
        Self {
            cache_id,
            field_name: field_name.into(),
            sheet: sheet.into(),
            anchor,
            name: None,
            caption: None,
            target_pivot_ids: Vec::new(),
            granularity: TimelineGranularity::Months,
            style_name: Some("TimeSlicerStyleLight1".to_string()),
            created_timeline: None,
            executed_once: false,
        }
    }

    pub fn with_name(mut self, name: impl Into<String>) -> Self {
        self.name = Some(name.into());
        self
    }

    pub fn with_caption(mut self, caption: impl Into<String>) -> Self {
        self.caption = Some(caption.into());
        self
    }

    pub fn with_target_pivots(mut self, pivot_ids: Vec<u32>) -> Self {
        self.target_pivot_ids = pivot_ids;
        self
    }

    pub fn with_granularity(mut self, granularity: TimelineGranularity) -> Self {
        self.granularity = granularity;
        self
    }

    pub fn with_style_name(mut self, style: Option<String>) -> Self {
        self.style_name = style;
        self
    }

    pub fn created_timeline_id(&self) -> Option<u32> {
        self.created_timeline.as_ref().map(|t| t.id)
    }
}

impl Command for CreatePivotTimelineCommand {
    fn label(&self) -> &str {
        "Create Timeline"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::PivotTables)?;
        if self.executed_once {
            if let Some(tl) = &self.created_timeline {
                wb.insert_pivot_timeline_direct(tl.clone());
            }
            return Ok(());
        }
        let canonical_sheet = wb.sheet(&self.sheet)?.name().to_string();
        let cache = wb
            .get_pivot_cache(self.cache_id)
            .ok_or(GridError::PivotCacheNotFound(self.cache_id))?;
        let fi = cache.field_index(&self.field_name).ok_or_else(|| {
            GridError::InvalidPivotTable(format!(
                "timeline field '{}' not found in PivotCache {}",
                self.field_name, self.cache_id
            ))
        })?;
        if !cache.fields[fi].database_field {
            return Err(GridError::InvalidPivotTable(format!(
                "timeline cannot use calculated field '{}'",
                cache.fields[fi].name
            )));
        }
        let canonical_field = cache.fields[fi].name.clone();
        for &pid in &self.target_pivot_ids {
            let pt = wb
                .get_pivot_table(pid)
                .ok_or(GridError::PivotTableNotFound(pid))?;
            if pt.cache_id != self.cache_id {
                return Err(GridError::InvalidPivotTable(format!(
                    "PivotTable {pid} does not share PivotCache {}",
                    self.cache_id
                )));
            }
        }
        let id = wb.next_pivot_timeline_id();
        let name = match &self.name {
            Some(n) if !n.trim().is_empty() => n.trim().to_string(),
            _ => wb.next_default_timeline_name(),
        };
        let caption = self
            .caption
            .clone()
            .filter(|c| !c.trim().is_empty())
            .unwrap_or_else(|| canonical_field.clone());
        let cache_name = format!(
            "NativeTimeline_{}_{}",
            canonical_field
                .chars()
                .map(|c| if c.is_ascii_alphanumeric() { c } else { '_' })
                .collect::<String>(),
            id
        );
        let timeline = PivotTimeline {
            id,
            name,
            caption,
            cache_name,
            pivot_cache_id: self.cache_id,
            field_name: canonical_field,
            target_pivot_ids: self.target_pivot_ids.clone(),
            granularity: self.granularity,
            start_date: None,
            end_date: None,
            sheet: canonical_sheet,
            anchor: self.anchor.clone(),
            style_name: self.style_name.clone(),
        };
        timeline.validate()?;
        wb.insert_pivot_timeline_direct(timeline.clone());
        self.created_timeline = Some(timeline);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(tl) = &self.created_timeline {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
            let _ = wb.remove_pivot_timeline_direct(tl.id);
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = self
            .created_timeline
            .as_ref()
            .map(|t| t.sheet.clone())
            .unwrap_or_else(|| {
                wb.sheet(&self.sheet)
                    .map(|s| s.name().to_string())
                    .unwrap_or_else(|_| self.sheet.clone())
            });
        let name = self
            .created_timeline
            .as_ref()
            .map(|t| t.name.clone())
            .or_else(|| self.name.clone())
            .unwrap_or_else(|| self.field_name.clone());
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: canonical.clone(),
                op: "create_timeline".to_string(),
                detail: format!("{name} ({})", self.field_name),
            },
            Some(canonical),
            Some(name),
            format!("Create Timeline for '{}'", self.field_name),
        )]
    }
}

/// Sets or clears a PivotTimeline's date filter and/or granularity and refreshes targeted PivotTables.
#[derive(Debug, Clone)]
pub struct SetTimelineSelectionCommand {
    timeline_id: u32,
    start_date: Option<(i32, u32, u32)>,
    end_date: Option<(i32, u32, u32)>,
    granularity: Option<TimelineGranularity>,
    prev_timeline: Option<PivotTimeline>,
    next_timeline: Option<PivotTimeline>,
    prev_tables: Vec<PivotTable>,
    next_tables: Vec<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl SetTimelineSelectionCommand {
    pub fn new(
        timeline_id: u32,
        start_date: Option<(i32, u32, u32)>,
        end_date: Option<(i32, u32, u32)>,
        granularity: Option<TimelineGranularity>,
    ) -> Self {
        Self {
            timeline_id,
            start_date,
            end_date,
            granularity,
            prev_timeline: None,
            next_timeline: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for SetTimelineSelectionCommand {
    fn label(&self) -> &str {
        "Update Timeline Filter"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(tl) = wb.get_pivot_timeline(self.timeline_id) {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
            let target_sheets: Vec<String> = wb
                .pivot_tables()
                .iter()
                .filter(|pt| tl.targets_pivot(pt))
                .map(|pt| pt.sheet.clone())
                .collect();
            for sh in target_sheets {
                wb.ensure_sheet_permission(&sh, SheetPermission::PivotTables)?;
            }
        }
        if self.executed_once {
            if let Some(tl) = &self.next_timeline {
                wb.restore_pivot_timeline_direct(tl.clone());
            }
            for pt in &self.next_tables {
                wb.restore_pivot_table_direct(pt.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let prev_timeline = wb
            .get_pivot_timeline(self.timeline_id)
            .cloned()
            .ok_or(GridError::PivotTimelineNotFound(self.timeline_id))?;
        let mut next_timeline = prev_timeline.clone();
        next_timeline.start_date = self.start_date;
        next_timeline.end_date = self.end_date;
        if let Some(g) = self.granularity {
            next_timeline.granularity = g;
        }
        next_timeline.validate()?;

        let target_pids: Vec<u32> = wb
            .pivot_tables()
            .iter()
            .filter(|pt| next_timeline.targets_pivot(pt))
            .map(|pt| pt.id)
            .collect();
        let prev_tables: Vec<PivotTable> = target_pids
            .iter()
            .filter_map(|id| wb.get_pivot_table(*id).cloned())
            .collect();
        let affected_sheets: Vec<String> = prev_tables.iter().map(|p| p.sheet.clone()).collect();
        let ws_before = snapshot_sheets_before(wb, &affected_sheets);

        wb.restore_pivot_timeline_direct(next_timeline.clone());
        let mut touched = Vec::new();
        for &pid in &target_pids {
            match refresh_pivot_table(wb, pid, false) {
                Ok(t) => touched.extend(t),
                Err(e) => {
                    wb.restore_pivot_timeline_direct(prev_timeline);
                    for pt in &prev_tables {
                        wb.restore_pivot_table_direct(pt.clone());
                    }
                    let diffs = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
                    let _ = replay_pivot_cell_changes(wb, &diffs, false);
                    return Err(e);
                }
            }
        }
        let cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
        let next_tables: Vec<PivotTable> = target_pids
            .iter()
            .filter_map(|id| wb.get_pivot_table(*id).cloned())
            .collect();

        self.prev_timeline = Some(prev_timeline);
        self.next_timeline = Some(next_timeline);
        self.prev_tables = prev_tables;
        self.next_tables = next_tables;
        self.cell_changes = cell_changes;
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(tl) = &self.prev_timeline {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
            for pt in &self.prev_tables {
                wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
            }
            wb.restore_pivot_timeline_direct(tl.clone());
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        for pt in &self.prev_tables {
            wb.restore_pivot_table_direct(pt.clone());
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let tl = self
            .next_timeline
            .as_ref()
            .or_else(|| wb.get_pivot_timeline(self.timeline_id));
        let sheet = tl.map(|t| t.sheet.clone()).unwrap_or_default();
        let name = tl
            .map(|t| t.name.clone())
            .unwrap_or_else(|| format!("id={}", self.timeline_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "filter_timeline".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name),
            "Update Timeline Filter",
        )]
    }
}

/// Deletes a PivotTimeline and refreshes linked PivotTables if a date filter was active.
#[derive(Debug, Clone)]
pub struct DeletePivotTimelineCommand {
    timeline_id: u32,
    removed_timeline: Option<PivotTimeline>,
    prev_tables: Vec<PivotTable>,
    next_tables: Vec<PivotTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl DeletePivotTimelineCommand {
    pub fn new(timeline_id: u32) -> Self {
        Self {
            timeline_id,
            removed_timeline: None,
            prev_tables: Vec::new(),
            next_tables: Vec::new(),
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for DeletePivotTimelineCommand {
    fn label(&self) -> &str {
        "Delete Timeline"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref tl) = self.removed_timeline {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
        } else if let Some(tl) = wb.get_pivot_timeline(self.timeline_id) {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
            if tl.start_date.is_some() || tl.end_date.is_some() {
                let target_sheets: Vec<String> = wb
                    .pivot_tables()
                    .iter()
                    .filter(|pt| tl.targets_pivot(pt))
                    .map(|pt| pt.sheet.clone())
                    .collect();
                for sh in target_sheets {
                    wb.ensure_sheet_permission(&sh, SheetPermission::PivotTables)?;
                }
            }
        }
        if self.executed_once {
            if let Some(tl) = &self.removed_timeline {
                let _ = wb.remove_pivot_timeline_direct(tl.id);
            }
            for pt in &self.next_tables {
                wb.restore_pivot_table_direct(pt.clone());
            }
            replay_pivot_cell_changes(wb, &self.cell_changes, true)?;
            wb.mark_pivots_dirty();
            wb.eval_if_auto();
            return Ok(());
        }

        let removed = wb.remove_pivot_timeline_direct(self.timeline_id)?;
        let mut prev_tables = Vec::new();
        let mut next_tables = Vec::new();
        let mut cell_changes = Vec::new();

        if removed.start_date.is_some() || removed.end_date.is_some() {
            let target_pids: Vec<u32> = wb
                .pivot_tables()
                .iter()
                .filter(|pt| removed.targets_pivot(pt))
                .map(|pt| pt.id)
                .collect();
            prev_tables = target_pids
                .iter()
                .filter_map(|id| wb.get_pivot_table(*id).cloned())
                .collect();
            let affected_sheets: Vec<String> =
                prev_tables.iter().map(|p| p.sheet.clone()).collect();
            let ws_before = snapshot_sheets_before(wb, &affected_sheets);
            let mut touched = Vec::new();
            for &pid in &target_pids {
                match refresh_pivot_table(wb, pid, false) {
                    Ok(t) => touched.extend(t),
                    Err(e) => {
                        wb.restore_pivot_timeline_direct(removed);
                        for pt in &prev_tables {
                            wb.restore_pivot_table_direct(pt.clone());
                        }
                        let diffs = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
                        let _ = replay_pivot_cell_changes(wb, &diffs, false);
                        return Err(e);
                    }
                }
            }
            cell_changes = collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
            next_tables = target_pids
                .iter()
                .filter_map(|id| wb.get_pivot_table(*id).cloned())
                .collect();
        }

        self.removed_timeline = Some(removed);
        self.prev_tables = prev_tables;
        self.next_tables = next_tables;
        self.cell_changes = cell_changes;
        self.executed_once = true;
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(ref tl) = self.removed_timeline {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
            for pt in &self.prev_tables {
                wb.ensure_sheet_permission(&pt.sheet, SheetPermission::PivotTables)?;
            }
            wb.restore_pivot_timeline_direct(tl.clone());
        }
        replay_pivot_cell_changes(wb, &self.cell_changes, false)?;
        for pt in &self.prev_tables {
            wb.restore_pivot_table_direct(pt.clone());
        }
        wb.mark_pivots_dirty();
        wb.eval_if_auto();
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        let sheet = self
            .removed_timeline
            .as_ref()
            .map(|t| t.sheet.clone())
            .unwrap_or_default();
        let name = self
            .removed_timeline
            .as_ref()
            .map(|t| t.name.clone())
            .unwrap_or_else(|| format!("id={}", self.timeline_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "delete_timeline".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name),
            "Delete Timeline",
        )]
    }
}

/// Updates metadata, layout anchor, or granularity on a PivotTimeline with undo/redo.
#[derive(Debug, Clone)]
pub struct UpdatePivotTimelineCommand {
    timeline_id: u32,
    update: PivotTimelineUpdate,
    prev_timeline: Option<PivotTimeline>,
    next_timeline: Option<PivotTimeline>,
}

impl UpdatePivotTimelineCommand {
    pub fn new(timeline_id: u32, update: PivotTimelineUpdate) -> Self {
        Self {
            timeline_id,
            update,
            prev_timeline: None,
            next_timeline: None,
        }
    }
}

impl Command for UpdatePivotTimelineCommand {
    fn label(&self) -> &str {
        "Update Timeline"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(tl) = wb.get_pivot_timeline(self.timeline_id) {
            wb.ensure_sheet_permission(&tl.sheet, SheetPermission::PivotTables)?;
        }
        let next = if let Some(ref cached) = self.next_timeline {
            cached.clone()
        } else {
            let cur = wb
                .get_pivot_timeline(self.timeline_id)
                .ok_or(GridError::PivotTimelineNotFound(self.timeline_id))?
                .clone();
            let mut updated = cur.clone();
            self.update.apply(&mut updated)?;
            self.prev_timeline = Some(cur);
            self.next_timeline = Some(updated.clone());
            updated
        };
        wb.restore_pivot_timeline_direct(next);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref prev) = self.prev_timeline {
            wb.ensure_sheet_permission(&prev.sheet, SheetPermission::PivotTables)?;
            wb.restore_pivot_timeline_direct(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let tl = self
            .next_timeline
            .as_ref()
            .or_else(|| wb.get_pivot_timeline(self.timeline_id));
        let sheet = tl.map(|t| t.sheet.clone()).unwrap_or_default();
        let name = tl
            .map(|t| t.name.clone())
            .unwrap_or_else(|| format!("id={}", self.timeline_id));
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: sheet.clone(),
                op: "update_timeline".to_string(),
                detail: name.clone(),
            },
            (!sheet.is_empty()).then_some(sheet),
            Some(name),
            "Update Timeline",
        )]
    }
}

#[derive(Debug, Clone)]
pub struct CreateSparklineGroupCommand {
    sheet: String,
    group: SparklineGroup,
    prev_groups: Option<Vec<SparklineGroup>>,
    next_groups: Option<Vec<SparklineGroup>>,
}

impl CreateSparklineGroupCommand {
    pub fn new(sheet: impl Into<String>, group: SparklineGroup) -> Self {
        Self {
            sheet: sheet.into(),
            group,
            prev_groups: None,
            next_groups: None,
        }
    }
}

impl Command for CreateSparklineGroupCommand {
    fn label(&self) -> &str {
        "Create Sparkline Group"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(ref cached_next) = self.next_groups {
            wb.sheet_mut(&canonical)?
                .set_sparkline_groups(cached_next.clone());
            return Ok(());
        }
        self.group.validate()?;
        let ws = wb.sheet_mut(&canonical)?;
        let prev = ws.sparkline_groups().to_vec();
        let occupied: HashSet<CellCoord> = self.group.items.iter().map(|it| it.location).collect();
        let mut next = Vec::with_capacity(prev.len() + 1);
        for mut existing in prev.clone() {
            existing.items.retain(|it| !occupied.contains(&it.location));
            if !existing.items.is_empty() {
                next.push(existing);
            }
        }
        let mut created = self.group.clone();
        if created.id == 0 {
            created.id = next.iter().map(|g| g.id).max().unwrap_or(0) + 1;
        }
        next.push(created.clone());
        self.group = created;
        self.prev_groups = Some(prev);
        self.next_groups = Some(next.clone());
        ws.set_sparkline_groups(next);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(ref prev) = self.prev_groups {
            wb.sheet_mut(&canonical)?.set_sparkline_groups(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::SparklineOp {
                sheet: canonical.clone(),
                op: "create".to_string(),
                detail: format!("id={} items={}", self.group.id, self.group.items.len()),
            },
            Some(canonical),
            None,
            "Create Sparkline Group",
        )]
    }
}

#[derive(Debug, Clone)]
pub struct UpdateSparklineGroupCommand {
    sheet: String,
    group_id: u32,
    update: SparklineGroupUpdate,
    prev_group: Option<SparklineGroup>,
    next_group: Option<SparklineGroup>,
}

impl UpdateSparklineGroupCommand {
    pub fn new(sheet: impl Into<String>, group_id: u32, update: SparklineGroupUpdate) -> Self {
        Self {
            sheet: sheet.into(),
            group_id,
            update,
            prev_group: None,
            next_group: None,
        }
    }
}

impl Command for UpdateSparklineGroupCommand {
    fn label(&self) -> &str {
        "Update Sparkline Group"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        let ws = wb.sheet_mut(&canonical)?;
        let target = ws
            .sparkline_groups_mut()
            .iter_mut()
            .find(|g| g.id == self.group_id)
            .ok_or(GridError::SparklineNotFound(self.group_id))?;
        if let Some(ref cached) = self.next_group {
            *target = cached.clone();
            return Ok(());
        }
        let prev = target.clone();
        self.update.apply(target)?;
        self.prev_group = Some(prev);
        self.next_group = Some(target.clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(ref prev) = self.prev_group {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(target) = ws
                .sparkline_groups_mut()
                .iter_mut()
                .find(|g| g.id == self.group_id)
            {
                *target = prev.clone();
            }
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::SparklineOp {
                sheet: canonical.clone(),
                op: "update".to_string(),
                detail: format!("id={}", self.group_id),
            },
            Some(canonical),
            None,
            "Update Sparkline Group",
        )]
    }
}

#[derive(Debug, Clone)]
enum SparklineDeleteScope {
    ById(u32),
    InRange(CellCoord, CellCoord),
}

#[derive(Debug, Clone)]
pub struct DeleteSparklineGroupCommand {
    sheet: String,
    scope: SparklineDeleteScope,
    prev_groups: Option<Vec<SparklineGroup>>,
    next_groups: Option<Vec<SparklineGroup>>,
}

impl DeleteSparklineGroupCommand {
    pub fn by_id(sheet: impl Into<String>, group_id: u32) -> Self {
        Self {
            sheet: sheet.into(),
            scope: SparklineDeleteScope::ById(group_id),
            prev_groups: None,
            next_groups: None,
        }
    }

    pub fn in_range(sheet: impl Into<String>, tl: CellCoord, br: CellCoord) -> Self {
        let min_tl = CellCoord {
            row: tl.row.min(br.row),
            col: tl.col.min(br.col),
        };
        let max_br = CellCoord {
            row: tl.row.max(br.row),
            col: tl.col.max(br.col),
        };
        Self {
            sheet: sheet.into(),
            scope: SparklineDeleteScope::InRange(min_tl, max_br),
            prev_groups: None,
            next_groups: None,
        }
    }
}

impl Command for DeleteSparklineGroupCommand {
    fn label(&self) -> &str {
        "Delete Sparklines"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(ref cached_next) = self.next_groups {
            wb.sheet_mut(&canonical)?
                .set_sparkline_groups(cached_next.clone());
            return Ok(());
        }
        let ws = wb.sheet_mut(&canonical)?;
        let prev = ws.sparkline_groups().to_vec();
        let mut next = prev.clone();
        match self.scope {
            SparklineDeleteScope::ById(gid) => {
                let before = next.len();
                next.retain(|g| g.id != gid);
                if next.len() == before {
                    return Err(GridError::SparklineNotFound(gid));
                }
            }
            SparklineDeleteScope::InRange(tl, br) => {
                let mut removed_any = false;
                for grp in &mut next {
                    let before = grp.items.len();
                    grp.items.retain(|it| {
                        it.location.row < tl.row
                            || it.location.row > br.row
                            || it.location.col < tl.col
                            || it.location.col > br.col
                    });
                    if grp.items.len() != before {
                        removed_any = true;
                    }
                }
                next.retain(|g| !g.items.is_empty());
                if !removed_any {
                    return Err(GridError::InvalidSparkline(format!(
                        "no sparklines found in {}:{}",
                        tl.to_a1(),
                        br.to_a1()
                    )));
                }
            }
        }
        self.prev_groups = Some(prev);
        self.next_groups = Some(next.clone());
        ws.set_sparkline_groups(next);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(ref prev) = self.prev_groups {
            wb.sheet_mut(&canonical)?.set_sparkline_groups(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let detail = match self.scope {
            SparklineDeleteScope::ById(id) => format!("id={id}"),
            SparklineDeleteScope::InRange(tl, br) => format!("{}:{}", tl.to_a1(), br.to_a1()),
        };
        vec![MacroAction::new(
            MacroActionKind::SparklineOp {
                sheet: canonical.clone(),
                op: "delete".to_string(),
                detail,
            },
            Some(canonical),
            None,
            "Delete Sparkline Group",
        )]
    }
}

/// Checks that creating/resizing a table on `sheet` does not overlap any existing PivotTable.
pub(crate) fn ensure_no_pivot_overlap(
    wb: &Workbook,
    sheet: &str,
    tl: CellCoord,
    br: CellCoord,
) -> Result<(), GridError> {
    for pt in wb.pivot_tables_on_sheet(sheet) {
        if let Some((ptl, pbr)) = pt.occupied_bounds {
            if ranges_overlap((tl, br), (ptl, pbr)) {
                return Err(GridError::PivotOverlap {
                    existing: (ptl.as_tuple(), pbr.as_tuple()),
                    requested: (tl.as_tuple(), br.as_tuple()),
                });
            }
        }
    }
    Ok(())
}

type DrillDownOutcomeSink = std::sync::Arc<std::sync::Mutex<Option<(String, String, usize)>>>;

/// Extracts underlying PivotCache records for a PivotTable cell onto a new worksheet table ("Show Details").
#[derive(Debug, Clone)]
pub struct DrillDownPivotCommand {
    pivot_id: u32,
    coord: CellCoord,
    created_sheet: Option<String>,
    created_sheet_idx: Option<usize>,
    created_table_name: Option<String>,
    saved_table_bounds: Option<(CellCoord, CellCoord)>,
    record_count: usize,
    headers: Vec<String>,
    saved_worksheet: Option<Worksheet>,
    executed_once: bool,
    result_sink: Option<DrillDownOutcomeSink>,
}

impl DrillDownPivotCommand {
    pub fn new(pivot_id: u32, coord: CellCoord) -> Self {
        Self {
            pivot_id,
            coord,
            created_sheet: None,
            created_sheet_idx: None,
            created_table_name: None,
            saved_table_bounds: None,
            record_count: 0,
            headers: Vec::new(),
            saved_worksheet: None,
            executed_once: false,
            result_sink: None,
        }
    }

    pub fn with_result_sink(mut self, sink: DrillDownOutcomeSink) -> Self {
        self.result_sink = Some(sink);
        self
    }

    pub fn created_sheet(&self) -> Option<&str> {
        self.created_sheet.as_deref()
    }

    pub fn created_table_name(&self) -> Option<&str> {
        self.created_table_name.as_deref()
    }

    pub fn record_count(&self) -> usize {
        self.record_count
    }

    pub fn headers(&self) -> &[String] {
        &self.headers
    }
}

impl Command for DrillDownPivotCommand {
    fn label(&self) -> &str {
        "Show PivotTable Details"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if self.executed_once {
            if let (Some(idx), Some(ref ws)) = (self.created_sheet_idx, &self.saved_worksheet) {
                wb.ensure_workbook_structure_unlocked("drill down pivot table")?;
                wb.insert_sheet_at(idx, ws.clone())?;
                if let Some(ref tbl_name) = self.created_table_name {
                    wb.formula_state_mut().mark_table_dirty(tbl_name);
                }
                if let (Some(ref sh), Some((tl, br))) =
                    (&self.created_sheet, self.saved_table_bounds)
                {
                    wb.mark_formulas_in_rect_dirty(sh, tl, br);
                }
                if let Some(ref sink) = self.result_sink {
                    if let Ok(mut guard) = sink.lock() {
                        *guard = Some((
                            self.created_sheet.clone().unwrap_or_default(),
                            self.created_table_name.clone().unwrap_or_default(),
                            self.record_count,
                        ));
                    }
                }
                return Ok(());
            }
        }

        let res = extract_pivot_drilldown(wb, self.pivot_id, self.coord)?;
        if res.headers.is_empty() {
            return Err(GridError::InvalidPivotTable(
                "PivotCache has no columns to drill down into".into(),
            ));
        }
        wb.ensure_workbook_structure_unlocked("drill down pivot table")?;
        let sheet_idx = wb.add_sheet_direct(&res.sheet_name)?;
        let sheet_name = wb.sheet_by_index(sheet_idx).name().to_string();

        let headers = disambiguate_header_names(&res.headers);
        let ncols = headers.len().max(1);
        for (ci, hdr) in headers.iter().enumerate() {
            let sid = wb.shared_strings_mut().intern(hdr);
            wb.sheet_by_index_mut(sheet_idx).set_record(
                CellCoord {
                    row: 0,
                    col: ci as u16,
                },
                Some(CellRecord {
                    value: StoredValue::SharedText(sid),
                    formula: None,
                    style_id: 0,
                    array: Default::default(),
                }),
            );
        }

        let mut col_style_ids = vec![0u32; ncols];
        for (ci, nf_opt) in res.num_formats.iter().enumerate() {
            if let Some(nf) = nf_opt.as_deref().filter(|s| !s.trim().is_empty()) {
                let st = CellStyle {
                    num_format: nf.to_string(),
                    ..Default::default()
                };
                col_style_ids[ci] = wb.styles_mut().intern(st);
            }
        }

        for (ri, row_vals) in res.rows.iter().enumerate() {
            let r = (ri + 1) as u32;
            for (ci, val) in row_vals.iter().enumerate() {
                let coord = CellCoord {
                    row: r,
                    col: ci as u16,
                };
                let (stored, mut sid) = match val {
                    PivotCacheValue::Missing => (StoredValue::Empty, 0),
                    PivotCacheValue::String(s) => {
                        if s.is_empty() {
                            (StoredValue::Empty, 0)
                        } else {
                            (
                                StoredValue::SharedText(wb.shared_strings_mut().intern(s)),
                                col_style_ids.get(ci).copied().unwrap_or(0),
                            )
                        }
                    }
                    PivotCacheValue::Number(n) => (
                        StoredValue::Number(if *n == 0.0 { 0.0 } else { *n }),
                        col_style_ids.get(ci).copied().unwrap_or(0),
                    ),
                    PivotCacheValue::DateTime(n) => {
                        let d_sid = if col_style_ids.get(ci).copied().unwrap_or(0) != 0 {
                            col_style_ids[ci]
                        } else {
                            let st = CellStyle {
                                num_format: "yyyy-mm-dd".to_string(),
                                ..Default::default()
                            };
                            wb.styles_mut().intern(st)
                        };
                        (StoredValue::Number(*n), d_sid)
                    }
                    PivotCacheValue::Boolean(b) => (StoredValue::Bool(*b), 0),
                    PivotCacheValue::Error(e) => (StoredValue::Error(*e), 0),
                };
                if !matches!(stored, StoredValue::Empty) {
                    if sid == 0 {
                        sid = col_style_ids.get(ci).copied().unwrap_or(0);
                    }
                    wb.sheet_by_index_mut(sheet_idx).set_record(
                        coord,
                        Some(CellRecord {
                            value: stored,
                            formula: None,
                            style_id: sid,
                            array: Default::default(),
                        }),
                    );
                }
            }
        }

        let end_row = (res.rows.len().max(1)) as u32;
        let end_col = (ncols - 1) as u16;
        let tl = CellCoord::new(0, 0)?;
        let br = CellCoord::new(end_row, end_col)?;
        let tbl_id = wb.next_table_id();
        let tbl_name = wb.next_default_table_name();
        let cols: Vec<crate::grid::TableColumn> = headers
            .iter()
            .enumerate()
            .map(|(i, h)| crate::grid::TableColumn::new((i + 1) as u32, h.clone()))
            .collect();
        let table = ExcelTable {
            id: tbl_id,
            name: tbl_name.clone(),
            display_name: tbl_name.clone(),
            range: (tl, br),
            header_row_count: 1,
            totals_row_count: 0,
            show_first_column: false,
            show_last_column: false,
            show_row_stripes: true,
            show_column_stripes: false,
            style_name: "TableStyleMedium9".to_string(),
            columns: cols,
            auto_filter: Some(crate::grid::AutoFilterState::new(tl, br)),
        };
        wb.sheet_by_index_mut(sheet_idx).tables_mut().push(table);
        wb.formula_state_mut().mark_table_dirty(&tbl_name);
        wb.mark_formulas_in_rect_dirty(&sheet_name, tl, br);

        self.created_sheet = Some(sheet_name.clone());
        self.created_sheet_idx = Some(sheet_idx);
        self.created_table_name = Some(tbl_name.clone());
        self.saved_table_bounds = Some((tl, br));
        self.record_count = res.record_count;
        self.headers = headers;
        self.saved_worksheet = Some(wb.sheet_by_index(sheet_idx).clone());
        self.executed_once = true;
        if let Some(ref sink) = self.result_sink {
            if let Ok(mut guard) = sink.lock() {
                *guard = Some((sheet_name, tbl_name, res.record_count));
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let Some(ref sh) = self.created_sheet else {
            return Ok(());
        };
        wb.ensure_workbook_structure_unlocked("undo pivot drill-down")?;
        let (idx, ws) = wb.remove_sheet_direct(sh)?;
        self.created_sheet_idx = Some(idx);
        self.saved_worksheet = Some(ws);
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::PivotOp {
                sheet: self.created_sheet.clone().unwrap_or_default(),
                op: "drill_down".to_string(),
                detail: self.created_table_name.clone().unwrap_or_default(),
            },
            self.created_sheet.clone(),
            self.created_table_name.clone(),
            "Show PivotTable Details",
        )]
    }
}
