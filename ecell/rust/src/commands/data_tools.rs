use std::collections::{HashMap, HashSet};
use std::ops::ControlFlow;
use std::sync::{Arc, Mutex};

use crate::formula::shift_formula;
use crate::grid::cf::{normalize_sqref, subtract_rect_from_sqref};
use crate::grid::data_model::{DataModel, DataModelRelationship, DataModelTable, DaxMeasure};
use crate::grid::data_tools::RemoveDuplicatesResult;
use crate::grid::validation::{normalize_and_validate_rule, ValidationRule};
use crate::grid::{
    ranges_overlap, resolve_parent_style, AutoFilterState, CellComment, CellCoord, CellHyperlink,
    CellRecord, GridError, SortSpec, Workbook,
};

use super::macro_rec::{MacroAction, MacroActionKind};
use super::Command;

/// Sets or replaces a Data Validation rule on its target `sqref`, subtracting `sqref` from any
/// overlapping rules on the sheet with full undo/redo support.
#[derive(Debug, Clone)]
pub struct SetValidationCommand {
    sheet: String,
    rule: ValidationRule,
    prev_rules: Option<Vec<ValidationRule>>,
    next_rules: Option<Vec<ValidationRule>>,
}

impl SetValidationCommand {
    pub fn new(sheet: impl Into<String>, rule: ValidationRule) -> Self {
        Self {
            sheet: sheet.into(),
            rule,
            prev_rules: None,
            next_rules: None,
        }
    }
}

impl Command for SetValidationCommand {
    fn label(&self) -> &str {
        "Set Data Validation"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(next) = &self.next_rules {
            wb.sheet_mut(&canonical)?.set_validation_rules(next.clone());
            return Ok(());
        }

        let norm_rule = normalize_and_validate_rule(self.rule.clone())?;
        let ws = wb.sheet_mut(&canonical)?;
        let prev = ws.validation_rules().to_vec();
        let mut next: Vec<ValidationRule> = Vec::with_capacity(prev.len() + 1);

        for existing in &prev {
            let mut rem_sqref = existing.sqref.clone();
            for &rect in &norm_rule.sqref {
                rem_sqref = subtract_rect_from_sqref(&rem_sqref, rect.0, rect.1);
            }
            if rem_sqref.is_empty() {
                continue;
            }
            let mut updated = existing.clone();
            let old_anchor = existing.anchor();
            updated.sqref = normalize_sqref(rem_sqref)?;
            let new_anchor = updated.anchor();
            updated.shift_relative_formulas(
                new_anchor.row as i32 - old_anchor.row as i32,
                new_anchor.col as i32 - old_anchor.col as i32,
            );
            next.push(updated);
        }
        next.push(norm_rule);

        ws.set_validation_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(prev) = &self.prev_rules {
            wb.sheet_mut(&canonical)?.set_validation_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let summary = format!(
            "{} ({})",
            self.rule.dv_type.as_str(),
            self.rule.formula1.as_deref().unwrap_or("")
        );
        vec![MacroAction::new(
            MacroActionKind::SetValidation {
                sheet: canonical.clone(),
                sqref: self.rule.sqref.clone(),
                summary,
            },
            Some(canonical),
            None,
            "Set Data Validation",
        )]
    }
}

/// Deletes Data Validation rules intersecting a range (splitting & anchor-shifting partial overlaps)
/// or clears all Data Validation rules on a worksheet.
#[derive(Debug, Clone)]
pub struct DeleteValidationCommand {
    sheet: String,
    target_range: Option<(CellCoord, CellCoord)>,
    prev_rules: Option<Vec<ValidationRule>>,
    next_rules: Option<Vec<ValidationRule>>,
}

impl DeleteValidationCommand {
    pub fn range(sheet: impl Into<String>, tl: CellCoord, br: CellCoord) -> Self {
        let min_r = tl.row.min(br.row);
        let max_r = tl.row.max(br.row);
        let min_c = tl.col.min(br.col);
        let max_c = tl.col.max(br.col);
        Self {
            sheet: sheet.into(),
            target_range: Some((
                CellCoord {
                    row: min_r,
                    col: min_c,
                },
                CellCoord {
                    row: max_r,
                    col: max_c,
                },
            )),
            prev_rules: None,
            next_rules: None,
        }
    }

    pub fn all(sheet: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            target_range: None,
            prev_rules: None,
            next_rules: None,
        }
    }
}

impl Command for DeleteValidationCommand {
    fn label(&self) -> &str {
        "Delete Data Validation"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(next) = &self.next_rules {
            wb.sheet_mut(&canonical)?.set_validation_rules(next.clone());
            return Ok(());
        }

        let ws = wb.sheet_mut(&canonical)?;
        let prev = ws.validation_rules().to_vec();
        let next = match self.target_range {
            None => Vec::new(),
            Some((tl, br)) => {
                let _ = CellCoord::new(tl.row, tl.col)?;
                let _ = CellCoord::new(br.row, br.col)?;
                let mut kept = Vec::new();
                for existing in &prev {
                    let rem_sqref = subtract_rect_from_sqref(&existing.sqref, tl, br);
                    if rem_sqref.is_empty() {
                        continue;
                    }
                    let mut updated = existing.clone();
                    let old_anchor = existing.anchor();
                    updated.sqref = normalize_sqref(rem_sqref)?;
                    let new_anchor = updated.anchor();
                    updated.shift_relative_formulas(
                        new_anchor.row as i32 - old_anchor.row as i32,
                        new_anchor.col as i32 - old_anchor.col as i32,
                    );
                    kept.push(updated);
                }
                kept
            }
        };

        ws.set_validation_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(prev) = &self.prev_rules {
            wb.sheet_mut(&canonical)?.set_validation_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::DeleteValidation {
                sheet: canonical.clone(),
                range: self.target_range,
            },
            Some(canonical),
            None,
            "Delete Data Validation",
        )]
    }
}

/// Removes duplicate rows within `tl..=br` across `col_offsets`, compacting remaining rows upward
/// while preserving styles, shifted formulas, comments, and hyperlinks atomically.
#[derive(Debug, Clone)]
pub struct RemoveDuplicatesCommand {
    sheet: String,
    tl: CellCoord,
    br: CellCoord,
    col_offsets: Vec<u16>,
    has_header: bool,
    record_changes: Vec<(CellCoord, Option<CellRecord>, Option<CellRecord>)>,
    override_changes: Vec<(CellCoord, bool, bool)>,
    comment_changes: Vec<(CellCoord, Option<CellComment>, Option<CellComment>)>,
    hyperlink_changes: Vec<(CellCoord, Option<CellHyperlink>, Option<CellHyperlink>)>,
    prev_tables: Option<Vec<crate::grid::ExcelTable>>,
    next_tables: Option<Vec<crate::grid::ExcelTable>>,
    prev_sheet_af: Option<Option<AutoFilterState>>,
    next_sheet_af: Option<Option<AutoFilterState>>,
    prev_sheet_sort: Option<Option<SortSpec>>,
    next_sheet_sort: Option<Option<SortSpec>>,
    affected_tables: Vec<String>,
    dirty_coords: Vec<CellCoord>,
    result: Option<RemoveDuplicatesResult>,
    result_sink: Option<Arc<Mutex<Option<RemoveDuplicatesResult>>>>,
    executed_once: bool,
}

impl RemoveDuplicatesCommand {
    pub fn new(
        sheet: impl Into<String>,
        tl: CellCoord,
        br: CellCoord,
        col_offsets: Vec<u16>,
        has_header: bool,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            tl: CellCoord {
                row: tl.row.min(br.row),
                col: tl.col.min(br.col),
            },
            br: CellCoord {
                row: tl.row.max(br.row),
                col: tl.col.max(br.col),
            },
            col_offsets,
            has_header,
            record_changes: Vec::new(),
            override_changes: Vec::new(),
            comment_changes: Vec::new(),
            hyperlink_changes: Vec::new(),
            prev_tables: None,
            next_tables: None,
            prev_sheet_af: None,
            next_sheet_af: None,
            prev_sheet_sort: None,
            next_sheet_sort: None,
            affected_tables: Vec::new(),
            dirty_coords: Vec::new(),
            result: None,
            result_sink: None,
            executed_once: false,
        }
    }

    pub(crate) fn with_result_sink(
        mut self,
        sink: Arc<Mutex<Option<RemoveDuplicatesResult>>>,
    ) -> Self {
        self.result_sink = Some(sink);
        self
    }

    pub fn result(&self) -> Option<&RemoveDuplicatesResult> {
        self.result.as_ref()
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
                if let Some(tbls) = &self.next_tables {
                    ws.set_tables(tbls.clone());
                }
                if let Some(af) = &self.next_sheet_af {
                    ws.set_auto_filter(af.clone());
                }
                if let Some(ss) = &self.next_sheet_sort {
                    ws.set_sort_state(ss.clone());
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
                if let Some(tbls) = &self.prev_tables {
                    ws.set_tables(tbls.clone());
                }
                if let Some(af) = &self.prev_sheet_af {
                    ws.set_auto_filter(af.clone());
                }
                if let Some(ss) = &self.prev_sheet_sort {
                    ws.set_sort_state(ss.clone());
                }
            }
        }
        for tname in &self.affected_tables {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        for &coord in &self.dirty_coords {
            wb.mark_cell_dirty(canonical, coord);
        }
        wb.recompute_sheet_filter_hidden_rows(canonical)?;
        wb.eval_if_auto();
        Ok(())
    }
}

impl Command for RemoveDuplicatesCommand {
    fn label(&self) -> &str {
        "Remove Duplicates"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        if self.executed_once {
            self.apply_replay(wb, &canonical, true)?;
            if let (Some(sink), Some(res)) = (&self.result_sink, &self.result) {
                if let Ok(mut g) = sink.lock() {
                    *g = Some(res.clone());
                }
            }
            return Ok(());
        }

        let _ = CellCoord::new(self.tl.row, self.tl.col)?;
        let _ = CellCoord::new(self.br.row, self.br.col)?;
        let width = self.br.col - self.tl.col + 1;
        if self.col_offsets.is_empty() {
            return Err(GridError::InvalidDataTool(
                "at least one key column offset is required".to_string(),
            ));
        }
        for &off in &self.col_offsets {
            if off >= width {
                return Err(GridError::InvalidDataTool(format!(
                    "column offset {} out of range bounds (width {})",
                    off, width
                )));
            }
        }

        let data_r0 = if self.has_header {
            self.tl.row.saturating_add(1)
        } else {
            self.tl.row
        };

        let (raw_eff_br_row, ub_col) = match wb.sheet(&canonical)?.used_range() {
            Some((_, (ub_row, ub_col))) if data_r0 <= self.br.row && ub_row >= data_r0 => {
                (self.br.row.min(ub_row), ub_col)
            }
            used_opt => {
                if used_opt.is_none() && data_r0 <= self.br.row {
                    wb.ensure_range_editable(
                        &canonical,
                        CellCoord {
                            row: data_r0,
                            col: self.tl.col,
                        },
                        self.br,
                    )?;
                }
                let res = RemoveDuplicatesResult {
                    removed_count: 0,
                    remaining_count: 0,
                };
                self.result = Some(res.clone());
                if let Some(sink) = &self.result_sink {
                    if let Ok(mut g) = sink.lock() {
                        *g = Some(res);
                    }
                }
                self.executed_once = true;
                return Ok(());
            }
        };

        // Exclude single-table Totals Row if an explicit table selection spans into or past old_tr.
        let eff_br_row = {
            let ws = wb.sheet(&canonical)?;
            let matching: Vec<_> = ws
                .tables()
                .iter()
                .filter(|tbl| {
                    self.tl.col >= tbl.range.0.col
                        && self.br.col <= tbl.range.1.col
                        && self.tl.row >= tbl.range.0.row
                        && raw_eff_br_row <= tbl.range.1.row
                })
                .collect();
            if matching.len() == 1 {
                if let Some(old_tr) = matching[0].totals_row() {
                    if old_tr > matching[0].range.0.row
                        && self.tl.row < old_tr
                        && (self.br.row >= old_tr || raw_eff_br_row >= old_tr)
                    {
                        raw_eff_br_row.min(old_tr - 1)
                    } else {
                        raw_eff_br_row
                    }
                } else {
                    raw_eff_br_row
                }
            } else {
                raw_eff_br_row
            }
        };

        let scan_br = CellCoord {
            row: eff_br_row,
            col: self.br.col,
        };
        if data_r0 <= eff_br_row {
            let prot_col_br = if self.br.col == crate::MAX_COLS - 1 {
                self.br.col.min(ub_col.max(self.tl.col))
            } else {
                self.br.col
            };
            wb.ensure_range_editable(
                &canonical,
                CellCoord {
                    row: data_r0,
                    col: self.tl.col,
                },
                CellCoord {
                    row: eff_br_row,
                    col: prot_col_br,
                },
            )?;
        }

        // Guard merged ranges
        {
            let ws = wb.sheet(&canonical)?;
            for &(m_tl, m_br) in ws.merged_ranges() {
                if ranges_overlap((m_tl, m_br), (self.tl, scan_br)) {
                    let inside_full = m_tl.row >= self.tl.row
                        && m_br.row <= eff_br_row
                        && m_tl.col >= self.tl.col
                        && m_br.col <= self.br.col;
                    if !inside_full || m_br.row >= data_r0 {
                        return Err(GridError::MergeOverlap {
                            existing: (m_tl.as_tuple(), m_br.as_tuple()),
                            requested: (self.tl.as_tuple(), scan_br.as_tuple()),
                        });
                    }
                }
            }
        }

        if data_r0 > eff_br_row {
            let res = RemoveDuplicatesResult {
                removed_count: 0,
                remaining_count: 0,
            };
            self.result = Some(res.clone());
            if let Some(sink) = &self.result_sink {
                if let Ok(mut g) = sink.lock() {
                    *g = Some(res);
                }
            }
            self.executed_once = true;
            return Ok(());
        }

        let total_data_rows = eff_br_row - data_r0 + 1;
        let mut seen: HashSet<Vec<String>> = HashSet::new();
        let mut kept_rows: Vec<u32> = Vec::with_capacity(total_data_rows as usize);

        for r in data_r0..=eff_br_row {
            let mut key = Vec::with_capacity(self.col_offsets.len());
            for &off in &self.col_offsets {
                let c = self.tl.col + off;
                let disp = wb.get_cell_display(&canonical, r, c)?;
                let norm = disp.trim().to_ascii_lowercase();
                key.push(norm);
            }
            if seen.insert(key) {
                kept_rows.push(r);
            }
        }

        let remaining_count = kept_rows.len() as u32;
        let removed_count = total_data_rows - remaining_count;
        let res = RemoveDuplicatesResult {
            removed_count,
            remaining_count,
        };
        self.result = Some(res.clone());
        if let Some(sink) = &self.result_sink {
            if let Ok(mut g) = sink.lock() {
                *g = Some(res);
            }
        }

        if removed_count == 0 {
            self.executed_once = true;
            return Ok(());
        }

        // Snapshot active columns inside data_r0..=eff_br_row across all records, overrides, comments, hyperlinks
        let mut active_cols_by_row: HashMap<u32, HashSet<u16>> = HashMap::new();
        let mut spill_detaches: Vec<CellCoord> = Vec::new();
        {
            let ws = wb.sheet(&canonical)?;
            let _ = ws.visit_range_records(
                data_r0,
                eff_br_row,
                self.tl.col,
                self.br.col,
                |coord, _| {
                    active_cols_by_row
                        .entry(coord.row)
                        .or_default()
                        .insert(coord.col);
                    if ws.is_spill_ghost(coord) {
                        spill_detaches.push(coord);
                    }
                    ControlFlow::<()>::Continue(())
                },
            );
            for coord in
                ws.iter_default_style_overrides(data_r0, self.tl.col, eff_br_row, self.br.col)
            {
                active_cols_by_row
                    .entry(coord.row)
                    .or_default()
                    .insert(coord.col);
            }
            for &coord in ws.comments().keys() {
                if coord.row >= data_r0
                    && coord.row <= eff_br_row
                    && coord.col >= self.tl.col
                    && coord.col <= self.br.col
                {
                    active_cols_by_row
                        .entry(coord.row)
                        .or_default()
                        .insert(coord.col);
                }
            }
            for &coord in ws.hyperlinks().keys() {
                if coord.row >= data_r0
                    && coord.row <= eff_br_row
                    && coord.col >= self.tl.col
                    && coord.col <= self.br.col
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

        #[derive(Default)]
        struct RowBackup {
            records: HashMap<u16, Option<CellRecord>>,
            eff_styles: HashMap<u16, u32>,
            comments: HashMap<u16, Option<CellComment>>,
            hyperlinks: HashMap<u16, Option<CellHyperlink>>,
        }

        let mut kept_snaps: Vec<RowBackup> = Vec::with_capacity(kept_rows.len());
        {
            let ws = wb.sheet(&canonical)?;
            for &src_r in &kept_rows {
                let mut snap = RowBackup::default();
                let mut cols: Vec<u16> = active_cols_by_row
                    .get(&src_r)
                    .map(|s| s.iter().copied().collect())
                    .unwrap_or_default();
                cols.sort_unstable();
                for c in cols {
                    let sc = CellCoord { row: src_r, col: c };
                    snap.records.insert(c, ws.get_record(sc).cloned());
                    snap.eff_styles.insert(c, ws.effective_style_id(sc));
                    snap.comments.insert(c, ws.get_comment(sc).cloned());
                    snap.hyperlinks.insert(c, ws.get_hyperlink(sc).cloned());
                }
                kept_snaps.push(snap);
            }
        }

        let mut rec_changes = Vec::new();
        let mut ovr_changes = Vec::new();
        let mut cmt_changes = Vec::new();
        let mut hl_changes = Vec::new();
        let mut dirty_coords = Vec::new();
        let mut affected_tables = Vec::new();

        {
            let ws = wb.sheet_mut(&canonical)?;
            let def_sid = ws.default_style_id();

            for (idx, (&src_r, snap)) in kept_rows.iter().zip(kept_snaps.iter()).enumerate() {
                let dest_r = data_r0 + idx as u32;
                let dr = dest_r as i32 - src_r as i32;
                let row_style_differs = src_r != dest_r
                    && ws.get_row_style_override(src_r)? != ws.get_row_style_override(dest_r)?;

                let mut col_set: HashSet<u16> = HashSet::new();
                if row_style_differs {
                    col_set.extend(self.tl.col..=self.br.col);
                } else {
                    if let Some(s) = active_cols_by_row.get(&src_r) {
                        col_set.extend(s.iter().copied());
                    }
                    if let Some(d) = active_cols_by_row.get(&dest_r) {
                        col_set.extend(d.iter().copied());
                    }
                }
                let mut cols: Vec<u16> = col_set.into_iter().collect();
                cols.sort_unstable();
                let dest_row_style = ws.get_row_style_override(dest_r)?;

                for c in cols {
                    let dc = CellCoord {
                        row: dest_r,
                        col: c,
                    };
                    let old_rec = ws.get_record(dc).cloned();
                    let old_ovr = ws.has_default_style_override(dc);
                    let old_cmt = ws.get_comment(dc).cloned();
                    let old_hl = ws.get_hyperlink(dc).cloned();

                    let src_eff_sid = snap.eff_styles.get(&c).copied().unwrap_or_else(|| {
                        let sc = CellCoord { row: src_r, col: c };
                        ws.effective_style_id(sc)
                    });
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

                    let src_rec_opt = snap.records.get(&c).and_then(|o| o.as_ref());
                    let new_rec = match src_rec_opt {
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
                        _ if new_raw_sid != 0 => Some(CellRecord::empty_with_style(new_raw_sid)),
                        _ => None,
                    };
                    let new_cmt = snap.comments.get(&c).and_then(|o| o.clone());
                    let new_hl = snap.hyperlinks.get(&c).and_then(|o| o.clone());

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

            // Clear compacted tail rows
            for clear_r in (data_r0 + remaining_count)..=eff_br_row {
                let mut cols: Vec<u16> = active_cols_by_row
                    .get(&clear_r)
                    .map(|s| s.iter().copied().collect())
                    .unwrap_or_default();
                cols.sort_unstable();
                for c in cols {
                    let dc = CellCoord {
                        row: clear_r,
                        col: c,
                    };
                    let old_rec = ws.get_record(dc).cloned();
                    let old_ovr = ws.has_default_style_override(dc);
                    let old_cmt = ws.get_comment(dc).cloned();
                    let old_hl = ws.get_hyperlink(dc).cloned();
                    if old_rec.is_some() {
                        ws.set_record(dc, None);
                        rec_changes.push((dc, old_rec, None));
                    }
                    if old_ovr {
                        ws.set_default_style_override(dc, false);
                        ovr_changes.push((dc, true, false));
                    }
                    if old_cmt.is_some() {
                        ws.set_comment(dc, None);
                        cmt_changes.push((dc, old_cmt, None));
                    }
                    if old_hl.is_some() {
                        ws.set_hyperlink(dc, None);
                        hl_changes.push((dc, old_hl, None));
                    }
                    dirty_coords.push(dc);
                }
            }

            // Shrink matching Excel Table bounds (moving Totals Row up first when excluded!)
            let prev_tbls = ws.tables().to_vec();
            let mut next_tbls = prev_tbls.clone();
            let mut tables_changed = false;
            for tbl in &mut next_tbls {
                if ranges_overlap((self.tl, scan_br), tbl.range)
                    && !affected_tables
                        .iter()
                        .any(|n: &String| n.eq_ignore_ascii_case(&tbl.name))
                {
                    affected_tables.push(tbl.name.clone());
                }
                if self.tl.col >= tbl.range.0.col
                    && self.br.col <= tbl.range.1.col
                    && self.tl.row >= tbl.range.0.row
                    && eff_br_row <= tbl.range.1.row
                {
                    let new_bottom = tbl.range.1.row.saturating_sub(removed_count);
                    if new_bottom > tbl.range.0.row {
                        if let Some(old_tr) = tbl.totals_row() {
                            if eff_br_row < old_tr
                                && new_bottom > tbl.range.0.row + tbl.header_row_count as u32
                            {
                                let dest_row_style = ws.get_row_style_override(new_bottom)?;
                                for c in tbl.range.0.col..=tbl.range.1.col {
                                    let sc = CellCoord {
                                        row: old_tr,
                                        col: c,
                                    };
                                    let dc = CellCoord {
                                        row: new_bottom,
                                        col: c,
                                    };
                                    let src_rec = ws.get_record(sc).cloned();
                                    let src_eff_sid = ws.effective_style_id(sc);
                                    let src_cmt = ws.get_comment(sc).cloned();
                                    let src_hl = ws.get_hyperlink(sc).cloned();

                                    let old_dst_rec = ws.get_record(dc).cloned();
                                    let old_dst_ovr = ws.has_default_style_override(dc);
                                    let old_dst_cmt = ws.get_comment(dc).cloned();
                                    let old_dst_hl = ws.get_hyperlink(dc).cloned();

                                    let dest_col_style = ws.get_col_style_override(c)?;
                                    let dest_parent_sid = resolve_parent_style(
                                        dest_row_style,
                                        dest_col_style,
                                        def_sid,
                                    );
                                    let (new_raw_sid, new_ovr) = if src_eff_sid == dest_parent_sid {
                                        (0, false)
                                    } else if src_eff_sid == 0 {
                                        (0, true)
                                    } else {
                                        (src_eff_sid, false)
                                    };
                                    let new_rec = match src_rec.as_ref() {
                                        Some(sr) if sr.has_content() || new_raw_sid != 0 => {
                                            let mut nr = sr.clone();
                                            nr.style_id = new_raw_sid;
                                            Some(nr)
                                        }
                                        _ if new_raw_sid != 0 => {
                                            Some(CellRecord::empty_with_style(new_raw_sid))
                                        }
                                        _ => None,
                                    };

                                    if new_rec != old_dst_rec {
                                        ws.set_record(dc, new_rec.clone());
                                        rec_changes.push((dc, old_dst_rec, new_rec));
                                    }
                                    if new_ovr != old_dst_ovr {
                                        ws.set_default_style_override(dc, new_ovr);
                                        ovr_changes.push((dc, old_dst_ovr, new_ovr));
                                    }
                                    if src_cmt != old_dst_cmt {
                                        ws.set_comment(dc, src_cmt.clone());
                                        cmt_changes.push((dc, old_dst_cmt, src_cmt));
                                    }
                                    if src_hl != old_dst_hl {
                                        ws.set_hyperlink(dc, src_hl.clone());
                                        hl_changes.push((dc, old_dst_hl, src_hl));
                                    }
                                    dirty_coords.push(dc);

                                    // Clear vacated old totals row cell
                                    let old_src_ovr = ws.has_default_style_override(sc);
                                    if src_rec.is_some() {
                                        ws.set_record(sc, None);
                                        rec_changes.push((sc, src_rec, None));
                                    }
                                    if old_src_ovr {
                                        ws.set_default_style_override(sc, false);
                                        ovr_changes.push((sc, true, false));
                                    }
                                    if let Some(oc) = ws.get_comment(sc).cloned() {
                                        ws.set_comment(sc, None);
                                        cmt_changes.push((sc, Some(oc), None));
                                    }
                                    if let Some(oh) = ws.get_hyperlink(sc).cloned() {
                                        ws.set_hyperlink(sc, None);
                                        hl_changes.push((sc, Some(oh), None));
                                    }
                                    dirty_coords.push(sc);
                                }
                            }
                        }
                        tbl.range.1.row = new_bottom;
                        let def_fr = tbl.default_filter_range().unwrap_or(tbl.range);
                        if let Some(ref mut af) = tbl.auto_filter {
                            af.range = def_fr;
                            if let Some(ref mut ss) = af.sort_state {
                                if ss.range.1.row > def_fr.1.row {
                                    ss.range.1.row = def_fr.1.row.max(ss.range.0.row);
                                }
                            }
                        }
                        tables_changed = true;
                    }
                }
            }
            if tables_changed {
                ws.set_tables(next_tbls.clone());
                self.prev_tables = Some(prev_tbls);
                self.next_tables = Some(next_tbls);
            }

            let prev_af = ws.auto_filter().cloned();
            if let Some(mut next_af) = prev_af.clone() {
                if !tables_changed
                    && self.tl.col >= next_af.range.0.col
                    && self.br.col <= next_af.range.1.col
                    && self.tl.row >= next_af.range.0.row
                    && eff_br_row <= next_af.range.1.row
                    && next_af.range.1.row < crate::MAX_ROWS - 1
                    && next_af.range.1.row > next_af.range.0.row
                {
                    let new_af_bot = next_af
                        .range
                        .1
                        .row
                        .saturating_sub(removed_count)
                        .max(next_af.range.0.row + 1);
                    let mut af_changed = false;
                    if new_af_bot != next_af.range.1.row {
                        next_af.range.1.row = new_af_bot;
                        af_changed = true;
                    }
                    if let Some(ref mut ss) = next_af.sort_state {
                        let clamped_bot = new_af_bot.max(ss.range.0.row);
                        if ss.range.1.row > clamped_bot {
                            ss.range.1.row = clamped_bot;
                            af_changed = true;
                        }
                    }
                    if af_changed {
                        ws.set_auto_filter(Some(next_af.clone()));
                        self.prev_sheet_af = Some(prev_af);
                        self.next_sheet_af = Some(Some(next_af));
                    }
                }
            }

            let prev_ss = ws.sort_state().cloned();
            if let Some(mut next_ss) = prev_ss.clone() {
                if !tables_changed
                    && self.tl.col >= next_ss.range.0.col
                    && self.br.col <= next_ss.range.1.col
                    && self.tl.row >= next_ss.range.0.row.saturating_sub(1)
                    && eff_br_row <= next_ss.range.1.row
                {
                    let new_ss_bot = next_ss
                        .range
                        .1
                        .row
                        .saturating_sub(removed_count)
                        .max(next_ss.range.0.row);
                    if new_ss_bot < next_ss.range.1.row {
                        next_ss.range.1.row = new_ss_bot;
                        ws.set_sort_state(Some(next_ss.clone()));
                        self.prev_sheet_sort = Some(prev_ss);
                        self.next_sheet_sort = Some(Some(next_ss));
                    }
                }
            }
        }

        self.record_changes = rec_changes;
        self.override_changes = ovr_changes;
        self.comment_changes = cmt_changes;
        self.hyperlink_changes = hl_changes;
        self.affected_tables = affected_tables;
        self.dirty_coords = dirty_coords;

        for tname in &self.affected_tables {
            wb.formula_state_mut().mark_table_dirty(tname);
        }
        for &coord in &self.dirty_coords {
            wb.mark_cell_dirty(&canonical, coord);
        }
        wb.recompute_sheet_filter_hidden_rows(&canonical)?;
        wb.eval_if_auto();
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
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
        if self.record_changes.is_empty()
            && self.override_changes.is_empty()
            && self.comment_changes.is_empty()
            && self.hyperlink_changes.is_empty()
        {
            let data_r0 = if self.has_header {
                self.tl.row.saturating_add(1)
            } else {
                self.tl.row
            };
            if data_r0 <= self.br.row {
                wb.ensure_range_editable(
                    &canonical,
                    CellCoord {
                        row: data_r0,
                        col: self.tl.col,
                    },
                    self.br,
                )?;
            }
        }
        self.apply_replay(wb, &canonical, false)
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let a1 = format!("{}:{}", self.tl.to_a1(), self.br.to_a1());
        vec![MacroAction::new(
            MacroActionKind::RemoveDuplicates {
                sheet: canonical.clone(),
                tl: self.tl,
                br: self.br,
                col_offsets: self.col_offsets.clone(),
                has_header: self.has_header,
            },
            Some(canonical),
            Some(a1.clone()),
            format!("Remove Duplicates on {a1}"),
        )]
    }
}

/// Groups, ungroups, or assigns explicit outline levels on rows or columns with undo/redo.
#[derive(Debug, Clone)]
enum OutlineOp {
    DeltaRange {
        is_col: bool,
        start: u32,
        end: u32,
        delta: i8,
    },
    ExplicitRows {
        targets: Vec<(u32, u8)>,
        summary_below: bool,
    },
}

#[derive(Debug, Clone)]
pub struct GroupOutlineCommand {
    sheet: String,
    op: OutlineOp,
    prev_row_levels: Option<HashMap<u32, u8>>,
    next_row_levels: Option<HashMap<u32, u8>>,
    prev_col_levels: Option<HashMap<u16, u8>>,
    next_col_levels: Option<HashMap<u16, u8>>,
    prev_collapsed_rows: Option<HashSet<u32>>,
    next_collapsed_rows: Option<HashSet<u32>>,
    prev_summary_below: Option<bool>,
    dirty_rows: Vec<u32>,
    executed_once: bool,
}

impl GroupOutlineCommand {
    pub fn rows(sheet: impl Into<String>, r0: u32, r1: u32, is_group: bool) -> Self {
        Self {
            sheet: sheet.into(),
            op: OutlineOp::DeltaRange {
                is_col: false,
                start: r0.min(r1),
                end: r0.max(r1),
                delta: if is_group { 1 } else { -1 },
            },
            prev_row_levels: None,
            next_row_levels: None,
            prev_col_levels: None,
            next_col_levels: None,
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_summary_below: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }

    pub fn cols(sheet: impl Into<String>, c0: u16, c1: u16, is_group: bool) -> Self {
        Self {
            sheet: sheet.into(),
            op: OutlineOp::DeltaRange {
                is_col: true,
                start: c0.min(c1) as u32,
                end: c0.max(c1) as u32,
                delta: if is_group { 1 } else { -1 },
            },
            prev_row_levels: None,
            next_row_levels: None,
            prev_col_levels: None,
            next_col_levels: None,
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_summary_below: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }

    pub(crate) fn set_row_levels(
        sheet: impl Into<String>,
        targets: Vec<(u32, u8)>,
        summary_below: bool,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            op: OutlineOp::ExplicitRows {
                targets,
                summary_below,
            },
            prev_row_levels: None,
            next_row_levels: None,
            prev_col_levels: None,
            next_col_levels: None,
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_summary_below: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for GroupOutlineCommand {
    fn label(&self) -> &str {
        "Outline Group"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(ref next) = self.next_row_levels {
                ws.set_row_outline_levels(next.clone());
            }
            if let Some(ref next) = self.next_col_levels {
                ws.set_col_outline_levels(next.clone());
            }
            if let Some(ref next_cr) = self.next_collapsed_rows {
                ws.set_collapsed_outline_rows(next_cr.clone());
            }
            if let OutlineOp::ExplicitRows { summary_below, .. } = self.op {
                ws.set_outline_summary_below(summary_below);
            }
            ws.recompute_outline_visibility();
            if !self.dirty_rows.is_empty() {
                wb.mark_row_visibility_dirty(&canonical, &self.dirty_rows);
                wb.eval_if_auto();
            }
            return Ok(());
        }

        let (prev_hidden, prev_bands) = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.hidden_rows().clone(),
                ws.manual_hidden_row_bands().to_vec(),
            )
        };
        match &self.op {
            OutlineOp::DeltaRange {
                is_col,
                start,
                end,
                delta,
            } => {
                if *is_col {
                    let c0 = u16::try_from(*start).map_err(|_| GridError::ColOutOfBounds {
                        col: u16::MAX,
                        max: crate::MAX_COLS,
                    })?;
                    let c1 = u16::try_from(*end).map_err(|_| GridError::ColOutOfBounds {
                        col: u16::MAX,
                        max: crate::MAX_COLS,
                    })?;
                    let ws = wb.sheet_mut(&canonical)?;
                    self.prev_col_levels = Some(ws.col_outline_levels().clone());
                    for c in c0..=c1 {
                        let cur = ws.get_col_outline_level(c);
                        let nxt = (cur as i16 + *delta as i16).clamp(0, 8) as u8;
                        ws.set_col_outline_level(c, nxt)?;
                    }
                    ws.recompute_outline_visibility();
                    self.next_col_levels = Some(ws.col_outline_levels().clone());
                } else {
                    let ws = wb.sheet_mut(&canonical)?;
                    self.prev_row_levels = Some(ws.row_outline_levels().clone());
                    self.prev_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
                    for r in *start..=*end {
                        let cur = ws.get_row_outline_level(r);
                        let nxt = (cur as i16 + *delta as i16).clamp(0, 8) as u8;
                        ws.set_row_outline_level(r, nxt)?;
                    }
                    ws.recompute_outline_visibility();
                    self.next_row_levels = Some(ws.row_outline_levels().clone());
                    self.next_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
                }
            }
            OutlineOp::ExplicitRows {
                targets,
                summary_below,
            } => {
                let ws = wb.sheet_mut(&canonical)?;
                self.prev_row_levels = Some(ws.row_outline_levels().clone());
                self.prev_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
                self.prev_summary_below = Some(ws.outline_summary_below());
                ws.set_outline_summary_below(*summary_below);
                for &(r, lvl) in targets {
                    ws.set_row_outline_level(r, lvl)?;
                    ws.set_row_outline_collapsed(r, false)?;
                }
                ws.recompute_outline_visibility();
                self.next_row_levels = Some(ws.row_outline_levels().clone());
                self.next_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
            }
        }

        let (changed_rows, _) = wb
            .sheet(&canonical)?
            .effective_row_visibility_diff(&prev_hidden, &prev_bands);
        self.dirty_rows = changed_rows.clone();
        if !changed_rows.is_empty() {
            wb.mark_row_visibility_dirty(&canonical, &changed_rows);
            wb.eval_if_auto();
        }
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        let ws = wb.sheet_mut(&canonical)?;
        if let Some(ref prev) = self.prev_row_levels {
            ws.set_row_outline_levels(prev.clone());
        }
        if let Some(ref prev) = self.prev_col_levels {
            ws.set_col_outline_levels(prev.clone());
        }
        if let Some(ref prev_cr) = self.prev_collapsed_rows {
            ws.set_collapsed_outline_rows(prev_cr.clone());
        }
        if let Some(prev_sb) = self.prev_summary_below {
            ws.set_outline_summary_below(prev_sb);
        }
        ws.recompute_outline_visibility();
        if !self.dirty_rows.is_empty() {
            wb.mark_row_visibility_dirty(&canonical, &self.dirty_rows);
            wb.eval_if_auto();
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let (action, is_col, start, end, value) = match &self.op {
            OutlineOp::DeltaRange {
                is_col,
                start,
                end,
                delta,
            } => (
                if *delta > 0 { "group" } else { "ungroup" },
                *is_col,
                *start,
                *end,
                *delta as i32,
            ),
            OutlineOp::ExplicitRows { targets, .. } => (
                "set_row_levels",
                false,
                targets.iter().map(|(r, _)| *r).min().unwrap_or(0),
                targets.iter().map(|(r, _)| *r).max().unwrap_or(0),
                targets.len() as i32,
            ),
        };
        vec![MacroAction::new(
            MacroActionKind::OutlineOp {
                sheet: canonical.clone(),
                action: action.to_string(),
                is_col,
                start,
                end,
                value,
            },
            Some(canonical),
            None,
            format!("Outline {action}"),
        )]
    }
}

/// Toggles collapsed state on an outline summary row or column with undo/redo.
#[derive(Debug, Clone)]
pub struct ToggleOutlineGroupCommand {
    sheet: String,
    is_col: bool,
    index: u32,
    collapsed: bool,
    prev_collapsed_rows: Option<HashSet<u32>>,
    next_collapsed_rows: Option<HashSet<u32>>,
    prev_collapsed_cols: Option<HashSet<u16>>,
    next_collapsed_cols: Option<HashSet<u16>>,
    dirty_rows: Vec<u32>,
    executed_once: bool,
}

impl ToggleOutlineGroupCommand {
    pub fn row(sheet: impl Into<String>, summary_row: u32, collapsed: bool) -> Self {
        Self {
            sheet: sheet.into(),
            is_col: false,
            index: summary_row,
            collapsed,
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_collapsed_cols: None,
            next_collapsed_cols: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }

    pub fn col(sheet: impl Into<String>, summary_col: u16, collapsed: bool) -> Self {
        Self {
            sheet: sheet.into(),
            is_col: true,
            index: summary_col as u32,
            collapsed,
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_collapsed_cols: None,
            next_collapsed_cols: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for ToggleOutlineGroupCommand {
    fn label(&self) -> &str {
        "Toggle Outline Group"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(ref next) = self.next_collapsed_rows {
                ws.set_collapsed_outline_rows(next.clone());
            }
            if let Some(ref next) = self.next_collapsed_cols {
                ws.set_collapsed_outline_cols(next.clone());
            }
            ws.recompute_outline_visibility();
            if !self.dirty_rows.is_empty() {
                wb.mark_row_visibility_dirty(&canonical, &self.dirty_rows);
                wb.eval_if_auto();
            }
            return Ok(());
        }

        let (prev_hidden, prev_bands) = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.hidden_rows().clone(),
                ws.manual_hidden_row_bands().to_vec(),
            )
        };
        if self.is_col {
            let c = u16::try_from(self.index).map_err(|_| GridError::ColOutOfBounds {
                col: u16::MAX,
                max: crate::MAX_COLS,
            })?;
            let ws = wb.sheet_mut(&canonical)?;
            self.prev_collapsed_cols = Some(ws.collapsed_outline_cols().clone());
            ws.set_col_outline_collapsed(c, self.collapsed)?;
            ws.recompute_outline_visibility();
            self.next_collapsed_cols = Some(ws.collapsed_outline_cols().clone());
        } else {
            let ws = wb.sheet_mut(&canonical)?;
            self.prev_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
            ws.set_row_outline_collapsed(self.index, self.collapsed)?;
            ws.recompute_outline_visibility();
            self.next_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
        }

        let (changed_rows, _) = wb
            .sheet(&canonical)?
            .effective_row_visibility_diff(&prev_hidden, &prev_bands);
        self.dirty_rows = changed_rows.clone();
        if !changed_rows.is_empty() {
            wb.mark_row_visibility_dirty(&canonical, &changed_rows);
            wb.eval_if_auto();
        }
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        let ws = wb.sheet_mut(&canonical)?;
        if let Some(ref prev) = self.prev_collapsed_rows {
            ws.set_collapsed_outline_rows(prev.clone());
        }
        if let Some(ref prev) = self.prev_collapsed_cols {
            ws.set_collapsed_outline_cols(prev.clone());
        }
        ws.recompute_outline_visibility();
        if !self.dirty_rows.is_empty() {
            wb.mark_row_visibility_dirty(&canonical, &self.dirty_rows);
            wb.eval_if_auto();
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let action = if self.collapsed { "collapse" } else { "expand" };
        vec![MacroAction::new(
            MacroActionKind::OutlineOp {
                sheet: canonical.clone(),
                action: action.to_string(),
                is_col: self.is_col,
                start: self.index,
                end: self.index,
                value: if self.collapsed { 1 } else { 0 },
            },
            Some(canonical),
            None,
            format!("Outline {action}"),
        )]
    }
}

/// Shows/collapses outline groups globally so only rows or columns up to `level` are visible.
#[derive(Debug, Clone)]
pub struct ShowOutlineLevelCommand {
    sheet: String,
    is_col: bool,
    level: u8,
    prev_collapsed_rows: Option<HashSet<u32>>,
    next_collapsed_rows: Option<HashSet<u32>>,
    prev_collapsed_cols: Option<HashSet<u16>>,
    next_collapsed_cols: Option<HashSet<u16>>,
    dirty_rows: Vec<u32>,
    executed_once: bool,
}

impl ShowOutlineLevelCommand {
    pub fn rows(sheet: impl Into<String>, level: u8) -> Self {
        Self {
            sheet: sheet.into(),
            is_col: false,
            level: level.min(8),
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_collapsed_cols: None,
            next_collapsed_cols: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }

    pub fn cols(sheet: impl Into<String>, level: u8) -> Self {
        Self {
            sheet: sheet.into(),
            is_col: true,
            level: level.min(8),
            prev_collapsed_rows: None,
            next_collapsed_rows: None,
            prev_collapsed_cols: None,
            next_collapsed_cols: None,
            dirty_rows: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for ShowOutlineLevelCommand {
    fn label(&self) -> &str {
        "Show Outline Level"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(ref next) = self.next_collapsed_rows {
                ws.set_collapsed_outline_rows(next.clone());
            }
            if let Some(ref next) = self.next_collapsed_cols {
                ws.set_collapsed_outline_cols(next.clone());
            }
            ws.recompute_outline_visibility();
            if !self.dirty_rows.is_empty() {
                wb.mark_row_visibility_dirty(&canonical, &self.dirty_rows);
                wb.eval_if_auto();
            }
            return Ok(());
        }

        let (prev_hidden, prev_bands) = {
            let ws = wb.sheet(&canonical)?;
            (
                ws.hidden_rows().clone(),
                ws.manual_hidden_row_bands().to_vec(),
            )
        };
        if self.is_col {
            let ws = wb.sheet_mut(&canonical)?;
            self.prev_collapsed_cols = Some(ws.collapsed_outline_cols().clone());
            let mut next = HashSet::new();
            let max_c = ws.col_outline_levels().keys().copied().max().unwrap_or(0);
            let sum_right = ws.outline_summary_right();
            for c in 0..=(max_c + 1).min(crate::MAX_COLS - 1) {
                let sl = ws.get_col_outline_level(c);
                let child_lvl = if sum_right && c > 0 {
                    ws.get_col_outline_level(c - 1)
                } else if !sum_right && c + 1 < crate::MAX_COLS {
                    ws.get_col_outline_level(c + 1)
                } else {
                    0
                };
                if child_lvl > sl && child_lvl > self.level {
                    next.insert(c);
                }
            }
            ws.set_collapsed_outline_cols(next.clone());
            ws.recompute_outline_visibility();
            self.next_collapsed_cols = Some(next);
        } else {
            let ws = wb.sheet_mut(&canonical)?;
            self.prev_collapsed_rows = Some(ws.collapsed_outline_rows().clone());
            let mut next = HashSet::new();
            let max_r = ws.row_outline_levels().keys().copied().max().unwrap_or(0);
            let sum_below = ws.outline_summary_below();
            for r in 0..=(max_r + 1).min(crate::MAX_ROWS - 1) {
                let sl = ws.get_row_outline_level(r);
                let child_lvl = if sum_below && r > 0 {
                    ws.get_row_outline_level(r - 1)
                } else if !sum_below && r + 1 < crate::MAX_ROWS {
                    ws.get_row_outline_level(r + 1)
                } else {
                    0
                };
                if child_lvl > sl && child_lvl > self.level {
                    next.insert(r);
                }
            }
            ws.set_collapsed_outline_rows(next.clone());
            ws.recompute_outline_visibility();
            self.next_collapsed_rows = Some(next);
        }

        let (changed_rows, _) = wb
            .sheet(&canonical)?
            .effective_row_visibility_diff(&prev_hidden, &prev_bands);
        self.dirty_rows = changed_rows.clone();
        if !changed_rows.is_empty() {
            wb.mark_row_visibility_dirty(&canonical, &changed_rows);
            wb.eval_if_auto();
        }
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        let ws = wb.sheet_mut(&canonical)?;
        if let Some(ref prev) = self.prev_collapsed_rows {
            ws.set_collapsed_outline_rows(prev.clone());
        }
        if let Some(ref prev) = self.prev_collapsed_cols {
            ws.set_collapsed_outline_cols(prev.clone());
        }
        ws.recompute_outline_visibility();
        if !self.dirty_rows.is_empty() {
            wb.mark_row_visibility_dirty(&canonical, &self.dirty_rows);
            wb.eval_if_auto();
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::OutlineOp {
                sheet: canonical.clone(),
                action: "show_level".to_string(),
                is_col: self.is_col,
                start: 0,
                end: 0,
                value: self.level as i32,
            },
            Some(canonical),
            None,
            format!("Show Outline Level {}", self.level),
        )]
    }
}

/// Inserts or updates an auxiliary OOXML part (such as `customXml/item1.xml`) with undo/redo support.
#[derive(Debug, Clone)]
pub struct SetCustomPartCommand {
    part_path: String,
    data: Vec<u8>,
    content_type: Option<String>,
    workbook_rel_type: Option<String>,
    had_cache: bool,
    prev_snapshot: Option<crate::ooxml::CustomPartUndoSnapshot>,
}

impl SetCustomPartCommand {
    pub fn new(
        part_path: impl Into<String>,
        data: Vec<u8>,
        content_type: Option<String>,
        workbook_rel_type: Option<String>,
    ) -> Self {
        Self {
            part_path: part_path.into(),
            data,
            content_type,
            workbook_rel_type,
            had_cache: false,
            prev_snapshot: None,
        }
    }
}

impl Command for SetCustomPartCommand {
    fn label(&self) -> &str {
        "Set Custom OOXML Part"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.validate_custom_part_path(&self.part_path)?;
        if self.prev_snapshot.is_none() {
            self.had_cache = wb.ooxml_cache().is_some();
            if let Some(cache) = wb.ooxml_cache() {
                self.prev_snapshot = Some(cache.capture_custom_part_snapshot(&self.part_path)?);
            }
        }
        wb.set_custom_part(
            &self.part_path,
            self.data.clone(),
            self.content_type.as_deref(),
            self.workbook_rel_type.as_deref(),
        )
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.had_cache {
            wb.set_ooxml_cache(None);
            return Ok(());
        }
        if let (Some(cache), Some(snap)) = (wb.ooxml_cache_mut(), self.prev_snapshot.as_ref()) {
            cache.restore_custom_part_snapshot(snap);
        }
        Ok(())
    }
}

/// Deletes an auxiliary OOXML part (such as `customXml/item1.xml`) with undo/redo support.
#[derive(Debug, Clone)]
pub struct RemoveCustomPartCommand {
    part_path: String,
    prev_snapshot: Option<crate::ooxml::CustomPartUndoSnapshot>,
}

impl RemoveCustomPartCommand {
    pub fn new(part_path: impl Into<String>) -> Self {
        Self {
            part_path: part_path.into(),
            prev_snapshot: None,
        }
    }
}

impl Command for RemoveCustomPartCommand {
    fn label(&self) -> &str {
        "Remove Custom OOXML Part"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.validate_custom_part_path(&self.part_path)?;
        if self.prev_snapshot.is_none() {
            if let Some(cache) = wb.ooxml_cache() {
                self.prev_snapshot = Some(cache.capture_custom_part_snapshot(&self.part_path)?);
            }
        }
        wb.remove_custom_part(&self.part_path)?;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let (Some(cache), Some(snap)) = (wb.ooxml_cache_mut(), self.prev_snapshot.as_ref()) {
            cache.restore_custom_part_snapshot(snap);
        }
        Ok(())
    }
}

#[derive(Debug, Clone)]
enum ImportModelSource {
    Range {
        table_name: String,
        sheet: String,
        tl: CellCoord,
        br: CellCoord,
        has_headers: bool,
    },
    Table(DataModelTable),
}

/// Adds or replaces a Data Model table from a worksheet range or direct payload with undo/redo.
#[derive(Debug, Clone)]
pub struct ImportDataModelTableCommand {
    source: ImportModelSource,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl ImportDataModelTableCommand {
    pub fn from_range(
        table_name: impl Into<String>,
        sheet: impl Into<String>,
        tl: CellCoord,
        br: CellCoord,
        has_headers: bool,
    ) -> Self {
        Self {
            source: ImportModelSource::Range {
                table_name: table_name.into(),
                sheet: sheet.into(),
                tl,
                br,
                has_headers,
            },
            prev_model: None,
            next_model: None,
        }
    }

    pub fn from_table(table: DataModelTable) -> Self {
        Self {
            source: ImportModelSource::Table(table),
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for ImportDataModelTableCommand {
    fn label(&self) -> &str {
        "Add Table to Data Model"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        match &self.source {
            ImportModelSource::Range {
                table_name,
                sheet,
                tl,
                br,
                has_headers,
            } => wb.import_sheet_range_to_data_model(table_name, sheet, *tl, *br, *has_headers)?,
            ImportModelSource::Table(table) => wb.data_model_mut().upsert_table(table.clone())?,
        }
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Removes a Data Model table (and dependent relationships/measures) with undo/redo.
#[derive(Debug, Clone)]
pub struct RemoveDataModelTableCommand {
    table_name: String,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl RemoveDataModelTableCommand {
    pub fn new(table_name: impl Into<String>) -> Self {
        Self {
            table_name: table_name.into(),
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for RemoveDataModelTableCommand {
    fn label(&self) -> &str {
        "Remove Data Model Table"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        if !wb.data_model_mut().remove_table(&self.table_name) {
            return Err(GridError::InvalidDataTool(format!(
                "Data Model table '{}' not found",
                self.table_name
            )));
        }
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Adds or replaces a Many-to-One relationship in the Data Model with undo/redo.
#[derive(Debug, Clone)]
pub struct AddRelationshipCommand {
    rel: DataModelRelationship,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl AddRelationshipCommand {
    pub fn new(rel: DataModelRelationship) -> Self {
        Self {
            rel,
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for AddRelationshipCommand {
    fn label(&self) -> &str {
        "Add Data Model Relationship"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        wb.data_model_mut().add_relationship(self.rel.clone())?;
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Removes a relationship from the Data Model with undo/redo.
#[derive(Debug, Clone)]
pub struct RemoveRelationshipCommand {
    from_table: String,
    from_column: String,
    to_table: String,
    to_column: String,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl RemoveRelationshipCommand {
    pub fn new(
        from_table: impl Into<String>,
        from_column: impl Into<String>,
        to_table: impl Into<String>,
        to_column: impl Into<String>,
    ) -> Self {
        Self {
            from_table: from_table.into(),
            from_column: from_column.into(),
            to_table: to_table.into(),
            to_column: to_column.into(),
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for RemoveRelationshipCommand {
    fn label(&self) -> &str {
        "Remove Data Model Relationship"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        if !wb.data_model_mut().remove_relationship(
            &self.from_table,
            &self.from_column,
            &self.to_table,
            &self.to_column,
        ) {
            return Err(GridError::InvalidDataTool(
                "Data Model relationship not found".into(),
            ));
        }
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Creates or updates a DAX measure in the Data Model with undo/redo.
#[derive(Debug, Clone)]
pub struct SetDaxMeasureCommand {
    measure: DaxMeasure,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl SetDaxMeasureCommand {
    pub fn new(measure: DaxMeasure) -> Self {
        Self {
            measure,
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for SetDaxMeasureCommand {
    fn label(&self) -> &str {
        "Set DAX Measure"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        wb.data_model_mut().upsert_measure(self.measure.clone())?;
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Removes a DAX measure from the Data Model with undo/redo.
#[derive(Debug, Clone)]
pub struct RemoveDaxMeasureCommand {
    measure_name: String,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl RemoveDaxMeasureCommand {
    pub fn new(measure_name: impl Into<String>) -> Self {
        Self {
            measure_name: measure_name.into(),
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for RemoveDaxMeasureCommand {
    fn label(&self) -> &str {
        "Remove DAX Measure"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        if !wb.data_model_mut().remove_measure(&self.measure_name) {
            return Err(GridError::InvalidDataTool(format!(
                "DAX measure '{}' not found",
                self.measure_name
            )));
        }
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Adds or replaces a row-evaluated DAX calculated column with undo/redo.
#[derive(Debug, Clone)]
pub struct AddDaxCalcColumnCommand {
    table_name: String,
    col_name: String,
    expr: String,
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl AddDaxCalcColumnCommand {
    pub fn new(
        table_name: impl Into<String>,
        col_name: impl Into<String>,
        expr: impl Into<String>,
    ) -> Self {
        Self {
            table_name: table_name.into(),
            col_name: col_name.into(),
            expr: expr.into(),
            prev_model: None,
            next_model: None,
        }
    }
}

impl Command for AddDaxCalcColumnCommand {
    fn label(&self) -> &str {
        "Add DAX Calculated Column"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        wb.data_model_mut()
            .add_calculated_column(&self.table_name, &self.col_name, &self.expr)?;
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

/// Re-evaluates all DAX calculated columns in the Data Model with undo/redo.
#[derive(Debug, Clone, Default)]
pub struct RecalculateDataModelCommand {
    prev_model: Option<DataModel>,
    next_model: Option<DataModel>,
}

impl RecalculateDataModelCommand {
    pub fn new() -> Self {
        Self::default()
    }
}

impl Command for RecalculateDataModelCommand {
    fn label(&self) -> &str {
        "Recalculate Data Model"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(next) = &self.next_model {
            wb.set_loaded_data_model(next.clone());
            return Ok(());
        }
        let prev = wb.data_model().clone();
        wb.data_model_mut().recalculate_calculated_columns()?;
        self.prev_model = Some(prev);
        self.next_model = Some(wb.data_model().clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_model {
            wb.set_loaded_data_model(prev.clone());
        }
        Ok(())
    }
}

struct BufferedVbaHost<'a> {
    wb: &'a Workbook,
    active_sheet: String,
    pending_order: Vec<(String, CellCoord)>,
    pending_map: HashMap<(String, u32, u16), String>,
    logs: Vec<String>,
    form_states: HashMap<String, HashMap<String, String>>,
    shown_forms: Vec<String>,
    unloaded_forms: Vec<String>,
    input_box_cb: Option<crate::vba::VbaInputBoxFn>,
    trusted_external_com: bool,
    fso_allowed_roots: Vec<std::path::PathBuf>,
    external_com_cb: Option<crate::vba::VbaExternalComFn>,
}

impl<'a> BufferedVbaHost<'a> {
    fn new(wb: &'a Workbook, active_sheet: String) -> Self {
        Self {
            wb,
            active_sheet,
            pending_order: Vec::new(),
            pending_map: HashMap::new(),
            logs: Vec::new(),
            form_states: HashMap::new(),
            shown_forms: Vec::new(),
            unloaded_forms: Vec::new(),
            input_box_cb: None,
            trusted_external_com: false,
            fso_allowed_roots: Vec::new(),
            external_com_cb: None,
        }
    }
}

fn parse_vba_a1_ref(
    wb: &Workbook,
    default_sheet: &str,
    sheet_override: Option<&str>,
    raw_ref: &str,
) -> Result<(String, u32, u16, u32, u16), GridError> {
    let trimmed = raw_ref.trim();
    let (sheet_part, cell_part) = if let Some(bang) = trimmed.rfind('!') {
        let s = trimmed[..bang].trim().trim_matches('\'').replace("''", "'");
        (Some(s), trimmed[bang + 1..].trim())
    } else {
        (None, trimmed)
    };
    let target_sheet = sheet_part
        .as_deref()
        .or(sheet_override)
        .unwrap_or(default_sheet);
    let canonical = wb.sheet(target_sheet)?.name().to_string();
    if let Some((a, b)) = cell_part.split_once(':') {
        let ca = CellCoord::from_a1(&a.trim().replace('$', ""))?;
        let cb = CellCoord::from_a1(&b.trim().replace('$', ""))?;
        Ok((
            canonical,
            ca.row.min(cb.row),
            ca.col.min(cb.col),
            ca.row.max(cb.row),
            ca.col.max(cb.col),
        ))
    } else {
        let c = CellCoord::from_a1(&cell_part.trim().replace('$', ""))?;
        Ok((canonical, c.row, c.col, c.row, c.col))
    }
}

impl<'a> crate::vba::VbaWorkbookHost for BufferedVbaHost<'a> {
    fn active_sheet(&self) -> String {
        self.active_sheet.clone()
    }

    fn sheet_exists(&self, name: &str) -> bool {
        self.wb.sheet(name).is_ok()
    }

    fn resolve_range(
        &self,
        sheet_override: Option<&str>,
        reference: &str,
    ) -> Result<(String, u32, u16, u32, u16), GridError> {
        parse_vba_a1_ref(self.wb, &self.active_sheet, sheet_override, reference)
    }

    fn get_cell_value(&self, sheet: &str, r: u32, c: u16) -> crate::grid::CellValue {
        if let Ok(sh) = self.wb.sheet(sheet) {
            let key = (sh.name().to_ascii_lowercase(), r, c);
            if let Some(raw) = self.pending_map.get(&key) {
                let trimmed = raw.trim();
                if raw.is_empty() || raw.starts_with('=') {
                    return crate::grid::CellValue::Empty;
                }
                if trimmed.eq_ignore_ascii_case("TRUE") {
                    return crate::grid::CellValue::Bool(true);
                }
                if trimmed.eq_ignore_ascii_case("FALSE") {
                    return crate::grid::CellValue::Bool(false);
                }
                if let Some(err) = crate::grid::ExcelError::parse(trimmed) {
                    return crate::grid::CellValue::Error(err);
                }
                if let Ok(num) = trimmed.parse::<f64>() {
                    if num.is_finite() {
                        return crate::grid::CellValue::Number(if num == 0.0 { 0.0 } else { num });
                    }
                }
                return crate::grid::CellValue::Text(raw.clone());
            }
        }
        self.wb
            .get_cell_value(sheet, r, c)
            .unwrap_or(crate::grid::CellValue::Empty)
    }

    fn get_cell_formula(&self, sheet: &str, r: u32, c: u16) -> Option<String> {
        if let Ok(sh) = self.wb.sheet(sheet) {
            let key = (sh.name().to_ascii_lowercase(), r, c);
            if let Some(raw) = self.pending_map.get(&key) {
                return if raw.starts_with('=') {
                    Some(raw.clone())
                } else {
                    None
                };
            }
            return sh
                .get_record(CellCoord { row: r, col: c })
                .and_then(|rec| rec.formula.clone());
        }
        None
    }

    fn set_cell_input(
        &mut self,
        sheet: &str,
        r: u32,
        c: u16,
        input: &str,
    ) -> Result<(), GridError> {
        let canonical = self.wb.sheet(sheet)?.name().to_string();
        let coord = CellCoord::new(r, c)?;
        self.wb.ensure_cell_editable(&canonical, coord)?;
        let key = (canonical.to_ascii_lowercase(), r, c);
        if !self.pending_map.contains_key(&key) {
            self.pending_order.push((canonical, coord));
        }
        self.pending_map.insert(key, input.to_string());
        Ok(())
    }

    fn emit_log(&mut self, line: String) {
        self.logs.push(line);
    }

    fn sheet_names(&self) -> Vec<String> {
        self.wb
            .sheet_names()
            .into_iter()
            .map(str::to_string)
            .collect()
    }

    fn on_userform_show(
        &mut self,
        form_name: &str,
        controls: &mut HashMap<String, String>,
    ) -> Result<(), GridError> {
        let fkey = form_name.trim().to_ascii_lowercase();
        if !self
            .shown_forms
            .iter()
            .any(|s| s.eq_ignore_ascii_case(&fkey))
        {
            self.shown_forms.push(form_name.to_string());
        }
        if let Some(seed) = self.form_states.get(&fkey) {
            for (k, v) in seed {
                controls.insert(k.to_ascii_lowercase(), v.clone());
            }
        }
        self.form_states.insert(fkey, controls.clone());
        Ok(())
    }

    fn on_userform_unload(&mut self, form_name: &str) {
        let fkey = form_name.trim().to_ascii_lowercase();
        if !self
            .unloaded_forms
            .iter()
            .any(|s| s.eq_ignore_ascii_case(&fkey))
        {
            self.unloaded_forms.push(form_name.to_string());
        }
    }

    fn on_input_box(
        &mut self,
        prompt: &str,
        title: &str,
        default_val: &str,
    ) -> Result<Option<String>, GridError> {
        if let Some(ref cb) = self.input_box_cb {
            return cb.call(prompt, title, default_val);
        }
        Ok(Some(default_val.to_string()))
    }

    fn captured_logs(&self) -> Vec<String> {
        self.logs.clone()
    }

    fn trusted_external_com(&self) -> bool {
        self.trusted_external_com
    }

    fn fso_allowed_roots(&self) -> Vec<std::path::PathBuf> {
        self.fso_allowed_roots.clone()
    }

    fn external_com_handler(&self) -> Option<crate::vba::VbaExternalComFn> {
        self.external_com_cb.clone()
    }
}

/// Output capture bundle produced by executing a VBA macro against the workbook.
#[derive(Debug, Clone)]
pub struct VbaMacroOutput {
    pub value: Option<crate::formula::EvalValue>,
    pub logs: Vec<String>,
    pub changed_cells: usize,
    pub form_controls: HashMap<String, String>,
    pub form_control_meta: HashMap<String, crate::vba::VbaFormCtrlMeta>,
    pub shown_forms: Vec<String>,
    pub unloaded: bool,
    pub out_args: Vec<Option<crate::formula::EvalValue>>,
    pub enable_events_final: bool,
}

/// Executes a sandboxed VBA `Sub`/`Function` macro against the workbook with atomic Undo/Redo.
#[derive(Debug, Clone)]
pub struct RunVbaMacroCommand {
    proc_name: String,
    module_name: Option<String>,
    args: Vec<Option<crate::formula::EvalValue>>,
    sheet_arg: Option<String>,
    range_target: Option<(String, u32, u16, u32, u16)>,
    initial_form_controls: Option<HashMap<String, String>>,
    initial_form_meta: Option<HashMap<String, crate::vba::VbaFormCtrlMeta>>,
    initial_form_states: HashMap<String, HashMap<String, String>>,
    active_sheet: Option<String>,
    input_box_cb: Option<crate::vba::VbaInputBoxFn>,
    trusted_external_com: bool,
    fso_allowed_roots: Vec<std::path::PathBuf>,
    external_com_cb: Option<crate::vba::VbaExternalComFn>,
    sub_cmds: Vec<super::SetRangeCommand>,
    pub result_value: Option<crate::formula::EvalValue>,
    pub logs: Vec<String>,
    pub changed_cells: usize,
    pub form_controls: HashMap<String, String>,
    pub form_control_meta: HashMap<String, crate::vba::VbaFormCtrlMeta>,
    pub shown_forms: Vec<String>,
    pub unloaded: bool,
    pub out_args: Vec<Option<crate::formula::EvalValue>>,
    pub enable_events_final: bool,
    output_sink: Option<Arc<Mutex<Option<VbaMacroOutput>>>>,
    executed_once: bool,
}

impl RunVbaMacroCommand {
    pub fn new(
        proc_name: impl Into<String>,
        args: Vec<Option<crate::formula::EvalValue>>,
        active_sheet: Option<String>,
    ) -> Self {
        Self {
            proc_name: proc_name.into(),
            module_name: None,
            args,
            sheet_arg: None,
            range_target: None,
            initial_form_controls: None,
            initial_form_meta: None,
            initial_form_states: HashMap::new(),
            active_sheet,
            input_box_cb: None,
            trusted_external_com: false,
            fso_allowed_roots: Vec::new(),
            external_com_cb: None,
            sub_cmds: Vec::new(),
            result_value: None,
            logs: Vec::new(),
            changed_cells: 0,
            form_controls: HashMap::new(),
            form_control_meta: HashMap::new(),
            shown_forms: Vec::new(),
            unloaded: false,
            out_args: Vec::new(),
            enable_events_final: true,
            output_sink: None,
            executed_once: false,
        }
    }

    /// Creates a pre-executed undoable command directly from buffered debug-session edits.
    pub fn from_buffered_edits(
        active_sheet: Option<String>,
        by_sheet: Vec<(String, Vec<(CellCoord, String)>)>,
        logs: Vec<String>,
    ) -> Self {
        let mut changed_cells = 0usize;
        let mut sub_cmds = Vec::with_capacity(by_sheet.len());
        for (sh, edits) in by_sheet {
            if !edits.is_empty() {
                changed_cells += edits.len();
                sub_cmds.push(super::SetRangeCommand::new(sh, edits));
            }
        }
        Self {
            proc_name: "<DebugSession>".to_string(),
            module_name: None,
            args: Vec::new(),
            sheet_arg: None,
            range_target: None,
            initial_form_controls: None,
            initial_form_meta: None,
            initial_form_states: HashMap::new(),
            active_sheet,
            input_box_cb: None,
            trusted_external_com: false,
            fso_allowed_roots: Vec::new(),
            external_com_cb: None,
            sub_cmds,
            result_value: None,
            logs,
            changed_cells,
            form_controls: HashMap::new(),
            form_control_meta: HashMap::new(),
            shown_forms: Vec::new(),
            unloaded: false,
            out_args: Vec::new(),
            enable_events_final: true,
            output_sink: None,
            executed_once: true,
        }
    }

    pub fn with_module(mut self, module_name: Option<String>) -> Self {
        self.module_name = module_name;
        self
    }

    pub fn with_sheet_arg(mut self, sheet_arg: Option<String>) -> Self {
        self.sheet_arg = sheet_arg;
        self
    }

    pub fn with_range_target(mut self, target: Option<(String, u32, u16, u32, u16)>) -> Self {
        self.range_target = target;
        self
    }

    pub fn with_form_controls(mut self, controls: Option<HashMap<String, String>>) -> Self {
        if let (Some(mod_nm), Some(ctrls)) = (&self.module_name, &controls) {
            self.initial_form_states
                .insert(mod_nm.trim().to_ascii_lowercase(), ctrls.clone());
        }
        self.initial_form_controls = controls;
        self
    }

    pub fn with_form_control_meta(
        mut self,
        meta: Option<HashMap<String, crate::vba::VbaFormCtrlMeta>>,
    ) -> Self {
        self.initial_form_meta = meta;
        self
    }

    pub fn with_input_box_cb(mut self, cb: Option<crate::vba::VbaInputBoxFn>) -> Self {
        self.input_box_cb = cb;
        self
    }

    pub fn with_trusted_external_com(mut self, enabled: bool) -> Self {
        self.trusted_external_com = enabled;
        self
    }

    pub fn with_fso_allowed_roots(mut self, roots: Vec<std::path::PathBuf>) -> Self {
        self.fso_allowed_roots = roots;
        self
    }

    pub fn with_external_com_cb(mut self, cb: Option<crate::vba::VbaExternalComFn>) -> Self {
        self.external_com_cb = cb;
        self
    }

    pub fn with_output_sink(mut self, sink: Arc<Mutex<Option<VbaMacroOutput>>>) -> Self {
        self.output_sink = Some(sink);
        self
    }
}

impl Command for RunVbaMacroCommand {
    fn label(&self) -> &str {
        "Run VBA Macro"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if self.executed_once {
            for idx in 0..self.sub_cmds.len() {
                if let Err(err) = self.sub_cmds[idx].execute(wb) {
                    for prev in self.sub_cmds[..idx].iter_mut().rev() {
                        let _ = prev.undo(wb);
                    }
                    return Err(err);
                }
            }
            wb.eval_if_auto();
            return Ok(());
        }
        let proj = wb
            .vba_project_info()
            .ok_or_else(|| GridError::VbaError("no VBA project loaded in workbook".into()))?
            .clone();
        let def_sheet = match &self.active_sheet {
            Some(s) => wb.sheet(s)?.name().to_string(),
            None => wb
                .sheet_names()
                .into_iter()
                .next()
                .ok_or_else(|| GridError::VbaError("workbook has no sheets".into()))?
                .to_string(),
        };

        let mut host = BufferedVbaHost::new(wb, def_sheet);
        host.form_states = self.initial_form_states.clone();
        host.input_box_cb = self.input_box_cb.clone();
        host.trusted_external_com = self.trusted_external_com;
        host.fso_allowed_roots = self.fso_allowed_roots.clone();
        host.external_com_cb = self.external_com_cb.clone();
        let (ret, mut form_controls, form_control_meta, unloaded, out_args, enable_events_final) =
            if let Some(ref mod_name) = self.module_name {
                let range_ref = self
                    .range_target
                    .as_ref()
                    .map(|(sh, r0, c0, r1, c1)| (sh.as_str(), *r0, *c0, *r1, *c1));
                let outcome = crate::vba::run_vba_module_proc_with_meta(
                    &proj,
                    mod_name,
                    &self.proc_name,
                    &self.args,
                    self.sheet_arg.as_deref(),
                    range_ref,
                    self.initial_form_controls.as_ref(),
                    self.initial_form_meta.as_ref(),
                    &mut host,
                )?;
                (
                    outcome.value,
                    outcome.form_controls,
                    outcome.form_control_meta,
                    outcome.unloaded,
                    outcome.out_args,
                    outcome.enable_events_final,
                )
            } else {
                let v = crate::vba::run_vba_macro(&proj, &self.proc_name, &self.args, &mut host)?;
                (v, HashMap::new(), HashMap::new(), false, Vec::new(), true)
            };
        if form_controls.is_empty() {
            if let Some(first_form) = host.shown_forms.first() {
                if let Some(state) = host.form_states.get(&first_form.to_ascii_lowercase()) {
                    form_controls = state.clone();
                }
            }
        }
        let unloaded = unloaded || !host.unloaded_forms.is_empty();

        let mut by_sheet: HashMap<String, Vec<(CellCoord, String)>> = HashMap::new();
        let mut sheet_order: Vec<String> = Vec::new();
        for (sh, coord) in &host.pending_order {
            let key = (sh.to_ascii_lowercase(), coord.row, coord.col);
            let input = host.pending_map.get(&key).cloned().unwrap_or_default();
            if !by_sheet.contains_key(sh) {
                sheet_order.push(sh.clone());
            }
            by_sheet
                .entry(sh.clone())
                .or_default()
                .push((*coord, input));
        }

        self.changed_cells = host.pending_order.len();
        self.logs = host.logs;
        self.result_value = Some(ret);
        self.form_controls = form_controls.clone();
        self.form_control_meta = form_control_meta.clone();
        self.shown_forms = host.shown_forms.clone();
        self.unloaded = unloaded;
        self.out_args = out_args.clone();
        self.enable_events_final = enable_events_final;

        let mut cmds = Vec::with_capacity(sheet_order.len());
        for sh in sheet_order {
            let edits = by_sheet.remove(&sh).unwrap_or_default();
            if !edits.is_empty() {
                cmds.push(super::SetRangeCommand::new(sh, edits));
            }
        }
        for idx in 0..cmds.len() {
            if let Err(err) = cmds[idx].execute(wb) {
                for prev in cmds[..idx].iter_mut().rev() {
                    let _ = prev.undo(wb);
                }
                return Err(err);
            }
        }
        if let Some(ref sink) = self.output_sink {
            if let Ok(mut g) = sink.lock() {
                *g = Some(VbaMacroOutput {
                    value: self.result_value.clone(),
                    logs: self.logs.clone(),
                    changed_cells: self.changed_cells,
                    form_controls: self.form_controls.clone(),
                    form_control_meta: self.form_control_meta.clone(),
                    shown_forms: self.shown_forms.clone(),
                    unloaded: self.unloaded,
                    out_args: self.out_args.clone(),
                    enable_events_final: self.enable_events_final,
                });
            }
        }
        self.sub_cmds = cmds;
        self.executed_once = true;
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        for cmd in self.sub_cmds.iter_mut().rev() {
            cmd.undo(wb)?;
        }
        wb.eval_if_auto();
        Ok(())
    }
}

fn mark_vba_project_procedures_dirty(wb: &mut Workbook) {
    let names: Vec<String> = wb
        .vba_project_info()
        .map(|p| {
            p.modules
                .iter()
                .flat_map(|m| m.procedures.iter().map(|pr| pr.name.clone()))
                .collect()
        })
        .unwrap_or_default();
    for name in names {
        wb.formula_state_mut().mark_defined_name_dirty(&name);
    }
}

/// Undoable command to create or replace a VBA source module without wiping workbook Undo/Redo history.
#[derive(Debug, Clone)]
pub struct SetVbaModuleCommand {
    name: String,
    kind: crate::vba::VbaModuleKind,
    source: String,
    prev_project: Option<crate::vba::VbaProjectInfo>,
    executed_once: bool,
}

impl SetVbaModuleCommand {
    pub fn new(
        name: impl Into<String>,
        kind: crate::vba::VbaModuleKind,
        source: impl Into<String>,
    ) -> Self {
        Self {
            name: name.into(),
            kind,
            source: source.into(),
            prev_project: None,
            executed_once: false,
        }
    }
}

impl Command for SetVbaModuleCommand {
    fn label(&self) -> &str {
        "Edit VBA Module"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            self.prev_project = wb.vba_project_info().cloned();
            self.executed_once = true;
        }
        wb.set_vba_source_module(&self.name, self.kind, &self.source)
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        mark_vba_project_procedures_dirty(wb);
        wb.set_vba_project(self.prev_project.clone());
        mark_vba_project_procedures_dirty(wb);
        wb.eval_if_auto();
        Ok(())
    }
}

/// Undoable command to remove a VBA module from the workbook project.
#[derive(Debug, Clone)]
pub struct RemoveVbaModuleCommand {
    name: String,
    prev_project: Option<crate::vba::VbaProjectInfo>,
    executed_once: bool,
}

impl RemoveVbaModuleCommand {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            prev_project: None,
            executed_once: false,
        }
    }
}

impl Command for RemoveVbaModuleCommand {
    fn label(&self) -> &str {
        "Remove VBA Module"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            self.prev_project = wb.vba_project_info().cloned();
            self.executed_once = true;
        }
        wb.remove_vba_module(&self.name)
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        mark_vba_project_procedures_dirty(wb);
        wb.set_vba_project(self.prev_project.clone());
        mark_vba_project_procedures_dirty(wb);
        wb.eval_if_auto();
        Ok(())
    }
}

/// Track Changes disposition action for `ReviewChangeCommand`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ReviewChangeAction {
    AcceptOne(u64),
    RejectOne(u64),
    AcceptAll,
    RejectAll,
}

/// Undoable command accepting or rejecting tracked cell edits cleanly.
#[derive(Debug, Clone)]
pub struct ReviewChangeCommand {
    action: ReviewChangeAction,
    prev_log: Option<(Vec<crate::grid::ChangeLogEntry>, u64)>,
    next_log: Option<(Vec<crate::grid::ChangeLogEntry>, u64)>,
    revert_cmds: Vec<super::SetRangeCommand>,
    executed_once: bool,
}

impl ReviewChangeCommand {
    pub fn new(action: ReviewChangeAction) -> Self {
        Self {
            action,
            prev_log: None,
            next_log: None,
            revert_cmds: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for ReviewChangeCommand {
    fn label(&self) -> &str {
        match self.action {
            ReviewChangeAction::AcceptOne(_) | ReviewChangeAction::AcceptAll => "Accept Change",
            ReviewChangeAction::RejectOne(_) | ReviewChangeAction::RejectAll => "Reject Change",
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        use crate::grid::ChangeReviewStatus;

        wb.ensure_workbook_revisions_unlocked("review tracked changes")?;
        if self.executed_once {
            wb.without_change_tracking(|wb| -> Result<(), GridError> {
                for cmd in &mut self.revert_cmds {
                    cmd.execute(wb)?;
                }
                Ok(())
            })?;
            if let Some((ref log, next_id)) = self.next_log {
                wb.set_change_log_state(log.clone(), next_id);
            }
            wb.eval_if_auto();
            return Ok(());
        }

        let prev_entries = wb.change_log().to_vec();
        let next_id = wb.next_change_id_value();
        let mut next_entries = prev_entries.clone();
        let mut reverts: Vec<(String, crate::grid::CellCoord, String)> = Vec::new();
        let mut matched = false;

        match self.action {
            ReviewChangeAction::AcceptOne(cid) => {
                if let Some(entry) = next_entries.iter_mut().find(|e| e.id == cid) {
                    entry.status = ChangeReviewStatus::Accepted;
                    matched = true;
                }
            }
            ReviewChangeAction::RejectOne(cid) => {
                if let Some(entry) = next_entries.iter_mut().find(|e| e.id == cid) {
                    if entry.status != ChangeReviewStatus::Rejected {
                        reverts.push((
                            entry.sheet.clone(),
                            entry.coord,
                            entry.old_input.clone().unwrap_or_default(),
                        ));
                    }
                    entry.status = ChangeReviewStatus::Rejected;
                    matched = true;
                }
            }
            ReviewChangeAction::AcceptAll => {
                for entry in &mut next_entries {
                    if entry.status == ChangeReviewStatus::Pending {
                        entry.status = ChangeReviewStatus::Accepted;
                        matched = true;
                    }
                }
            }
            ReviewChangeAction::RejectAll => {
                for entry in next_entries.iter_mut().rev() {
                    if entry.status == ChangeReviewStatus::Pending {
                        entry.status = ChangeReviewStatus::Rejected;
                        reverts.push((
                            entry.sheet.clone(),
                            entry.coord,
                            entry.old_input.clone().unwrap_or_default(),
                        ));
                        matched = true;
                    }
                }
            }
        }

        if !matched
            && matches!(
                self.action,
                ReviewChangeAction::AcceptOne(_) | ReviewChangeAction::RejectOne(_)
            )
        {
            return Err(GridError::InvalidDataTool(
                "tracked change entry not found".into(),
            ));
        }

        let mut revert_cmds: Vec<super::SetRangeCommand> = Vec::new();
        for (sh, coord, old_val) in reverts {
            if wb.sheet(&sh).is_ok() {
                revert_cmds.push(super::SetRangeCommand::single(sh, coord, old_val));
            }
        }

        let exec_res = wb.without_change_tracking(|wb| -> Result<(), GridError> {
            for idx in 0..revert_cmds.len() {
                if let Err(err) = revert_cmds[idx].execute(wb) {
                    for prev in revert_cmds[..idx].iter_mut().rev() {
                        let _ = prev.undo(wb);
                    }
                    return Err(err);
                }
            }
            Ok(())
        });
        exec_res?;

        wb.set_change_log_state(next_entries.clone(), next_id);
        wb.eval_if_auto();
        self.prev_log = Some((prev_entries, next_id));
        self.next_log = Some((next_entries, next_id));
        self.revert_cmds = revert_cmds;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        wb.without_change_tracking(|wb| -> Result<(), GridError> {
            for cmd in self.revert_cmds.iter_mut().rev() {
                cmd.undo(wb)?;
            }
            Ok(())
        })?;
        if let Some((ref log, next_id)) = self.prev_log {
            wb.set_change_log_state(log.clone(), next_id);
        }
        wb.eval_if_auto();
        Ok(())
    }
}

/// Undoable Document Inspector command scrubbing selected metadata/annotation categories.
#[derive(Debug, Clone)]
pub struct ScrubDocumentCommand {
    categories: Vec<String>,
    prev_comments: Vec<(
        String,
        HashMap<crate::grid::CellCoord, crate::grid::CellComment>,
    )>,
    prev_threaded: Vec<(String, Vec<crate::grid::ThreadedComment>)>,
    prev_ink: Vec<(String, Vec<crate::grid::InkStroke>)>,
    prev_visibility: Vec<(String, crate::grid::SheetVisibility)>,
    prev_hidden_state: Vec<(String, crate::grid::SheetHiddenSnapshot)>,
    prev_persons: Option<Vec<crate::grid::PersonRecord>>,
    prev_change_log: Option<(Vec<crate::grid::ChangeLogEntry>, u64, bool)>,
    prev_cache: Option<crate::ooxml::OoxmlArchiveCache>,
    prev_doc_properties: Option<crate::grid::WorkbookDocumentProperties>,
    removed_counts: HashMap<String, usize>,
    executed_once: bool,
}

impl ScrubDocumentCommand {
    pub fn new(categories: Vec<String>) -> Self {
        Self {
            categories,
            prev_comments: Vec::new(),
            prev_threaded: Vec::new(),
            prev_ink: Vec::new(),
            prev_visibility: Vec::new(),
            prev_hidden_state: Vec::new(),
            prev_persons: None,
            prev_change_log: None,
            prev_cache: None,
            prev_doc_properties: None,
            removed_counts: HashMap::new(),
            executed_once: false,
        }
    }

    pub fn removed_counts(&self) -> &HashMap<String, usize> {
        &self.removed_counts
    }
}

impl Command for ScrubDocumentCommand {
    fn label(&self) -> &str {
        "Document Inspector Scrub"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let cats: Vec<String> = self
            .categories
            .iter()
            .map(|c| c.trim().to_ascii_lowercase())
            .collect();
        let has = |name: &str| cats.iter().any(|c| c == name || c == "all");

        if !self.executed_once {
            self.prev_cache = wb.ooxml_cache().cloned();
            self.prev_doc_properties = Some(wb.doc_properties().clone());
            let names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
            for sname in &names {
                let ws = wb.sheet(sname)?;
                if has("comments") {
                    self.prev_comments
                        .push((sname.clone(), ws.comments().clone()));
                }
                if has("threaded_comments") {
                    self.prev_threaded
                        .push((sname.clone(), ws.threaded_comments().to_vec()));
                }
                if has("ink") {
                    self.prev_ink
                        .push((sname.clone(), ws.ink_strokes().to_vec()));
                }
                if has("hidden_sheets") {
                    self.prev_visibility.push((sname.clone(), ws.visibility()));
                }
                if has("hidden_rows_cols") {
                    self.prev_hidden_state
                        .push((sname.clone(), ws.capture_hidden_snapshot()));
                }
            }
            if has("threaded_comments") {
                self.prev_persons = Some(wb.persons().to_vec());
            }
            if has("track_changes") {
                self.prev_change_log = Some((
                    wb.change_log().to_vec(),
                    wb.next_change_id_value(),
                    wb.is_change_tracking_enabled(),
                ));
            }
        }

        if has("track_changes") && (!wb.change_log().is_empty() || wb.is_change_tracking_enabled())
        {
            wb.ensure_workbook_revisions_unlocked("scrub tracked changes")?;
        }
        let names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
        let mut any_hidden_sheet = false;
        for sname in &names {
            let ws = wb.sheet(sname)?;
            if has("hidden_sheets") && ws.visibility() != crate::grid::SheetVisibility::Visible {
                any_hidden_sheet = true;
            }
            let touches_objects = (has("comments") && !ws.comments().is_empty())
                || (has("threaded_comments") && !ws.threaded_comments().is_empty())
                || (has("ink") && !ws.ink_strokes().is_empty());
            if touches_objects {
                wb.ensure_sheet_permission(sname, crate::grid::SheetPermission::EditObjects)?;
            }
            if has("hidden_rows_cols") && ws.hidden_rows_cols_count() > 0 {
                if ws.has_hidden_rows() {
                    wb.ensure_sheet_permission(sname, crate::grid::SheetPermission::FormatRows)?;
                }
                if ws.has_hidden_cols() {
                    wb.ensure_sheet_permission(sname, crate::grid::SheetPermission::FormatColumns)?;
                }
            }
        }
        if any_hidden_sheet {
            wb.ensure_workbook_structure_unlocked("unhide hidden sheets")?;
        }

        let mut counts: HashMap<String, usize> = HashMap::new();
        for sname in &names {
            let ws = wb.sheet_mut(sname)?;
            if has("comments") {
                let removed = ws.clear_comments().len();
                *counts.entry("comments".to_string()).or_insert(0) += removed;
            }
            if has("threaded_comments") {
                let removed = ws.set_threaded_comments(Vec::new()).len();
                *counts.entry("threaded_comments".to_string()).or_insert(0) += removed;
            }
            if has("ink") {
                let removed = ws.set_ink_strokes(Vec::new()).len();
                *counts.entry("ink".to_string()).or_insert(0) += removed;
            }
            if has("hidden_sheets") && ws.visibility() != crate::grid::SheetVisibility::Visible {
                ws.set_visibility(crate::grid::SheetVisibility::Visible);
                *counts.entry("hidden_sheets".to_string()).or_insert(0) += 1;
            }
            if has("hidden_rows_cols") {
                let hidden_n = ws.hidden_rows_cols_count();
                if hidden_n > 0 {
                    ws.unhide_all_rows_and_cols();
                    *counts.entry("hidden_rows_cols".to_string()).or_insert(0) += hidden_n;
                }
            }
        }
        if has("threaded_comments") {
            let _ = wb.set_persons(Vec::new());
        }
        if has("track_changes") {
            let n = wb.change_log().len();
            wb.set_change_tracking_enabled(false, None);
            wb.set_change_log_state(Vec::new(), 1);
            *counts.entry("track_changes".to_string()).or_insert(0) += n;
        }
        if has("doc_props") {
            wb.clear_doc_properties();
        }
        if let Some(cache) = wb.ooxml_cache_mut() {
            if has("xml_signatures") {
                let n = cache.remove_parts_with_prefix("_xmlsignatures/")?;
                counts.insert("xml_signatures".to_string(), n);
            }
            if has("doc_props") {
                let n = cache.remove_parts_with_prefix("docprops/")?;
                counts.insert("doc_props".to_string(), n);
            }
            if has("custom_xml") {
                let n = cache.remove_user_custom_xml_parts()?;
                counts.insert("custom_xml".to_string(), n);
            }
        }
        self.removed_counts = counts;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        wb.set_ooxml_cache(self.prev_cache.clone());
        if let Some(ref props) = self.prev_doc_properties {
            wb.set_doc_properties_direct(props.clone());
        }
        for (sname, prev) in &self.prev_comments {
            if let Ok(ws) = wb.sheet_mut(sname) {
                ws.restore_comments(prev.clone());
            }
        }
        for (sname, prev) in &self.prev_threaded {
            if let Ok(ws) = wb.sheet_mut(sname) {
                ws.set_threaded_comments(prev.clone());
            }
        }
        for (sname, prev) in &self.prev_ink {
            if let Ok(ws) = wb.sheet_mut(sname) {
                ws.set_ink_strokes(prev.clone());
            }
        }
        for (sname, vis) in &self.prev_visibility {
            if let Ok(ws) = wb.sheet_mut(sname) {
                ws.set_visibility(*vis);
            }
        }
        for (sname, snap) in &self.prev_hidden_state {
            if let Ok(ws) = wb.sheet_mut(sname) {
                ws.restore_hidden_snapshot(snap);
            }
        }
        if let Some(ref persons) = self.prev_persons {
            wb.set_persons(persons.clone());
        }
        if let Some((ref entries, next_id, enabled)) = self.prev_change_log {
            wb.set_change_tracking_enabled(enabled, None);
            wb.set_change_log_state(entries.clone(), next_id);
        }
        wb.sync_next_ink_stroke_id();
        Ok(())
    }
}

/// Undoable command creating/updating a What-If Data Table on a worksheet.
#[derive(Debug, Clone)]
pub struct SetDataTableCommand {
    sheet: String,
    spec: crate::grid::DataTableSpec,
    prev_tables: Option<Vec<crate::grid::DataTableSpec>>,
    prev_records: Vec<(CellCoord, Option<CellRecord>)>,
    next_records: Vec<(CellCoord, Option<CellRecord>)>,
    executed_once: bool,
}

impl SetDataTableCommand {
    pub fn new(sheet: impl Into<String>, spec: crate::grid::DataTableSpec) -> Self {
        Self {
            sheet: sheet.into(),
            spec,
            prev_tables: None,
            prev_records: Vec::new(),
            next_records: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for SetDataTableCommand {
    fn label(&self) -> &str {
        "Data Table"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for r in self.spec.result_tl.row..=self.spec.result_br.row {
            for c in self.spec.result_tl.col..=self.spec.result_br.col {
                wb.ensure_cell_editable(&canonical, CellCoord { row: r, col: c })?;
            }
        }
        if self.executed_once {
            let ws = wb.sheet_mut(&canonical)?;
            let mut tables = self.prev_tables.clone().unwrap_or_default();
            tables.retain(|existing| {
                !ranges_overlap(
                    (existing.result_tl, existing.result_br),
                    (self.spec.result_tl, self.spec.result_br),
                )
            });
            tables.push(self.spec.clone());
            ws.set_data_tables(tables);
            for (coord, rec) in &self.next_records {
                wb.sheet_mut(&canonical)?.set_record(*coord, rec.clone());
                wb.mark_cell_dirty(&canonical, *coord);
            }
            wb.recalculate();
            return Ok(());
        }

        let prev_tables = wb.sheet(&canonical)?.data_tables().to_vec();
        let mut prev_records = Vec::new();
        for r in self.spec.result_tl.row..=self.spec.result_br.row {
            for c in self.spec.result_tl.col..=self.spec.result_br.col {
                let coord = CellCoord { row: r, col: c };
                prev_records.push((coord, wb.sheet(&canonical)?.get_record(coord).cloned()));
            }
        }
        let s_idx = wb.sheet_index(&canonical).expect("canonical sheet exists");
        let computed = crate::grid::data_tools::eval_data_table_on_workbook(wb, s_idx, &self.spec)?;
        let mut next_records = Vec::with_capacity(computed.len());
        for (coord, val) in computed {
            let sid = wb
                .sheet(&canonical)?
                .get_record(coord)
                .map(|r| r.style_id)
                .unwrap_or(0);
            let rec = CellRecord {
                value: val,
                formula: None,
                style_id: sid,
                array: Default::default(),
            };
            let stored_rec = if rec.is_empty() { None } else { Some(rec) };
            wb.sheet_mut(&canonical)?
                .set_record(coord, stored_rec.clone());
            wb.mark_cell_dirty(&canonical, coord);
            next_records.push((coord, stored_rec));
        }

        let mut next_tables = prev_tables.clone();
        next_tables.retain(|existing| {
            !ranges_overlap(
                (existing.result_tl, existing.result_br),
                (self.spec.result_tl, self.spec.result_br),
            )
        });
        next_tables.push(self.spec.clone());
        wb.sheet_mut(&canonical)?.set_data_tables(next_tables);

        self.prev_tables = Some(prev_tables);
        self.prev_records = prev_records;
        self.next_records = next_records;
        self.executed_once = true;
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for r in self.spec.result_tl.row..=self.spec.result_br.row {
            for c in self.spec.result_tl.col..=self.spec.result_br.col {
                wb.ensure_cell_editable(&canonical, CellCoord { row: r, col: c })?;
            }
        }
        if let Some(ref prev_tables) = self.prev_tables {
            wb.sheet_mut(&canonical)?
                .set_data_tables(prev_tables.clone());
        }
        for (coord, rec) in &self.prev_records {
            wb.sheet_mut(&canonical)?.set_record(*coord, rec.clone());
            wb.mark_cell_dirty(&canonical, *coord);
        }
        wb.recalculate();
        Ok(())
    }
}

/// Undoable command adding or updating a named What-If Scenario on a worksheet.
#[derive(Debug, Clone)]
pub struct SaveScenarioCommand {
    sheet: String,
    scenario: crate::grid::ScenarioSpec,
    prev_scenarios: Option<Vec<crate::grid::ScenarioSpec>>,
}

impl SaveScenarioCommand {
    pub fn new(sheet: impl Into<String>, scenario: crate::grid::ScenarioSpec) -> Self {
        Self {
            sheet: sheet.into(),
            scenario,
            prev_scenarios: None,
        }
    }
}

impl Command for SaveScenarioCommand {
    fn label(&self) -> &str {
        "Save Scenario"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let name = self.scenario.name.trim();
        if name.is_empty() {
            return Err(GridError::InvalidDataTool(
                "Scenario name cannot be empty".to_string(),
            ));
        }
        if self.scenario.changing_cells.is_empty() || self.scenario.changing_cells.len() > 32 {
            return Err(GridError::InvalidDataTool(
                "Scenario must specify between 1 and 32 changing cells".to_string(),
            ));
        }
        let mut seen = HashSet::new();
        for ic in &self.scenario.changing_cells {
            if !seen.insert(ic.coord) {
                return Err(GridError::InvalidDataTool(format!(
                    "Duplicate changing cell {} in scenario '{}'",
                    ic.coord.to_a1(),
                    name
                )));
            }
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let ws = wb.sheet_mut(&canonical)?;
        let prev = ws.scenarios().to_vec();
        let mut next = prev.clone();
        let mut cleaned = self.scenario.clone();
        cleaned.name = name.to_string();
        if let Some(pos) = next
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(&cleaned.name))
        {
            next[pos] = cleaned;
        } else {
            next.push(cleaned);
        }
        ws.set_scenarios(next);
        if self.prev_scenarios.is_none() {
            self.prev_scenarios = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref prev) = self.prev_scenarios {
            let canonical = wb.sheet(&self.sheet)?.name().to_string();
            wb.sheet_mut(&canonical)?.set_scenarios(prev.clone());
        }
        Ok(())
    }
}

/// Undoable command deleting a named What-If Scenario from a worksheet.
#[derive(Debug, Clone)]
pub struct DeleteScenarioCommand {
    sheet: String,
    name: String,
    prev_state: Option<(Vec<crate::grid::ScenarioSpec>, Option<usize>, Option<usize>)>,
}

impl DeleteScenarioCommand {
    pub fn new(sheet: impl Into<String>, name: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            name: name.into(),
            prev_state: None,
        }
    }
}

impl Command for DeleteScenarioCommand {
    fn label(&self) -> &str {
        "Delete Scenario"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let ws = wb.sheet_mut(&canonical)?;
        let prev_sc = ws.scenarios().to_vec();
        let Some(pos) = prev_sc
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(self.name.trim()))
        else {
            return Err(GridError::InvalidDataTool(format!(
                "Scenario '{}' not found",
                self.name
            )));
        };
        let prev_curr = ws.current_scenario();
        let prev_show = ws.show_scenario();
        if self.prev_state.is_none() {
            self.prev_state = Some((prev_sc.clone(), prev_curr, prev_show));
        }
        let mut next = prev_sc;
        next.remove(pos);
        let adj = |opt: Option<usize>| -> Option<usize> {
            match opt {
                Some(i) if i == pos => None,
                Some(i) if i > pos => Some(i - 1),
                other => other,
            }
        };
        ws.set_scenarios(next);
        ws.set_current_scenario(adj(prev_curr));
        ws.set_show_scenario(adj(prev_show));
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some((ref prev_sc, prev_curr, prev_show)) = self.prev_state {
            let canonical = wb.sheet(&self.sheet)?.name().to_string();
            let ws = wb.sheet_mut(&canonical)?;
            ws.set_scenarios(prev_sc.clone());
            ws.set_current_scenario(prev_curr);
            ws.set_show_scenario(prev_show);
        }
        Ok(())
    }
}

/// Undoable command applying a named What-If Scenario onto its worksheet.
#[derive(Debug, Clone)]
pub struct ShowScenarioCommand {
    sheet: String,
    name: String,
    prev_records: Vec<(CellCoord, Option<CellRecord>)>,
    prev_indices: Option<(Option<usize>, Option<usize>)>,
    target_idx: Option<usize>,
}

impl ShowScenarioCommand {
    pub fn new(sheet: impl Into<String>, name: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            name: name.into(),
            prev_records: Vec::new(),
            prev_indices: None,
            target_idx: None,
        }
    }
}

impl Command for ShowScenarioCommand {
    fn label(&self) -> &str {
        "Show Scenario"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let (idx, sc) = {
            let ws = wb.sheet(&canonical)?;
            let Some(pos) = ws
                .scenarios()
                .iter()
                .position(|s| s.name.eq_ignore_ascii_case(self.name.trim()))
            else {
                return Err(GridError::InvalidDataTool(format!(
                    "Scenario '{}' not found",
                    self.name
                )));
            };
            (pos, ws.scenarios()[pos].clone())
        };
        for ic in &sc.changing_cells {
            wb.ensure_cell_editable(&canonical, ic.coord)?;
        }
        if self.prev_indices.is_none() {
            let ws = wb.sheet(&canonical)?;
            self.prev_indices = Some((ws.current_scenario(), ws.show_scenario()));
            let mut prev_recs = Vec::with_capacity(sc.changing_cells.len());
            for ic in &sc.changing_cells {
                prev_recs.push((ic.coord, ws.get_record(ic.coord).cloned()));
            }
            self.prev_records = prev_recs;
            self.target_idx = Some(idx);
        }
        for ic in &sc.changing_cells {
            let sid = wb
                .sheet(&canonical)?
                .get_record(ic.coord)
                .map(|r| r.style_id)
                .unwrap_or(0);
            let next_rec = wb.parse_input_preserving_style(&ic.value, sid);
            wb.sheet_mut(&canonical)?.set_record(ic.coord, next_rec);
            wb.mark_cell_dirty(&canonical, ic.coord);
        }
        let ws = wb.sheet_mut(&canonical)?;
        ws.set_current_scenario(Some(idx));
        ws.set_show_scenario(Some(idx));
        wb.eval_if_auto();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for (coord, _rec) in &self.prev_records {
            wb.ensure_cell_editable(&canonical, *coord)?;
        }
        for (coord, rec) in &self.prev_records {
            wb.sheet_mut(&canonical)?.set_record(*coord, rec.clone());
            wb.mark_cell_dirty(&canonical, *coord);
        }
        if let Some((prev_curr, prev_show)) = self.prev_indices {
            let ws = wb.sheet_mut(&canonical)?;
            ws.set_current_scenario(prev_curr);
            ws.set_show_scenario(prev_show);
        }
        wb.eval_if_auto();
        Ok(())
    }
}

/// Undoable command breaking all external workbook formula links to `book_name`,
/// converting each external formula into its cached static value.
#[derive(Debug, Clone)]
pub struct BreakExternalLinkCommand {
    book_name: String,
    cell_changes: Vec<(String, CellCoord, CellRecord, CellRecord)>,
    prev_links: Option<Vec<crate::grid::ExternalWorkbookLink>>,
    next_links: Option<Vec<crate::grid::ExternalWorkbookLink>>,
    count_sink: Option<Arc<Mutex<usize>>>,
    executed_once: bool,
}

impl BreakExternalLinkCommand {
    pub fn new(book_name: impl Into<String>) -> Self {
        Self {
            book_name: book_name.into(),
            cell_changes: Vec::new(),
            prev_links: None,
            next_links: None,
            count_sink: None,
            executed_once: false,
        }
    }

    pub fn with_count_sink(mut self, sink: Arc<Mutex<usize>>) -> Self {
        self.count_sink = Some(sink);
        self
    }
}

impl Command for BreakExternalLinkCommand {
    fn label(&self) -> &str {
        "Break External Link"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if self.executed_once {
            for (sheet, coord, _prev, next) in &self.cell_changes {
                wb.ensure_cell_editable(sheet, *coord)?;
                wb.sheet_mut(sheet)?.set_record(*coord, Some(next.clone()));
                wb.mark_cell_dirty(sheet, *coord);
            }
            if let Some(ref nl) = self.next_links {
                wb.set_external_links_direct(nl.clone());
            }
            if let Some(ref sink) = self.count_sink {
                if let Ok(mut g) = sink.lock() {
                    *g = self.cell_changes.len();
                }
            }
            wb.recalculate();
            return Ok(());
        }

        let needle = self.book_name.trim().to_string();
        let matched_idx = wb.match_external_link_idx(&needle);
        let one_based = matched_idx.map(|i| (i + 1).to_string());
        let matched_name = matched_idx.map(|i| wb.external_links()[i].name.clone());
        let matched_target_base = matched_idx.map(|i| {
            let t = &wb.external_links()[i].target;
            std::path::Path::new(t)
                .file_name()
                .and_then(|s| s.to_str())
                .unwrap_or(t)
                .to_string()
        });

        let mut changes = Vec::new();
        let sheet_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_string).collect();
        for sname in &sheet_names {
            let mut coords_with_formulas = Vec::new();
            for (coord, rec) in wb.sheet(sname)?.iter_non_empty() {
                if rec.formula.is_some() {
                    coords_with_formulas.push((coord, rec.clone()));
                }
            }
            for (coord, rec) in coords_with_formulas {
                let Some(ref f_str) = rec.formula else {
                    continue;
                };
                let Ok(expr) = crate::formula::parse_formula(f_str) else {
                    continue;
                };
                let hit = crate::formula::expr_references_external_book(&expr, &mut |b| {
                    b.eq_ignore_ascii_case(&needle)
                        || one_based.as_deref().is_some_and(|ib| b == ib)
                        || matched_name
                            .as_deref()
                            .is_some_and(|mn| b.eq_ignore_ascii_case(mn))
                        || matched_target_base
                            .as_deref()
                            .is_some_and(|tb| b.eq_ignore_ascii_case(tb))
                });
                if hit {
                    wb.ensure_cell_editable(sname, coord)?;
                    let static_val = wb.value_to_stored(wb.resolve_value(&rec.value));
                    let next_rec = CellRecord {
                        value: static_val,
                        formula: None,
                        style_id: rec.style_id,
                        array: Default::default(),
                    };
                    changes.push((sname.clone(), coord, rec, next_rec));
                }
            }
        }

        let prev_links = wb.external_links().to_vec();
        let mut next_links = prev_links.clone();
        if let Some(pos) = matched_idx {
            if pos < next_links.len() {
                next_links.remove(pos);
            }
        } else {
            next_links.retain(|l| !l.name.eq_ignore_ascii_case(&needle));
        }

        for (sheet, coord, _prev, next) in &changes {
            wb.sheet_mut(sheet)?.set_record(*coord, Some(next.clone()));
            wb.mark_cell_dirty(sheet, *coord);
        }
        wb.set_external_links_direct(next_links.clone());

        if let Some(ref sink) = self.count_sink {
            if let Ok(mut g) = sink.lock() {
                *g = changes.len();
            }
        }
        self.cell_changes = changes;
        self.prev_links = Some(prev_links);
        self.next_links = Some(next_links);
        self.executed_once = true;
        wb.recalculate();
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        for (sheet, coord, prev, _next) in &self.cell_changes {
            wb.ensure_cell_editable(sheet, *coord)?;
            wb.sheet_mut(sheet)?.set_record(*coord, Some(prev.clone()));
            wb.mark_cell_dirty(sheet, *coord);
        }
        if let Some(ref pl) = self.prev_links {
            wb.set_external_links_direct(pl.clone());
        }
        wb.recalculate();
        Ok(())
    }
}
