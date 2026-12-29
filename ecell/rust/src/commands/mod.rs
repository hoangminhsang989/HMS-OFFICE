mod cf;
mod data_tools;
mod drawings_charts;
mod filter_sort;
pub mod macro_rec;
mod page_protect;
mod pivot_sparklines;
mod shift_axis;

pub use crate::grid::TotalsCalculation;
pub use macro_rec::{render_actions_to_python, MacroAction, MacroActionKind, MacroRecorder};

pub use cf::{
    AddCfRuleCommand, ClearCfRulesCommand, DeleteCfRuleCommand, ReorderCfRulesCommand,
    UpdateCfRuleCommand,
};
pub use data_tools::{
    AddDaxCalcColumnCommand, AddRelationshipCommand, BreakExternalLinkCommand,
    DeleteScenarioCommand, DeleteValidationCommand, GroupOutlineCommand,
    ImportDataModelTableCommand, RecalculateDataModelCommand, RemoveCustomPartCommand,
    RemoveDataModelTableCommand, RemoveDaxMeasureCommand, RemoveDuplicatesCommand,
    RemoveRelationshipCommand, RemoveVbaModuleCommand, ReviewChangeAction, ReviewChangeCommand,
    RunVbaMacroCommand, SaveScenarioCommand, ScrubDocumentCommand, SetCustomPartCommand,
    SetDataTableCommand, SetDaxMeasureCommand, SetValidationCommand, SetVbaModuleCommand,
    ShowOutlineLevelCommand, ShowScenarioCommand, ToggleOutlineGroupCommand, VbaMacroOutput,
};
pub use drawings_charts::{
    ActivateFormControlCommand, AddDrawingCommand, AddInkStrokeCommand, AddThreadedCommentCommand,
    ClearInkStrokesCommand, CreateChartCommand, DeleteChartCommand, DeleteCommentCommand,
    DeleteDrawingCommand, DeleteThreadedCommentCommand, RemoveInkStrokeCommand,
    ReorderDrawingCommand, ResolveThreadedCommentCommand, SetCommentCommand, SetHyperlinkCommand,
    UpdateChartCommand, UpdateDrawingCommand,
};
pub use filter_sort::{
    ApplyColumnFilterCommand, ClearAutoFilterCommand, ReapplyAutoFilterCommand, SortRangeCommand,
    ToggleAutoFilterCommand,
};
pub use page_protect::{
    ApplyCustomViewCommand, DeleteCustomViewCommand, ProtectSheetCommand, ProtectWorkbookCommand,
    ResetAllPageBreaksCommand, SaveCustomViewCommand, SetPrintAreaCommand, SetPrintTitlesCommand,
    SetProtectedRangesCommand, SetWindowViewCommand, ToggleManualPageBreakCommand,
    UnprotectSheetCommand, UnprotectWorkbookCommand, UpdatePageSetupCommand,
};
pub use pivot_sparklines::{
    CreatePivotSlicerCommand, CreatePivotTableCommand, CreatePivotTimelineCommand,
    CreateSparklineGroupCommand, DeletePivotSlicerCommand, DeletePivotTableCommand,
    DeletePivotTimelineCommand, DeleteSparklineGroupCommand, DrillDownPivotCommand,
    RefreshPivotTableCommand, SetTimelineSelectionCommand, ToggleSlicerSelectionCommand,
    UpdatePivotSlicerCommand, UpdatePivotTableCommand, UpdatePivotTimelineCommand,
    UpdateSparklineGroupCommand,
};
pub use shift_axis::{ShiftCellsCommand, ShiftColsRightCommand, ShiftRowsBelowCommand};

use std::collections::{HashMap, HashSet};
use std::fmt;
use std::ops::ControlFlow;

use crate::formula::shift_formula;
use crate::grid::{
    anchor_point_to_px, disambiguate_header_names, px_to_anchor_point, ranges_overlap,
    refresh_pivot_table, resolve_drawing_rect, resolve_parent_style, validate_table_name,
    AnchorKind, AnchorPlacement, ArrayExtent, AutoFilterState, CellCoord, CellRecord, CellValue,
    ChangeLogEntry, ChartSpec, DefinedName, DrawingObject, ExcelTable, GridError, PivotCache,
    PivotSlicer, PivotTable, PivotTimeline, RichTextRun, SheetPermission, StoredValue, StringId,
    StylePatch, StyleTable, TableColumn, Workbook, Worksheet, DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
};
use crate::{MAX_COLS, MAX_ROWS};

/// Formats the current system UTC time as compact ISO-8601 (`YYYY-MM-DDTHH:MM:SSZ`).
pub(crate) fn current_utc_iso_8601() -> String {
    use std::time::{SystemTime, UNIX_EPOCH};
    let secs = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_secs() as i64;
    let days = secs.div_euclid(86_400);
    let rem = secs.rem_euclid(86_400);
    let hh = rem / 3600;
    let mm = (rem % 3600) / 60;
    let ss = rem % 60;
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = (yoe as i64) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let yr = y + i64::from(m <= 2);
    format!("{yr:04}-{m:02}-{d:02}T{hh:02}:{mm:02}:{ss:02}Z")
}

/// Reversible workbook mutation command.
pub trait Command: fmt::Debug + Send + Sync {
    fn label(&self) -> &str;
    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError>;
    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError>;
    fn is_protection_command(&self) -> bool {
        false
    }
    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        Vec::new()
    }
}

/// Sets or clears one or more cells on a sheet as a single undoable step.
#[derive(Debug, Clone)]
pub struct SetRangeCommand {
    sheet: String,
    edits: Vec<(CellCoord, String)>,
    prev_state: Vec<(CellCoord, Option<CellRecord>)>,
    next_state: Vec<(CellCoord, Option<CellRecord>)>,
    prev_tables: Option<Vec<ExcelTable>>,
    next_tables: Option<Vec<ExcelTable>>,
    extra_prev_cells: Vec<(String, CellCoord, Option<CellRecord>)>,
    extra_next_cells: Vec<(String, CellCoord, Option<CellRecord>)>,
    prev_change_log: Option<(Vec<ChangeLogEntry>, u64)>,
    next_change_log: Option<(Vec<ChangeLogEntry>, u64)>,
    executed_once: bool,
}

impl SetRangeCommand {
    pub fn new(sheet: impl Into<String>, edits: Vec<(CellCoord, String)>) -> Self {
        Self {
            sheet: sheet.into(),
            edits,
            prev_state: Vec::new(),
            next_state: Vec::new(),
            prev_tables: None,
            next_tables: None,
            extra_prev_cells: Vec::new(),
            extra_next_cells: Vec::new(),
            prev_change_log: None,
            next_change_log: None,
            executed_once: false,
        }
    }

    pub fn single(sheet: impl Into<String>, coord: CellCoord, raw: impl Into<String>) -> Self {
        Self::new(sheet, vec![(coord, raw.into())])
    }
}

impl Command for SetRangeCommand {
    fn label(&self) -> &str {
        "Set Cells"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for &(coord, _) in &self.edits {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        if !self.executed_once {
            self.prev_state.clear();
            self.next_state.clear();
            self.extra_prev_cells.clear();
            self.extra_next_cells.clear();
            {
                let ws = wb.sheet(&canonical)?;
                if !ws.spill_origins().is_empty() {
                    let touched: HashSet<CellCoord> = self.edits.iter().map(|&(c, _)| c).collect();
                    ws.ensure_arrays_whole(|c| touched.contains(&c))?;
                }
            }
            let before_tables = wb.sheet(&canonical)?.tables().to_vec();
            self.prev_tables = Some(before_tables.clone());
            let track = wb.is_change_tracking_enabled();
            if track {
                self.prev_change_log = Some((wb.change_log().to_vec(), wb.next_change_id_value()));
            }
            let ts_utc = if track {
                current_utc_iso_8601()
            } else {
                String::new()
            };

            let mut edited_coords = Vec::with_capacity(self.edits.len());
            for (coord, raw) in &self.edits {
                wb.detach_spill_ghost_for_edit(&canonical, *coord, true)?;
                let existing_rec = wb.sheet(&canonical)?.get_record(*coord).cloned();
                let old_input = if track {
                    wb.format_record_input(existing_rec.as_ref())
                } else {
                    None
                };
                let prior_style_id = existing_rec.as_ref().map_or(0, |rec| rec.style_id);
                let eff_style_id = wb.sheet(&canonical)?.effective_style_id(*coord);
                let next_rec = wb.parse_input_preserving_style_with_effective(
                    raw,
                    prior_style_id,
                    eff_style_id,
                );
                let is_formula_rec = next_rec.as_ref().is_some_and(|rec| rec.formula.is_some());
                let ws = wb.sheet_mut(&canonical)?;
                let old_rec = ws.set_record(*coord, next_rec.clone());
                self.prev_state.push((*coord, old_rec));
                self.next_state.push((*coord, next_rec));
                edited_coords.push(*coord);
                if let Some(s_idx) = wb.sheet_index(&canonical) {
                    let eff_raw = if is_formula_rec { raw.as_str() } else { "" };
                    wb.update_compile_rejected_structured_ref(&canonical, s_idx, *coord, eff_raw);
                }
                wb.mark_cell_dirty(&canonical, *coord);
                if track && old_input.as_deref().unwrap_or("") != raw {
                    wb.record_cell_change(
                        &canonical,
                        *coord,
                        old_input,
                        raw.clone(),
                        ts_utc.clone(),
                    );
                }
            }
            if track {
                self.next_change_log = Some((wb.change_log().to_vec(), wb.next_change_id_value()));
            }

            let mut extra_prev = Vec::new();
            let tables_mutated = {
                let mut cap_opt = Some(&mut extra_prev);
                wb.apply_table_edit_side_effects(&canonical, &edited_coords, &mut cap_opt)?
            };
            if tables_mutated {
                self.next_tables = Some(wb.sheet(&canonical)?.tables().to_vec());
                for &(coord, _) in &self.edits {
                    if let Some(slot) = self.next_state.iter_mut().find(|(c, _)| *c == coord) {
                        slot.1 = wb.sheet(&canonical)?.get_record(coord).cloned();
                    }
                }
                for (s_name, coord, old_rec) in extra_prev {
                    if s_name.eq_ignore_ascii_case(&canonical) && edited_coords.contains(&coord) {
                        continue;
                    }
                    let next_rec = wb.sheet(&s_name)?.get_record(coord).cloned();
                    self.extra_prev_cells.push((s_name.clone(), coord, old_rec));
                    self.extra_next_cells.push((s_name, coord, next_rec));
                }
            } else {
                self.prev_tables = None;
            }
            self.executed_once = true;
        } else {
            for (s_name, coord, _) in &self.extra_next_cells {
                wb.ensure_cell_editable(s_name, *coord)?;
            }
            for (s_name, coord, _) in &self.extra_prev_cells {
                wb.ensure_cell_editable(s_name, *coord)?;
            }
            for (coord, next_rec) in &self.next_state {
                wb.detach_spill_ghost_for_edit(&canonical, *coord, false)?;
                let ws = wb.sheet_mut(&canonical)?;
                ws.set_record(*coord, next_rec.clone());
            }
            for (s_name, coord, next_rec) in &self.extra_next_cells {
                let ws = wb.sheet_mut(s_name)?;
                ws.set_record(*coord, next_rec.clone());
            }
            if let Some(next_tbls) = &self.next_tables {
                let old_names: Vec<String> = wb
                    .sheet(&canonical)?
                    .tables()
                    .iter()
                    .map(|t| t.name.clone())
                    .collect();
                let new_names: Vec<String> = next_tbls.iter().map(|t| t.name.clone()).collect();
                wb.sheet_mut(&canonical)?.set_tables(next_tbls.clone());
                for name in old_names.into_iter().chain(new_names) {
                    wb.formula_state_mut().mark_table_dirty(&name);
                }
            }
            for (coord, _) in &self.next_state {
                wb.mark_cell_dirty(&canonical, *coord);
            }
            for (s_name, coord, _) in &self.extra_next_cells {
                wb.mark_cell_dirty(s_name, *coord);
            }
            if let Some((ref log, next_id)) = self.next_change_log {
                wb.set_change_log_state(log.clone(), next_id);
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for &(coord, _) in &self.edits {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        for (s_name, coord, _) in &self.extra_prev_cells {
            wb.ensure_cell_editable(s_name, *coord)?;
        }
        for (s_name, coord, _) in &self.extra_next_cells {
            wb.ensure_cell_editable(s_name, *coord)?;
        }
        for (coord, _) in self.prev_state.iter().rev() {
            wb.detach_spill_ghost_for_edit(&canonical, *coord, false)?;
        }
        for (s_name, coord, _) in self.extra_prev_cells.iter().rev() {
            wb.detach_spill_ghost_for_edit(s_name, *coord, false)?;
        }
        {
            let ws = wb.sheet_mut(&canonical)?;
            for (coord, old_rec) in self.prev_state.iter().rev() {
                ws.set_record(*coord, old_rec.clone());
            }
        }
        for (s_name, coord, old_rec) in self.extra_prev_cells.iter().rev() {
            let ws = wb.sheet_mut(s_name)?;
            ws.set_record(*coord, old_rec.clone());
        }
        if let Some(prev_tbls) = &self.prev_tables {
            let cur_names: Vec<String> = wb
                .sheet(&canonical)?
                .tables()
                .iter()
                .map(|t| t.name.clone())
                .collect();
            let old_names: Vec<String> = prev_tbls.iter().map(|t| t.name.clone()).collect();
            wb.sheet_mut(&canonical)?.set_tables(prev_tbls.clone());
            for name in cur_names.into_iter().chain(old_names) {
                wb.formula_state_mut().mark_table_dirty(&name);
            }
        }
        for (coord, _) in self.prev_state.iter().rev() {
            wb.mark_cell_dirty(&canonical, *coord);
            wb.mark_spill_blockers_in_rect(&canonical, *coord, *coord)?;
        }
        for (s_name, coord, _) in self.extra_prev_cells.iter().rev() {
            wb.mark_cell_dirty(s_name, *coord);
            wb.mark_spill_blockers_in_rect(s_name, *coord, *coord)?;
        }
        if let Some((ref log, next_id)) = self.prev_change_log {
            wb.set_change_log_state(log.clone(), next_id);
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        if self.edits.is_empty() {
            return Vec::new();
        }
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let target = if self.edits.len() == 1 {
            self.edits[0].0.to_a1()
        } else {
            let r0 = self.edits.iter().map(|(c, _)| c.row).min().unwrap_or(0);
            let r1 = self.edits.iter().map(|(c, _)| c.row).max().unwrap_or(0);
            let c0 = self.edits.iter().map(|(c, _)| c.col).min().unwrap_or(0);
            let c1 = self.edits.iter().map(|(c, _)| c.col).max().unwrap_or(0);
            format!(
                "{}:{}",
                CellCoord { row: r0, col: c0 }.to_a1(),
                CellCoord { row: r1, col: c1 }.to_a1()
            )
        };
        vec![MacroAction::new(
            MacroActionKind::SetRange {
                sheet: canonical.clone(),
                edits: self.edits.clone(),
            },
            Some(canonical),
            Some(target.clone()),
            format!("Set {target}"),
        )]
    }
}

/// Enters one formula for a block of cells, as Ctrl+Shift+Enter does.
#[derive(Debug, Clone)]
pub struct SetArrayFormulaCommand {
    inner: SetRangeCommand,
    tl: CellCoord,
    br: CellCoord,
}

impl SetArrayFormulaCommand {
    pub fn new(
        sheet: impl Into<String>,
        tl: CellCoord,
        br: CellCoord,
        formula: impl Into<String>,
    ) -> Self {
        let mut edits = vec![(tl, formula.into())];
        for row in tl.row..=br.row {
            for col in tl.col..=br.col {
                let coord = CellCoord { row, col };
                if coord != tl {
                    edits.push((coord, String::new()));
                }
            }
        }
        Self {
            inner: SetRangeCommand::new(sheet, edits),
            tl,
            br,
        }
    }
}

impl Command for SetArrayFormulaCommand {
    fn label(&self) -> &str {
        "Array Formula"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let first_time = !self.inner.executed_once;
        let extent = ArrayExtent::new(self.br.row - self.tl.row + 1, self.br.col - self.tl.col + 1)
            .ok_or_else(|| {
                GridError::InvalidDataTool("The array formula covers too many cells.".to_string())
            })?;
        if first_time {
            let ws = wb.sheet(&self.inner.sheet)?;
            let area = (self.tl, self.br);
            if ws.merged_ranges().iter().any(|&m| ranges_overlap(m, area)) {
                return Err(GridError::InvalidDataTool(
                    "Array formulas are not valid in merged cells.".to_string(),
                ));
            }
            if self.tl != self.br && ws.tables().iter().any(|t| ranges_overlap(t.range, area)) {
                return Err(GridError::InvalidDataTool(
                    "Multi-cell array formulas are not allowed in tables.".to_string(),
                ));
            }
        }
        self.inner.execute(wb)?;
        if first_time {
            let ws = wb.sheet_mut(&self.inner.sheet)?;
            if let Some(mut rec) = ws
                .get_record(self.tl)
                .filter(|r| r.formula.is_some())
                .cloned()
            {
                rec.array = extent;
                if let Some(slot) = self
                    .inner
                    .next_state
                    .iter_mut()
                    .find(|(c, _)| *c == self.tl)
                {
                    slot.1 = Some(rec.clone());
                }
                ws.set_record(self.tl, Some(rec));
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.inner.undo(wb)
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        self.inner.describe_macro(wb)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AxisKind {
    Row,
    Column,
}

/// Resizes a row height or column width with undo/redo restoration.
#[derive(Debug, Clone)]
pub struct ResizeAxisCommand {
    sheet: String,
    kind: AxisKind,
    index: u32,
    new_size: Option<f64>,
    prev_size: Option<Option<f64>>,
    prev_manual_hidden: Option<bool>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
}

impl ResizeAxisCommand {
    pub fn col_width(sheet: impl Into<String>, col: u16, width: Option<f64>) -> Self {
        Self {
            sheet: sheet.into(),
            kind: AxisKind::Column,
            index: col as u32,
            new_size: width,
            prev_size: None,
            prev_manual_hidden: None,
            prev_drawings: None,
            next_drawings: None,
        }
    }

    pub fn row_height(sheet: impl Into<String>, row: u32, height: Option<f64>) -> Self {
        Self {
            sheet: sheet.into(),
            kind: AxisKind::Row,
            index: row,
            new_size: height,
            prev_size: None,
            prev_manual_hidden: None,
            prev_drawings: None,
            next_drawings: None,
        }
    }

    fn apply_size(
        ws: &mut Worksheet,
        kind: AxisKind,
        index: u32,
        size: Option<f64>,
    ) -> Result<Option<f64>, GridError> {
        match kind {
            AxisKind::Column => {
                let col = u16::try_from(index).map_err(|_| GridError::ColOutOfBounds {
                    col: u16::MAX,
                    max: crate::MAX_COLS,
                })?;
                ws.set_col_width(col, size)
            }
            AxisKind::Row => ws.set_row_height(index, size),
        }
    }
}

impl Command for ResizeAxisCommand {
    fn label(&self) -> &str {
        match self.kind {
            AxisKind::Row => "Resize Row",
            AxisKind::Column => "Resize Column",
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let perm = match self.kind {
            AxisKind::Column => SheetPermission::FormatColumns,
            AxisKind::Row => SheetPermission::FormatRows,
        };
        wb.ensure_sheet_permission(&canonical, perm)?;
        let (prev_hidden, old_manual) = if self.kind == AxisKind::Row {
            let ws = wb.sheet(&canonical)?;
            (
                ws.is_row_hidden(self.index)?,
                Some(ws.is_row_manually_hidden(self.index)?),
            )
        } else {
            (false, None)
        };
        let (captured_rects, has_pinned) = if self.prev_size.is_none() {
            let ws = wb.sheet(&canonical)?;
            capture_pinned_drawing_rects(ws)
        } else {
            (None, false)
        };
        if has_pinned {
            self.prev_drawings = Some(wb.sheet(&canonical)?.drawings().to_vec());
        }

        let old = {
            let ws = wb.sheet_mut(&canonical)?;
            let prev = Self::apply_size(ws, self.kind, self.index, self.new_size)?;
            if let Some(ref rects) = captured_rects {
                let adjusted = reanchor_pinned_drawings(ws, rects);
                ws.set_drawings(adjusted.clone());
                self.next_drawings = Some(adjusted);
            } else if let Some(ref next_drw) = self.next_drawings {
                ws.set_drawings(next_drw.clone());
            }
            prev
        };
        if self.prev_size.is_none() {
            self.prev_size = Some(old);
            self.prev_manual_hidden = old_manual;
        }
        if self.kind == AxisKind::Row {
            let now_hidden = wb.sheet(&canonical)?.is_row_hidden(self.index)?;
            if now_hidden != prev_hidden {
                wb.mark_row_visibility_dirty(&canonical, &[self.index]);
                wb.eval_if_auto();
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let perm = match self.kind {
            AxisKind::Column => SheetPermission::FormatColumns,
            AxisKind::Row => SheetPermission::FormatRows,
        };
        wb.ensure_sheet_permission(&canonical, perm)?;
        if let Some(old) = self.prev_size {
            let prev_hidden = if self.kind == AxisKind::Row {
                wb.sheet(&canonical)?.is_row_hidden(self.index)?
            } else {
                false
            };
            {
                let ws = wb.sheet_mut(&canonical)?;
                Self::apply_size(ws, self.kind, self.index, old)?;
                if self.kind == AxisKind::Row {
                    if let Some(pmh) = self.prev_manual_hidden {
                        ws.set_manual_row_hidden(self.index, pmh)?;
                    }
                }
                if let Some(ref prev_drw) = self.prev_drawings {
                    ws.set_drawings(prev_drw.clone());
                }
            }
            if self.kind == AxisKind::Row {
                let now_hidden = wb.sheet(&canonical)?.is_row_hidden(self.index)?;
                if now_hidden != prev_hidden {
                    wb.mark_row_visibility_dirty(&canonical, &[self.index]);
                    wb.eval_if_auto();
                }
            }
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let is_col = self.kind == AxisKind::Column;
        let tgt = if is_col {
            crate::grid::col_to_letters(self.index as u16)
        } else {
            (self.index + 1).to_string()
        };
        vec![MacroAction::new(
            MacroActionKind::ResizeAxis {
                sheet: canonical.clone(),
                is_col,
                index: self.index,
                size: self.new_size,
            },
            Some(canonical),
            Some(tgt.clone()),
            format!("{} {tgt}", self.label()),
        )]
    }
}

type PinnedDrawingRect = (u32, (f64, f64, f64, f64), AnchorPlacement);
type PinnedDrawingRects = Vec<PinnedDrawingRect>;

fn capture_pinned_drawing_rects(ws: &Worksheet) -> (Option<PinnedDrawingRects>, bool) {
    let has_pinned = ws.drawings().iter().any(|d| {
        matches!(
            d.anchor,
            AnchorKind::TwoCell { edit_as, .. } if edit_as != AnchorPlacement::MoveAndSize
        )
    });
    if !has_pinned {
        return (None, false);
    }
    let rects = ws
        .drawings()
        .iter()
        .filter_map(|d| match d.anchor {
            AnchorKind::TwoCell { edit_as, .. } if edit_as != AnchorPlacement::MoveAndSize => {
                Some((
                    d.id,
                    resolve_drawing_rect(ws, d, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT),
                    edit_as,
                ))
            }
            _ => None,
        })
        .collect();
    (Some(rects), true)
}

fn reanchor_pinned_drawings(ws: &Worksheet, rects: &[PinnedDrawingRect]) -> Vec<DrawingObject> {
    let mut adjusted = ws.drawings().to_vec();
    for (did, (ox, oy, ow, oh), placement) in rects {
        if let Some(d) = adjusted.iter_mut().find(|x| x.id == *did) {
            if let AnchorKind::TwoCell { from, to, .. } = &mut d.anchor {
                match placement {
                    AnchorPlacement::Move => {
                        let (nx, ny) =
                            anchor_point_to_px(ws, from, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
                        *to = px_to_anchor_point(
                            ws,
                            nx + *ow,
                            ny + *oh,
                            DEFAULT_COL_WIDTH,
                            DEFAULT_ROW_HEIGHT,
                        );
                    }
                    AnchorPlacement::FreeFloating => {
                        *from =
                            px_to_anchor_point(ws, *ox, *oy, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
                        *to = px_to_anchor_point(
                            ws,
                            *ox + *ow,
                            *oy + *oh,
                            DEFAULT_COL_WIDTH,
                            DEFAULT_ROW_HEIGHT,
                        );
                    }
                    AnchorPlacement::MoveAndSize => {}
                }
            }
        }
    }
    adjusted
}

/// Resizes an inclusive contiguous range of rows or columns atomically using sparse bands.
#[derive(Debug, Clone)]
pub struct ResizeAxisRangeCommand {
    sheet: String,
    kind: AxisKind,
    start: u32,
    end: u32,
    new_size: Option<f64>,
    prev_row_heights: Option<HashMap<u32, f64>>,
    prev_row_bands: Option<Vec<(u32, u32, f64)>>,
    prev_manual_hidden_rows: Option<HashSet<u32>>,
    prev_manual_hidden_row_bands: Option<Vec<(u32, u32)>>,
    prev_col_widths: Option<HashMap<u16, f64>>,
    prev_col_bands: Option<Vec<(u32, u32, f64)>>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
}

impl ResizeAxisRangeCommand {
    pub fn row_height_range(
        sheet: impl Into<String>,
        start_row: u32,
        end_row: u32,
        height: Option<f64>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            kind: AxisKind::Row,
            start: start_row.min(end_row),
            end: start_row.max(end_row),
            new_size: height,
            prev_row_heights: None,
            prev_row_bands: None,
            prev_manual_hidden_rows: None,
            prev_manual_hidden_row_bands: None,
            prev_col_widths: None,
            prev_col_bands: None,
            prev_drawings: None,
            next_drawings: None,
        }
    }

    pub fn col_width_range(
        sheet: impl Into<String>,
        start_col: u16,
        end_col: u16,
        width: Option<f64>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            kind: AxisKind::Column,
            start: start_col.min(end_col) as u32,
            end: start_col.max(end_col) as u32,
            new_size: width,
            prev_row_heights: None,
            prev_row_bands: None,
            prev_manual_hidden_rows: None,
            prev_manual_hidden_row_bands: None,
            prev_col_widths: None,
            prev_col_bands: None,
            prev_drawings: None,
            next_drawings: None,
        }
    }
}

impl Command for ResizeAxisRangeCommand {
    fn label(&self) -> &str {
        match self.kind {
            AxisKind::Row => "Resize Row Range",
            AxisKind::Column => "Resize Column Range",
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let perm = match self.kind {
            AxisKind::Column => SheetPermission::FormatColumns,
            AxisKind::Row => SheetPermission::FormatRows,
        };
        wb.ensure_sheet_permission(&canonical, perm)?;
        let first_exec = self.prev_row_heights.is_none() && self.prev_col_widths.is_none();
        let (captured_rects, has_pinned) = if first_exec {
            capture_pinned_drawing_rects(wb.sheet(&canonical)?)
        } else {
            (None, false)
        };
        if has_pinned {
            self.prev_drawings = Some(wb.sheet(&canonical)?.drawings().to_vec());
        }

        if self.kind == AxisKind::Row {
            if self.prev_row_heights.is_none() {
                let ws = wb.sheet(&canonical)?;
                self.prev_row_heights = Some(ws.row_heights().clone());
                self.prev_row_bands = Some(ws.row_height_bands().to_vec());
                self.prev_manual_hidden_rows = Some(ws.manual_hidden_rows().clone());
                self.prev_manual_hidden_row_bands = Some(ws.manual_hidden_row_bands().to_vec());
            }
            let vis_changed = {
                let ws = wb.sheet_mut(&canonical)?;
                let vc = ws.set_row_heights_range(self.start, self.end, self.new_size)?;
                if let Some(ref rects) = captured_rects {
                    let adjusted = reanchor_pinned_drawings(ws, rects);
                    ws.set_drawings(adjusted.clone());
                    self.next_drawings = Some(adjusted);
                } else if let Some(ref next_drw) = self.next_drawings {
                    ws.set_drawings(next_drw.clone());
                }
                vc
            };
            if vis_changed {
                wb.mark_row_visibility_range_dirty(&canonical, self.start, self.end);
                wb.eval_if_auto();
            }
        } else {
            let c0 = u16::try_from(self.start).map_err(|_| GridError::ColOutOfBounds {
                col: u16::MAX,
                max: MAX_COLS,
            })?;
            let c1 = u16::try_from(self.end).map_err(|_| GridError::ColOutOfBounds {
                col: u16::MAX,
                max: MAX_COLS,
            })?;
            if self.prev_col_widths.is_none() {
                let ws = wb.sheet(&canonical)?;
                self.prev_col_widths = Some(ws.col_widths().clone());
                self.prev_col_bands = Some(ws.col_width_bands().to_vec());
            }
            let ws = wb.sheet_mut(&canonical)?;
            ws.set_col_widths_range(c0, c1, self.new_size)?;
            if let Some(ref rects) = captured_rects {
                let adjusted = reanchor_pinned_drawings(ws, rects);
                ws.set_drawings(adjusted.clone());
                self.next_drawings = Some(adjusted);
            } else if let Some(ref next_drw) = self.next_drawings {
                ws.set_drawings(next_drw.clone());
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        let perm = match self.kind {
            AxisKind::Column => SheetPermission::FormatColumns,
            AxisKind::Row => SheetPermission::FormatRows,
        };
        wb.ensure_sheet_permission(&canonical, perm)?;
        if self.kind == AxisKind::Row {
            if let (Some(rh), Some(rb), Some(mh), Some(mb)) = (
                &self.prev_row_heights,
                &self.prev_row_bands,
                &self.prev_manual_hidden_rows,
                &self.prev_manual_hidden_row_bands,
            ) {
                let ws = wb.sheet_mut(&canonical)?;
                ws.set_row_heights_map(rh.clone());
                ws.set_row_height_bands(rb.clone());
                ws.set_manual_hidden_row_bands(mb.clone());
                ws.set_manual_hidden_rows(mh.clone());
                if let Some(ref prev_drw) = self.prev_drawings {
                    ws.set_drawings(prev_drw.clone());
                }
                wb.mark_row_visibility_range_dirty(&canonical, self.start, self.end);
                wb.eval_if_auto();
            }
        } else if let (Some(cw), Some(cb)) = (&self.prev_col_widths, &self.prev_col_bands) {
            let ws = wb.sheet_mut(&canonical)?;
            ws.set_col_widths_map(cw.clone());
            ws.set_col_width_bands(cb.clone());
            if let Some(ref prev_drw) = self.prev_drawings {
                ws.set_drawings(prev_drw.clone());
            }
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let is_col = self.kind == AxisKind::Column;
        let tgt = if is_col {
            if self.start == self.end {
                crate::grid::col_to_letters(self.start as u16)
            } else {
                format!(
                    "{}:{}",
                    crate::grid::col_to_letters(self.start as u16),
                    crate::grid::col_to_letters(self.end as u16)
                )
            }
        } else if self.start == self.end {
            (self.start + 1).to_string()
        } else {
            format!("{}:{}", self.start + 1, self.end + 1)
        };
        vec![MacroAction::new(
            MacroActionKind::ResizeAxisRange {
                sheet: canonical.clone(),
                is_col,
                start: self.start,
                end: self.end,
                size: self.new_size,
            },
            Some(canonical),
            Some(tgt.clone()),
            format!("{} {tgt}", self.label()),
        )]
    }
}

#[derive(Debug, Clone)]
struct DeletedSheetBackup {
    idx: usize,
    worksheet: Box<Worksheet>,
    defined_names: Vec<DefinedName>,
    charts: Vec<ChartSpec>,
    pivot_caches: Vec<PivotCache>,
    pivot_tables: Vec<PivotTable>,
    pivot_slicers: Vec<PivotSlicer>,
    pivot_timelines: Vec<PivotTimeline>,
    custom_views_prev: Vec<crate::grid::CustomWorkbookViewSpec>,
}

#[derive(Debug, Clone)]
struct DeletedSheetPivotReplay {
    prev_tables: Vec<PivotTable>,
    next_tables: Vec<PivotTable>,
    cell_changes: Vec<pivot_sparklines::CellBackupChange>,
}

#[derive(Debug, Clone)]
enum SheetOp {
    Add {
        name: String,
    },
    Rename {
        old_name: String,
        new_name: String,
        actual_old_name: Option<String>,
    },
    Delete {
        name: String,
        backup: Option<Box<DeletedSheetBackup>>,
        pivot_replay: Option<DeletedSheetPivotReplay>,
    },
}

/// Adds, renames, or deletes a worksheet with full undo/redo support.
#[derive(Debug, Clone)]
pub struct SheetMutCommand {
    op: SheetOp,
}

impl SheetMutCommand {
    pub fn add(name: impl Into<String>) -> Self {
        Self {
            op: SheetOp::Add { name: name.into() },
        }
    }

    pub fn rename(old_name: impl Into<String>, new_name: impl Into<String>) -> Self {
        Self {
            op: SheetOp::Rename {
                old_name: old_name.into(),
                new_name: new_name.into(),
                actual_old_name: None,
            },
        }
    }

    pub fn delete(name: impl Into<String>) -> Self {
        Self {
            op: SheetOp::Delete {
                name: name.into(),
                backup: None,
                pivot_replay: None,
            },
        }
    }
}

impl Command for SheetMutCommand {
    fn label(&self) -> &str {
        match &self.op {
            SheetOp::Add { .. } => "Add Sheet",
            SheetOp::Rename { .. } => "Rename Sheet",
            SheetOp::Delete { .. } => "Delete Sheet",
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        match &self.op {
            SheetOp::Add { .. } => wb.ensure_workbook_structure_unlocked("add sheet")?,
            SheetOp::Rename { .. } => wb.ensure_workbook_structure_unlocked("rename sheet")?,
            SheetOp::Delete { .. } => wb.ensure_workbook_structure_unlocked("delete sheet")?,
        }
        match &mut self.op {
            SheetOp::Add { name } => {
                wb.add_sheet_direct(name)?;
            }
            SheetOp::Rename {
                old_name,
                new_name,
                actual_old_name,
            } => {
                let prev = wb.rename_sheet_direct(old_name, new_name)?;
                *actual_old_name = Some(prev);
            }
            SheetOp::Delete {
                name,
                backup,
                pivot_replay,
            } => {
                if let Some(ref replay) = *pivot_replay {
                    let meta = wb.remove_sheet_with_metadata(name)?;
                    for pt in &replay.next_tables {
                        wb.restore_pivot_table_direct(pt.clone());
                    }
                    pivot_sparklines::replay_pivot_cell_changes(wb, &replay.cell_changes, true)?;
                    *backup = Some(Box::new(DeletedSheetBackup {
                        idx: meta.idx,
                        worksheet: Box::new(meta.worksheet),
                        defined_names: meta.defined_names,
                        charts: meta.charts,
                        pivot_caches: meta.pivot_caches,
                        pivot_tables: meta.pivot_tables,
                        pivot_slicers: meta.pivot_slicers,
                        pivot_timelines: meta.pivot_timelines,
                        custom_views_prev: meta.custom_views_prev,
                    }));
                    wb.mark_pivots_dirty();
                    wb.eval_if_auto();
                    return Ok(());
                }

                if wb.sheets().len() <= 1 {
                    return Err(GridError::CannotDeleteLastSheet);
                }
                let removed_name = wb.sheet(name)?.name().to_string();
                let target_pids = wb.surviving_pivot_ids_for_sheet_slicers(&removed_name);
                let prev_tables: Vec<PivotTable> = target_pids
                    .iter()
                    .filter_map(|id| wb.get_pivot_table(*id).cloned())
                    .collect();
                let affected_sheets: Vec<String> =
                    prev_tables.iter().map(|p| p.sheet.clone()).collect();
                let ws_before = pivot_sparklines::snapshot_sheets_before(wb, &affected_sheets);

                let meta = wb.remove_sheet_with_metadata(name)?;
                let mut touched = Vec::new();
                for &pid in &target_pids {
                    match refresh_pivot_table(wb, pid, false) {
                        Ok(t) => touched.extend(t),
                        Err(e) => {
                            wb.insert_sheet_at(meta.idx, meta.worksheet)?;
                            for dn in meta.defined_names {
                                wb.restore_defined_name_direct(dn);
                            }
                            for ch in meta.charts {
                                wb.restore_chart_direct(ch);
                            }
                            for pc in meta.pivot_caches {
                                wb.restore_pivot_cache_direct(pc);
                            }
                            for pt in meta.pivot_tables {
                                wb.restore_pivot_table_direct(pt);
                            }
                            for sl in meta.pivot_slicers {
                                wb.restore_pivot_slicer_direct(sl);
                            }
                            for tl in meta.pivot_timelines {
                                wb.restore_pivot_timeline_direct(tl);
                            }
                            if !meta.custom_views_prev.is_empty() {
                                wb.set_custom_views_direct(meta.custom_views_prev);
                            }
                            for pt in &prev_tables {
                                wb.restore_pivot_table_direct(pt.clone());
                            }
                            let diffs = pivot_sparklines::collect_cell_diffs_and_mark_dirty(
                                wb, &ws_before, &touched,
                            );
                            let _ = pivot_sparklines::replay_pivot_cell_changes(wb, &diffs, false);
                            return Err(e);
                        }
                    }
                }
                let cell_changes =
                    pivot_sparklines::collect_cell_diffs_and_mark_dirty(wb, &ws_before, &touched);
                let next_tables: Vec<PivotTable> = target_pids
                    .iter()
                    .filter_map(|id| wb.get_pivot_table(*id).cloned())
                    .collect();
                *backup = Some(Box::new(DeletedSheetBackup {
                    idx: meta.idx,
                    worksheet: Box::new(meta.worksheet),
                    defined_names: meta.defined_names,
                    charts: meta.charts,
                    pivot_caches: meta.pivot_caches,
                    pivot_tables: meta.pivot_tables,
                    pivot_slicers: meta.pivot_slicers,
                    pivot_timelines: meta.pivot_timelines,
                    custom_views_prev: meta.custom_views_prev,
                }));
                *pivot_replay = Some(DeletedSheetPivotReplay {
                    prev_tables,
                    next_tables,
                    cell_changes,
                });
                wb.mark_pivots_dirty();
                wb.eval_if_auto();
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        match &self.op {
            SheetOp::Add { .. } => wb.ensure_workbook_structure_unlocked("undo add sheet")?,
            SheetOp::Rename { .. } => wb.ensure_workbook_structure_unlocked("undo rename sheet")?,
            SheetOp::Delete { .. } => wb.ensure_workbook_structure_unlocked("undo delete sheet")?,
        }
        match &mut self.op {
            SheetOp::Add { name } => {
                wb.remove_sheet_direct(name)?;
            }
            SheetOp::Rename {
                old_name,
                new_name,
                actual_old_name,
            } => {
                let restore_name = actual_old_name.as_deref().unwrap_or(old_name.as_str());
                wb.rename_sheet_direct(new_name, restore_name)?;
            }
            SheetOp::Delete {
                backup,
                pivot_replay,
                ..
            } => {
                if let Some(b) = backup.take() {
                    let b = *b;
                    wb.insert_sheet_at(b.idx, *b.worksheet)?;
                    if let Some(ref replay) = *pivot_replay {
                        pivot_sparklines::replay_pivot_cell_changes(
                            wb,
                            &replay.cell_changes,
                            false,
                        )?;
                        for pt in &replay.prev_tables {
                            wb.restore_pivot_table_direct(pt.clone());
                        }
                    }
                    for dn in b.defined_names {
                        wb.restore_defined_name_direct(dn);
                    }
                    for ch in b.charts {
                        wb.restore_chart_direct(ch);
                    }
                    for pc in b.pivot_caches {
                        wb.restore_pivot_cache_direct(pc);
                    }
                    for pt in b.pivot_tables {
                        wb.restore_pivot_table_direct(pt);
                    }
                    for sl in b.pivot_slicers {
                        wb.restore_pivot_slicer_direct(sl);
                    }
                    for tl in b.pivot_timelines {
                        wb.restore_pivot_timeline_direct(tl);
                    }
                    if !b.custom_views_prev.is_empty() {
                        wb.set_custom_views_direct(b.custom_views_prev);
                    }
                    wb.mark_pivots_dirty();
                    wb.eval_if_auto();
                }
            }
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        match &self.op {
            SheetOp::Add { name } => vec![MacroAction::new(
                MacroActionKind::AddSheet { name: name.clone() },
                Some(name.clone()),
                Some(name.clone()),
                format!("Add Sheet '{name}'"),
            )],
            SheetOp::Rename {
                old_name,
                new_name,
                actual_old_name,
            } => {
                let prev = actual_old_name
                    .as_deref()
                    .unwrap_or(old_name.as_str())
                    .to_string();
                vec![MacroAction::new(
                    MacroActionKind::RenameSheet {
                        old_name: prev.clone(),
                        new_name: new_name.clone(),
                    },
                    Some(new_name.clone()),
                    Some(new_name.clone()),
                    format!("Rename Sheet '{prev}' -> '{new_name}'"),
                )]
            }
            SheetOp::Delete { name, .. } => vec![MacroAction::new(
                MacroActionKind::DeleteSheet { name: name.clone() },
                Some(name.clone()),
                Some(name.clone()),
                format!("Delete Sheet '{name}'"),
            )],
        }
    }
}

fn patch_style_id(
    styles: &mut StyleTable,
    base_id: u32,
    patch: &StylePatch,
    cache: &mut HashMap<u32, u32>,
) -> Result<u32, GridError> {
    if let Some(&cached) = cache.get(&base_id) {
        return Ok(cached);
    }
    let base = styles.get(base_id).clone();
    let next = patch.apply_to(&base)?;
    let next_id = styles.intern(next);
    cache.insert(base_id, next_id);
    Ok(next_id)
}

/// Applies a partial `StylePatch` over a range, full column(s), full row(s), or full sheet
/// with full undo/redo support.
#[derive(Debug, Clone)]
pub struct SetStyleCommand {
    sheet: String,
    tl: CellCoord,
    br: CellCoord,
    patch: StylePatch,
    default_change: Option<(u32, u32)>,
    row_changes: Vec<(u32, Option<u32>, Option<u32>)>,
    col_changes: Vec<(u16, Option<u32>, Option<u32>)>,
    cell_changes: Vec<(CellCoord, u32, u32)>,
    override_changes: Vec<(CellCoord, bool, bool)>,
    /// Texts with formats of their own, which take the new font as well.
    text_changes: Vec<(CellCoord, StoredValue, StoredValue)>,
    executed_once: bool,
}

struct PatchCtx<'a> {
    ws: &'a Worksheet,
    styles: &'a mut StyleTable,
    cache: &'a mut HashMap<u32, u32>,
}

impl SetStyleCommand {
    pub fn range(
        sheet: impl Into<String>,
        start: CellCoord,
        end: CellCoord,
        patch: StylePatch,
    ) -> Self {
        let tl = CellCoord {
            row: start.row.min(end.row),
            col: start.col.min(end.col),
        };
        let br = CellCoord {
            row: start.row.max(end.row),
            col: start.col.max(end.col),
        };
        Self {
            sheet: sheet.into(),
            tl,
            br,
            patch,
            default_change: None,
            row_changes: Vec::new(),
            col_changes: Vec::new(),
            cell_changes: Vec::new(),
            override_changes: Vec::new(),
            text_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn row_style(sheet: impl Into<String>, row: u32, patch: StylePatch) -> Self {
        Self::range(
            sheet,
            CellCoord { row, col: 0 },
            CellCoord {
                row,
                col: MAX_COLS - 1,
            },
            patch,
        )
    }

    pub fn col_style(sheet: impl Into<String>, col: u16, patch: StylePatch) -> Self {
        Self::range(
            sheet,
            CellCoord { row: 0, col },
            CellCoord {
                row: MAX_ROWS - 1,
                col,
            },
            patch,
        )
    }

    fn record_cell_patch(
        &mut self,
        ctx: &mut PatchCtx<'_>,
        coord: CellCoord,
        parent_sid_after: u32,
    ) -> Result<(), GridError> {
        let eff_sid = ctx.ws.effective_style_id(coord);
        let new_sid = patch_style_id(ctx.styles, eff_sid, &self.patch, ctx.cache)?;
        let old_raw = ctx.ws.get_record(coord).map_or(0, |r| r.style_id);
        let old_ovr = ctx.ws.has_default_style_override(coord);
        let (new_raw, new_ovr) = if new_sid == 0 && parent_sid_after != 0 {
            (0, true)
        } else {
            (new_sid, false)
        };
        if new_raw != old_raw {
            self.cell_changes.push((coord, old_raw, new_raw));
        }
        if new_ovr != old_ovr {
            self.override_changes.push((coord, old_ovr, new_ovr));
        }
        Ok(())
    }

    fn apply_forward(&self, ws: &mut Worksheet) -> Result<(), GridError> {
        if let Some((_, new_def)) = self.default_change {
            ws.set_default_style_id(new_def);
        }
        for &(r, _, new_opt) in &self.row_changes {
            ws.set_row_style(r, new_opt)?;
        }
        for &(c, _, new_opt) in &self.col_changes {
            ws.set_col_style(c, new_opt)?;
        }
        for &(coord, _, new_raw) in &self.cell_changes {
            ws.set_cell_style(coord, new_raw);
        }
        for &(coord, _, new_ovr) in &self.override_changes {
            ws.set_default_style_override(coord, new_ovr);
        }
        set_text_values(
            ws,
            self.text_changes
                .iter()
                .map(|(c, _, new)| (*c, new.clone())),
        );
        Ok(())
    }

    fn compute_text_changes(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        self.text_changes.clear();
        let Some(font) = &self.patch.font else {
            return Ok(());
        };
        if !wb.shared_strings().has_extras() {
            return Ok(());
        }
        let ws = wb.sheet(&self.sheet)?;
        let mut found: Vec<(CellCoord, StringId)> = Vec::new();
        let _ = ws.visit_range_records(
            self.tl.row,
            self.br.row,
            self.tl.col,
            self.br.col,
            |coord, rec| {
                if let StoredValue::SharedText(id) = rec.value {
                    found.push((coord, id));
                }
                ControlFlow::<()>::Continue(())
            },
        );
        for (coord, id) in found {
            let sst = wb.shared_strings();
            let (Some(old), Some(text)) = (sst.extras(id), sst.get(id).map(str::to_owned)) else {
                continue;
            };
            if old.runs.is_empty() {
                continue;
            }
            let mut extras = old.clone();
            match font {
                Some(f) => {
                    for run in extras.runs.iter_mut().filter(|r| r.has_formatting()) {
                        run.apply_font_patch(f);
                    }
                }
                None => extras.runs.clear(),
            }
            if &extras != old {
                let new_id = wb.shared_strings_mut().intern_with_extras(&text, extras);
                self.text_changes.push((
                    coord,
                    StoredValue::SharedText(id),
                    StoredValue::SharedText(new_id),
                ));
            }
        }
        Ok(())
    }

    fn compute_changes(
        &mut self,
        ws: &Worksheet,
        styles: &mut StyleTable,
    ) -> Result<(), GridError> {
        let r0 = self.tl.row;
        let r1 = self.br.row;
        let c0 = self.tl.col;
        let c1 = self.br.col;
        let is_full_cols = r0 == 0 && r1 == MAX_ROWS - 1;
        let is_full_rows = c0 == 0 && c1 == MAX_COLS - 1;

        let mut cache: HashMap<u32, u32> = HashMap::new();
        self.default_change = None;
        self.row_changes.clear();
        self.col_changes.clear();
        self.cell_changes.clear();
        self.override_changes.clear();

        if is_full_cols && is_full_rows {
            let old_def = ws.default_style_id();
            let new_def = patch_style_id(styles, old_def, &self.patch, &mut cache)?;
            if new_def != old_def {
                self.default_change = Some((old_def, new_def));
            }

            let mut row_after_map: HashMap<u32, Option<u32>> = HashMap::new();
            for (&r, &old_sid) in ws.row_styles() {
                let new_sid = patch_style_id(styles, old_sid, &self.patch, &mut cache)?;
                let new_opt = (new_sid != new_def).then_some(new_sid);
                row_after_map.insert(r, new_opt);
                if new_opt != Some(old_sid) {
                    self.row_changes.push((r, Some(old_sid), new_opt));
                }
            }

            let mut col_after_map: HashMap<u16, Option<u32>> = HashMap::new();
            for (&c, &old_sid) in ws.col_styles() {
                let new_sid = patch_style_id(styles, old_sid, &self.patch, &mut cache)?;
                let new_opt = (new_sid != new_def).then_some(new_sid);
                col_after_map.insert(c, new_opt);
                if new_opt != Some(old_sid) {
                    self.col_changes.push((c, Some(old_sid), new_opt));
                }
            }

            let mut seen: HashSet<CellCoord> = HashSet::new();
            let mut coords: Vec<CellCoord> = Vec::new();
            for (coord, rec) in ws.iter_records() {
                if (rec.style_id != 0 || ws.has_default_style_override(coord)) && seen.insert(coord)
                {
                    coords.push(coord);
                }
            }
            for &coord in ws.default_style_overrides() {
                if seen.insert(coord) {
                    coords.push(coord);
                }
            }
            // If a row override collapses to None (`== new_def`) while an intersecting column
            // keeps a distinct style, preserve that cell's patched row style explicitly.
            for (&r, &row_opt_after) in &row_after_map {
                if row_opt_after.is_none() {
                    for (&c, &col_opt_after) in &col_after_map {
                        if col_opt_after.is_some() {
                            let coord = CellCoord { row: r, col: c };
                            if seen.insert(coord) {
                                coords.push(coord);
                            }
                        }
                    }
                }
            }

            for coord in coords {
                let row_opt = row_after_map
                    .get(&coord.row)
                    .copied()
                    .unwrap_or_else(|| ws.get_row_style_override(coord.row).unwrap_or(None));
                let col_opt = col_after_map
                    .get(&coord.col)
                    .copied()
                    .unwrap_or_else(|| ws.get_col_style_override(coord.col).unwrap_or(None));
                let parent_after = resolve_parent_style(row_opt, col_opt, new_def);
                let mut ctx = PatchCtx {
                    ws,
                    styles,
                    cache: &mut cache,
                };
                self.record_cell_patch(&mut ctx, coord, parent_after)?;
            }
        } else if is_full_cols {
            let def_sid = ws.default_style_id();
            let row_style_rows: Vec<u32> = ws.row_styles().keys().copied().collect();
            let mut records_by_col: HashMap<u16, Vec<CellCoord>> = HashMap::new();
            let _ = ws.visit_range_records(0, MAX_ROWS - 1, c0, c1, |coord, rec| {
                if rec.style_id != 0 || ws.has_default_style_override(coord) {
                    records_by_col.entry(coord.col).or_default().push(coord);
                }
                ControlFlow::<()>::Continue(())
            });
            for &coord in ws.default_style_overrides() {
                if coord.col >= c0 && coord.col <= c1 {
                    records_by_col.entry(coord.col).or_default().push(coord);
                }
            }

            for col in c0..=c1 {
                let old_col_opt = ws.get_col_style_override(col)?;
                let base_col_sid = old_col_opt.unwrap_or(def_sid);
                let new_col_sid = patch_style_id(styles, base_col_sid, &self.patch, &mut cache)?;
                let new_col_opt = (new_col_sid != def_sid).then_some(new_col_sid);
                if new_col_opt != old_col_opt {
                    self.col_changes.push((col, old_col_opt, new_col_opt));
                }

                let mut seen: HashSet<CellCoord> = HashSet::new();
                let mut touched: Vec<CellCoord> = Vec::new();
                if let Some(col_coords) = records_by_col.remove(&col) {
                    for coord in col_coords {
                        if seen.insert(coord) {
                            touched.push(coord);
                        }
                    }
                }
                for &r in &row_style_rows {
                    let coord = CellCoord { row: r, col };
                    if seen.insert(coord) {
                        touched.push(coord);
                    }
                }
                for coord in touched {
                    let row_opt = ws.get_row_style_override(coord.row)?;
                    let parent_after = resolve_parent_style(row_opt, new_col_opt, def_sid);
                    let mut ctx = PatchCtx {
                        ws,
                        styles,
                        cache: &mut cache,
                    };
                    self.record_cell_patch(&mut ctx, coord, parent_after)?;
                }
            }
        } else if is_full_rows {
            let def_sid = ws.default_style_id();
            let col_style_cols: Vec<u16> = ws.col_styles().keys().copied().collect();
            let mut records_by_row: HashMap<u32, Vec<CellCoord>> = HashMap::new();
            let _ = ws.visit_range_records(r0, r1, 0, MAX_COLS - 1, |coord, rec| {
                if rec.style_id != 0 || ws.has_default_style_override(coord) {
                    records_by_row.entry(coord.row).or_default().push(coord);
                }
                ControlFlow::<()>::Continue(())
            });
            for &coord in ws.default_style_overrides() {
                if coord.row >= r0 && coord.row <= r1 {
                    records_by_row.entry(coord.row).or_default().push(coord);
                }
            }

            for row in r0..=r1 {
                let old_row_opt = ws.get_row_style_override(row)?;
                let base_row_sid = old_row_opt.unwrap_or(def_sid);
                let new_row_sid = patch_style_id(styles, base_row_sid, &self.patch, &mut cache)?;
                let new_row_opt = (new_row_sid != def_sid).then_some(new_row_sid);
                if new_row_opt != old_row_opt {
                    self.row_changes.push((row, old_row_opt, new_row_opt));
                }

                let mut seen: HashSet<CellCoord> = HashSet::new();
                let mut touched: Vec<CellCoord> = Vec::new();
                if let Some(row_coords) = records_by_row.remove(&row) {
                    for coord in row_coords {
                        if seen.insert(coord) {
                            touched.push(coord);
                        }
                    }
                }
                for &c in &col_style_cols {
                    let coord = CellCoord { row, col: c };
                    if seen.insert(coord) {
                        touched.push(coord);
                    }
                }
                for coord in touched {
                    let col_opt = ws.get_col_style_override(coord.col)?;
                    let parent_after = resolve_parent_style(new_row_opt, col_opt, def_sid);
                    let mut ctx = PatchCtx {
                        ws,
                        styles,
                        cache: &mut cache,
                    };
                    self.record_cell_patch(&mut ctx, coord, parent_after)?;
                }
            }
        } else {
            let def_sid = ws.default_style_id();
            for r in r0..=r1 {
                let row_opt = ws.get_row_style_override(r)?;
                for c in c0..=c1 {
                    let coord = CellCoord { row: r, col: c };
                    let col_opt = ws.get_col_style_override(c)?;
                    let parent_after = resolve_parent_style(row_opt, col_opt, def_sid);
                    let mut ctx = PatchCtx {
                        ws,
                        styles,
                        cache: &mut cache,
                    };
                    self.record_cell_patch(&mut ctx, coord, parent_after)?;
                }
            }
        }
        Ok(())
    }
}

impl Command for SetStyleCommand {
    fn label(&self) -> &str {
        "Apply Style"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let _ = CellCoord::new(self.tl.row, self.tl.col)?;
        let _ = CellCoord::new(self.br.row, self.br.col)?;
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::FormatCells)?;
        if self.patch.protection.is_some() {
            wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        }
        let idx = wb
            .sheet_index(&self.sheet)
            .ok_or_else(|| GridError::SheetNotFound(self.sheet.clone()))?;
        if self.executed_once {
            let ws = wb.sheet_mut(&self.sheet)?;
            return self.apply_forward(ws);
        }

        self.patch.validate()?;
        let is_full_cols = self.tl.row == 0 && self.br.row == MAX_ROWS - 1;
        let is_full_rows = self.tl.col == 0 && self.br.col == MAX_COLS - 1;
        if !is_full_cols && !is_full_rows {
            let area =
                (self.br.row - self.tl.row + 1) as u64 * (self.br.col - self.tl.col + 1) as u64;
            if area > 1_000_000 {
                return Err(GridError::InvalidStyle(
                    "rectangular style range exceeds 1,000,000 cells; use full row or column styling"
                        .to_string(),
                ));
            }
        }

        let mut styles = std::mem::take(wb.styles_mut());
        let compute_res = {
            let ws = wb.sheet_by_index(idx);
            self.compute_changes(ws, &mut styles)
        };
        *wb.styles_mut() = styles;
        compute_res?;
        self.compute_text_changes(wb)?;

        let ws = wb.sheet_mut(&self.sheet)?;
        self.apply_forward(ws)?;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::FormatCells)?;
        if self.patch.protection.is_some() {
            wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        }
        let ws = wb.sheet_mut(&self.sheet)?;
        set_text_values(
            ws,
            self.text_changes
                .iter()
                .map(|(c, old, _)| (*c, old.clone())),
        );
        for &(coord, old_ovr, _) in self.override_changes.iter().rev() {
            ws.set_default_style_override(coord, old_ovr);
        }
        for &(coord, old_raw, _) in self.cell_changes.iter().rev() {
            ws.set_cell_style(coord, old_raw);
        }
        for &(c, old_opt, _) in self.col_changes.iter().rev() {
            ws.set_col_style(c, old_opt)?;
        }
        for &(r, old_opt, _) in self.row_changes.iter().rev() {
            ws.set_row_style(r, old_opt)?;
        }
        if let Some((old_def, _)) = self.default_change {
            ws.set_default_style_id(old_def);
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let target = if self.tl == self.br {
            self.tl.to_a1()
        } else {
            format!("{}:{}", self.tl.to_a1(), self.br.to_a1())
        };
        vec![MacroAction::new(
            MacroActionKind::SetStyle {
                sheet: canonical.clone(),
                tl: self.tl,
                br: self.br,
                patch: self.patch.clone(),
            },
            Some(canonical),
            Some(target.clone()),
            format!("Style {target}"),
        )]
    }
}

/// Puts back or replaces the texts of cells without touching their styles.
fn set_text_values(ws: &mut Worksheet, values: impl Iterator<Item = (CellCoord, StoredValue)>) {
    for (coord, value) in values {
        if let Some(mut rec) = ws.get_record(coord).cloned() {
            rec.value = value;
            ws.set_record(coord, Some(rec));
        }
    }
}

/// Gives the characters of cells formats of their own. The text itself is the one the cell has;
/// runs that spell something else are ignored.
#[derive(Debug, Clone)]
pub struct SetRichTextCommand {
    sheet: String,
    edits: Vec<(CellCoord, Vec<RichTextRun>)>,
    changes: Vec<(CellCoord, StoredValue, StoredValue)>,
    executed_once: bool,
}

impl SetRichTextCommand {
    pub fn new(sheet: impl Into<String>, edits: Vec<(CellCoord, Vec<RichTextRun>)>) -> Self {
        Self {
            sheet: sheet.into(),
            edits,
            changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for SetRichTextCommand {
    fn label(&self) -> &str {
        "Format Characters"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for &(coord, _) in &self.edits {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        if !self.executed_once {
            for (coord, runs) in &self.edits {
                let Some(rec) = wb.sheet(&canonical)?.get_record(*coord).cloned() else {
                    continue;
                };
                let (None, CellValue::Text(text)) = (&rec.formula, wb.resolve_value(&rec.value))
                else {
                    continue;
                };
                let spelled: String = runs.iter().map(|r| r.text.as_str()).collect();
                if !runs.is_empty() && spelled != text {
                    continue;
                }
                let mut extras = wb
                    .cell_text_extras(&canonical, *coord)
                    .cloned()
                    .unwrap_or_default();
                extras.runs = if runs.iter().any(RichTextRun::has_formatting) {
                    runs.clone()
                } else {
                    Vec::new()
                };
                let id = wb.shared_strings_mut().intern_with_extras(&text, extras);
                self.changes
                    .push((*coord, rec.value, StoredValue::SharedText(id)));
            }
            self.executed_once = true;
        }
        let ws = wb.sheet_mut(&canonical)?;
        set_text_values(ws, self.changes.iter().map(|(c, _, new)| (*c, new.clone())));
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        for &(coord, _) in &self.edits {
            wb.ensure_cell_editable(&canonical, coord)?;
        }
        let ws = wb.sheet_mut(&canonical)?;
        set_text_values(
            ws,
            self.changes
                .iter()
                .rev()
                .map(|(c, old, _)| (*c, old.clone())),
        );
        Ok(())
    }
}

/// Merges or unmerges cell ranges with overlap rejection and exact cell/span restoration.
#[derive(Debug, Clone)]
pub struct MergeRangeCommand {
    sheet: String,
    tl: CellCoord,
    br: CellCoord,
    is_unmerge: bool,
    prev_merged_ranges: Option<Vec<(CellCoord, CellCoord)>>,
    cleared_cells: Vec<(CellCoord, CellRecord)>,
    executed_once: bool,
}

impl MergeRangeCommand {
    pub fn merge(sheet: impl Into<String>, start: CellCoord, end: CellCoord) -> Self {
        Self {
            sheet: sheet.into(),
            tl: CellCoord {
                row: start.row.min(end.row),
                col: start.col.min(end.col),
            },
            br: CellCoord {
                row: start.row.max(end.row),
                col: start.col.max(end.col),
            },
            is_unmerge: false,
            prev_merged_ranges: None,
            cleared_cells: Vec::new(),
            executed_once: false,
        }
    }

    pub fn unmerge(sheet: impl Into<String>, start: CellCoord, end: CellCoord) -> Self {
        Self {
            sheet: sheet.into(),
            tl: CellCoord {
                row: start.row.min(end.row),
                col: start.col.min(end.col),
            },
            br: CellCoord {
                row: start.row.max(end.row),
                col: start.col.max(end.col),
            },
            is_unmerge: true,
            prev_merged_ranges: None,
            cleared_cells: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for MergeRangeCommand {
    fn label(&self) -> &str {
        if self.is_unmerge {
            "Unmerge Cells"
        } else {
            "Merge Cells"
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::FormatCells)?;
        wb.ensure_range_editable(&self.sheet, self.tl, self.br)?;
        if self.is_unmerge {
            let removed_ranges: Vec<(CellCoord, CellCoord)> = {
                let ws = wb.sheet_mut(&self.sheet)?;
                if !self.executed_once {
                    self.prev_merged_ranges = Some(ws.merged_ranges().to_vec());
                    self.executed_once = true;
                }
                let target = (self.tl, self.br);
                let mut removed = Vec::new();
                let mut kept = Vec::new();
                for &m in ws.merged_ranges() {
                    if ranges_overlap(m, target) {
                        removed.push(m);
                    } else {
                        kept.push(m);
                    }
                }
                ws.set_merged_ranges(kept);
                removed
            };
            wb.mark_spill_blockers_in_rect(&self.sheet, self.tl, self.br)?;
            for (m_tl, m_br) in removed_ranges {
                wb.mark_spill_blockers_in_rect(&self.sheet, m_tl, m_br)?;
            }
            return Ok(());
        }

        // Merge: verify no overlap before mutating anything.
        let canonical = {
            let ws = wb.sheet(&self.sheet)?;
            ws.can_merge(self.tl, self.br)?;
            if !self.executed_once && self.tl != self.br {
                ws.ensure_no_arrays(self.tl, self.br)?;
            }
            ws.name().to_string()
        };
        pivot_sparklines::ensure_no_pivot_overlap(wb, &canonical, self.tl, self.br)?;

        // Detach any spill ghosts inside the merged area before capturing cleared_cells
        let overlapping_ghosts: Vec<CellCoord> = {
            let ws = wb.sheet(&self.sheet)?;
            ws.spill_targets()
                .keys()
                .copied()
                .filter(|c| {
                    c.row >= self.tl.row
                        && c.row <= self.br.row
                        && c.col >= self.tl.col
                        && c.col <= self.br.col
                })
                .collect()
        };
        for ghost in overlapping_ghosts {
            wb.detach_spill_ghost_for_edit(&self.sheet, ghost, true)?;
        }

        if !self.executed_once {
            let ws = wb.sheet(&self.sheet)?;
            self.prev_merged_ranges = Some(ws.merged_ranges().to_vec());
            self.cleared_cells.clear();
            if self.tl != self.br {
                let mut to_clear = Vec::new();
                let _ = ws.visit_range_records(
                    self.tl.row,
                    self.br.row,
                    self.tl.col,
                    self.br.col,
                    |coord, rec| {
                        if coord != self.tl && rec.has_content() {
                            to_clear.push((coord, rec.clone()));
                        }
                        ControlFlow::<()>::Continue(())
                    },
                );
                self.cleared_cells = to_clear;
            }
            self.executed_once = true;
        }

        let cleared_coords: Vec<(CellCoord, u32)> = self
            .cleared_cells
            .iter()
            .map(|(coord, rec)| (*coord, rec.style_id))
            .collect();
        {
            let ws = wb.sheet_mut(&self.sheet)?;
            if self.tl != self.br {
                for &(coord, style_id) in &cleared_coords {
                    let next_rec = if style_id != 0 {
                        Some(CellRecord::empty_with_style(style_id))
                    } else {
                        None
                    };
                    ws.set_record(coord, next_rec);
                }
                let mut next = self
                    .prev_merged_ranges
                    .clone()
                    .unwrap_or_else(|| ws.merged_ranges().to_vec());
                next.push((self.tl, self.br));
                ws.set_merged_ranges(next);
            }
        }
        for (coord, _) in cleared_coords {
            wb.mark_cell_dirty(&self.sheet, coord);
        }
        wb.mark_spill_blockers_in_rect(&self.sheet, self.tl, self.br)?;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::FormatCells)?;
        wb.ensure_range_editable(&self.sheet, self.tl, self.br)?;
        for (coord, _) in &self.cleared_cells {
            wb.ensure_cell_editable(&self.sheet, *coord)?;
        }
        let mut unmerged_ranges: Vec<(CellCoord, CellCoord)> = Vec::new();
        if let Some(prev) = &self.prev_merged_ranges {
            let ws = wb.sheet_mut(&self.sheet)?;
            if self.is_unmerge {
                let target = (self.tl, self.br);
                unmerged_ranges = prev
                    .iter()
                    .copied()
                    .filter(|&m| ranges_overlap(m, target))
                    .collect();
            }
            ws.set_merged_ranges(prev.clone());
        }
        let restored = self.cleared_cells.clone();
        {
            let ws = wb.sheet_mut(&self.sheet)?;
            for (coord, old_rec) in &restored {
                ws.set_record(*coord, Some(old_rec.clone()));
            }
        }
        for (coord, _) in restored {
            wb.mark_cell_dirty(&self.sheet, coord);
        }
        wb.mark_spill_blockers_in_rect(&self.sheet, self.tl, self.br)?;
        for (m_tl, m_br) in unmerged_ranges {
            wb.mark_spill_blockers_in_rect(&self.sheet, m_tl, m_br)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        if !self.is_unmerge && self.tl == self.br {
            return Vec::new();
        }
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let target = if self.tl == self.br {
            self.tl.to_a1()
        } else {
            format!("{}:{}", self.tl.to_a1(), self.br.to_a1())
        };
        vec![MacroAction::new(
            MacroActionKind::MergeRange {
                sheet: canonical.clone(),
                tl: self.tl,
                br: self.br,
                unmerge: self.is_unmerge,
            },
            Some(canonical),
            Some(target.clone()),
            format!("{} {target}", self.label()),
        )]
    }
}

/// Creates or updates a workbook- or sheet-scoped Defined Name with undo/redo support.
#[derive(Debug, Clone)]
pub struct SetDefinedNameCommand {
    entry: DefinedName,
    prev_entry: Option<Option<DefinedName>>,
}

impl SetDefinedNameCommand {
    pub fn new(entry: DefinedName) -> Self {
        Self {
            entry,
            prev_entry: None,
        }
    }
}

impl Command for SetDefinedNameCommand {
    fn label(&self) -> &str {
        "Set Defined Name"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(scope_sheet) = self.entry.scope.as_deref() {
            if self.entry.name.eq_ignore_ascii_case("_xlnm.Print_Area")
                || self.entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles")
            {
                wb.ensure_sheet_contents_unlocked(scope_sheet)?;
            }
        }
        let prev = wb.set_defined_name_direct(self.entry.clone())?;
        if self.prev_entry.is_none() {
            self.prev_entry = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(scope_sheet) = self.entry.scope.as_deref() {
            if self.entry.name.eq_ignore_ascii_case("_xlnm.Print_Area")
                || self.entry.name.eq_ignore_ascii_case("_xlnm.Print_Titles")
            {
                wb.ensure_sheet_contents_unlocked(scope_sheet)?;
            }
        }
        match &self.prev_entry {
            Some(Some(old)) => {
                wb.restore_defined_name_direct(old.clone());
            }
            Some(None) => {
                let _ =
                    wb.remove_defined_name_direct(&self.entry.name, self.entry.scope.as_deref());
            }
            None => {}
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::SetDefinedName {
                name: self.entry.name.clone(),
                scope: self.entry.scope.clone(),
                formula_or_ref: self.entry.formula_or_ref.clone(),
                comment: self.entry.comment.clone(),
                hidden: self.entry.hidden,
            },
            self.entry.scope.clone(),
            Some(self.entry.name.clone()),
            format!("Set Defined Name '{}'", self.entry.name),
        )]
    }
}

/// Deletes a workbook- or sheet-scoped Defined Name with undo/redo support.
#[derive(Debug, Clone)]
pub struct DeleteDefinedNameCommand {
    name: String,
    scope: Option<String>,
    removed: Option<DefinedName>,
}

impl DeleteDefinedNameCommand {
    pub fn new(name: impl Into<String>, scope: Option<String>) -> Self {
        Self {
            name: name.into(),
            scope,
            removed: None,
        }
    }
}

impl Command for DeleteDefinedNameCommand {
    fn label(&self) -> &str {
        "Delete Defined Name"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(scope_sheet) = self.scope.as_deref() {
            if self.name.eq_ignore_ascii_case("_xlnm.Print_Area")
                || self.name.eq_ignore_ascii_case("_xlnm.Print_Titles")
            {
                wb.ensure_sheet_contents_unlocked(scope_sheet)?;
            }
        }
        let old = wb.remove_defined_name_direct(&self.name, self.scope.as_deref())?;
        self.removed = Some(old);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(scope_sheet) = self.scope.as_deref() {
            if self.name.eq_ignore_ascii_case("_xlnm.Print_Area")
                || self.name.eq_ignore_ascii_case("_xlnm.Print_Titles")
            {
                wb.ensure_sheet_contents_unlocked(scope_sheet)?;
            }
        }
        if let Some(old) = &self.removed {
            wb.restore_defined_name_direct(old.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::DeleteDefinedName {
                name: self.name.clone(),
                scope: self.scope.clone(),
            },
            self.scope.clone(),
            Some(self.name.clone()),
            format!("Delete Defined Name '{}'", self.name),
        )]
    }
}

/// Sets worksheet freeze panes `(frozen_rows, frozen_cols)` with undo/redo support.
#[derive(Debug, Clone)]
pub struct FreezePanesCommand {
    sheet: String,
    rows: u32,
    cols: u16,
    prev_panes: Option<(u32, u16)>,
    prev_split: Option<(u32, u16)>,
    prev_split_pane: Option<Option<String>>,
}

impl FreezePanesCommand {
    pub fn new(sheet: impl Into<String>, rows: u32, cols: u16) -> Self {
        Self {
            sheet: sheet.into(),
            rows,
            cols,
            prev_panes: None,
            prev_split: None,
            prev_split_pane: None,
        }
    }
}

impl Command for FreezePanesCommand {
    fn label(&self) -> &str {
        "Freeze Panes"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_workbook_windows_unlocked()?;
        let ws = wb.sheet_mut(&self.sheet)?;
        let prev_split = ws.split_panes();
        let prev_split_pane = ws.split_active_pane().map(str::to_string);
        let prev = ws.set_freeze_panes(self.rows, self.cols)?;
        if self.prev_panes.is_none() {
            self.prev_panes = Some(prev);
            self.prev_split = Some(prev_split);
            self.prev_split_pane = Some(prev_split_pane);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_workbook_windows_unlocked()?;
        if let Some((r, c)) = self.prev_panes {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_freeze_panes(r, c)?;
            if let Some((sr, sc)) = self.prev_split {
                if sr > 0 || sc > 0 {
                    ws.set_split_panes(sr, sc)?;
                    ws.set_split_active_pane(self.prev_split_pane.clone().flatten());
                }
            }
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        vec![MacroAction::new(
            MacroActionKind::FreezePanes {
                sheet: canonical.clone(),
                rows: self.rows,
                cols: self.cols,
            },
            Some(canonical),
            Some(format!("{}x{}", self.rows, self.cols)),
            format!("Freeze Panes ({}, {})", self.rows, self.cols),
        )]
    }
}

/// Sets worksheet 4-quadrant split panes `(split_rows, split_cols)` with undo/redo support.
#[derive(Debug, Clone)]
pub struct SetSplitPanesCommand {
    sheet: String,
    rows: u32,
    cols: u16,
    active_pane: Option<String>,
    prev_split: Option<(u32, u16)>,
    prev_split_pane: Option<Option<String>>,
    prev_freeze: Option<(u32, u16)>,
}

impl SetSplitPanesCommand {
    pub fn new(
        sheet: impl Into<String>,
        rows: u32,
        cols: u16,
        active_pane: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            rows,
            cols,
            active_pane,
            prev_split: None,
            prev_split_pane: None,
            prev_freeze: None,
        }
    }
}

impl Command for SetSplitPanesCommand {
    fn label(&self) -> &str {
        "Split Panes"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_workbook_windows_unlocked()?;
        let ws = wb.sheet_mut(&self.sheet)?;
        let prev_freeze = ws.freeze_panes();
        let prev_split_pane = ws.split_active_pane().map(str::to_string);
        let prev = ws.set_split_panes(self.rows, self.cols)?;
        if (self.rows > 0 || self.cols > 0) && self.active_pane.is_some() {
            ws.set_split_active_pane(self.active_pane.clone());
        }
        if self.prev_split.is_none() {
            self.prev_split = Some(prev);
            self.prev_split_pane = Some(prev_split_pane);
            self.prev_freeze = Some(prev_freeze);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_workbook_windows_unlocked()?;
        if let Some((sr, sc)) = self.prev_split {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_split_panes(sr, sc)?;
            ws.set_split_active_pane(self.prev_split_pane.clone().flatten());
            if let Some((fr, fc)) = self.prev_freeze {
                if fr > 0 || fc > 0 {
                    ws.set_freeze_panes(fr, fc)?;
                }
            }
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        vec![MacroAction::new(
            MacroActionKind::SplitPanes {
                sheet: canonical.clone(),
                rows: self.rows,
                cols: self.cols,
            },
            Some(canonical),
            Some(format!("{}x{}", self.rows, self.cols)),
            format!("Split Panes ({}, {})", self.rows, self.cols),
        )]
    }
}

/// Atomically applies cell replacements across one or more sheets as a single undoable step.
#[derive(Debug, Clone)]
pub struct ReplaceAllCommand {
    sheet_commands: Vec<SetRangeCommand>,
}

impl ReplaceAllCommand {
    pub fn new(edits_by_sheet: Vec<(String, Vec<(CellCoord, String)>)>) -> Self {
        let sheet_commands = edits_by_sheet
            .into_iter()
            .filter(|(_, edits)| !edits.is_empty())
            .map(|(sheet, edits)| SetRangeCommand::new(sheet, edits))
            .collect();
        Self { sheet_commands }
    }

    pub fn is_empty(&self) -> bool {
        self.sheet_commands.is_empty()
    }
}

impl Command for ReplaceAllCommand {
    fn label(&self) -> &str {
        "Replace All"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        for i in 0..self.sheet_commands.len() {
            if let Err(err) = self.sheet_commands[i].execute(wb) {
                wb.with_protection_bypass(|wb| {
                    for j in (0..i).rev() {
                        let _ = self.sheet_commands[j].undo(wb);
                    }
                });
                return Err(err);
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        for i in (0..self.sheet_commands.len()).rev() {
            if let Err(err) = self.sheet_commands[i].undo(wb) {
                wb.with_protection_bypass(|wb| {
                    for j in (i + 1)..self.sheet_commands.len() {
                        let _ = self.sheet_commands[j].execute(wb);
                    }
                });
                return Err(err);
            }
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let mut out = Vec::new();
        for cmd in &self.sheet_commands {
            out.extend(cmd.describe_macro(wb));
        }
        out
    }
}

/// Executes and reverses a sequence of commands atomically as a single undoable step.
#[derive(Debug)]
pub struct BatchCommand {
    label: String,
    cmds: Vec<Box<dyn Command>>,
}

impl BatchCommand {
    pub fn new(label: impl Into<String>, cmds: Vec<Box<dyn Command>>) -> Self {
        Self {
            label: label.into(),
            cmds,
        }
    }

    pub fn is_empty(&self) -> bool {
        self.cmds.is_empty()
    }

    pub fn len(&self) -> usize {
        self.cmds.len()
    }
}

impl Command for BatchCommand {
    fn label(&self) -> &str {
        &self.label
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        for i in 0..self.cmds.len() {
            if let Err(err) = self.cmds[i].execute(wb) {
                wb.with_protection_bypass(|wb| {
                    for j in (0..i).rev() {
                        let _ = self.cmds[j].undo(wb);
                    }
                });
                return Err(err);
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        for i in (0..self.cmds.len()).rev() {
            if let Err(err) = self.cmds[i].undo(wb) {
                wb.with_protection_bypass(|wb| {
                    for j in (i + 1)..self.cmds.len() {
                        let _ = self.cmds[j].execute(wb);
                    }
                });
                return Err(err);
            }
        }
        Ok(())
    }

    fn is_protection_command(&self) -> bool {
        !self.cmds.is_empty() && self.cmds.iter().all(|c| c.is_protection_command())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let mut out = Vec::new();
        for cmd in &self.cmds {
            out.extend(cmd.describe_macro(wb));
        }
        out
    }
}

#[derive(Debug)]
struct UndoGroupFrame {
    label: String,
    cmds: Vec<Box<dyn Command>>,
    rec_checkpoint: usize,
}

/// Undo/Redo history stack for `Workbook` commands with atomic batch/group support and macro recording.
#[derive(Debug, Default)]
pub struct CommandHistory {
    undo_stack: Vec<Box<dyn Command>>,
    redo_stack: Vec<Box<dyn Command>>,
    active_groups: Vec<UndoGroupFrame>,
    recorder: MacroRecorder,
}

impl CommandHistory {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn is_macro_recording(&self) -> bool {
        self.recorder.is_recording()
    }

    pub fn start_macro_recording(&mut self) {
        self.recorder.start(self.undo_stack.len());
    }

    pub fn stop_macro_recording(&mut self) -> String {
        self.recorder.stop()
    }

    pub fn recorded_macro_actions(&self) -> &[MacroAction] {
        self.recorder.actions()
    }

    pub fn export_recorded_macro_script(&self) -> String {
        self.recorder.export_python_script()
    }

    pub fn clear_recorded_macro(&mut self) {
        self.recorder.clear();
    }

    pub fn record_direct_macro_action(&mut self, action: MacroAction) {
        self.recorder.record_direct(vec![action]);
    }

    pub fn is_in_group(&self) -> bool {
        !self.active_groups.is_empty()
    }

    pub fn group_depth(&self) -> usize {
        self.active_groups.len()
    }

    pub fn begin_group(&mut self, label: impl Into<String>) {
        self.active_groups.push(UndoGroupFrame {
            label: label.into(),
            cmds: Vec::new(),
            rec_checkpoint: self.recorder.action_len(),
        });
    }

    pub fn end_group(&mut self, label_override: Option<&str>) -> Result<bool, GridError> {
        let Some(mut frame) = self.active_groups.pop() else {
            return Err(GridError::InvalidUndoGroup(
                "no active undo group to end".to_string(),
            ));
        };
        if frame.cmds.is_empty() {
            return Ok(false);
        }
        if let Some(lbl) = label_override {
            if !lbl.trim().is_empty() {
                frame.label = lbl.to_string();
            }
        }
        let grouped: Box<dyn Command> = if frame.cmds.len() == 1 {
            if let Some(single) = frame.cmds.pop() {
                single
            } else {
                Box::new(BatchCommand::new(frame.label, frame.cmds))
            }
        } else {
            Box::new(BatchCommand::new(frame.label, frame.cmds))
        };
        if let Some(parent) = self.active_groups.last_mut() {
            parent.cmds.push(grouped);
        } else {
            self.redo_stack.clear();
            self.undo_stack.push(grouped);
            self.recorder.on_group_committed(frame.rec_checkpoint);
        }
        Ok(true)
    }

    pub fn cancel_group(&mut self, wb: &mut Workbook) -> Result<usize, GridError> {
        let Some(mut frame) = self.active_groups.pop() else {
            return Err(GridError::InvalidUndoGroup(
                "no active undo group to cancel".to_string(),
            ));
        };
        let count = frame.cmds.len();
        wb.with_protection_bypass(|wb| -> Result<(), GridError> {
            for cmd in frame.cmds.iter_mut().rev() {
                cmd.undo(wb)?;
            }
            Ok(())
        })?;
        self.recorder.on_group_cancelled(frame.rec_checkpoint);
        Ok(count)
    }

    pub fn execute(
        &mut self,
        mut cmd: Box<dyn Command>,
        wb: &mut Workbook,
    ) -> Result<(), GridError> {
        cmd.execute(wb)?;
        let actions = if self.recorder.is_recording() {
            cmd.describe_macro(wb)
        } else {
            Vec::new()
        };
        let in_group = !self.active_groups.is_empty();
        if let Some(group) = self.active_groups.last_mut() {
            group.cmds.push(cmd);
        } else {
            self.redo_stack.clear();
            self.undo_stack.push(cmd);
        }
        self.recorder.on_execute(actions, in_group);
        Ok(())
    }

    pub fn undo(&mut self, wb: &mut Workbook) -> Result<bool, GridError> {
        if self.is_in_group() {
            return Err(GridError::InvalidUndoGroup(
                "cannot undo while an undo group is active".to_string(),
            ));
        }
        let Some(mut cmd) = self.undo_stack.pop() else {
            return Ok(false);
        };
        let res = if cmd.is_protection_command() {
            wb.with_protection_bypass(|wb| cmd.undo(wb))
        } else {
            cmd.undo(wb)
        };
        if let Err(err) = res {
            self.undo_stack.push(cmd);
            return Err(err);
        }
        self.redo_stack.push(cmd);
        self.recorder.on_undo(self.undo_stack.len());
        Ok(true)
    }

    pub fn redo(&mut self, wb: &mut Workbook) -> Result<bool, GridError> {
        if self.is_in_group() {
            return Err(GridError::InvalidUndoGroup(
                "cannot redo while an undo group is active".to_string(),
            ));
        }
        let Some(mut cmd) = self.redo_stack.pop() else {
            return Ok(false);
        };
        let res = if cmd.is_protection_command() {
            wb.with_protection_bypass(|wb| cmd.execute(wb))
        } else {
            cmd.execute(wb)
        };
        if let Err(err) = res {
            self.redo_stack.push(cmd);
            return Err(err);
        }
        let actions = if self.recorder.is_recording() {
            cmd.describe_macro(wb)
        } else {
            Vec::new()
        };
        self.undo_stack.push(cmd);
        self.recorder.on_redo(actions);
        Ok(true)
    }

    pub fn can_undo(&self) -> bool {
        !self.undo_stack.is_empty()
    }

    pub fn can_redo(&self) -> bool {
        !self.redo_stack.is_empty()
    }

    pub fn undo_len(&self) -> usize {
        self.undo_stack.len()
    }

    pub fn redo_len(&self) -> usize {
        self.redo_stack.len()
    }

    pub fn clear_undo_redo(&mut self) {
        self.undo_stack.clear();
        self.redo_stack.clear();
        self.recorder.on_clear_history();
    }
}

// ============================================================================
// Phase 5 Task 1: Excel Table Commands
// ============================================================================

type CellBackupChange = (String, CellCoord, Option<CellRecord>, Option<CellRecord>);

fn set_cell_text_recorded(
    wb: &mut Workbook,
    sheet: &str,
    coord: CellCoord,
    raw: &str,
    changes: &mut Vec<CellBackupChange>,
) -> Result<(), GridError> {
    let canonical = wb.sheet(sheet)?.name().to_string();
    let old_rec = wb.sheet(&canonical)?.get_record(coord).cloned();
    let style_id = old_rec.as_ref().map_or(0, |r| r.style_id);
    let next_rec = wb.parse_input_preserving_style(raw, style_id);
    wb.sheet_mut(&canonical)?
        .set_record(coord, next_rec.clone());
    wb.mark_cell_dirty(&canonical, coord);
    record_cell_change(changes, &canonical, coord, old_rec, next_rec);
    Ok(())
}

fn clear_cell_recorded(
    wb: &mut Workbook,
    sheet: &str,
    coord: CellCoord,
    changes: &mut Vec<CellBackupChange>,
) -> Result<(), GridError> {
    let canonical = wb.sheet(sheet)?.name().to_string();
    let old_rec = wb.sheet(&canonical)?.get_record(coord).cloned();
    let style_id = old_rec.as_ref().map_or(0, |r| r.style_id);
    let next_rec = (style_id != 0).then(|| CellRecord::empty_with_style(style_id));
    wb.sheet_mut(&canonical)?
        .set_record(coord, next_rec.clone());
    wb.mark_cell_dirty(&canonical, coord);
    record_cell_change(changes, &canonical, coord, old_rec, next_rec);
    Ok(())
}

fn record_cell_change(
    changes: &mut Vec<CellBackupChange>,
    sheet: &str,
    coord: CellCoord,
    old_rec: Option<CellRecord>,
    next_rec: Option<CellRecord>,
) {
    if let Some(existing) = changes
        .iter_mut()
        .find(|(s, c, _, _)| s.eq_ignore_ascii_case(sheet) && *c == coord)
    {
        existing.3 = next_rec;
    } else {
        changes.push((sheet.to_string(), coord, old_rec, next_rec));
    }
}

fn replay_cell_changes(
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

fn normalize_formula_text(raw: &str) -> String {
    let trimmed = raw.trim();
    if trimmed.starts_with('=') {
        trimmed.to_string()
    } else {
        format!("={trimmed}")
    }
}

/// Creates a new Excel Table (`Ctrl+T`) on a worksheet with header disambiguation and overlap checks.
#[derive(Debug, Clone)]
pub struct CreateTableCommand {
    sheet: String,
    start: CellCoord,
    end: CellCoord,
    name: Option<String>,
    has_headers: bool,
    style_name: Option<String>,
    created_table: Option<ExcelTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl CreateTableCommand {
    pub fn new(
        sheet: impl Into<String>,
        start: CellCoord,
        end: CellCoord,
        name: Option<String>,
        has_headers: bool,
        style_name: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            start,
            end,
            name,
            has_headers,
            style_name,
            created_table: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn table_name(&self) -> Option<&str> {
        self.created_table.as_ref().map(|t| t.name.as_str())
    }
}

fn ensure_no_sheet_autofilter_overlap(
    ws: &Worksheet,
    tl: CellCoord,
    br: CellCoord,
) -> Result<(), GridError> {
    if let Some(af) = ws.auto_filter() {
        if ranges_overlap((tl, br), af.range) {
            return Err(GridError::InvalidAutoFilterRange(
                "table range overlaps an active sheet AutoFilter".to_string(),
            ));
        }
    }
    Ok(())
}

fn sync_table_filter_visibility(
    wb: &mut Workbook,
    canonical: &str,
    range_a: (CellCoord, CellCoord),
    range_b: (CellCoord, CellCoord),
) -> Result<(), GridError> {
    let mut dirty_rows = wb.recompute_sheet_filter_hidden_rows(canonical)?;
    let r0 = range_a.0.row.min(range_b.0.row);
    let raw_r1 = range_a.1.row.max(range_b.1.row);
    let r1 = if raw_r1 == MAX_ROWS - 1 {
        wb.sheet(canonical)?
            .used_range()
            .map_or(r0.saturating_sub(1), |(_, (ur1, _))| ur1.min(raw_r1))
    } else {
        raw_r1
    };
    if r1 >= r0 {
        dirty_rows.extend(r0..=r1);
        dirty_rows.sort_unstable();
        dirty_rows.dedup();
    }
    if !dirty_rows.is_empty() {
        wb.mark_row_visibility_dirty(canonical, &dirty_rows);
    }
    Ok(())
}

impl Command for CreateTableCommand {
    fn label(&self) -> &str {
        "Create Table"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            replay_cell_changes(wb, &self.cell_changes, true)?;
            if let Some(tbl) = &self.created_table {
                wb.sheet_mut(&canonical)?.tables_mut().push(tbl.clone());
                wb.formula_state_mut().mark_table_dirty(&tbl.name);
                wb.mark_formulas_in_rect_dirty(&canonical, tbl.range.0, tbl.range.1);
            }
            return Ok(());
        }

        let (tl, br) =
            Workbook::normalize_table_creation_bounds(self.start, self.end, self.has_headers)?;
        let ws = wb.sheet(&canonical)?;
        ws.validate_table_bounds(tl, br, None)?;
        ensure_no_sheet_autofilter_overlap(ws, tl, br)?;
        pivot_sparklines::ensure_no_pivot_overlap(wb, &canonical, tl, br)?;

        let table_name = match self
            .name
            .as_deref()
            .map(str::trim)
            .filter(|s| !s.is_empty())
        {
            Some(n) => {
                validate_table_name(n)?;
                if wb.table_name_exists(n, None) {
                    return Err(GridError::DuplicateTable(n.to_string()));
                }
                n.to_string()
            }
            None => wb.next_default_table_name(),
        };

        let id = wb.next_table_id();
        let (columns, header_updates) =
            wb.build_table_columns_from_sheet(&canonical, tl, br, self.has_headers)?;

        let mut changes = Vec::new();
        for (coord, text) in header_updates {
            set_cell_text_recorded(wb, &canonical, coord, &text, &mut changes)?;
        }

        let style = self
            .style_name
            .as_deref()
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .unwrap_or("TableStyleMedium2")
            .to_string();

        let table = ExcelTable {
            id,
            name: table_name.clone(),
            display_name: table_name.clone(),
            range: (tl, br),
            header_row_count: if self.has_headers { 1 } else { 0 },
            totals_row_count: 0,
            show_first_column: false,
            show_last_column: false,
            show_row_stripes: true,
            show_column_stripes: false,
            style_name: style,
            columns,
            auto_filter: if self.has_headers {
                Some(AutoFilterState::new(tl, br))
            } else {
                None
            },
        };

        wb.sheet_mut(&canonical)?.tables_mut().push(table.clone());
        wb.formula_state_mut().mark_table_dirty(&table.name);
        wb.mark_formulas_in_rect_dirty(&canonical, tl, br);
        self.created_table = Some(table);
        self.cell_changes = changes;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some(tbl) = &self.created_table {
            wb.sheet_mut(&canonical)?
                .tables_mut()
                .retain(|t| t.id != tbl.id);
            wb.formula_state_mut().mark_table_dirty(&tbl.name);
            wb.mark_formulas_in_rect_dirty(&canonical, tbl.range.0, tbl.range.1);
        }
        replay_cell_changes(wb, &self.cell_changes, false)?;
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let (tl, br, tname, has_headers, style_name) = if let Some(ref tbl) = self.created_table {
            (
                tbl.range.0,
                tbl.range.1,
                tbl.name.clone(),
                tbl.header_row_count > 0,
                tbl.style_name.clone(),
            )
        } else {
            let tl = CellCoord {
                row: self.start.row.min(self.end.row),
                col: self.start.col.min(self.end.col),
            };
            let br = CellCoord {
                row: self.start.row.max(self.end.row),
                col: self.start.col.max(self.end.col),
            };
            (
                tl,
                br,
                self.name.clone().unwrap_or_else(|| "Table1".to_string()),
                self.has_headers,
                self.style_name
                    .clone()
                    .unwrap_or_else(|| "TableStyleMedium2".to_string()),
            )
        };
        let target = format!("{}:{}", tl.to_a1(), br.to_a1());
        vec![MacroAction::new(
            MacroActionKind::CreateTable {
                sheet: canonical.clone(),
                name: tname.clone(),
                tl,
                br,
                has_headers,
                style_name,
            },
            Some(canonical),
            Some(tname.clone()),
            format!("Create Table '{tname}' ({target})"),
        )]
    }
}

/// Converts an Excel Table back to a normal cell range while preserving all cell values & styles.
#[derive(Debug, Clone)]
pub struct DeleteTableCommand {
    sheet: String,
    table_name: String,
    removed: Option<(usize, ExcelTable)>,
    prev_filter_hidden: Option<HashSet<u32>>,
    next_filter_hidden: Option<HashSet<u32>>,
    rewritten_formulas: Vec<(String, CellCoord, String)>,
    rewritten_defined_names: Vec<DefinedName>,
}

impl DeleteTableCommand {
    pub fn new(sheet: impl Into<String>, table_name: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            table_name: table_name.into(),
            removed: None,
            prev_filter_hidden: None,
            next_filter_hidden: None,
            rewritten_formulas: Vec::new(),
            rewritten_defined_names: Vec::new(),
        }
    }
}

impl Command for DeleteTableCommand {
    fn label(&self) -> &str {
        "Convert Table to Range"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.prev_filter_hidden.is_none() {
            self.prev_filter_hidden = Some(wb.sheet(&canonical)?.filter_hidden_rows().clone());
        }
        let pos = wb
            .sheet(&canonical)?
            .tables()
            .iter()
            .position(|t| t.name.eq_ignore_ascii_case(&self.table_name))
            .ok_or_else(|| GridError::TableNotFound(self.table_name.clone()))?;
        let tbl_snapshot = wb.sheet(&canonical)?.tables()[pos].clone();

        // P59-T07C & P60-T06B/6C: Mirror Excel 16 `ListObject.Unlist()` — convert every
        // structured and bare table reference targeting `tbl_snapshot` across all sheets AND all
        // `DefinedName`s into explicit absolute A1 cell/range references before removing the table.
        let allow_bare = !wb.has_unresolved_name_slot(&tbl_snapshot.name);
        let cell_opts = crate::formula::parser::UnlistTableOptions {
            allow_bare_table_ref: allow_bare,
            force_sheet_prefix: false,
        };
        let dn_opts = crate::formula::parser::UnlistTableOptions {
            allow_bare_table_ref: allow_bare,
            force_sheet_prefix: true,
        };
        let mut updates: Vec<(String, CellCoord, String, String)> = Vec::new();
        for ws in wb.sheets() {
            let sname = ws.name().to_string();
            for (coord, rec) in ws.iter_non_empty() {
                if let Some(ref f_str) = rec.formula {
                    if let Some(rewritten) = crate::formula::parser::unlist_table_refs_in_formula(
                        f_str,
                        &sname,
                        Some(coord),
                        &canonical,
                        &tbl_snapshot,
                        wb,
                        cell_opts,
                    ) {
                        if rewritten != *f_str {
                            updates.push((sname.clone(), coord, f_str.clone(), rewritten));
                        }
                    }
                }
            }
        }
        self.rewritten_formulas.clear();
        for (sname, coord, old_f, new_f) in updates {
            let _ = wb.set_cell_input_direct(&sname, coord.row, coord.col, &new_f)?;
            self.rewritten_formulas.push((sname, coord, old_f));
        }

        let mut dn_updates: Vec<(DefinedName, DefinedName)> = Vec::new();
        for dn in wb.defined_names() {
            let eff_sheet = dn.scope.as_deref().unwrap_or(&canonical);
            let has_eq = dn.formula_or_ref.starts_with('=');
            let with_eq = if has_eq {
                dn.formula_or_ref.clone()
            } else {
                format!("={}", dn.formula_or_ref)
            };
            if let Some(rewritten) = crate::formula::parser::unlist_table_refs_in_formula(
                &with_eq,
                eff_sheet,
                None,
                &canonical,
                &tbl_snapshot,
                wb,
                dn_opts,
            ) {
                let final_ref = if has_eq {
                    rewritten
                } else {
                    rewritten
                        .strip_prefix('=')
                        .unwrap_or(&rewritten)
                        .to_string()
                };
                if final_ref != dn.formula_or_ref {
                    let mut next_dn = dn.clone();
                    next_dn.formula_or_ref = final_ref;
                    dn_updates.push((dn.clone(), next_dn));
                }
            }
        }
        self.rewritten_defined_names.clear();
        for (old_dn, next_dn) in dn_updates {
            let _ = wb.set_defined_name_direct(next_dn)?;
            self.rewritten_defined_names.push(old_dn);
        }

        let tbl = wb.sheet_mut(&canonical)?.tables_mut().remove(pos);
        wb.formula_state_mut().mark_table_dirty(&tbl.name);
        wb.mark_formulas_in_rect_dirty(&canonical, tbl.range.0, tbl.range.1);
        let _ = wb.recompute_sheet_filter_hidden_rows(&canonical)?;
        self.next_filter_hidden = Some(wb.sheet(&canonical)?.filter_hidden_rows().clone());
        self.removed = Some((pos, tbl));
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let Some((pos, tbl)) = self.removed.take() {
            let mut changed_rows: Vec<u32> = Vec::new();
            {
                let ws = wb.sheet_mut(&canonical)?;
                let idx = pos.min(ws.tables().len());
                ws.tables_mut().insert(idx, tbl.clone());
                if let Some(ref prev_fh) = self.prev_filter_hidden {
                    let old_fh = ws.filter_hidden_rows().clone();
                    changed_rows = old_fh.symmetric_difference(prev_fh).copied().collect();
                    changed_rows.sort_unstable();
                    let manual = ws.manual_hidden_rows().clone();
                    ws.restore_hidden_row_sets(manual, prev_fh.clone());
                }
            }
            for (sname, coord, old_f) in self.rewritten_formulas.drain(..) {
                let _ = wb.set_cell_input_direct(&sname, coord.row, coord.col, &old_f)?;
            }
            for old_dn in self.rewritten_defined_names.drain(..) {
                wb.restore_defined_name_direct(old_dn);
            }
            if !changed_rows.is_empty() {
                wb.mark_row_visibility_dirty(&canonical, &changed_rows);
            }
            wb.formula_state_mut().mark_table_dirty(&tbl.name);
            wb.mark_formulas_in_rect_dirty(&canonical, tbl.range.0, tbl.range.1);
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let name = self
            .removed
            .as_ref()
            .map_or_else(|| self.table_name.clone(), |(_, t)| t.name.clone());
        vec![MacroAction::new(
            MacroActionKind::DeleteTable {
                sheet: canonical.clone(),
                name: name.clone(),
            },
            Some(canonical),
            Some(name.clone()),
            format!("Delete Table '{name}'"),
        )]
    }
}

/// Updates properties of an Excel Table (name, style, totals/headers rows, stripe flags).
#[derive(Debug, Clone)]
pub struct UpdateTableCommand {
    sheet: String,
    table_name: String,
    pub new_name: Option<String>,
    pub style_name: Option<String>,
    pub show_totals: Option<bool>,
    pub show_headers: Option<bool>,
    pub show_first_column: Option<bool>,
    pub show_last_column: Option<bool>,
    pub show_row_stripes: Option<bool>,
    pub show_column_stripes: Option<bool>,
    prev_table: Option<ExcelTable>,
    next_table: Option<ExcelTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl UpdateTableCommand {
    pub fn new(sheet: impl Into<String>, table_name: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            table_name: table_name.into(),
            new_name: None,
            style_name: None,
            show_totals: None,
            show_headers: None,
            show_first_column: None,
            show_last_column: None,
            show_row_stripes: None,
            show_column_stripes: None,
            prev_table: None,
            next_table: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn show_totals(
        sheet: impl Into<String>,
        table_name: impl Into<String>,
        enabled: bool,
    ) -> Self {
        let mut cmd = Self::new(sheet, table_name);
        cmd.show_totals = Some(enabled);
        cmd
    }

    pub fn resulting_table_name(&self) -> &str {
        self.next_table
            .as_ref()
            .map_or(self.table_name.as_str(), |t| t.name.as_str())
    }
}

impl Command for UpdateTableCommand {
    fn label(&self) -> &str {
        "Update Table"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            replay_cell_changes(wb, &self.cell_changes, true)?;
            if let (Some(prev_t), Some(next_t)) = (&self.prev_table, &self.next_table) {
                let ws = wb.sheet_mut(&canonical)?;
                if let Some(slot) = ws.tables_mut().iter_mut().find(|t| t.id == prev_t.id) {
                    *slot = next_t.clone();
                }
                wb.formula_state_mut().mark_table_dirty(&prev_t.name);
                wb.formula_state_mut().mark_table_dirty(&next_t.name);
                wb.mark_formulas_in_rect_dirty(&canonical, next_t.range.0, next_t.range.1);
                sync_table_filter_visibility(wb, &canonical, prev_t.range, next_t.range)?;
            } else {
                let _ = wb.recompute_sheet_filter_hidden_rows(&canonical)?;
            }
            return Ok(());
        }

        let (t_idx, mut tbl) = {
            let ws = wb.sheet(&canonical)?;
            let idx = ws
                .tables()
                .iter()
                .position(|t| t.name.eq_ignore_ascii_case(&self.table_name))
                .ok_or_else(|| GridError::TableNotFound(self.table_name.clone()))?;
            (idx, ws.tables()[idx].clone())
        };
        let prev_tbl = tbl.clone();
        let mut changes: Vec<CellBackupChange> = Vec::new();
        let mut formula_rename: Option<(String, String)> = None;

        if let Some(ref raw_new_name) = self.new_name {
            let trimmed = raw_new_name.trim();
            validate_table_name(trimmed)?;
            if wb.table_name_exists(trimmed, Some(tbl.id)) {
                return Err(GridError::DuplicateTable(trimmed.to_string()));
            }
            if trimmed != tbl.name {
                let old_name = tbl.name.clone();
                tbl.name = trimmed.to_string();
                tbl.display_name = trimmed.to_string();
                if !old_name.eq_ignore_ascii_case(trimmed) {
                    formula_rename = Some((old_name, trimmed.to_string()));
                }
            }
        }

        if let Some(ref st) = self.style_name {
            let trimmed = st.trim();
            if !trimmed.is_empty() {
                tbl.style_name = trimmed.to_string();
            }
        }
        if let Some(v) = self.show_first_column {
            tbl.show_first_column = v;
        }
        if let Some(v) = self.show_last_column {
            tbl.show_last_column = v;
        }
        if let Some(v) = self.show_row_stripes {
            tbl.show_row_stripes = v;
        }
        if let Some(v) = self.show_column_stripes {
            tbl.show_column_stripes = v;
        }

        if let Some(want_headers) = self.show_headers {
            let has_headers = tbl.header_row_count > 0;
            if want_headers && !has_headers {
                if tbl.range.0.row == 0 {
                    return Err(GridError::InvalidTableRange(
                        "cannot insert header row above row 1".to_string(),
                    ));
                }
                let new_hr = tbl.range.0.row - 1;
                let new_tl = CellCoord {
                    row: new_hr,
                    col: tbl.range.0.col,
                };
                let ws = wb.sheet(&canonical)?;
                ws.validate_table_bounds(new_tl, tbl.range.1, Some(tbl.id))?;
                ensure_no_sheet_autofilter_overlap(ws, new_tl, tbl.range.1)?;
                tbl.range.0 = new_tl;
                tbl.header_row_count = 1;
                tbl.auto_filter = tbl
                    .default_filter_range()
                    .map(|(a, b)| AutoFilterState::new(a, b));
                for (i, col) in tbl.columns.iter().enumerate() {
                    let coord = CellCoord {
                        row: new_hr,
                        col: tbl.range.0.col + i as u16,
                    };
                    set_cell_text_recorded(wb, &canonical, coord, &col.name, &mut changes)?;
                }
            } else if !want_headers && has_headers {
                let min_remaining = tbl.totals_row_count as u32 + 1;
                if tbl.range.1.row < tbl.range.0.row + min_remaining {
                    return Err(GridError::InvalidTableRange(
                        "cannot remove header row from table with no data row".to_string(),
                    ));
                }
                let old_hr = tbl.range.0.row;
                for c in tbl.range.0.col..=tbl.range.1.col {
                    clear_cell_recorded(
                        wb,
                        &canonical,
                        CellCoord {
                            row: old_hr,
                            col: c,
                        },
                        &mut changes,
                    )?;
                }
                tbl.range.0.row += 1;
                tbl.header_row_count = 0;
                tbl.auto_filter = None;
            }
        }

        if let Some(want_totals) = self.show_totals {
            let has_totals = tbl.totals_row_count > 0;
            if want_totals && !has_totals {
                if tbl.range.1.row + 1 >= MAX_ROWS {
                    return Err(GridError::InvalidTableRange(
                        "cannot insert totals row past worksheet bottom".to_string(),
                    ));
                }
                let new_tr = tbl.range.1.row + 1;
                let new_br = CellCoord {
                    row: new_tr,
                    col: tbl.range.1.col,
                };
                let ws = wb.sheet(&canonical)?;
                ws.validate_table_bounds(tbl.range.0, new_br, Some(tbl.id))?;
                ensure_no_sheet_autofilter_overlap(ws, tbl.range.0, new_br)?;
                let old_tl_col = tbl.range.0.col;
                tbl.range.1 = new_br;
                tbl.totals_row_count = 1;
                tbl.sync_auto_filter_range(old_tl_col);

                let t_name_now = tbl.name.clone();
                let col0 = tbl.range.0.col;
                for (i, col) in tbl.columns.iter_mut().enumerate() {
                    let coord = CellCoord {
                        row: new_tr,
                        col: col0 + i as u16,
                    };
                    if let Some(code) = col.totals_calculation.subtotal_code() {
                        let formula =
                            Workbook::format_subtotal_formula(&t_name_now, &col.name, code);
                        set_cell_text_recorded(wb, &canonical, coord, &formula, &mut changes)?;
                    } else if col.totals_calculation == TotalsCalculation::Custom {
                        if let Some(ref tf) = col.totals_formula {
                            let formula = normalize_formula_text(tf);
                            set_cell_text_recorded(wb, &canonical, coord, &formula, &mut changes)?;
                        }
                    } else if i == 0 {
                        let existing_empty = wb
                            .sheet(&canonical)?
                            .get_record(coord)
                            .is_none_or(|r| !r.has_content());
                        if existing_empty {
                            let lbl = col
                                .totals_label
                                .clone()
                                .unwrap_or_else(|| "Total".to_string());
                            col.totals_label = Some(lbl.clone());
                            set_cell_text_recorded(wb, &canonical, coord, &lbl, &mut changes)?;
                        }
                    }
                }
            } else if !want_totals && has_totals {
                if tbl.range.1.row <= tbl.range.0.row {
                    return Err(GridError::InvalidTableRange(
                        "cannot shrink table below single row".to_string(),
                    ));
                }
                let old_tr = tbl.range.1.row;
                for c in tbl.range.0.col..=tbl.range.1.col {
                    clear_cell_recorded(
                        wb,
                        &canonical,
                        CellCoord {
                            row: old_tr,
                            col: c,
                        },
                        &mut changes,
                    )?;
                }
                let old_tl_col = tbl.range.0.col;
                tbl.range.1.row -= 1;
                tbl.totals_row_count = 0;
                tbl.sync_auto_filter_range(old_tl_col);
            }
        }

        wb.sheet_mut(&canonical)?.tables_mut()[t_idx] = tbl.clone();

        if let Some((old_name, new_name)) = formula_rename {
            let mut captured = Vec::new();
            {
                let mut cap_opt = Some(&mut captured);
                wb.rewrite_formulas_for_table_rename(&old_name, &new_name, &mut cap_opt);
            }
            for (s_name, coord, old_rec) in captured {
                let next_rec = wb.sheet(&s_name)?.get_record(coord).cloned();
                record_cell_change(&mut changes, &s_name, coord, old_rec, next_rec);
            }
            // Refresh tbl after column formula rewrites inside workbook
            if let Some(updated_tbl) = wb.sheet(&canonical)?.table_by_name(&new_name).cloned() {
                tbl = updated_tbl;
            }
        }

        wb.formula_state_mut().mark_table_dirty(&prev_tbl.name);
        wb.formula_state_mut().mark_table_dirty(&tbl.name);
        wb.mark_formulas_in_rect_dirty(&canonical, prev_tbl.range.0, prev_tbl.range.1);
        wb.mark_formulas_in_rect_dirty(&canonical, tbl.range.0, tbl.range.1);
        sync_table_filter_visibility(wb, &canonical, prev_tbl.range, tbl.range)?;

        self.prev_table = Some(prev_tbl);
        self.next_table = Some(tbl);
        self.cell_changes = changes;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let (Some(prev_t), Some(next_t)) = (&self.prev_table, &self.next_table) {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(slot) = ws.tables_mut().iter_mut().find(|t| t.id == prev_t.id) {
                *slot = prev_t.clone();
            }
            wb.formula_state_mut().mark_table_dirty(&next_t.name);
            wb.formula_state_mut().mark_table_dirty(&prev_t.name);
            wb.mark_formulas_in_rect_dirty(&canonical, next_t.range.0, next_t.range.1);
            wb.mark_formulas_in_rect_dirty(&canonical, prev_t.range.0, prev_t.range.1);
            replay_cell_changes(wb, &self.cell_changes, false)?;
            sync_table_filter_visibility(wb, &canonical, next_t.range, prev_t.range)?;
        } else {
            replay_cell_changes(wb, &self.cell_changes, false)?;
            let _ = wb.recompute_sheet_filter_hidden_rows(&canonical)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let orig_name = self
            .prev_table
            .as_ref()
            .map_or_else(|| self.table_name.clone(), |t| t.name.clone());
        vec![MacroAction::new(
            MacroActionKind::UpdateTable {
                sheet: canonical.clone(),
                name: orig_name.clone(),
                new_name: self.new_name.clone(),
                style_name: self.style_name.clone(),
                show_totals: self.show_totals,
                show_headers: self.show_headers,
                show_first_column: self.show_first_column,
                show_last_column: self.show_last_column,
                show_row_stripes: self.show_row_stripes,
                show_column_stripes: self.show_column_stripes,
            },
            Some(canonical),
            Some(orig_name.clone()),
            format!("Update Table '{orig_name}'"),
        )]
    }
}

/// Resizes an Excel Table's range with overlap/merge checks and calculated-column fill.
#[derive(Debug, Clone)]
pub struct ResizeTableCommand {
    sheet: String,
    table_name: String,
    new_start: CellCoord,
    new_end: CellCoord,
    prev_table: Option<ExcelTable>,
    next_table: Option<ExcelTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl ResizeTableCommand {
    pub fn new(
        sheet: impl Into<String>,
        table_name: impl Into<String>,
        new_start: CellCoord,
        new_end: CellCoord,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            table_name: table_name.into(),
            new_start,
            new_end,
            prev_table: None,
            next_table: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for ResizeTableCommand {
    fn label(&self) -> &str {
        "Resize Table"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            replay_cell_changes(wb, &self.cell_changes, true)?;
            if let Some(next_t) = &self.next_table {
                let ws = wb.sheet_mut(&canonical)?;
                if let Some(slot) = ws.tables_mut().iter_mut().find(|t| t.id == next_t.id) {
                    *slot = next_t.clone();
                }
                wb.formula_state_mut().mark_table_dirty(&next_t.name);
                wb.mark_formulas_in_rect_dirty(&canonical, next_t.range.0, next_t.range.1);
            }
            if let Some(prev_t) = &self.prev_table {
                wb.formula_state_mut().mark_table_dirty(&prev_t.name);
                wb.mark_formulas_in_rect_dirty(&canonical, prev_t.range.0, prev_t.range.1);
            }
            match (&self.prev_table, &self.next_table) {
                (Some(prev_t), Some(next_t)) => {
                    sync_table_filter_visibility(wb, &canonical, prev_t.range, next_t.range)?;
                }
                _ => {
                    let _ = wb.recompute_sheet_filter_hidden_rows(&canonical)?;
                }
            }
            return Ok(());
        }

        let tl = CellCoord {
            row: self.new_start.row.min(self.new_end.row),
            col: self.new_start.col.min(self.new_end.col),
        };
        let br = CellCoord {
            row: self.new_start.row.max(self.new_end.row),
            col: self.new_start.col.max(self.new_end.col),
        };

        let (t_idx, prev_tbl) = {
            let ws = wb.sheet(&canonical)?;
            let idx = ws
                .tables()
                .iter()
                .position(|t| t.name.eq_ignore_ascii_case(&self.table_name))
                .ok_or_else(|| GridError::TableNotFound(self.table_name.clone()))?;
            (idx, ws.tables()[idx].clone())
        };

        let min_rows = (prev_tbl.header_row_count as u32 + prev_tbl.totals_row_count as u32).max(1);
        if br.row - tl.row + 1 < min_rows {
            return Err(GridError::InvalidTableRange(
                "table range too small for header/totals rows".to_string(),
            ));
        }

        {
            let ws = wb.sheet(&canonical)?;
            ws.validate_table_bounds(tl, br, Some(prev_tbl.id))?;
            ensure_no_sheet_autofilter_overlap(ws, tl, br)?;
            pivot_sparklines::ensure_no_pivot_overlap(wb, &canonical, tl, br)?;
        }

        let mut next_tbl = prev_tbl.clone();
        next_tbl.range = (tl, br);
        next_tbl.sync_auto_filter_range(prev_tbl.range.0.col);

        let col_count = (br.col - tl.col + 1) as usize;
        let has_headers = next_tbl.header_row_count > 0;
        let mut raw_names = Vec::with_capacity(col_count);
        let mut old_meta_by_pos: Vec<Option<TableColumn>> = Vec::with_capacity(col_count);

        for i in 0..col_count {
            let abs_col = tl.col + i as u16;
            if abs_col >= prev_tbl.range.0.col && abs_col <= prev_tbl.range.1.col {
                let old_i = (abs_col - prev_tbl.range.0.col) as usize;
                let existing = prev_tbl.columns[old_i].clone();
                raw_names.push(existing.name.clone());
                old_meta_by_pos.push(Some(existing));
            } else {
                let raw = if has_headers {
                    wb.get_cell_display(&canonical, tl.row, abs_col)
                        .unwrap_or_default()
                } else {
                    String::new()
                };
                raw_names.push(raw);
                old_meta_by_pos.push(None);
            }
        }

        let disambiguated = disambiguate_header_names(&raw_names);
        let mut next_id = prev_tbl.columns.iter().map(|c| c.id).max().unwrap_or(0) + 1;
        let mut new_cols = Vec::with_capacity(col_count);
        let mut changes: Vec<CellBackupChange> = Vec::new();

        for (i, name) in disambiguated.into_iter().enumerate() {
            let abs_col = tl.col + i as u16;
            let col_obj = if let Some(mut existing) = old_meta_by_pos[i].take() {
                existing.name = name.clone();
                existing
            } else {
                let id = next_id;
                next_id += 1;
                TableColumn::new(id, name.clone())
            };
            if has_headers {
                let cur_disp = wb
                    .get_cell_display(&canonical, tl.row, abs_col)
                    .unwrap_or_default();
                if cur_disp != col_obj.name {
                    set_cell_text_recorded(
                        wb,
                        &canonical,
                        CellCoord {
                            row: tl.row,
                            col: abs_col,
                        },
                        &col_obj.name,
                        &mut changes,
                    )?;
                }
            }
            new_cols.push(col_obj);
        }
        next_tbl.columns = new_cols;

        // Propagate calculated column formulas to any newly covered data rows
        if let Some((d0, d1)) = next_tbl.data_row_range() {
            for (i, col_obj) in next_tbl.columns.iter().enumerate() {
                if let Some(ref base_f) = col_obj.calculated_column_formula {
                    let abs_col = tl.col + i as u16;
                    for r in d0..=d1 {
                        let c = CellCoord {
                            row: r,
                            col: abs_col,
                        };
                        let empty = wb
                            .sheet(&canonical)?
                            .get_record(c)
                            .is_none_or(|rec| !rec.has_content());
                        if empty {
                            let shifted = shift_formula(base_f, r as i32 - d0 as i32, 0);
                            set_cell_text_recorded(wb, &canonical, c, &shifted, &mut changes)?;
                        }
                    }
                }
            }
        }

        wb.sheet_mut(&canonical)?.tables_mut()[t_idx] = next_tbl.clone();
        wb.formula_state_mut().mark_table_dirty(&next_tbl.name);
        wb.mark_formulas_in_rect_dirty(&canonical, prev_tbl.range.0, prev_tbl.range.1);
        wb.mark_formulas_in_rect_dirty(&canonical, next_tbl.range.0, next_tbl.range.1);
        sync_table_filter_visibility(wb, &canonical, prev_tbl.range, next_tbl.range)?;

        self.prev_table = Some(prev_tbl);
        self.next_table = Some(next_tbl);
        self.cell_changes = changes;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let (Some(prev_t), Some(next_t)) = (&self.prev_table, &self.next_table) {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(slot) = ws.tables_mut().iter_mut().find(|t| t.id == prev_t.id) {
                *slot = prev_t.clone();
            }
            wb.formula_state_mut().mark_table_dirty(&prev_t.name);
            wb.mark_formulas_in_rect_dirty(&canonical, next_t.range.0, next_t.range.1);
            wb.mark_formulas_in_rect_dirty(&canonical, prev_t.range.0, prev_t.range.1);
            replay_cell_changes(wb, &self.cell_changes, false)?;
            sync_table_filter_visibility(wb, &canonical, next_t.range, prev_t.range)?;
        } else {
            replay_cell_changes(wb, &self.cell_changes, false)?;
            let _ = wb.recompute_sheet_filter_hidden_rows(&canonical)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let (tl, br, name) = if let Some(ref nt) = self.next_table {
            (nt.range.0, nt.range.1, nt.name.clone())
        } else {
            (
                CellCoord {
                    row: self.new_start.row.min(self.new_end.row),
                    col: self.new_start.col.min(self.new_end.col),
                },
                CellCoord {
                    row: self.new_start.row.max(self.new_end.row),
                    col: self.new_start.col.max(self.new_end.col),
                },
                self.table_name.clone(),
            )
        };
        let rng = format!("{}:{}", tl.to_a1(), br.to_a1());
        vec![MacroAction::new(
            MacroActionKind::ResizeTable {
                sheet: canonical.clone(),
                name: name.clone(),
                tl,
                br,
            },
            Some(canonical),
            Some(name.clone()),
            format!("Resize Table '{name}' to {rng}"),
        )]
    }
}

#[derive(Debug, Clone)]
enum ColumnSelector {
    Index(usize),
    Name(String),
}

/// Configures a column's totals calculation (enabling totals row if needed) and writes
/// `=SUBTOTAL(...)` or custom formula with full undo/redo support.
#[derive(Debug, Clone)]
pub struct SetTableColumnTotalCommand {
    sheet: String,
    table_name: String,
    column: ColumnSelector,
    calc: TotalsCalculation,
    custom_formula: Option<String>,
    prev_table: Option<ExcelTable>,
    next_table: Option<ExcelTable>,
    cell_changes: Vec<CellBackupChange>,
    executed_once: bool,
}

impl SetTableColumnTotalCommand {
    pub fn by_name(
        sheet: impl Into<String>,
        table_name: impl Into<String>,
        column_name: impl Into<String>,
        calc: TotalsCalculation,
        custom_formula: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            table_name: table_name.into(),
            column: ColumnSelector::Name(column_name.into()),
            calc,
            custom_formula,
            prev_table: None,
            next_table: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }

    pub fn by_index(
        sheet: impl Into<String>,
        table_name: impl Into<String>,
        column_index: usize,
        calc: TotalsCalculation,
        custom_formula: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            table_name: table_name.into(),
            column: ColumnSelector::Index(column_index),
            calc,
            custom_formula,
            prev_table: None,
            next_table: None,
            cell_changes: Vec::new(),
            executed_once: false,
        }
    }
}

impl Command for SetTableColumnTotalCommand {
    fn label(&self) -> &str {
        "Set Table Column Total"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if self.executed_once {
            replay_cell_changes(wb, &self.cell_changes, true)?;
            if let (Some(prev_t), Some(next_t)) = (&self.prev_table, &self.next_table) {
                let ws = wb.sheet_mut(&canonical)?;
                if let Some(slot) = ws.tables_mut().iter_mut().find(|t| t.id == next_t.id) {
                    *slot = next_t.clone();
                }
                wb.formula_state_mut().mark_table_dirty(&next_t.name);
                sync_table_filter_visibility(wb, &canonical, prev_t.range, next_t.range)?;
            }
            return Ok(());
        }

        let (t_idx, mut tbl) = {
            let ws = wb.sheet(&canonical)?;
            let idx = ws
                .tables()
                .iter()
                .position(|t| t.name.eq_ignore_ascii_case(&self.table_name))
                .ok_or_else(|| GridError::TableNotFound(self.table_name.clone()))?;
            (idx, ws.tables()[idx].clone())
        };
        let prev_tbl = tbl.clone();

        let col_idx = match &self.column {
            ColumnSelector::Index(i) => {
                if *i >= tbl.columns.len() {
                    return Err(GridError::TableColumnNotFound {
                        table: tbl.name.clone(),
                        column: i.to_string(),
                    });
                }
                *i
            }
            ColumnSelector::Name(name) => {
                tbl.column_index(name)
                    .ok_or_else(|| GridError::TableColumnNotFound {
                        table: tbl.name.clone(),
                        column: name.clone(),
                    })?
            }
        };

        let mut changes: Vec<CellBackupChange> = Vec::new();
        if tbl.totals_row_count == 0 {
            if tbl.range.1.row + 1 >= MAX_ROWS {
                return Err(GridError::InvalidTableRange(
                    "cannot insert totals row past worksheet bottom".to_string(),
                ));
            }
            let new_tr = tbl.range.1.row + 1;
            let new_br = CellCoord {
                row: new_tr,
                col: tbl.range.1.col,
            };
            {
                let ws = wb.sheet(&canonical)?;
                ws.validate_table_bounds(tbl.range.0, new_br, Some(tbl.id))?;
                ensure_no_sheet_autofilter_overlap(ws, tbl.range.0, new_br)?;
            }
            let old_tl_col = tbl.range.0.col;
            tbl.range.1 = new_br;
            tbl.totals_row_count = 1;
            tbl.sync_auto_filter_range(old_tl_col);

            if col_idx != 0 {
                let c0_coord = CellCoord {
                    row: new_tr,
                    col: tbl.range.0.col,
                };
                let empty0 = wb
                    .sheet(&canonical)?
                    .get_record(c0_coord)
                    .is_none_or(|r| !r.has_content());
                if empty0 {
                    let lbl = tbl.columns[0]
                        .totals_label
                        .clone()
                        .unwrap_or_else(|| "Total".to_string());
                    tbl.columns[0].totals_label = Some(lbl.clone());
                    set_cell_text_recorded(wb, &canonical, c0_coord, &lbl, &mut changes)?;
                }
            }
        }

        let Some(tr) = tbl.totals_row() else {
            return Err(GridError::InvalidTableRange(
                "totals row is not enabled".to_string(),
            ));
        };
        let target_coord = CellCoord {
            row: tr,
            col: tbl.range.0.col + col_idx as u16,
        };
        let t_name = tbl.name.clone();
        let col_meta = &mut tbl.columns[col_idx];
        col_meta.totals_calculation = self.calc;

        if let Some(code) = self.calc.subtotal_code() {
            col_meta.totals_formula = None;
            col_meta.totals_label = None;
            let formula = Workbook::format_subtotal_formula(&t_name, &col_meta.name, code);
            set_cell_text_recorded(wb, &canonical, target_coord, &formula, &mut changes)?;
        } else if self.calc == TotalsCalculation::Custom {
            let raw_f = self.custom_formula.as_deref().unwrap_or("=0");
            let norm = normalize_formula_text(raw_f);
            col_meta.totals_formula = Some(norm.clone());
            col_meta.totals_label = None;
            set_cell_text_recorded(wb, &canonical, target_coord, &norm, &mut changes)?;
        } else {
            col_meta.totals_formula = None;
            col_meta.totals_label = None;
            clear_cell_recorded(wb, &canonical, target_coord, &mut changes)?;
        }

        wb.sheet_mut(&canonical)?.tables_mut()[t_idx] = tbl.clone();
        wb.formula_state_mut().mark_table_dirty(&tbl.name);
        sync_table_filter_visibility(wb, &canonical, prev_tbl.range, tbl.range)?;

        self.prev_table = Some(prev_tbl);
        self.next_table = Some(tbl);
        self.cell_changes = changes;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        if let (Some(prev_t), Some(next_t)) = (&self.prev_table, &self.next_table) {
            let ws = wb.sheet_mut(&canonical)?;
            if let Some(slot) = ws.tables_mut().iter_mut().find(|t| t.id == prev_t.id) {
                *slot = prev_t.clone();
            }
            wb.formula_state_mut().mark_table_dirty(&prev_t.name);
            replay_cell_changes(wb, &self.cell_changes, false)?;
            sync_table_filter_visibility(wb, &canonical, next_t.range, prev_t.range)?;
        } else {
            replay_cell_changes(wb, &self.cell_changes, false)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let col_label = match &self.column {
            ColumnSelector::Name(n) => n.clone(),
            ColumnSelector::Index(i) => self
                .next_table
                .as_ref()
                .and_then(|t| t.columns.get(*i))
                .map_or_else(|| (i + 1).to_string(), |c| c.name.clone()),
        };
        vec![MacroAction::new(
            MacroActionKind::SetTableColumnTotal {
                sheet: canonical.clone(),
                table_name: self.table_name.clone(),
                column: col_label.clone(),
                calc: self.calc.as_str().to_string(),
                custom_formula: self.custom_formula.clone(),
            },
            Some(canonical),
            Some(self.table_name.clone()),
            format!("Set Table '{}' Total ({col_label})", self.table_name),
        )]
    }
}
