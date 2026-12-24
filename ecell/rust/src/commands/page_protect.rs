use std::collections::{BTreeSet, HashSet};

use zeroize::Zeroize;

use super::macro_rec::{MacroAction, MacroActionKind};
use super::{AxisKind, Command};
use crate::grid::{
    AutoFilterState, CellCoord, CustomWorkbookViewSpec, DefinedName, GridError, PageSetupSpec,
    PrintTitlesSpec, ProtectedRange, SheetHiddenSnapshot, SheetProtection, WindowViewMode,
    Workbook, WorkbookProtection,
};

const PRINT_AREA_NAME: &str = "_xlnm.Print_Area";
const PRINT_TITLES_NAME: &str = "_xlnm.Print_Titles";

/// Updates worksheet `PageSetupSpec` with validation and undo/redo support.
#[derive(Debug, Clone)]
pub struct UpdatePageSetupCommand {
    sheet: String,
    next_spec: PageSetupSpec,
    prev_spec: Option<PageSetupSpec>,
}

impl UpdatePageSetupCommand {
    pub fn new(sheet: impl Into<String>, spec: PageSetupSpec) -> Self {
        Self {
            sheet: sheet.into(),
            next_spec: spec,
            prev_spec: None,
        }
    }
}

impl Command for UpdatePageSetupCommand {
    fn label(&self) -> &str {
        "Page Setup"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        self.next_spec.validate()?;
        let ws = wb.sheet_mut(&self.sheet)?;
        let prev = ws.set_page_setup(self.next_spec.clone())?;
        if self.prev_spec.is_none() {
            self.prev_spec = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        if let Some(prev) = &self.prev_spec {
            wb.sheet_mut(&self.sheet)?.set_page_setup(prev.clone())?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::UpdatePageSetup {
                sheet: canonical.clone(),
                spec: Box::new(self.next_spec.clone()),
            },
            Some(canonical),
            None,
            "Update PageSetup",
        )]
    }
}

/// Adds, removes, or toggles a manual row/column page break (`index >= 1`).
#[derive(Debug, Clone)]
pub struct ToggleManualPageBreakCommand {
    sheet: String,
    axis: AxisKind,
    index: u32,
    enabled: Option<bool>,
    prev_enabled: Option<bool>,
    resolved_enabled: Option<bool>,
}

impl ToggleManualPageBreakCommand {
    pub fn row(sheet: impl Into<String>, row: u32, enabled: Option<bool>) -> Self {
        Self {
            sheet: sheet.into(),
            axis: AxisKind::Row,
            index: row,
            enabled,
            prev_enabled: None,
            resolved_enabled: None,
        }
    }

    pub fn col(sheet: impl Into<String>, col: u16, enabled: Option<bool>) -> Self {
        Self {
            sheet: sheet.into(),
            axis: AxisKind::Column,
            index: col as u32,
            enabled,
            prev_enabled: None,
            resolved_enabled: None,
        }
    }
}

impl Command for ToggleManualPageBreakCommand {
    fn label(&self) -> &str {
        "Page Break"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        let ws = wb.sheet_mut(&self.sheet)?;
        let target_enabled = match self.resolved_enabled {
            Some(v) => v,
            None => match self.enabled {
                Some(v) => v,
                None => match self.axis {
                    AxisKind::Row => !ws.manual_row_breaks().contains(&self.index),
                    AxisKind::Column => {
                        let c =
                            u16::try_from(self.index).map_err(|_| GridError::ColOutOfBounds {
                                col: u16::MAX,
                                max: crate::MAX_COLS,
                            })?;
                        !ws.manual_col_breaks().contains(&c)
                    }
                },
            },
        };
        let was_enabled = match self.axis {
            AxisKind::Row => ws.set_manual_row_break(self.index, target_enabled)?,
            AxisKind::Column => {
                let c = u16::try_from(self.index).map_err(|_| GridError::ColOutOfBounds {
                    col: u16::MAX,
                    max: crate::MAX_COLS,
                })?;
                ws.set_manual_col_break(c, target_enabled)?
            }
        };
        if self.prev_enabled.is_none() {
            self.prev_enabled = Some(was_enabled);
            self.resolved_enabled = Some(target_enabled);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        if let Some(prev) = self.prev_enabled {
            let ws = wb.sheet_mut(&self.sheet)?;
            match self.axis {
                AxisKind::Row => {
                    let _ = ws.set_manual_row_break(self.index, prev)?;
                }
                AxisKind::Column => {
                    let c = u16::try_from(self.index).map_err(|_| GridError::ColOutOfBounds {
                        col: u16::MAX,
                        max: crate::MAX_COLS,
                    })?;
                    let _ = ws.set_manual_col_break(c, prev)?;
                }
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
            MacroActionKind::TogglePageBreak {
                sheet: canonical.clone(),
                is_col: matches!(self.axis, AxisKind::Column),
                index: self.index,
                enabled: self.resolved_enabled.or(self.enabled).unwrap_or(true),
            },
            Some(canonical),
            None,
            "Toggle Page Break",
        )]
    }
}

/// Clears all manual row and column page breaks on a worksheet with undo/redo.
#[derive(Debug, Clone)]
pub struct ResetAllPageBreaksCommand {
    sheet: String,
    prev_breaks: Option<(BTreeSet<u32>, BTreeSet<u16>)>,
}

impl ResetAllPageBreaksCommand {
    pub fn new(sheet: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            prev_breaks: None,
        }
    }
}

impl Command for ResetAllPageBreaksCommand {
    fn label(&self) -> &str {
        "Reset All Page Breaks"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        let ws = wb.sheet_mut(&self.sheet)?;
        let prev = ws.reset_all_page_breaks();
        if self.prev_breaks.is_none() {
            self.prev_breaks = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        if let Some((rows, cols)) = &self.prev_breaks {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_manual_row_breaks(rows.clone());
            ws.set_manual_col_breaks(cols.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::ResetPageBreaks {
                sheet: canonical.clone(),
            },
            Some(canonical),
            None,
            "Reset All Page Breaks",
        )]
    }
}

/// Updates worksheet `WindowViewMode`, `show_gridlines`, `show_headings`, and/or `right_to_left` with undo/redo.
#[derive(Debug, Clone)]
pub struct SetWindowViewCommand {
    sheet: String,
    view_mode: Option<WindowViewMode>,
    show_gridlines: Option<bool>,
    show_headings: Option<bool>,
    right_to_left: Option<bool>,
    prev_state: Option<(WindowViewMode, bool, bool, bool)>,
}

impl SetWindowViewCommand {
    pub fn new(
        sheet: impl Into<String>,
        view_mode: Option<WindowViewMode>,
        show_gridlines: Option<bool>,
        show_headings: Option<bool>,
    ) -> Self {
        Self::with_rtl(sheet, view_mode, show_gridlines, show_headings, None)
    }

    pub fn with_rtl(
        sheet: impl Into<String>,
        view_mode: Option<WindowViewMode>,
        show_gridlines: Option<bool>,
        show_headings: Option<bool>,
        right_to_left: Option<bool>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            view_mode,
            show_gridlines,
            show_headings,
            right_to_left,
            prev_state: None,
        }
    }

    pub fn view(sheet: impl Into<String>, mode: WindowViewMode) -> Self {
        Self::new(sheet, Some(mode), None, None)
    }

    pub fn gridlines(sheet: impl Into<String>, show: bool) -> Self {
        Self::new(sheet, None, Some(show), None)
    }

    pub fn headings(sheet: impl Into<String>, show: bool) -> Self {
        Self::new(sheet, None, None, Some(show))
    }

    pub fn rtl(sheet: impl Into<String>, right_to_left: bool) -> Self {
        Self::with_rtl(sheet, None, None, None, Some(right_to_left))
    }
}

impl Command for SetWindowViewCommand {
    fn label(&self) -> &str {
        "Sheet View"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let ws = wb.sheet_mut(&self.sheet)?;
        let prev = (
            ws.window_view(),
            ws.show_gridlines(),
            ws.show_headings(),
            ws.right_to_left(),
        );
        if let Some(v) = self.view_mode {
            ws.set_window_view(v);
        }
        if let Some(g) = self.show_gridlines {
            ws.set_show_gridlines(g);
        }
        if let Some(h) = self.show_headings {
            ws.set_show_headings(h);
        }
        if let Some(rtl) = self.right_to_left {
            ws.set_right_to_left(rtl);
        }
        if self.prev_state.is_none() {
            self.prev_state = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some((v, g, h, rtl)) = self.prev_state {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_window_view(v);
            ws.set_show_gridlines(g);
            ws.set_show_headings(h);
            ws.set_right_to_left(rtl);
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::SetWindowView {
                sheet: canonical.clone(),
                view_mode: self.view_mode.map(|v| v.as_str().to_string()),
                show_gridlines: self.show_gridlines,
                show_headings: self.show_headings,
                right_to_left: self.right_to_left,
            },
            Some(canonical),
            None,
            "Update Sheet View",
        )]
    }
}

#[derive(Debug, Clone)]
struct SheetViewUndoSnapshot {
    sheet_name: String,
    window_view: WindowViewMode,
    show_gridlines: bool,
    show_headings: bool,
    right_to_left: bool,
    freeze_panes: (u32, u16),
    split_panes: (u32, u16),
    split_active_pane: Option<String>,
    hidden_state: Option<SheetHiddenSnapshot>,
    auto_filter: Option<Option<AutoFilterState>>,
    page_setup: Option<PageSetupSpec>,
    manual_row_breaks: Option<BTreeSet<u32>>,
    manual_col_breaks: Option<BTreeSet<u16>>,
}

impl SheetViewUndoSnapshot {
    fn capture(ws: &crate::grid::Worksheet, include_hidden: bool, include_print: bool) -> Self {
        Self {
            sheet_name: ws.name().to_string(),
            window_view: ws.window_view(),
            show_gridlines: ws.show_gridlines(),
            show_headings: ws.show_headings(),
            right_to_left: ws.right_to_left(),
            freeze_panes: ws.freeze_panes(),
            split_panes: ws.split_panes(),
            split_active_pane: ws.split_active_pane().map(ToString::to_string),
            hidden_state: include_hidden.then(|| ws.capture_hidden_snapshot()),
            auto_filter: include_hidden.then(|| ws.auto_filter().cloned()),
            page_setup: include_print.then(|| ws.page_setup().clone()),
            manual_row_breaks: include_print.then(|| ws.manual_row_breaks().clone()),
            manual_col_breaks: include_print.then(|| ws.manual_col_breaks().clone()),
        }
    }

    fn apply_panes_to_sheet(
        ws: &mut crate::grid::Worksheet,
        freeze_panes: (u32, u16),
        split_panes: (u32, u16),
        split_active_pane: Option<String>,
    ) -> Result<(), GridError> {
        let _ = ws.set_freeze_panes(0, 0)?;
        let _ = ws.set_split_panes(0, 0)?;
        if freeze_panes.0 > 0 || freeze_panes.1 > 0 {
            let _ = ws.set_freeze_panes(freeze_panes.0, freeze_panes.1)?;
        } else if split_panes.0 > 0 || split_panes.1 > 0 {
            let _ = ws.set_split_panes(split_panes.0, split_panes.1)?;
            ws.set_split_active_pane(split_active_pane);
        }
        Ok(())
    }

    fn restore(&self, ws: &mut crate::grid::Worksheet) -> Result<(), GridError> {
        ws.set_window_view(self.window_view);
        ws.set_show_gridlines(self.show_gridlines);
        ws.set_show_headings(self.show_headings);
        ws.set_right_to_left(self.right_to_left);
        Self::apply_panes_to_sheet(
            ws,
            self.freeze_panes,
            self.split_panes,
            self.split_active_pane.clone(),
        )?;
        if let Some(ref hidden) = self.hidden_state {
            ws.restore_hidden_snapshot(hidden);
        }
        if let Some(ref af) = self.auto_filter {
            ws.set_auto_filter(af.clone());
        }
        if let Some(ref ps) = self.page_setup {
            let _ = ws.set_page_setup(ps.clone())?;
        }
        if let Some(ref rbrks) = self.manual_row_breaks {
            ws.set_manual_row_breaks(rbrks.clone());
        }
        if let Some(ref cbrks) = self.manual_col_breaks {
            ws.set_manual_col_breaks(cbrks.clone());
        }
        Ok(())
    }
}

/// Saves or replaces a workbook Custom View with undo/redo support.
#[derive(Debug, Clone)]
pub struct SaveCustomViewCommand {
    view: CustomWorkbookViewSpec,
    prev_views: Option<Vec<CustomWorkbookViewSpec>>,
}

impl SaveCustomViewCommand {
    pub fn new(view: CustomWorkbookViewSpec) -> Self {
        Self {
            view,
            prev_views: None,
        }
    }
}

impl Command for SaveCustomViewCommand {
    fn label(&self) -> &str {
        "Save Custom View"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if self.view.name.trim().is_empty() {
            return Err(GridError::InvalidPageSetup(
                "Custom view name cannot be empty".to_string(),
            ));
        }
        if self.prev_views.is_none() {
            self.prev_views = Some(wb.custom_views().to_vec());
        }
        wb.upsert_custom_view_direct(self.view.clone());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref prev) = self.prev_views {
            wb.set_custom_views_direct(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::SaveCustomView {
                name: self.view.name.clone(),
                print_settings: self.view.include_print_settings,
                hidden_rows_cols: self.view.include_hidden_rows_cols_filter,
            },
            None,
            None,
            "Save Custom View",
        )]
    }
}

/// Deletes a workbook Custom View with undo/redo support.
#[derive(Debug, Clone)]
pub struct DeleteCustomViewCommand {
    name: String,
    prev_views: Option<Vec<CustomWorkbookViewSpec>>,
}

impl DeleteCustomViewCommand {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            prev_views: None,
        }
    }
}

impl Command for DeleteCustomViewCommand {
    fn label(&self) -> &str {
        "Delete Custom View"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if wb.custom_view(&self.name).is_none() {
            return Err(GridError::InvalidPageSetup(format!(
                "Custom view '{}' not found",
                self.name
            )));
        }
        if self.prev_views.is_none() {
            self.prev_views = Some(wb.custom_views().to_vec());
        }
        wb.remove_custom_view_direct(&self.name);
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref prev) = self.prev_views {
            wb.set_custom_views_direct(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::DeleteCustomView {
                name: self.name.clone(),
            },
            None,
            None,
            "Delete Custom View",
        )]
    }
}

/// Applies a saved workbook Custom View to matching sheets with undo/redo support.
#[derive(Debug, Clone)]
pub struct ApplyCustomViewCommand {
    name: String,
    prev_snapshots: Option<Vec<SheetViewUndoSnapshot>>,
}

impl ApplyCustomViewCommand {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            prev_snapshots: None,
        }
    }
}

impl Command for ApplyCustomViewCommand {
    fn label(&self) -> &str {
        "Show Custom View"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let view = wb.custom_view(&self.name).cloned().ok_or_else(|| {
            GridError::InvalidPageSetup(format!("Custom view '{}' not found", self.name))
        })?;

        let sheet_names: Vec<String> = (0..wb.sheet_count())
            .map(|i| wb.sheet_by_index(i).name().to_string())
            .collect();

        if self.prev_snapshots.is_none() {
            let mut snaps = Vec::new();
            for sname in &sheet_names {
                if view.sheet_view_ci(sname).is_some() {
                    let ws = wb.sheet(sname)?;
                    snaps.push(SheetViewUndoSnapshot::capture(
                        ws,
                        view.include_hidden_rows_cols_filter,
                        view.include_print_settings,
                    ));
                }
            }
            self.prev_snapshots = Some(snaps);
        }

        for sname in sheet_names {
            let Some(sv) = view.sheet_view_ci(&sname) else {
                continue;
            };
            let ws = wb.sheet_mut(&sname)?;
            ws.set_window_view(sv.window_view);
            ws.set_show_gridlines(sv.show_gridlines);
            ws.set_show_headings(sv.show_headings);
            ws.set_right_to_left(sv.right_to_left);
            SheetViewUndoSnapshot::apply_panes_to_sheet(
                ws,
                sv.freeze_panes,
                sv.split_panes,
                sv.split_active_pane.clone(),
            )?;
            if view.include_hidden_rows_cols_filter {
                ws.restore_hidden_snapshot(&sv.hidden_state);
                ws.set_auto_filter(sv.auto_filter.clone());
            }
            if view.include_print_settings {
                if let Some(ref ps) = sv.page_setup {
                    let _ = ws.set_page_setup(ps.clone())?;
                }
                ws.set_manual_row_breaks(sv.manual_row_breaks.clone());
                ws.set_manual_col_breaks(sv.manual_col_breaks.clone());
            }
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref snaps) = self.prev_snapshots {
            for snap in snaps {
                if let Ok(ws) = wb.sheet_mut(&snap.sheet_name) {
                    snap.restore(ws)?;
                }
            }
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::ShowCustomView {
                name: self.name.clone(),
            },
            None,
            None,
            "Show Custom View",
        )]
    }
}

/// Sets or clears `_xlnm.Print_Area` on a sheet (synced with `Workbook::defined_names`) with undo/redo.
#[derive(Debug, Clone)]
pub struct SetPrintAreaCommand {
    sheet: String,
    areas: Option<Vec<(CellCoord, CellCoord)>>,
    prev_dn: Option<Option<DefinedName>>,
}

impl SetPrintAreaCommand {
    pub fn new(sheet: impl Into<String>, areas: Option<Vec<(CellCoord, CellCoord)>>) -> Self {
        Self {
            sheet: sheet.into(),
            areas,
            prev_dn: None,
        }
    }
}

impl Command for SetPrintAreaCommand {
    fn label(&self) -> &str {
        "Set Print Area"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        if self.prev_dn.is_none() {
            self.prev_dn = Some(
                wb.get_defined_name(PRINT_AREA_NAME, Some(&canonical))
                    .cloned(),
            );
        }
        wb.set_print_area_direct(&canonical, self.areas.as_deref())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        match &self.prev_dn {
            Some(Some(old)) => wb.restore_defined_name_direct(old.clone()),
            Some(None)
                if wb
                    .get_defined_name(PRINT_AREA_NAME, Some(&canonical))
                    .is_some() =>
            {
                let _ = wb.remove_defined_name_direct(PRINT_AREA_NAME, Some(&canonical));
            }
            Some(None) | None => {}
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::SetPrintArea {
                sheet: canonical.clone(),
                areas: self.areas.clone(),
            },
            Some(canonical),
            None,
            "Set Print Area",
        )]
    }
}

/// Sets or clears `_xlnm.Print_Titles` on a sheet (synced with `Workbook::defined_names`) with undo/redo.
#[derive(Debug, Clone)]
pub struct SetPrintTitlesCommand {
    sheet: String,
    titles: PrintTitlesSpec,
    prev_dn: Option<Option<DefinedName>>,
}

impl SetPrintTitlesCommand {
    pub fn new(sheet: impl Into<String>, titles: PrintTitlesSpec) -> Self {
        Self {
            sheet: sheet.into(),
            titles,
            prev_dn: None,
        }
    }
}

impl Command for SetPrintTitlesCommand {
    fn label(&self) -> &str {
        "Set Print Titles"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        if self.prev_dn.is_none() {
            self.prev_dn = Some(
                wb.get_defined_name(PRINT_TITLES_NAME, Some(&canonical))
                    .cloned(),
            );
        }
        wb.set_print_titles_direct(&canonical, &self.titles)
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_contents_unlocked(&canonical)?;
        match &self.prev_dn {
            Some(Some(old)) => wb.restore_defined_name_direct(old.clone()),
            Some(None)
                if wb
                    .get_defined_name(PRINT_TITLES_NAME, Some(&canonical))
                    .is_some() =>
            {
                let _ = wb.remove_defined_name_direct(PRINT_TITLES_NAME, Some(&canonical));
            }
            Some(None) | None => {}
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::SetPrintTitles {
                sheet: canonical.clone(),
                row_range: self.titles.row_range,
                col_range: self.titles.col_range,
            },
            Some(canonical),
            None,
            "Set Print Titles",
        )]
    }
}

/// Applies worksheet protection (`SheetProtection`) with full undo/redo support.
#[derive(Debug, Clone)]
pub struct ProtectSheetCommand {
    sheet: String,
    protection: SheetProtection,
    prev_protection: Option<Option<SheetProtection>>,
    prev_unlocked: Option<HashSet<String>>,
}

impl ProtectSheetCommand {
    pub fn new(sheet: impl Into<String>, protection: SheetProtection) -> Self {
        Self {
            sheet: sheet.into(),
            protection,
            prev_protection: None,
            prev_unlocked: None,
        }
    }
}

impl Command for ProtectSheetCommand {
    fn label(&self) -> &str {
        "Protect Sheet"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let bypass = wb.is_protection_bypassed();
        let ws = wb.sheet_mut(&self.sheet)?;
        if !bypass && ws.sheet_protection().is_some() {
            return Err(GridError::SheetProtected(format!(
                "sheet '{}' is already protected; unprotect it first",
                ws.name()
            )));
        }
        if self.prev_unlocked.is_none() {
            self.prev_unlocked = Some(ws.unlocked_range_titles().clone());
        }
        let target = self.protection.is_active().then(|| self.protection.clone());
        let prev = ws.set_sheet_protection(target);
        if self.prev_protection.is_none() {
            self.prev_protection = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_protection {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_sheet_protection(prev.clone());
            if let Some(ref unlocked) = self.prev_unlocked {
                ws.set_unlocked_range_titles(unlocked.clone());
            }
        }
        Ok(())
    }

    fn is_protection_command(&self) -> bool {
        true
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::ProtectSheet {
                sheet: canonical.clone(),
                allow_format_cells: self.protection.allow_format_cells,
                allow_format_columns: self.protection.allow_format_columns,
                allow_format_rows: self.protection.allow_format_rows,
                allow_insert_columns: self.protection.allow_insert_columns,
                allow_insert_rows: self.protection.allow_insert_rows,
                allow_insert_hyperlinks: self.protection.allow_insert_hyperlinks,
                allow_delete_columns: self.protection.allow_delete_columns,
                allow_delete_rows: self.protection.allow_delete_rows,
                allow_sort: self.protection.allow_sort,
                allow_auto_filter: self.protection.allow_auto_filter,
                allow_pivot_tables: self.protection.allow_pivot_tables,
                protect_contents: self.protection.sheet,
                objects: self.protection.objects,
                scenarios: self.protection.scenarios,
            },
            Some(canonical),
            None,
            "Protect Sheet",
        )]
    }
}

/// Verifies sheet protection password (when present) and removes worksheet protection with undo/redo.
#[derive(Debug, Clone)]
pub struct UnprotectSheetCommand {
    sheet: String,
    password: Option<String>,
    prev_protection: Option<Option<SheetProtection>>,
    prev_unlocked: Option<HashSet<String>>,
    executed_once: bool,
}

impl UnprotectSheetCommand {
    pub fn new(sheet: impl Into<String>, password: Option<String>) -> Self {
        Self {
            sheet: sheet.into(),
            password,
            prev_protection: None,
            prev_unlocked: None,
            executed_once: false,
        }
    }
}

impl Command for UnprotectSheetCommand {
    fn label(&self) -> &str {
        "Unprotect Sheet"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let bypass = wb.is_protection_bypassed();
        let ws = wb.sheet_mut(&self.sheet)?;
        if let Some(sp) = ws.sheet_protection() {
            if !bypass {
                if let Some(ref verifier) = sp.password_verifier {
                    let ok = self
                        .password
                        .as_deref()
                        .is_some_and(|pw| verifier.verify(pw));
                    if !ok {
                        return Err(GridError::InvalidPassword);
                    }
                }
            }
        }
        if let Some(mut pw) = self.password.take() {
            pw.zeroize();
        }
        if !self.executed_once {
            self.prev_unlocked = Some(ws.unlocked_range_titles().clone());
            self.prev_protection = Some(ws.set_sheet_protection(None));
            self.executed_once = true;
        } else {
            ws.set_sheet_protection(None);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_protection {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_sheet_protection(prev.clone());
            if let Some(ref unlocked) = self.prev_unlocked {
                ws.set_unlocked_range_titles(unlocked.clone());
            }
        }
        Ok(())
    }

    fn is_protection_command(&self) -> bool {
        true
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::UnprotectSheet {
                sheet: canonical.clone(),
            },
            Some(canonical),
            None,
            "Unprotect Sheet",
        )]
    }
}

impl Drop for UnprotectSheetCommand {
    fn drop(&mut self) {
        if let Some(mut pw) = self.password.take() {
            pw.zeroize();
        }
    }
}

/// Replaces worksheet `<protectedRanges>` (`AllowEditRange` definitions) with validation and undo/redo.
#[derive(Debug, Clone)]
pub struct SetProtectedRangesCommand {
    sheet: String,
    ranges: Vec<ProtectedRange>,
    prev_ranges: Option<Vec<ProtectedRange>>,
    prev_unlocked: Option<HashSet<String>>,
}

impl SetProtectedRangesCommand {
    pub fn new(sheet: impl Into<String>, ranges: Vec<ProtectedRange>) -> Self {
        Self {
            sheet: sheet.into(),
            ranges,
            prev_ranges: None,
            prev_unlocked: None,
        }
    }
}

impl Command for SetProtectedRangesCommand {
    fn label(&self) -> &str {
        "Set Allow Edit Ranges"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        let mut normalized = self.ranges.clone();
        for pr in &mut normalized {
            pr.validate_and_normalize()?;
        }
        let ws = wb.sheet_mut(&self.sheet)?;
        if self.prev_unlocked.is_none() {
            self.prev_unlocked = Some(ws.unlocked_range_titles().clone());
        }
        let prev = ws.set_protected_ranges(normalized);
        if self.prev_ranges.is_none() {
            self.prev_ranges = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_contents_unlocked(&self.sheet)?;
        if let Some(prev) = &self.prev_ranges {
            let ws = wb.sheet_mut(&self.sheet)?;
            ws.set_protected_ranges(prev.clone());
            if let Some(ref unlocked) = self.prev_unlocked {
                ws.set_unlocked_range_titles(unlocked.clone());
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
            MacroActionKind::SetProtectedRanges {
                sheet: canonical.clone(),
                count: self.ranges.len(),
            },
            Some(canonical),
            None,
            "Set Allow Edit Ranges",
        )]
    }
}

/// Applies `WorkbookProtection` (`lockStructure`, `lockWindows`, `lockRevision`) with undo/redo.
#[derive(Debug, Clone)]
pub struct ProtectWorkbookCommand {
    protection: WorkbookProtection,
    prev_protection: Option<Option<WorkbookProtection>>,
}

impl ProtectWorkbookCommand {
    pub fn new(protection: WorkbookProtection) -> Self {
        Self {
            protection,
            prev_protection: None,
        }
    }
}

impl Command for ProtectWorkbookCommand {
    fn label(&self) -> &str {
        "Protect Workbook"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !wb.is_protection_bypassed()
            && wb
                .workbook_protection()
                .is_some_and(WorkbookProtection::is_active)
        {
            return Err(GridError::WorkbookProtected(
                "workbook is already protected; unprotect it first".to_string(),
            ));
        }
        let prev = wb.set_workbook_protection(Some(self.protection.clone()));
        if self.prev_protection.is_none() {
            self.prev_protection = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_protection {
            wb.set_workbook_protection(prev.clone());
        }
        Ok(())
    }

    fn is_protection_command(&self) -> bool {
        true
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::ProtectWorkbook {
                lock_structure: self.protection.lock_structure,
                lock_windows: self.protection.lock_windows,
            },
            None,
            None,
            "Protect Workbook",
        )]
    }
}

/// Verifies workbook protection password (when present) and removes `WorkbookProtection` with undo/redo.
#[derive(Debug, Clone)]
pub struct UnprotectWorkbookCommand {
    password: Option<String>,
    prev_protection: Option<Option<WorkbookProtection>>,
    executed_once: bool,
}

impl UnprotectWorkbookCommand {
    pub fn new(password: Option<String>) -> Self {
        Self {
            password,
            prev_protection: None,
            executed_once: false,
        }
    }
}

impl Command for UnprotectWorkbookCommand {
    fn label(&self) -> &str {
        "Unprotect Workbook"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(wp) = wb.workbook_protection() {
            if !wb.is_protection_bypassed() {
                if let Some(ref verifier) = wp.password_verifier {
                    let ok = self
                        .password
                        .as_deref()
                        .is_some_and(|pw| verifier.verify(pw));
                    if !ok {
                        return Err(GridError::InvalidPassword);
                    }
                }
            }
        }
        if let Some(mut pw) = self.password.take() {
            pw.zeroize();
        }
        let prev = wb.set_workbook_protection(None);
        if !self.executed_once {
            self.prev_protection = Some(prev);
            self.executed_once = true;
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = &self.prev_protection {
            wb.set_workbook_protection(prev.clone());
        }
        Ok(())
    }

    fn is_protection_command(&self) -> bool {
        true
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        vec![MacroAction::new(
            MacroActionKind::UnprotectWorkbook,
            None,
            None,
            "Unprotect Workbook",
        )]
    }
}

impl Drop for UnprotectWorkbookCommand {
    fn drop(&mut self) {
        if let Some(mut pw) = self.password.take() {
            pw.zeroize();
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::grid::PasswordVerifier;

    #[test]
    fn test_unprotect_commands_clear_plaintext_password_on_execute() {
        let mut wb = Workbook::new();
        let sp = SheetProtection {
            password_verifier: Some(PasswordVerifier::sha512_from_password("s-secret").unwrap()),
            ..SheetProtection::default()
        };
        ProtectSheetCommand::new("Sheet1", sp)
            .execute(&mut wb)
            .unwrap();

        let mut unprot_sheet = UnprotectSheetCommand::new("Sheet1", Some("s-secret".to_string()));
        assert!(unprot_sheet.password.is_some());
        unprot_sheet.execute(&mut wb).unwrap();
        assert!(
            unprot_sheet.password.is_none(),
            "UnprotectSheetCommand must clear plaintext password after verification"
        );

        let wp = WorkbookProtection {
            lock_structure: true,
            lock_windows: false,
            lock_revision: false,
            password_verifier: Some(PasswordVerifier::sha512_from_password("w-secret").unwrap()),
            revisions_password_verifier: None,
        };
        ProtectWorkbookCommand::new(wp).execute(&mut wb).unwrap();

        let mut unprot_wb = UnprotectWorkbookCommand::new(Some("w-secret".to_string()));
        assert!(unprot_wb.password.is_some());
        unprot_wb.execute(&mut wb).unwrap();
        assert!(
            unprot_wb.password.is_none(),
            "UnprotectWorkbookCommand must clear plaintext password after verification"
        );
    }
}
