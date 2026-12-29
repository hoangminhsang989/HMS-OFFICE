use crate::grid::{
    normalize_drawing_z_orders, reorder_drawings, resolve_drawing_rect, AnchorKind, CellComment,
    CellCoord, CellHyperlink, ChartSpec, ChartUpdate, DrawingKind, DrawingObject, DrawingReorderOp,
    DrawingUpdate, FormControlKind, GridError, InkPenKind, InkStroke, PersonRecord,
    SheetPermission, ThreadedComment, Workbook, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT,
};

use super::macro_rec::{MacroAction, MacroActionKind};
use super::{current_utc_iso_8601, Command};

/// Adds a floating shape, text box, picture, or chart drawing to a worksheet with full undo/redo.
#[derive(Debug, Clone)]
pub struct AddDrawingCommand {
    sheet: String,
    drawing: DrawingObject,
    pending_media: Option<(Vec<u8>, Option<String>, Option<String>)>,
    added_id: Option<u32>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    executed_once: bool,
}

impl AddDrawingCommand {
    pub fn new(sheet: impl Into<String>, drawing: DrawingObject) -> Self {
        Self {
            sheet: sheet.into(),
            drawing,
            pending_media: None,
            added_id: None,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }

    pub fn with_media(
        sheet: impl Into<String>,
        drawing: DrawingObject,
        bytes: Vec<u8>,
        content_type: Option<String>,
        extension: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            drawing,
            pending_media: Some((bytes, content_type, extension)),
            added_id: None,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }

    pub fn added_drawing_id(&self) -> Option<u32> {
        self.added_id
    }
}

impl Command for AddDrawingCommand {
    fn label(&self) -> &str {
        "Add Drawing"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_drawings {
                wb.sheet_mut(&canonical)?.set_drawings(next.clone());
            }
            return Ok(());
        }

        let mut next_obj = self.drawing.clone();
        if self.pending_media.is_some()
            && !matches!(
                next_obj.kind,
                DrawingKind::Picture { .. } | DrawingKind::CameraPicture { .. }
            )
        {
            return Err(GridError::InvalidDrawing(
                "with_media requires DrawingKind::Picture or CameraPicture".to_string(),
            ));
        }
        next_obj.validate()?;
        if let Some((ref bytes, ref ct, ref ext)) = self.pending_media {
            let mid = wb.intern_media(bytes.clone(), ct.as_deref(), ext.as_deref())?;
            match &mut next_obj.kind {
                DrawingKind::Picture { media_id, .. }
                | DrawingKind::CameraPicture { media_id, .. } => {
                    *media_id = mid;
                }
                _ => {}
            }
        } else if let DrawingKind::Picture { media_id, .. }
        | DrawingKind::CameraPicture { media_id, .. } = &next_obj.kind
        {
            if wb.get_media(*media_id).is_none() {
                return Err(GridError::MediaNotFound(*media_id));
            }
        }
        if next_obj.id == 0 || wb.sheet(&canonical)?.drawing_by_id(next_obj.id).is_some() {
            next_obj.id = wb.next_drawing_id();
        }
        if next_obj.name.trim().is_empty() {
            let prefix = match &next_obj.kind {
                DrawingKind::Picture { .. } | DrawingKind::CameraPicture { .. } => "Picture",
                DrawingKind::Shape { preset, .. } if preset.is_textbox() => "TextBox",
                DrawingKind::Shape { .. } => "Shape",
                DrawingKind::ChartRef { .. } => "Chart",
                DrawingKind::FormControl { control_kind, .. } => match control_kind {
                    FormControlKind::Button => "Button",
                    FormControlKind::CheckBox => "Check Box",
                    FormControlKind::OptionButton => "Option Button",
                    FormControlKind::SpinButton => "Spinner",
                    FormControlKind::ListBox => "List Box",
                    FormControlKind::ComboBox => "Drop Down",
                },
            };
            next_obj.name = wb.next_default_drawing_name(&canonical, prefix)?;
        }

        let prev = wb.sheet(&canonical)?.drawings().to_vec();
        let mut next = prev.clone();
        next_obj.z_order = next.iter().map(|d| d.z_order + 1).max().unwrap_or(0);
        self.added_id = Some(next_obj.id);
        next.push(next_obj);
        normalize_drawing_z_orders(&mut next);
        wb.sheet_mut(&canonical)?.set_drawings(next.clone());
        self.prev_drawings = Some(prev);
        self.next_drawings = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_drawings {
            wb.sheet_mut(&canonical)?.set_drawings(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let resolved = self
            .added_id
            .and_then(|id| wb.sheet(&canonical).ok()?.drawing_by_id(id))
            .unwrap_or(&self.drawing);
        let (x_px, y_px, w_px, h_px) = wb
            .sheet(&canonical)
            .map(|ws| resolve_drawing_rect(ws, resolved, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT))
            .unwrap_or((0.0, 0.0, 100.0, 100.0));
        let (kind, preset, text) = match &resolved.kind {
            DrawingKind::Shape { preset, text, .. } => (
                "shape".to_string(),
                preset.as_str().to_string(),
                text.clone(),
            ),
            DrawingKind::Picture { description, .. } => (
                "picture".to_string(),
                "picture".to_string(),
                description.clone(),
            ),
            DrawingKind::CameraPicture { formula, .. } => (
                "camera_picture".to_string(),
                "camera".to_string(),
                formula.clone(),
            ),
            DrawingKind::ChartRef { .. } => {
                ("chart".to_string(), "chart".to_string(), String::new())
            }
            DrawingKind::FormControl {
                control_kind,
                label,
                ..
            } => (
                "form_control".to_string(),
                control_kind.as_str().to_string(),
                label.clone(),
            ),
        };
        vec![MacroAction::new(
            MacroActionKind::AddDrawing {
                sheet: canonical.clone(),
                name: resolved.name.clone(),
                kind,
                preset,
                text,
                x_px,
                y_px,
                w_px,
                h_px,
            },
            Some(canonical),
            Some(resolved.name.clone()),
            format!("Add Drawing '{}'", resolved.name),
        )]
    }
}

#[derive(Debug, Clone)]
enum UpdateDrawingMode {
    Patch(DrawingUpdate),
    Replace(DrawingObject),
}

/// Updates an existing drawing's anchor, rotation, visibility, lock state, text, or style.
#[derive(Debug, Clone)]
pub struct UpdateDrawingCommand {
    sheet: String,
    drawing_id: u32,
    mode: UpdateDrawingMode,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    executed_once: bool,
}

impl UpdateDrawingCommand {
    pub fn patch(sheet: impl Into<String>, drawing_id: u32, update: DrawingUpdate) -> Self {
        Self {
            sheet: sheet.into(),
            drawing_id,
            mode: UpdateDrawingMode::Patch(update),
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }

    pub fn replace(sheet: impl Into<String>, updated: DrawingObject) -> Self {
        let drawing_id = updated.id;
        Self {
            sheet: sheet.into(),
            drawing_id,
            mode: UpdateDrawingMode::Replace(updated),
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }
}

impl Command for UpdateDrawingCommand {
    fn label(&self) -> &str {
        "Update Drawing"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_drawings {
                wb.sheet_mut(&canonical)?.set_drawings(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.drawings().to_vec();
        let pos = prev
            .iter()
            .position(|d| d.id == self.drawing_id)
            .ok_or(GridError::DrawingNotFound(self.drawing_id))?;

        let mut next = prev.clone();
        match &self.mode {
            UpdateDrawingMode::Patch(upd) => {
                upd.apply_to(&mut next[pos])?;
            }
            UpdateDrawingMode::Replace(rep) => {
                rep.validate()?;
                if let DrawingKind::Picture { media_id, .. }
                | DrawingKind::CameraPicture { media_id, .. } = &rep.kind
                {
                    if wb.get_media(*media_id).is_none() {
                        return Err(GridError::MediaNotFound(*media_id));
                    }
                }
                let mut cloned = rep.clone();
                cloned.id = self.drawing_id;
                next[pos] = cloned;
            }
        }
        normalize_drawing_z_orders(&mut next);
        wb.sheet_mut(&canonical)?.set_drawings(next.clone());
        self.prev_drawings = Some(prev);
        self.next_drawings = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_drawings {
            wb.sheet_mut(&canonical)?.set_drawings(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::UpdateDrawing {
                sheet: canonical.clone(),
                drawing_id: self.drawing_id,
            },
            Some(canonical),
            None,
            format!("Update Drawing id={}", self.drawing_id),
        )]
    }
}

/// Deletes a floating drawing from a worksheet with full undo/redo restoration.
#[derive(Debug, Clone)]
pub struct DeleteDrawingCommand {
    sheet: String,
    drawing_id: u32,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    removed_chart: Option<ChartSpec>,
    executed_once: bool,
}

impl DeleteDrawingCommand {
    pub fn new(sheet: impl Into<String>, drawing_id: u32) -> Self {
        Self {
            sheet: sheet.into(),
            drawing_id,
            prev_drawings: None,
            next_drawings: None,
            removed_chart: None,
            executed_once: false,
        }
    }
}

impl Command for DeleteDrawingCommand {
    fn label(&self) -> &str {
        "Delete Drawing"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref ch) = self.removed_chart {
                let _ = wb.remove_chart_direct(ch.id);
            }
            if let Some(ref next) = self.next_drawings {
                wb.sheet_mut(&canonical)?.set_drawings(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.drawings().to_vec();
        let pos = prev
            .iter()
            .position(|d| d.id == self.drawing_id)
            .ok_or(GridError::DrawingNotFound(self.drawing_id))?;
        let mut next = prev.clone();
        let removed_obj = next.remove(pos);
        if let DrawingKind::ChartRef { chart_id } = removed_obj.kind {
            if wb.get_chart(chart_id).is_some() {
                self.removed_chart = Some(wb.remove_chart_direct(chart_id)?);
            }
        }
        normalize_drawing_z_orders(&mut next);
        wb.sheet_mut(&canonical)?.set_drawings(next.clone());
        self.prev_drawings = Some(prev);
        self.next_drawings = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref ch) = self.removed_chart {
            wb.restore_chart_direct(ch.clone());
        }
        if let Some(ref prev) = self.prev_drawings {
            wb.sheet_mut(&canonical)?.set_drawings(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        vec![MacroAction::new(
            MacroActionKind::DeleteDrawing {
                sheet: canonical.clone(),
                drawing_id: self.drawing_id,
            },
            Some(canonical),
            None,
            format!("Delete Drawing id={}", self.drawing_id),
        )]
    }
}

/// Reorders drawing Z-order (`bring_to_front`, `send_to_back`, `bring_forward`, `send_backward`).
#[derive(Debug, Clone)]
pub struct ReorderDrawingCommand {
    sheet: String,
    drawing_id: u32,
    op: DrawingReorderOp,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    executed_once: bool,
}

impl ReorderDrawingCommand {
    pub fn new(sheet: impl Into<String>, drawing_id: u32, op: DrawingReorderOp) -> Self {
        Self {
            sheet: sheet.into(),
            drawing_id,
            op,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }
}

impl Command for ReorderDrawingCommand {
    fn label(&self) -> &str {
        "Reorder Drawing"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_drawings {
                wb.sheet_mut(&canonical)?.set_drawings(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.drawings().to_vec();
        let mut next = prev.clone();
        reorder_drawings(&mut next, self.drawing_id, self.op)?;
        wb.sheet_mut(&canonical)?.set_drawings(next.clone());
        self.prev_drawings = Some(prev);
        self.next_drawings = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_drawings {
            wb.sheet_mut(&canonical)?.set_drawings(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let op = match self.op {
            DrawingReorderOp::BringToFront => "bring_to_front",
            DrawingReorderOp::SendToBack => "send_to_back",
            DrawingReorderOp::BringForward => "bring_forward",
            DrawingReorderOp::SendBackward => "send_backward",
        };
        vec![MacroAction::new(
            MacroActionKind::ReorderDrawing {
                sheet: canonical.clone(),
                drawing_id: self.drawing_id,
                op: op.to_string(),
            },
            Some(canonical),
            None,
            format!("Reorder Drawing id={} ({op})", self.drawing_id),
        )]
    }
}

/// Adds or updates a cell Note/Comment with full undo/redo support.
#[derive(Debug, Clone)]
pub struct SetCommentCommand {
    sheet: String,
    coord: CellCoord,
    comment: CellComment,
    prev_comment: Option<Option<CellComment>>,
}

impl SetCommentCommand {
    pub fn new(sheet: impl Into<String>, coord: CellCoord, comment: CellComment) -> Self {
        Self {
            sheet: sheet.into(),
            coord,
            comment,
            prev_comment: None,
        }
    }
}

impl Command for SetCommentCommand {
    fn label(&self) -> &str {
        "Set Comment"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::EditObjects)?;
        let coord = CellCoord::new(self.coord.row, self.coord.col)?;
        let prev = wb.set_cell_comment(
            &self.sheet,
            coord.row,
            coord.col,
            Some(self.comment.clone()),
        )?;
        if self.prev_comment.is_none() {
            self.prev_comment = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::EditObjects)?;
        if let Some(prev) = self.prev_comment.clone() {
            wb.set_cell_comment(&self.sheet, self.coord.row, self.coord.col, prev)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let a1 = self.coord.to_a1();
        vec![MacroAction::new(
            MacroActionKind::SetComment {
                sheet: canonical.clone(),
                coord: self.coord,
                text: Some(self.comment.text.clone()),
                author: self.comment.author.clone(),
            },
            Some(canonical),
            Some(a1.clone()),
            format!("Set Comment at {a1}"),
        )]
    }
}

/// Sets or removes a cell hyperlink with full undo/redo support.
#[derive(Debug, Clone)]
pub struct SetHyperlinkCommand {
    sheet: String,
    coord: CellCoord,
    link: Option<CellHyperlink>,
    prev_link: Option<Option<CellHyperlink>>,
}

impl SetHyperlinkCommand {
    pub fn new(sheet: impl Into<String>, coord: CellCoord, link: Option<CellHyperlink>) -> Self {
        Self {
            sheet: sheet.into(),
            coord,
            link,
            prev_link: None,
        }
    }
}

impl Command for SetHyperlinkCommand {
    fn label(&self) -> &str {
        if self.link.is_some() {
            "Set Hyperlink"
        } else {
            "Remove Hyperlink"
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let coord = CellCoord::new(self.coord.row, self.coord.col)?;
        let prev = wb.set_cell_hyperlink(&self.sheet, coord.row, coord.col, self.link.clone())?;
        if self.prev_link.is_none() {
            self.prev_link = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(prev) = self.prev_link.clone() {
            wb.set_cell_hyperlink(&self.sheet, self.coord.row, self.coord.col, prev)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let a1 = self.coord.to_a1();
        let (target, location, display, tooltip) = match &self.link {
            Some(l) => (
                Some(l.target.clone()),
                l.location.clone(),
                l.display.clone(),
                l.tooltip.clone(),
            ),
            None => (None, None, None, None),
        };
        let label = if self.link.is_some() {
            format!("Set Hyperlink at {a1}")
        } else {
            format!("Remove Hyperlink at {a1}")
        };
        vec![MacroAction::new(
            MacroActionKind::SetHyperlink {
                sheet: canonical.clone(),
                coord: self.coord,
                target,
                location,
                display,
                tooltip,
            },
            Some(canonical),
            Some(a1),
            label,
        )]
    }
}

/// Deletes a cell Note/Comment with full undo/redo restoration.
#[derive(Debug, Clone)]
pub struct DeleteCommentCommand {
    sheet: String,
    coord: CellCoord,
    prev_comment: Option<Option<CellComment>>,
}

impl DeleteCommentCommand {
    pub fn new(sheet: impl Into<String>, coord: CellCoord) -> Self {
        Self {
            sheet: sheet.into(),
            coord,
            prev_comment: None,
        }
    }
}

impl Command for DeleteCommentCommand {
    fn label(&self) -> &str {
        "Delete Comment"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::EditObjects)?;
        let coord = CellCoord::new(self.coord.row, self.coord.col)?;
        let prev = wb.set_cell_comment(&self.sheet, coord.row, coord.col, None)?;
        if self.prev_comment.is_none() {
            self.prev_comment = Some(prev);
        }
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        wb.ensure_sheet_permission(&self.sheet, SheetPermission::EditObjects)?;
        if let Some(prev) = self.prev_comment.clone() {
            wb.set_cell_comment(&self.sheet, self.coord.row, self.coord.col, prev)?;
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let a1 = self.coord.to_a1();
        vec![MacroAction::new(
            MacroActionKind::SetComment {
                sheet: canonical.clone(),
                coord: self.coord,
                text: None,
                author: None,
            },
            Some(canonical),
            Some(a1.clone()),
            format!("Delete Comment at {a1}"),
        )]
    }
}

// ============================================================================
// Phase 6 Task 2: Chart Commands
// ============================================================================

/// Creates a chart in `Workbook::charts` linked to a `DrawingKind::ChartRef` on `sheet`.
#[derive(Debug, Clone)]
pub struct CreateChartCommand {
    sheet: String,
    chart: ChartSpec,
    anchor: AnchorKind,
    drawing_name: Option<String>,
    hidden: bool,
    locked: bool,
    rotation_deg: f64,
    created_chart_id: Option<u32>,
    created_drawing_id: Option<u32>,
    final_chart: Option<ChartSpec>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    executed_once: bool,
}

impl CreateChartCommand {
    pub fn new(sheet: impl Into<String>, chart: ChartSpec, anchor: AnchorKind) -> Self {
        Self {
            sheet: sheet.into(),
            chart,
            anchor,
            drawing_name: None,
            hidden: false,
            locked: false,
            rotation_deg: 0.0,
            created_chart_id: None,
            created_drawing_id: None,
            final_chart: None,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }

    pub fn with_drawing_name(mut self, name: impl Into<String>) -> Self {
        self.drawing_name = Some(name.into());
        self
    }

    pub fn with_flags(mut self, hidden: bool, locked: bool, rotation_deg: f64) -> Self {
        self.hidden = hidden;
        self.locked = locked;
        self.rotation_deg = rotation_deg;
        self
    }

    pub fn created_chart_id(&self) -> Option<u32> {
        self.created_chart_id
    }

    pub fn created_drawing_id(&self) -> Option<u32> {
        self.created_drawing_id
    }
}

impl Command for CreateChartCommand {
    fn label(&self) -> &str {
        "Create Chart"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref ch) = self.final_chart {
                wb.restore_chart_direct(ch.clone());
            }
            if let Some(ref next) = self.next_drawings {
                wb.sheet_mut(&canonical)?.set_drawings(next.clone());
            }
            return Ok(());
        }

        self.anchor.validate()?;
        if !self.rotation_deg.is_finite() {
            return Err(GridError::InvalidDrawing(
                "rotation_deg must be finite".to_string(),
            ));
        }
        let mut next_chart = self.chart.clone();
        next_chart.sheet = canonical.clone();
        next_chart.validate()?;

        let chart_id = if next_chart.id == 0 || wb.get_chart(next_chart.id).is_some() {
            wb.next_chart_id()
        } else {
            next_chart.id
        };
        next_chart.id = chart_id;

        let drawing_id = wb.next_drawing_id();
        let dname = match &self.drawing_name {
            Some(n) if !n.trim().is_empty() => n.clone(),
            _ => wb.next_default_drawing_name(&canonical, "Chart")?,
        };
        let prev_drawings = wb.sheet(&canonical)?.drawings().to_vec();
        let mut next_drawings = prev_drawings.clone();
        let drawing_obj = DrawingObject {
            source: None,
            id: drawing_id,
            name: dname,
            anchor: self.anchor.clone(),
            z_order: next_drawings
                .iter()
                .map(|d| d.z_order + 1)
                .max()
                .unwrap_or(0),
            rotation_deg: self.rotation_deg,
            hidden: self.hidden,
            locked: self.locked,
            kind: DrawingKind::ChartRef { chart_id },
        };
        drawing_obj.validate()?;
        next_drawings.push(drawing_obj);
        normalize_drawing_z_orders(&mut next_drawings);

        wb.insert_chart_direct(next_chart.clone())?;
        wb.sheet_mut(&canonical)?
            .set_drawings(next_drawings.clone());

        self.created_chart_id = Some(chart_id);
        self.created_drawing_id = Some(drawing_id);
        self.final_chart = Some(next_chart);
        self.prev_drawings = Some(prev_drawings);
        self.next_drawings = Some(next_drawings);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(cid) = self.created_chart_id {
            let _ = wb.remove_chart_direct(cid);
        }
        if let Some(ref prev) = self.prev_drawings {
            wb.sheet_mut(&canonical)?.set_drawings(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| self.sheet.clone());
        let ch = self.final_chart.as_ref().unwrap_or(&self.chart);
        let drawing_name = self
            .created_drawing_id
            .and_then(|did| {
                wb.sheet(&canonical)
                    .ok()
                    .and_then(|ws| ws.drawing_by_id(did).map(|d| d.name.clone()))
            })
            .or_else(|| self.drawing_name.clone())
            .unwrap_or_else(|| format!("Chart {}", ch.id));
        let (x_px, y_px, w_px, h_px) = self
            .created_drawing_id
            .and_then(|did| {
                wb.sheet(&canonical).ok().and_then(|ws| {
                    ws.drawing_by_id(did)
                        .map(|d| resolve_drawing_rect(ws, d, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT))
                })
            })
            .unwrap_or((0.0, 0.0, 360.0, 220.0));
        vec![MacroAction::new(
            MacroActionKind::CreateChart {
                sheet: canonical.clone(),
                drawing_name,
                chart_type: ch.chart_type.to_typelib_i32(),
                title: ch.title.clone(),
                source_range: ch.source_range.clone(),
                x_px,
                y_px,
                w_px,
                h_px,
            },
            Some(canonical),
            ch.source_range.clone(),
            format!("Create Chart ({})", ch.chart_type.typelib_name()),
        )]
    }
}

#[derive(Debug, Clone)]
enum UpdateChartMode {
    Patch(ChartUpdate),
    Replace(ChartSpec),
}

/// Updates an existing chart's spec and optionally its linked drawing frame with undo/redo.
#[derive(Debug, Clone)]
pub struct UpdateChartCommand {
    chart_id: u32,
    mode: UpdateChartMode,
    drawing_update: Option<DrawingUpdate>,
    prev_chart: Option<ChartSpec>,
    next_chart: Option<ChartSpec>,
    drawing_sheet: Option<String>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    executed_once: bool,
}

impl UpdateChartCommand {
    pub fn patch(chart_id: u32, update: ChartUpdate) -> Self {
        Self {
            chart_id,
            mode: UpdateChartMode::Patch(update),
            drawing_update: None,
            prev_chart: None,
            next_chart: None,
            drawing_sheet: None,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }

    pub fn replace(updated: ChartSpec) -> Self {
        let chart_id = updated.id;
        Self {
            chart_id,
            mode: UpdateChartMode::Replace(updated),
            drawing_update: None,
            prev_chart: None,
            next_chart: None,
            drawing_sheet: None,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }

    pub fn with_drawing_update(mut self, upd: DrawingUpdate) -> Self {
        self.drawing_update = Some(upd);
        self
    }
}

impl Command for UpdateChartCommand {
    fn label(&self) -> &str {
        "Update Chart"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref ch) = self.next_chart {
            let sh = ch.sheet.clone();
            wb.ensure_sheet_permission(&sh, SheetPermission::EditObjects)?;
        } else if let Some(prev) = wb.get_chart(self.chart_id) {
            let sh = prev.sheet.clone();
            wb.ensure_sheet_permission(&sh, SheetPermission::EditObjects)?;
        }
        if self.executed_once {
            if let Some(ref ch) = self.next_chart {
                wb.restore_chart_direct(ch.clone());
            }
            if let (Some(ref sh), Some(ref next_d)) = (&self.drawing_sheet, &self.next_drawings) {
                wb.sheet_mut(sh)?.set_drawings(next_d.clone());
            }
            return Ok(());
        }

        let prev = wb
            .get_chart(self.chart_id)
            .cloned()
            .ok_or(GridError::ChartNotFound(self.chart_id))?;
        let mut next = match &self.mode {
            UpdateChartMode::Patch(upd) => {
                let mut cloned = prev.clone();
                upd.apply_to(&mut cloned)?;
                cloned
            }
            UpdateChartMode::Replace(rep) => {
                let mut cloned = rep.clone();
                cloned.id = self.chart_id;
                if cloned.source.is_none() {
                    // A chart put together anew keeps the looks of the one it replaces.
                    cloned.source.clone_from(&prev.source);
                }
                if cloned.sheet.trim().is_empty() {
                    cloned.sheet = prev.sheet.clone();
                } else {
                    cloned.sheet = wb.sheet(&cloned.sheet)?.name().to_string();
                }
                cloned.validate()?;
                cloned
            }
        };
        next.id = self.chart_id;

        if let Some(ref d_upd) = self.drawing_update {
            let sheet_names: Vec<String> =
                wb.sheet_names().into_iter().map(str::to_owned).collect();
            for sname in sheet_names {
                let prev_d = wb.sheet(&sname)?.drawings().to_vec();
                if let Some(pos) = prev_d.iter().position(|d| {
                    matches!(d.kind, DrawingKind::ChartRef { chart_id } if chart_id == self.chart_id)
                }) {
                    let mut next_d = prev_d.clone();
                    d_upd.apply_to(&mut next_d[pos])?;
                    normalize_drawing_z_orders(&mut next_d);
                    wb.sheet_mut(&sname)?.set_drawings(next_d.clone());
                    self.drawing_sheet = Some(sname);
                    self.prev_drawings = Some(prev_d);
                    self.next_drawings = Some(next_d);
                    break;
                }
            }
        }

        wb.insert_chart_direct(next.clone())?;
        self.prev_chart = Some(prev);
        self.next_chart = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(ref prev) = self.prev_chart {
            wb.ensure_sheet_permission(&prev.sheet, SheetPermission::EditObjects)?;
        }
        if let Some(ref sh) = self.drawing_sheet {
            wb.ensure_sheet_permission(sh, SheetPermission::EditObjects)?;
        }
        if let Some(ref prev) = self.prev_chart {
            wb.restore_chart_direct(prev.clone());
        }
        if let (Some(ref sh), Some(ref prev_d)) = (&self.drawing_sheet, &self.prev_drawings) {
            wb.sheet_mut(sh)?.set_drawings(prev_d.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let ch_opt = self
            .next_chart
            .as_ref()
            .or_else(|| wb.get_chart(self.chart_id));
        let sheet = self
            .drawing_sheet
            .clone()
            .or_else(|| ch_opt.map(|c| c.sheet.clone()))
            .unwrap_or_default();
        let drawing_name = self
            .prev_drawings
            .as_ref()
            .and_then(|ds| {
                ds.iter().find_map(|d| match d.kind {
                    DrawingKind::ChartRef { chart_id } if chart_id == self.chart_id => {
                        Some(d.name.clone())
                    }
                    _ => None,
                })
            })
            .or_else(|| {
                wb.sheet(&sheet).ok().and_then(|ws| {
                    ws.drawings().iter().find_map(|d| match d.kind {
                        DrawingKind::ChartRef { chart_id } if chart_id == self.chart_id => {
                            Some(d.name.clone())
                        }
                        _ => None,
                    })
                })
            })
            .unwrap_or_else(|| format!("Chart {}", self.chart_id));
        let new_drawing_name = self.drawing_update.as_ref().and_then(|u| u.name.clone());
        let (chart_type, title, source_range) = match &self.mode {
            UpdateChartMode::Patch(upd) => (
                upd.chart_type.map(|c| c.to_typelib_i32()),
                upd.title.as_ref().and_then(|o| o.clone()),
                upd.source_range.as_ref().and_then(|o| o.clone()),
            ),
            UpdateChartMode::Replace(rep) => (
                Some(rep.chart_type.to_typelib_i32()),
                rep.title.clone(),
                rep.source_range.clone(),
            ),
        };
        vec![MacroAction::new(
            MacroActionKind::UpdateChart {
                sheet: sheet.clone(),
                chart_id: self.chart_id,
                drawing_name,
                new_drawing_name,
                chart_type,
                title,
                source_range,
            },
            (!sheet.is_empty()).then_some(sheet),
            None,
            format!("Update Chart id={}", self.chart_id),
        )]
    }
}

/// Deletes a chart and its linked `DrawingKind::ChartRef` object with full undo/redo restoration.
#[derive(Debug, Clone)]
pub struct DeleteChartCommand {
    chart_id: u32,
    prev_chart: Option<ChartSpec>,
    drawing_sheet: Option<String>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    executed_once: bool,
}

impl DeleteChartCommand {
    pub fn new(chart_id: u32) -> Self {
        Self {
            chart_id,
            prev_chart: None,
            drawing_sheet: None,
            prev_drawings: None,
            next_drawings: None,
            executed_once: false,
        }
    }
}

impl Command for DeleteChartCommand {
    fn label(&self) -> &str {
        "Delete Chart"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if let Some(ref prev) = self.prev_chart {
            let sh = prev.sheet.clone();
            wb.ensure_sheet_permission(&sh, SheetPermission::EditObjects)?;
        } else if let Some(ch) = wb.get_chart(self.chart_id) {
            let sh = ch.sheet.clone();
            wb.ensure_sheet_permission(&sh, SheetPermission::EditObjects)?;
        }
        if self.executed_once {
            let _ = wb.remove_chart_direct(self.chart_id);
            if let (Some(ref sh), Some(ref next_d)) = (&self.drawing_sheet, &self.next_drawings) {
                wb.sheet_mut(sh)?.set_drawings(next_d.clone());
            }
            return Ok(());
        }

        let removed = wb.remove_chart_direct(self.chart_id)?;
        let sheet_names: Vec<String> = wb.sheet_names().into_iter().map(str::to_owned).collect();
        for sname in sheet_names {
            let prev_d = wb.sheet(&sname)?.drawings().to_vec();
            if prev_d.iter().any(|d| {
                matches!(d.kind, DrawingKind::ChartRef { chart_id } if chart_id == self.chart_id)
            }) {
                let mut next_d: Vec<DrawingObject> = prev_d
                    .iter()
                    .filter(|d| {
                        !matches!(d.kind, DrawingKind::ChartRef { chart_id } if chart_id == self.chart_id)
                    })
                    .cloned()
                    .collect();
                normalize_drawing_z_orders(&mut next_d);
                wb.sheet_mut(&sname)?.set_drawings(next_d.clone());
                self.drawing_sheet = Some(sname);
                self.prev_drawings = Some(prev_d);
                self.next_drawings = Some(next_d);
                break;
            }
        }
        self.prev_chart = Some(removed);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        if let Some(ref prev) = self.prev_chart {
            wb.ensure_sheet_permission(&prev.sheet, SheetPermission::EditObjects)?;
        }
        if let Some(ref sh) = self.drawing_sheet {
            wb.ensure_sheet_permission(sh, SheetPermission::EditObjects)?;
        }
        if let Some(ref prev) = self.prev_chart {
            wb.restore_chart_direct(prev.clone());
        }
        if let (Some(ref sh), Some(ref prev_d)) = (&self.drawing_sheet, &self.prev_drawings) {
            wb.sheet_mut(sh)?.set_drawings(prev_d.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, _wb: &Workbook) -> Vec<MacroAction> {
        let sheet = self
            .drawing_sheet
            .clone()
            .or_else(|| self.prev_chart.as_ref().map(|c| c.sheet.clone()))
            .unwrap_or_default();
        let drawing_name = self
            .prev_drawings
            .as_ref()
            .and_then(|ds| {
                ds.iter().find_map(|d| match d.kind {
                    DrawingKind::ChartRef { chart_id } if chart_id == self.chart_id => {
                        Some(d.name.clone())
                    }
                    _ => None,
                })
            })
            .unwrap_or_else(|| format!("Chart {}", self.chart_id));
        vec![MacroAction::new(
            MacroActionKind::DeleteChart {
                sheet: sheet.clone(),
                chart_id: self.chart_id,
                drawing_name,
            },
            (!sheet.is_empty()).then_some(sheet),
            None,
            format!("Delete Chart id={}", self.chart_id),
        )]
    }
}

fn parse_form_control_linked_cell(
    wb: &Workbook,
    default_sheet: &str,
    raw: &str,
) -> Result<(String, CellCoord), GridError> {
    let trimmed = raw.trim().trim_start_matches('=').trim();
    if trimmed.is_empty() {
        return Err(GridError::InvalidDrawing(
            "empty linked cell reference".into(),
        ));
    }
    let (sheet_part, cell_part) = if let Some(bang) = trimmed.rfind('!') {
        let s = trimmed[..bang].trim().trim_matches('\'').replace("''", "'");
        (Some(s), trimmed[bang + 1..].trim())
    } else {
        (None, trimmed)
    };
    let target_sheet = sheet_part.as_deref().unwrap_or(default_sheet);
    let canonical = wb.sheet(target_sheet)?.name().to_string();
    let clean_cell = cell_part.replace('$', "");
    let coord = CellCoord::from_a1(clean_cell.trim())?;
    Ok((canonical, coord))
}

fn normalized_link_key(default_sheet: &str, raw: Option<&str>) -> Option<String> {
    let trimmed = raw?.trim().trim_start_matches('=').trim();
    if trimmed.is_empty() {
        return None;
    }
    if let Some(bang) = trimmed.rfind('!') {
        let sh = trimmed[..bang]
            .trim()
            .trim_matches('\'')
            .replace("''", "'")
            .to_ascii_lowercase();
        let addr = trimmed[bang + 1..]
            .trim()
            .replace('$', "")
            .to_ascii_uppercase();
        Some(format!("{sh}!{addr}"))
    } else {
        let sh = default_sheet.to_ascii_lowercase();
        let addr = trimmed.replace('$', "").to_ascii_uppercase();
        Some(format!("{sh}!{addr}"))
    }
}

fn count_form_control_range_items(wb: &Workbook, default_sheet: &str, raw: Option<&str>) -> usize {
    let Some(trimmed) = raw.map(str::trim).map(|s| s.trim_start_matches('=').trim()) else {
        return 0;
    };
    if trimmed.is_empty() {
        return 0;
    }
    let (sheet_part, range_part) = if let Some(bang) = trimmed.rfind('!') {
        (
            Some(trimmed[..bang].trim().trim_matches('\'').replace("''", "'")),
            trimmed[bang + 1..].trim(),
        )
    } else {
        (None, trimmed)
    };
    let target_sheet = sheet_part.as_deref().unwrap_or(default_sheet);
    if wb.sheet(target_sheet).is_err() {
        return 0;
    }
    let clean = range_part.replace('$', "");
    if let Some((a, b)) = clean.split_once(':') {
        if let (Ok(c0), Ok(c1)) = (CellCoord::from_a1(a.trim()), CellCoord::from_a1(b.trim())) {
            let r_cnt = c0.row.abs_diff(c1.row) as usize + 1;
            let c_cnt = c0.col.abs_diff(c1.col) as usize + 1;
            return if r_cnt == 1 { c_cnt } else { r_cnt };
        }
    } else if CellCoord::from_a1(clean.trim()).is_ok() {
        return 1;
    }
    0
}

/// Toggles, selects, or steps a worksheet `FormControl` (`CheckBox`, `OptionButton`, `SpinButton`,
/// `ListBox`, `ComboBox`) and updates its `linked_cell` atomically.
#[derive(Debug, Clone)]
pub struct ActivateFormControlCommand {
    sheet: String,
    drawing_id: u32,
    delta: i32,
    selected_index: Option<i32>,
    prev_drawings: Option<Vec<DrawingObject>>,
    next_drawings: Option<Vec<DrawingObject>>,
    cell_cmd: Option<super::SetRangeCommand>,
    executed_once: bool,
}

impl ActivateFormControlCommand {
    pub fn new(sheet: impl Into<String>, drawing_id: u32, delta: i32) -> Self {
        Self {
            sheet: sheet.into(),
            drawing_id,
            delta,
            selected_index: None,
            prev_drawings: None,
            next_drawings: None,
            cell_cmd: None,
            executed_once: false,
        }
    }

    pub fn with_selected_index(mut self, selected_index: Option<i32>) -> Self {
        self.selected_index = selected_index;
        self
    }
}

impl Command for ActivateFormControlCommand {
    fn label(&self) -> &str {
        "Activate Form Control"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        if self.executed_once {
            if let Some(ref mut cmd) = self.cell_cmd {
                cmd.execute(wb)?;
            }
            if let Some(ref next) = self.next_drawings {
                wb.sheet_mut(&canonical)?.set_drawings(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.drawings().to_vec();
        let pos = prev
            .iter()
            .position(|d| d.id == self.drawing_id)
            .ok_or(GridError::DrawingNotFound(self.drawing_id))?;

        let mut next = prev.clone();
        let mut linked_cell_target: Option<String> = None;
        let mut cell_input: Option<String> = None;

        let clicked_kind = match &next[pos].kind {
            DrawingKind::FormControl { control_kind, .. } => *control_kind,
            _ => {
                return Err(GridError::InvalidDrawing(format!(
                    "drawing {} is not a form control",
                    self.drawing_id
                )))
            }
        };

        match clicked_kind {
            FormControlKind::Button => {}
            FormControlKind::CheckBox => {
                if let DrawingKind::FormControl {
                    linked_cell,
                    checked,
                    value,
                    ..
                } = &mut next[pos].kind
                {
                    *checked = !*checked;
                    *value = i32::from(*checked);
                    linked_cell_target = linked_cell.clone();
                    cell_input = Some(if *checked { "TRUE" } else { "FALSE" }.to_string());
                }
            }
            FormControlKind::OptionButton => {
                let target_link_norm = match &next[pos].kind {
                    DrawingKind::FormControl { linked_cell, .. } => {
                        linked_cell_target = linked_cell.clone();
                        normalized_link_key(&canonical, linked_cell.as_deref())
                    }
                    _ => None,
                };
                let mut ordinal = 0i32;
                for (i, d) in next.iter_mut().enumerate() {
                    if let DrawingKind::FormControl {
                        control_kind: FormControlKind::OptionButton,
                        linked_cell,
                        checked,
                        value,
                        ..
                    } = &mut d.kind
                    {
                        let same_group = match (
                            &target_link_norm,
                            normalized_link_key(&canonical, linked_cell.as_deref()),
                        ) {
                            (Some(a), Some(b)) => a == &b,
                            (None, None) => true,
                            _ => false,
                        };
                        if same_group {
                            ordinal += 1;
                            let is_sel = i == pos;
                            *checked = is_sel;
                            *value = i32::from(is_sel);
                            if is_sel {
                                cell_input = Some(ordinal.to_string());
                            }
                        }
                    }
                }
            }
            FormControlKind::SpinButton => {
                if let DrawingKind::FormControl {
                    linked_cell,
                    value,
                    min,
                    max,
                    step,
                    ..
                } = &mut next[pos].kind
                {
                    let step_delta =
                        if self.delta == 0 { 1 } else { self.delta }.saturating_mul((*step).max(1));
                    let next_val = value.saturating_add(step_delta).clamp(*min, *max);
                    *value = next_val;
                    linked_cell_target = linked_cell.clone();
                    cell_input = Some(next_val.to_string());
                }
            }
            FormControlKind::ListBox | FormControlKind::ComboBox => {
                let item_count = match &next[pos].kind {
                    DrawingKind::FormControl { input_range, .. } => {
                        count_form_control_range_items(wb, &canonical, input_range.as_deref())
                            as i32
                    }
                    _ => 0,
                };
                if let DrawingKind::FormControl {
                    linked_cell, value, ..
                } = &mut next[pos].kind
                {
                    let next_idx = if let Some(explicit) = self.selected_index {
                        if item_count > 0 && explicit > 0 {
                            explicit.clamp(1, item_count)
                        } else {
                            explicit.max(0)
                        }
                    } else {
                        let d = if self.delta == 0 { 1 } else { self.delta };
                        if item_count > 0 {
                            if *value < 1 {
                                1
                            } else {
                                (*value - 1 + d).rem_euclid(item_count) + 1
                            }
                        } else {
                            value.saturating_add(d).max(1)
                        }
                    };
                    *value = next_idx;
                    linked_cell_target = linked_cell.clone();
                    cell_input = Some(next_idx.to_string());
                }
            }
        }

        let mut built_cell_cmd = None;
        if let (Some(lc_str), Some(val_str)) = (linked_cell_target.as_deref(), cell_input) {
            if !lc_str.trim().is_empty() {
                let (dest_sheet, coord) = parse_form_control_linked_cell(wb, &canonical, lc_str)?;
                let mut cmd = super::SetRangeCommand::single(dest_sheet, coord, val_str);
                cmd.execute(wb)?;
                built_cell_cmd = Some(cmd);
            }
        }

        normalize_drawing_z_orders(&mut next);
        wb.sheet_mut(&canonical)?.set_drawings(next.clone());
        self.prev_drawings = Some(prev);
        self.next_drawings = Some(next);
        self.cell_cmd = built_cell_cmd;
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        if let Some(ref prev) = self.prev_drawings {
            wb.sheet_mut(&canonical)?.set_drawings(prev.clone());
        }
        if let Some(ref mut cmd) = self.cell_cmd {
            cmd.undo(wb)?;
        }
        Ok(())
    }
}

/// Undoable command to create a root threaded comment or reply on a worksheet cell.
#[derive(Debug, Clone)]
pub struct AddThreadedCommentCommand {
    sheet: String,
    coord: CellCoord,
    text: String,
    author: String,
    parent_id: Option<String>,
    timestamp: Option<String>,
    assigned_id: Option<String>,
    prev_comments: Option<Vec<ThreadedComment>>,
    prev_persons: Option<Vec<PersonRecord>>,
    next_comments: Option<Vec<ThreadedComment>>,
    next_persons: Option<Vec<PersonRecord>>,
    executed_once: bool,
}

impl AddThreadedCommentCommand {
    pub fn new(
        sheet: impl Into<String>,
        coord: CellCoord,
        text: impl Into<String>,
        author: impl Into<String>,
        parent_id: Option<String>,
        timestamp: Option<String>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            coord,
            text: text.into(),
            author: author.into(),
            parent_id,
            timestamp,
            assigned_id: None,
            prev_comments: None,
            prev_persons: None,
            next_comments: None,
            next_persons: None,
            executed_once: false,
        }
    }

    pub fn created_id(&self) -> Option<&str> {
        self.assigned_id.as_deref()
    }
}

impl Command for AddThreadedCommentCommand {
    fn label(&self) -> &str {
        "Add Threaded Comment"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        let coord = CellCoord::new(self.coord.row, self.coord.col)?;
        if self.executed_once {
            if let Some(ref p) = self.next_persons {
                wb.set_persons(p.clone());
            }
            if let Some(ref tc) = self.next_comments {
                wb.sheet_mut(&canonical)?.set_threaded_comments(tc.clone());
            }
            return Ok(());
        }

        let prev_persons = wb.persons().to_vec();
        let prev_comments = wb.sheet(&canonical)?.threaded_comments().to_vec();

        if let Some(ref pid) = self.parent_id {
            if !prev_comments.iter().any(|c| c.id == *pid) {
                return Err(GridError::InvalidDrawing(format!(
                    "parent threaded comment '{pid}' not found on sheet '{canonical}'"
                )));
            }
        }

        let person = wb.ensure_person(&self.author, None, None);
        let mut seq = prev_comments.len() as u64 + 1;
        let id = loop {
            let cand = format!(
                "{{TC-{:08X}-{seq:04}}}",
                (coord.row as u64) * 16384 + coord.col as u64
            );
            if !prev_comments
                .iter()
                .any(|c| c.id.eq_ignore_ascii_case(&cand))
            {
                break cand;
            }
            seq += 1;
        };
        let d_t = self
            .timestamp
            .clone()
            .filter(|s| !s.trim().is_empty())
            .unwrap_or_else(current_utc_iso_8601);

        let item = ThreadedComment {
            id: id.clone(),
            coord,
            parent_id: self.parent_id.clone(),
            person_id: person.id,
            done: false,
            d_t,
            text: self.text.clone(),
            mentions: Vec::new(),
        };
        let mut next_comments = prev_comments.clone();
        next_comments.push(item);

        wb.sheet_mut(&canonical)?
            .set_threaded_comments(next_comments.clone());
        self.assigned_id = Some(id);
        self.prev_persons = Some(prev_persons);
        self.prev_comments = Some(prev_comments);
        self.next_persons = Some(wb.persons().to_vec());
        self.next_comments = Some(next_comments);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref p) = self.prev_persons {
            wb.set_persons(p.clone());
        }
        if let Some(ref tc) = self.prev_comments {
            wb.sheet_mut(&canonical)?.set_threaded_comments(tc.clone());
        }
        Ok(())
    }
}

/// Undoable command to resolve or reopen a threaded comment thread on a worksheet.
#[derive(Debug, Clone)]
pub struct ResolveThreadedCommentCommand {
    sheet: String,
    comment_id: String,
    done: bool,
    prev_comments: Option<Vec<ThreadedComment>>,
    next_comments: Option<Vec<ThreadedComment>>,
    executed_once: bool,
}

impl ResolveThreadedCommentCommand {
    pub fn new(sheet: impl Into<String>, comment_id: impl Into<String>, done: bool) -> Self {
        Self {
            sheet: sheet.into(),
            comment_id: comment_id.into(),
            done,
            prev_comments: None,
            next_comments: None,
            executed_once: false,
        }
    }
}

impl Command for ResolveThreadedCommentCommand {
    fn label(&self) -> &str {
        "Resolve Threaded Comment"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_comments {
                wb.sheet_mut(&canonical)?
                    .set_threaded_comments(next.clone());
            }
            return Ok(());
        }
        let prev = wb.sheet(&canonical)?.threaded_comments().to_vec();
        let mut next = prev.clone();
        let target = next
            .iter_mut()
            .find(|c| c.id == self.comment_id)
            .ok_or_else(|| {
                GridError::InvalidDrawing(format!(
                    "threaded comment '{}' not found on '{}'",
                    self.comment_id, canonical
                ))
            })?;
        target.done = self.done;
        wb.sheet_mut(&canonical)?
            .set_threaded_comments(next.clone());
        self.prev_comments = Some(prev);
        self.next_comments = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_comments {
            wb.sheet_mut(&canonical)?
                .set_threaded_comments(prev.clone());
        }
        Ok(())
    }
}

/// Undoable command to delete a threaded comment (and its child replies if root).
#[derive(Debug, Clone)]
pub struct DeleteThreadedCommentCommand {
    sheet: String,
    comment_id: String,
    prev_comments: Option<Vec<ThreadedComment>>,
    next_comments: Option<Vec<ThreadedComment>>,
    executed_once: bool,
}

impl DeleteThreadedCommentCommand {
    pub fn new(sheet: impl Into<String>, comment_id: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            comment_id: comment_id.into(),
            prev_comments: None,
            next_comments: None,
            executed_once: false,
        }
    }
}

impl Command for DeleteThreadedCommentCommand {
    fn label(&self) -> &str {
        "Delete Threaded Comment"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_comments {
                wb.sheet_mut(&canonical)?
                    .set_threaded_comments(next.clone());
            }
            return Ok(());
        }
        let prev = wb.sheet(&canonical)?.threaded_comments().to_vec();
        if !prev.iter().any(|c| c.id == self.comment_id) {
            return Err(GridError::InvalidDrawing(format!(
                "threaded comment '{}' not found on '{}'",
                self.comment_id, canonical
            )));
        }
        let mut to_remove: std::collections::HashSet<String> = std::collections::HashSet::new();
        to_remove.insert(self.comment_id.clone());
        loop {
            let mut added = false;
            for c in &prev {
                if let Some(ref pid) = c.parent_id {
                    if to_remove.contains(pid) && to_remove.insert(c.id.clone()) {
                        added = true;
                    }
                }
            }
            if !added {
                break;
            }
        }
        let next: Vec<ThreadedComment> = prev
            .iter()
            .filter(|c| !to_remove.contains(&c.id))
            .cloned()
            .collect();
        wb.sheet_mut(&canonical)?
            .set_threaded_comments(next.clone());
        self.prev_comments = Some(prev);
        self.next_comments = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_comments {
            wb.sheet_mut(&canonical)?
                .set_threaded_comments(prev.clone());
        }
        Ok(())
    }
}

/// Undoable command adding a digital ink stroke on a worksheet canvas.
#[derive(Debug, Clone)]
pub struct AddInkStrokeCommand {
    sheet: String,
    pen_kind: InkPenKind,
    color_rgb: u32,
    width_px: f64,
    opacity: f64,
    points: Vec<(f64, f64)>,
    assigned_id: Option<u32>,
    prev_strokes: Option<Vec<InkStroke>>,
    next_strokes: Option<Vec<InkStroke>>,
    executed_once: bool,
}

impl AddInkStrokeCommand {
    pub fn new(
        sheet: impl Into<String>,
        pen_kind: InkPenKind,
        color_rgb: u32,
        width_px: f64,
        opacity: f64,
        points: Vec<(f64, f64)>,
    ) -> Self {
        Self {
            sheet: sheet.into(),
            pen_kind,
            color_rgb,
            width_px,
            opacity,
            points,
            assigned_id: None,
            prev_strokes: None,
            next_strokes: None,
            executed_once: false,
        }
    }

    pub fn created_stroke_id(&self) -> Option<u32> {
        self.assigned_id
    }
}

impl Command for AddInkStrokeCommand {
    fn label(&self) -> &str {
        "Add Ink Stroke"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_strokes {
                wb.sheet_mut(&canonical)?.set_ink_strokes(next.clone());
            }
            return Ok(());
        }
        if self.points.is_empty()
            || self
                .points
                .iter()
                .any(|(x, y)| !x.is_finite() || !y.is_finite())
        {
            return Err(GridError::InvalidDrawing(
                "ink stroke requires finite coordinates".into(),
            ));
        }
        let id = wb.alloc_ink_stroke_id();
        let stroke = InkStroke {
            id,
            pen_kind: self.pen_kind,
            color_rgb: self.color_rgb & 0x00FF_FFFF,
            width_px: self.width_px.clamp(0.5, 64.0),
            opacity: self.opacity.clamp(0.05, 1.0),
            points: self.points.clone(),
        };
        let prev = wb.sheet(&canonical)?.ink_strokes().to_vec();
        wb.sheet_mut(&canonical)?.add_ink_stroke(stroke);
        let next = wb.sheet(&canonical)?.ink_strokes().to_vec();
        self.assigned_id = Some(id);
        self.prev_strokes = Some(prev);
        self.next_strokes = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_strokes {
            wb.sheet_mut(&canonical)?.set_ink_strokes(prev.clone());
        }
        Ok(())
    }
}

/// Undoable command removing one ink stroke by ID.
#[derive(Debug, Clone)]
pub struct RemoveInkStrokeCommand {
    sheet: String,
    stroke_id: u32,
    prev_strokes: Option<Vec<InkStroke>>,
    next_strokes: Option<Vec<InkStroke>>,
    executed_once: bool,
}

impl RemoveInkStrokeCommand {
    pub fn new(sheet: impl Into<String>, stroke_id: u32) -> Self {
        Self {
            sheet: sheet.into(),
            stroke_id,
            prev_strokes: None,
            next_strokes: None,
            executed_once: false,
        }
    }
}

impl Command for RemoveInkStrokeCommand {
    fn label(&self) -> &str {
        "Erase Ink Stroke"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if self.executed_once {
            if let Some(ref next) = self.next_strokes {
                wb.sheet_mut(&canonical)?.set_ink_strokes(next.clone());
            }
            return Ok(());
        }
        let prev = wb.sheet(&canonical)?.ink_strokes().to_vec();
        let removed = wb.sheet_mut(&canonical)?.remove_ink_stroke(self.stroke_id);
        if removed.is_none() {
            return Err(GridError::DrawingNotFound(self.stroke_id));
        }
        self.prev_strokes = Some(prev);
        self.next_strokes = Some(wb.sheet(&canonical)?.ink_strokes().to_vec());
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_strokes {
            wb.sheet_mut(&canonical)?.set_ink_strokes(prev.clone());
        }
        Ok(())
    }
}

/// Undoable command clearing all ink strokes on a worksheet.
#[derive(Debug, Clone)]
pub struct ClearInkStrokesCommand {
    sheet: String,
    prev_strokes: Option<Vec<InkStroke>>,
    executed_once: bool,
}

impl ClearInkStrokesCommand {
    pub fn new(sheet: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            prev_strokes: None,
            executed_once: false,
        }
    }
}

impl Command for ClearInkStrokesCommand {
    fn label(&self) -> &str {
        "Clear All Ink"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if !self.executed_once {
            self.prev_strokes = Some(wb.sheet(&canonical)?.ink_strokes().to_vec());
            self.executed_once = true;
        }
        wb.sheet_mut(&canonical)?.set_ink_strokes(Vec::new());
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::EditObjects)?;
        if let Some(ref prev) = self.prev_strokes {
            wb.sheet_mut(&canonical)?.set_ink_strokes(prev.clone());
        }
        Ok(())
    }
}
