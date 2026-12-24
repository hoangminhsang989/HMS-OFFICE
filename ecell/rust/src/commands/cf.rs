use std::collections::HashSet;

use crate::grid::{
    normalize_sqref, ranges_overlap, subtract_rect_from_sqref, validate_cf_rule, CellCoord,
    ConditionalFormatRule, DxfStyle, GridError, SheetPermission, Workbook,
};

use super::{Command, MacroAction, MacroActionKind};

/// Adds a conditional formatting rule to a worksheet with full undo/redo support.
#[derive(Debug, Clone)]
pub struct AddCfRuleCommand {
    sheet: String,
    rule: ConditionalFormatRule,
    added_id: Option<u32>,
    prev_rules: Option<Vec<ConditionalFormatRule>>,
    next_rules: Option<Vec<ConditionalFormatRule>>,
    executed_once: bool,
}

impl AddCfRuleCommand {
    pub fn new(sheet: impl Into<String>, rule: ConditionalFormatRule) -> Self {
        Self {
            sheet: sheet.into(),
            rule,
            added_id: None,
            prev_rules: None,
            next_rules: None,
            executed_once: false,
        }
    }

    pub fn added_rule_id(&self) -> Option<u32> {
        self.added_id
    }
}

impl Command for AddCfRuleCommand {
    fn label(&self) -> &str {
        "Add Conditional Format Rule"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if self.executed_once {
            if let Some(ref next) = self.next_rules {
                wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
            }
            return Ok(());
        }

        let mut next_rule = self.rule.clone();
        next_rule.sqref = normalize_sqref(next_rule.sqref)?;
        validate_cf_rule(wb, &next_rule)?;

        let prev = wb.sheet(&canonical)?.cf_rules().to_vec();
        {
            let ws = wb.sheet(&canonical)?;
            if next_rule.id == 0 || ws.cf_rule_by_id(next_rule.id).is_some() {
                next_rule.id = ws.next_cf_rule_id();
            }
            if next_rule.priority == 0 {
                next_rule.priority = ws.next_cf_priority();
            }
        }
        self.added_id = Some(next_rule.id);

        let mut next = prev.clone();
        next.push(next_rule);
        wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if let Some(ref prev) = self.prev_rules {
            wb.sheet_mut(&canonical)?.set_cf_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let sqref = self.rule.sqref.clone();
        let target = crate::grid::format_sqref_str(&sqref);
        let cf_type = self.rule.kind.cf_type().to_typelib_i32();
        let (operator, formula1, formula2, extra_json) = match &self.rule.kind {
            crate::grid::CfRuleKind::CellIs {
                operator,
                formula1,
                formula2,
                ..
            } => (
                Some(operator.to_typelib_i32()),
                Some(formula1.clone()),
                formula2.clone(),
                None,
            ),
            crate::grid::CfRuleKind::Expression { formula, .. } => {
                (None, Some(formula.clone()), None, None)
            }
            crate::grid::CfRuleKind::TextRule { op, text, .. } => {
                (Some(op.to_typelib_i32()), Some(text.clone()), None, None)
            }
            crate::grid::CfRuleKind::Blanks { .. } | crate::grid::CfRuleKind::Errors { .. } => {
                (None, None, None, None)
            }
            crate::grid::CfRuleKind::TimePeriod { period, .. } => {
                (None, Some(period.to_typelib_i32().to_string()), None, None)
            }
            crate::grid::CfRuleKind::TopBottom {
                bottom,
                percent,
                rank,
                ..
            } => (
                None,
                Some(rank.to_string()),
                None,
                Some(
                    serde_json::json!({
                        "bottom": bottom,
                        "percent": percent,
                        "rank": rank,
                    })
                    .to_string(),
                ),
            ),
            crate::grid::CfRuleKind::AboveAverage {
                above,
                equal_average,
                std_dev,
                ..
            } => (
                None,
                None,
                None,
                Some(
                    serde_json::json!({
                        "above": above,
                        "equal_average": equal_average,
                        "std_dev": std_dev,
                    })
                    .to_string(),
                ),
            ),
            crate::grid::CfRuleKind::UniqueDuplicate { unique, .. } => (
                None,
                Some(if *unique { "True" } else { "False" }.to_string()),
                None,
                None,
            ),
            crate::grid::CfRuleKind::ColorScale { points } => {
                (None, None, None, serde_json::to_string(points).ok())
            }
            crate::grid::CfRuleKind::DataBar {
                min_cfvo,
                max_cfvo,
                color_rgb,
                negative_color_rgb,
                gradient,
                show_value,
                border_color_rgb,
            } => (
                None,
                None,
                None,
                Some(
                    serde_json::json!({
                        "min_cfvo": min_cfvo,
                        "max_cfvo": max_cfvo,
                        "color_rgb": color_rgb,
                        "negative_color_rgb": negative_color_rgb,
                        "gradient": gradient,
                        "show_value": show_value,
                        "border_color_rgb": border_color_rgb,
                    })
                    .to_string(),
                ),
            ),
            crate::grid::CfRuleKind::IconSet {
                icon_set,
                thresholds,
                reverse,
                show_value,
            } => (
                None,
                None,
                None,
                Some(
                    serde_json::json!({
                        "icon_set": icon_set.to_typelib_i32(),
                        "thresholds": thresholds,
                        "reverse": reverse,
                        "show_value": show_value,
                    })
                    .to_string(),
                ),
            ),
        };
        vec![MacroAction::new(
            MacroActionKind::AddCfRule {
                sheet: canonical.clone(),
                sqref,
                cf_type,
                operator,
                formula1,
                formula2,
                extra_json,
                summary: format!("Add CF Rule on {target}"),
            },
            Some(canonical),
            Some(target.clone()),
            format!("Add CF Rule on {target}"),
        )]
    }
}

/// Updates an existing conditional formatting rule by `id` with undo/redo support.
#[derive(Debug, Clone)]
pub struct UpdateCfRuleCommand {
    sheet: String,
    updated_rule: ConditionalFormatRule,
    prev_rules: Option<Vec<ConditionalFormatRule>>,
    next_rules: Option<Vec<ConditionalFormatRule>>,
    prev_rule: Option<ConditionalFormatRule>,
    next_rule: Option<ConditionalFormatRule>,
    rule_index_1: Option<usize>,
    prev_dxf: Option<DxfStyle>,
    next_dxf: Option<DxfStyle>,
    executed_once: bool,
}

impl UpdateCfRuleCommand {
    pub fn new(sheet: impl Into<String>, updated_rule: ConditionalFormatRule) -> Self {
        Self {
            sheet: sheet.into(),
            updated_rule,
            prev_rules: None,
            next_rules: None,
            prev_rule: None,
            next_rule: None,
            rule_index_1: None,
            prev_dxf: None,
            next_dxf: None,
            executed_once: false,
        }
    }
}

impl Command for UpdateCfRuleCommand {
    fn label(&self) -> &str {
        "Update Conditional Format Rule"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if self.executed_once {
            if let Some(ref next) = self.next_rules {
                wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
            }
            return Ok(());
        }

        let mut next_rule = self.updated_rule.clone();
        next_rule.sqref = normalize_sqref(next_rule.sqref)?;
        validate_cf_rule(wb, &next_rule)?;

        let prev = wb.sheet(&canonical)?.cf_rules().to_vec();
        let pos = prev
            .iter()
            .position(|r| r.id == next_rule.id)
            .ok_or(GridError::CfRuleNotFound(next_rule.id))?;
        let mut next = prev.clone();
        if next_rule.priority == 0 {
            next_rule.priority = next[pos].priority;
        }
        let prev_snap = prev[pos].clone();
        self.prev_dxf = prev_snap
            .kind
            .dxf_id()
            .and_then(|id| wb.dxfs().get(id).cloned());
        self.next_dxf = next_rule
            .kind
            .dxf_id()
            .and_then(|id| wb.dxfs().get(id).cloned());
        self.prev_rule = Some(prev_snap);
        self.next_rule = Some(next_rule.clone());
        self.rule_index_1 = Some(pos + 1);

        next[pos] = next_rule;
        wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if let Some(ref prev) = self.prev_rules {
            wb.sheet_mut(&canonical)?.set_cf_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let next_ref = self.next_rule.as_ref().unwrap_or(&self.updated_rule);
        let sqref = next_ref.sqref.clone();
        let target = crate::grid::format_sqref_str(&sqref);
        let rule_index_1 = self.rule_index_1.unwrap_or_else(|| {
            wb.sheet(&canonical)
                .ok()
                .and_then(|ws| ws.cf_rules().iter().position(|r| r.id == next_ref.id))
                .map_or(1, |i| i + 1)
        });
        let next_dxf = self.next_dxf.clone().or_else(|| {
            next_ref
                .kind
                .dxf_id()
                .and_then(|id| wb.dxfs().get(id).cloned())
        });
        vec![MacroAction::new(
            MacroActionKind::UpdateCfRule {
                sheet: canonical.clone(),
                rule_id: next_ref.id,
                rule_index_1,
                sqref,
                prev_rule_json: self
                    .prev_rule
                    .as_ref()
                    .and_then(|r| serde_json::to_string(r).ok()),
                next_rule_json: serde_json::to_string(next_ref).ok(),
                prev_dxf_json: self
                    .prev_dxf
                    .as_ref()
                    .and_then(|d| serde_json::to_string(d).ok()),
                next_dxf_json: next_dxf
                    .as_ref()
                    .and_then(|d| serde_json::to_string(d).ok()),
            },
            Some(canonical),
            Some(target),
            format!("Update CF Rule {}", next_ref.id),
        )]
    }
}

/// Deletes a conditional formatting rule by `id` with undo/redo support.
#[derive(Debug, Clone)]
pub struct DeleteCfRuleCommand {
    sheet: String,
    rule_id: u32,
    prev_rules: Option<Vec<ConditionalFormatRule>>,
    next_rules: Option<Vec<ConditionalFormatRule>>,
    executed_once: bool,
}

impl DeleteCfRuleCommand {
    pub fn new(sheet: impl Into<String>, rule_id: u32) -> Self {
        Self {
            sheet: sheet.into(),
            rule_id,
            prev_rules: None,
            next_rules: None,
            executed_once: false,
        }
    }
}

impl Command for DeleteCfRuleCommand {
    fn label(&self) -> &str {
        "Delete Conditional Format Rule"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if self.executed_once {
            if let Some(ref next) = self.next_rules {
                wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.cf_rules().to_vec();
        let pos = prev
            .iter()
            .position(|r| r.id == self.rule_id)
            .ok_or(GridError::CfRuleNotFound(self.rule_id))?;
        let mut next = prev.clone();
        next.remove(pos);
        wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if let Some(ref prev) = self.prev_rules {
            wb.sheet_mut(&canonical)?.set_cf_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        vec![MacroAction::new(
            MacroActionKind::DeleteCfRule {
                sheet: canonical.clone(),
                rule_id: self.rule_id,
            },
            Some(canonical),
            Some(self.rule_id.to_string()),
            format!("Delete CF Rule {}", self.rule_id),
        )]
    }
}

/// Reorders conditional formatting rules and reassigns sequential `1..=N` priorities.
#[derive(Debug, Clone)]
pub struct ReorderCfRulesCommand {
    sheet: String,
    ordered_ids: Vec<u32>,
    prev_rules: Option<Vec<ConditionalFormatRule>>,
    next_rules: Option<Vec<ConditionalFormatRule>>,
    executed_once: bool,
}

impl ReorderCfRulesCommand {
    pub fn new(sheet: impl Into<String>, ordered_ids: Vec<u32>) -> Self {
        Self {
            sheet: sheet.into(),
            ordered_ids,
            prev_rules: None,
            next_rules: None,
            executed_once: false,
        }
    }
}

impl Command for ReorderCfRulesCommand {
    fn label(&self) -> &str {
        "Reorder Conditional Format Rules"
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if self.executed_once {
            if let Some(ref next) = self.next_rules {
                wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.cf_rules().to_vec();
        let mut seen = HashSet::new();
        let mut next = Vec::with_capacity(prev.len());

        for &id in &self.ordered_ids {
            if !seen.insert(id) {
                return Err(GridError::InvalidConditionalFormat(format!(
                    "duplicate rule id {id} in reorder list"
                )));
            }
            let rule = prev
                .iter()
                .find(|r| r.id == id)
                .cloned()
                .ok_or(GridError::CfRuleNotFound(id))?;
            next.push(rule);
        }

        // Preserve any rules omitted from ordered_ids in their prior priority order.
        let mut remaining: Vec<ConditionalFormatRule> = prev
            .iter()
            .filter(|r| !seen.contains(&r.id))
            .cloned()
            .collect();
        remaining.sort_by_key(|r| (r.priority, r.id));
        next.extend(remaining);

        for (idx, r) in next.iter_mut().enumerate() {
            r.priority = (idx + 1) as u32;
        }

        wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if let Some(ref prev) = self.prev_rules {
            wb.sheet_mut(&canonical)?.set_cf_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        vec![MacroAction::new(
            MacroActionKind::ReorderCfRules {
                sheet: canonical.clone(),
                ordered_ids: self.ordered_ids.clone(),
            },
            Some(canonical),
            None,
            "Reorder CF Rules".to_string(),
        )]
    }
}

/// Clears all conditional formatting rules on a sheet, or clears/clips rules intersecting a range.
#[derive(Debug, Clone)]
pub struct ClearCfRulesCommand {
    sheet: String,
    range: Option<(CellCoord, CellCoord)>,
    prev_rules: Option<Vec<ConditionalFormatRule>>,
    next_rules: Option<Vec<ConditionalFormatRule>>,
    executed_once: bool,
}

impl ClearCfRulesCommand {
    pub fn all(sheet: impl Into<String>) -> Self {
        Self {
            sheet: sheet.into(),
            range: None,
            prev_rules: None,
            next_rules: None,
            executed_once: false,
        }
    }

    pub fn range(sheet: impl Into<String>, start: CellCoord, end: CellCoord) -> Self {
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
            range: Some((tl, br)),
            prev_rules: None,
            next_rules: None,
            executed_once: false,
        }
    }
}

impl Command for ClearCfRulesCommand {
    fn label(&self) -> &str {
        if self.range.is_some() {
            "Clear Conditional Format Rules from Range"
        } else {
            "Clear Conditional Format Rules from Sheet"
        }
    }

    fn execute(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if self.executed_once {
            if let Some(ref next) = self.next_rules {
                wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
            }
            return Ok(());
        }

        let prev = wb.sheet(&canonical)?.cf_rules().to_vec();
        let next = match self.range {
            None => Vec::new(),
            Some((cut_tl, cut_br)) => {
                let _ = CellCoord::new(cut_tl.row, cut_tl.col)?;
                let _ = CellCoord::new(cut_br.row, cut_br.col)?;
                let mut kept = Vec::new();
                for mut rule in prev.clone() {
                    if !rule
                        .sqref
                        .iter()
                        .any(|&rect| ranges_overlap(rect, (cut_tl, cut_br)))
                    {
                        kept.push(rule);
                        continue;
                    }
                    let old_anchor = rule.anchor();
                    let clipped = subtract_rect_from_sqref(&rule.sqref, cut_tl, cut_br);
                    if !clipped.is_empty() {
                        rule.sqref = clipped;
                        let new_anchor = rule.anchor();
                        if new_anchor != old_anchor {
                            let dr = new_anchor.row as i32 - old_anchor.row as i32;
                            let dc = new_anchor.col as i32 - old_anchor.col as i32;
                            crate::grid::cf::shift_rule_relative_formulas(&mut rule.kind, dr, dc);
                        }
                        kept.push(rule);
                    }
                }
                kept
            }
        };

        wb.sheet_mut(&canonical)?.set_cf_rules(next.clone());
        self.prev_rules = Some(prev);
        self.next_rules = Some(next);
        self.executed_once = true;
        Ok(())
    }

    fn undo(&mut self, wb: &mut Workbook) -> Result<(), GridError> {
        if !self.executed_once {
            return Ok(());
        }
        let canonical = wb.sheet(&self.sheet)?.name().to_string();
        wb.ensure_sheet_permission(&canonical, SheetPermission::FormatCells)?;
        if let Some(ref prev) = self.prev_rules {
            wb.sheet_mut(&canonical)?.set_cf_rules(prev.clone());
        }
        Ok(())
    }

    fn describe_macro(&self, wb: &Workbook) -> Vec<MacroAction> {
        let canonical = wb
            .sheet(&self.sheet)
            .map_or_else(|_| self.sheet.clone(), |ws| ws.name().to_string());
        let target = self
            .range
            .map(|(tl, br)| format!("{}:{}", tl.to_a1(), br.to_a1()));
        vec![MacroAction::new(
            MacroActionKind::ClearCfRules {
                sheet: canonical.clone(),
                range: self.range,
            },
            Some(canonical),
            target,
            self.label().to_string(),
        )]
    }
}
