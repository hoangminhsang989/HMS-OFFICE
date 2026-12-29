use std::collections::HashSet;
use std::ops::ControlFlow;

use serde::{Deserialize, Serialize};

use crate::format::{date_to_serial, format_general_number};
use crate::formula::eval::{eval_expr, eval_to_array_grid, eval_to_scalar, EvalContext, EvalValue};
use crate::formula::{parse_formula, shift_formula};

use super::cell::{CellValue, ExcelError};
use super::cf::{normalize_sqref, shift_cf_expr_preserving_eq, CfOperator};
use super::coord::CellCoord;
use super::sheet::ranges_overlap;
use super::workbook::Workbook;
use super::GridError;

const fn default_true() -> bool {
    true
}

const fn default_between() -> CfOperator {
    CfOperator::Between
}

typelib_enum! {
    /// Data validation rule type matching Excel `XlDVType`.
    pub enum ValidationType (default = Any) {
        Any => ("any", "xlValidateInputOnly", 0),
        Whole => ("whole", "xlValidateWholeNumber", 1),
        Decimal => ("decimal", "xlValidateDecimal", 2),
        List => ("list", "xlValidateList", 3),
        Date => ("date", "xlValidateDate", 4),
        Time => ("time", "xlValidateTime", 5),
        TextLength => ("text_length", "xlValidateTextLength", 6),
        Custom => ("custom", "xlValidateCustom", 7),
    }
}

impl ValidationType {
    /// Returns the OOXML `ST_DataValidationType` attribute string (`None` when `"none"`/`Any`).
    pub const fn as_ooxml_str(self) -> Option<&'static str> {
        match self {
            Self::Any => None,
            Self::Whole => Some("whole"),
            Self::Decimal => Some("decimal"),
            Self::List => Some("list"),
            Self::Date => Some("date"),
            Self::Time => Some("time"),
            Self::TextLength => Some("textLength"),
            Self::Custom => Some("custom"),
        }
    }

    pub const fn uses_operator(self) -> bool {
        matches!(
            self,
            Self::Whole | Self::Decimal | Self::Date | Self::Time | Self::TextLength
        )
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if norm.is_empty() {
            return Ok(Self::Any);
        }
        if let Some(v) = Self::parse_str(norm) {
            return Ok(v);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let low = norm.to_ascii_lowercase();
        let matched = match low.as_str() {
            "none" | "any" | "inputonly" | "input_only" => Some(Self::Any),
            "whole" | "wholenumber" | "whole_number" => Some(Self::Whole),
            "decimal" => Some(Self::Decimal),
            "list" => Some(Self::List),
            "date" => Some(Self::Date),
            "time" => Some(Self::Time),
            "textlength" | "text_length" | "text-length" => Some(Self::TextLength),
            "custom" => Some(Self::Custom),
            _ => None,
        };
        matched.ok_or_else(|| {
            GridError::InvalidDataValidation(format!("unknown validation type '{s}'"))
        })
    }
}

typelib_enum! {
    /// Data validation alert style matching Excel `XlDVAlertStyle`.
    pub enum ValidationAlertStyle (default = Stop) {
        Stop => ("stop", "xlValidAlertStop", 1),
        Warning => ("warning", "xlValidAlertWarning", 2),
        Information => ("information", "xlValidAlertInformation", 3),
    }
}

impl ValidationAlertStyle {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Stop => "stop",
            Self::Warning => "warning",
            Self::Information => "information",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if norm.is_empty() {
            return Ok(Self::Stop);
        }
        if let Some(v) = Self::parse_str(norm) {
            return Ok(v);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let low = norm.to_ascii_lowercase();
        let matched = match low.as_str() {
            "stop" => Some(Self::Stop),
            "warning" | "warn" => Some(Self::Warning),
            "information" | "info" => Some(Self::Information),
            _ => None,
        };
        matched
            .ok_or_else(|| GridError::InvalidDataValidation(format!("unknown alert style '{s}'")))
    }
}

/// Worksheet Data Validation rule (`<dataValidation>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ValidationRule {
    pub sqref: Vec<(CellCoord, CellCoord)>,
    #[serde(default)]
    pub dv_type: ValidationType,
    #[serde(default = "default_between")]
    pub operator: CfOperator,
    #[serde(default = "default_true")]
    pub allow_blank: bool,
    #[serde(default = "default_true")]
    pub show_dropdown: bool,
    #[serde(default)]
    pub formula1: Option<String>,
    #[serde(default)]
    pub formula2: Option<String>,
    #[serde(default = "default_true")]
    pub show_input: bool,
    #[serde(default)]
    pub input_title: String,
    #[serde(default)]
    pub input_message: String,
    #[serde(default = "default_true")]
    pub show_error: bool,
    #[serde(default)]
    pub alert_style: ValidationAlertStyle,
    #[serde(default)]
    pub error_title: String,
    #[serde(default)]
    pub error_message: String,
    /// Excel 16 `<dataValidation imeMode="..."/>` (`ST_DataValidationImeMode`).
    #[serde(default)]
    pub ime_mode: Option<String>,
}

impl ValidationRule {
    pub fn new(sqref: Vec<(CellCoord, CellCoord)>) -> Self {
        Self {
            sqref,
            dv_type: ValidationType::Any,
            operator: CfOperator::Between,
            allow_blank: true,
            show_dropdown: true,
            formula1: None,
            formula2: None,
            show_input: true,
            input_title: String::new(),
            input_message: String::new(),
            show_error: true,
            alert_style: ValidationAlertStyle::Stop,
            error_title: String::new(),
            error_message: String::new(),
            ime_mode: None,
        }
    }

    pub fn contains(&self, row: u32, col: u16) -> bool {
        self.sqref
            .iter()
            .any(|&(tl, br)| row >= tl.row && row <= br.row && col >= tl.col && col <= br.col)
    }

    pub fn intersects(&self, vr0: u32, vc0: u16, vr1: u32, vc1: u16) -> bool {
        let v_tl = CellCoord { row: vr0, col: vc0 };
        let v_br = CellCoord { row: vr1, col: vc1 };
        self.sqref
            .iter()
            .any(|&rect| ranges_overlap(rect, (v_tl, v_br)))
    }

    /// Top-left anchor cell across all rectangles in `sqref`.
    pub fn anchor(&self) -> CellCoord {
        let min_r = self.sqref.iter().map(|(tl, _)| tl.row).min().unwrap_or(0);
        let min_c = self.sqref.iter().map(|(tl, _)| tl.col).min().unwrap_or(0);
        CellCoord {
            row: min_r,
            col: min_c,
        }
    }

    /// Shifts formula references structurally across rows/columns (`formula_sheet` -> `target_sheet`),
    /// invalidating references inside deleted regions to `#REF!`.
    pub(crate) fn shift_structural_formulas(
        &mut self,
        formula_sheet: &str,
        target_sheet: &str,
        min_row: Option<u32>,
        min_col: Option<u16>,
        delta: i32,
        scope: crate::formula::ShiftScope,
    ) {
        if delta == 0 {
            return;
        }
        let is_list = self.dv_type == ValidationType::List;
        let is_custom = self.dv_type == ValidationType::Custom;
        for slot in [&mut self.formula1, &mut self.formula2] {
            let Some(ref mut f) = slot else {
                continue;
            };
            let trimmed = f.trim();
            if trimmed.is_empty() || (is_list && !trimmed.starts_with('=')) {
                continue;
            }
            if trimmed.starts_with('=') || is_custom {
                let has_eq = trimmed.starts_with('=');
                let eq_form = if has_eq {
                    trimmed.to_string()
                } else {
                    format!("={trimmed}")
                };
                let shifted = crate::formula::shift_formula_structural(
                    &eq_form,
                    formula_sheet,
                    target_sheet,
                    min_row,
                    min_col,
                    delta,
                    scope,
                );
                *f = if has_eq {
                    shifted
                } else {
                    shifted.strip_prefix('=').unwrap_or(&shifted).to_string()
                };
            }
        }
    }

    /// Shifts relative formula references when the rule's top-left anchor moves by `(dr, dc)`.
    pub fn shift_relative_formulas(&mut self, dr: i32, dc: i32) {
        if dr == 0 && dc == 0 {
            return;
        }
        let shift_opt = |slot: &mut Option<String>, is_list: bool| {
            let Some(ref mut f) = slot else {
                return;
            };
            let trimmed = f.trim();
            if trimmed.is_empty() {
                return;
            }
            if is_list && !trimmed.starts_with('=') {
                // Inline CSV list literal (never shifted)
                return;
            }
            if trimmed.starts_with('=') || self.dv_type == ValidationType::Custom {
                *f = shift_cf_expr_preserving_eq(f, dr, dc);
            }
        };
        let is_list = self.dv_type == ValidationType::List;
        shift_opt(&mut self.formula1, is_list);
        shift_opt(&mut self.formula2, is_list);
    }
}

/// Result of checking a cell input against an active `ValidationRule`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ValidationCheckResult {
    pub valid: bool,
    pub alert_style: ValidationAlertStyle,
    pub show_error: bool,
    pub error_title: String,
    pub error_message: String,
    pub dv_type: ValidationType,
}

impl ValidationCheckResult {
    fn pass(dv_type: ValidationType) -> Self {
        Self {
            valid: true,
            alert_style: ValidationAlertStyle::Stop,
            show_error: false,
            error_title: String::new(),
            error_message: String::new(),
            dv_type,
        }
    }

    fn fail(rule: &ValidationRule) -> Self {
        Self {
            valid: false,
            alert_style: rule.alert_style,
            show_error: rule.show_error,
            error_title: rule.error_title.clone(),
            error_message: rule.error_message.clone(),
            dv_type: rule.dv_type,
        }
    }
}

/// Validates structural invariants of a `ValidationRule`.
pub fn validate_validation_rule(rule: &ValidationRule) -> Result<(), GridError> {
    if rule.sqref.is_empty() {
        return Err(GridError::InvalidDataValidation(
            "data validation rule requires non-empty sqref".to_string(),
        ));
    }
    for &(tl, br) in &rule.sqref {
        let _ = CellCoord::new(tl.row, tl.col)?;
        let _ = CellCoord::new(br.row, br.col)?;
        if tl.row > br.row || tl.col > br.col {
            return Err(GridError::InvalidDataValidation(
                "sqref top-left exceeds bottom-right".to_string(),
            ));
        }
    }
    let f1_empty = rule
        .formula1
        .as_deref()
        .map(str::trim)
        .unwrap_or("")
        .is_empty();
    let f2_empty = rule
        .formula2
        .as_deref()
        .map(str::trim)
        .unwrap_or("")
        .is_empty();
    match rule.dv_type {
        ValidationType::Any => {}
        ValidationType::List | ValidationType::Custom => {
            if f1_empty {
                return Err(GridError::InvalidDataValidation(format!(
                    "{} validation requires formula1",
                    rule.dv_type.as_str()
                )));
            }
        }
        ValidationType::Whole
        | ValidationType::Decimal
        | ValidationType::Date
        | ValidationType::Time
        | ValidationType::TextLength => {
            if f1_empty {
                return Err(GridError::InvalidDataValidation(format!(
                    "{} validation requires formula1",
                    rule.dv_type.as_str()
                )));
            }
            if rule.operator.needs_two_formulas() && f2_empty {
                return Err(GridError::InvalidDataValidation(format!(
                    "{} validation with operator {} requires formula2",
                    rule.dv_type.as_str(),
                    rule.operator.as_str()
                )));
            }
        }
    }
    if rule.dv_type == ValidationType::Custom {
        if let Some(ref f1) = rule.formula1 {
            let eq = if f1.trim().starts_with('=') {
                f1.trim().to_string()
            } else {
                format!("={}", f1.trim())
            };
            parse_formula(&eq).map_err(|e| {
                GridError::InvalidDataValidation(format!("invalid custom formula '{f1}': {e}"))
            })?;
        }
    }
    Ok(())
}

/// Normalizes a rule's `sqref` and validates it.
pub fn normalize_and_validate_rule(mut rule: ValidationRule) -> Result<ValidationRule, GridError> {
    rule.sqref = normalize_sqref(rule.sqref)?;
    validate_validation_rule(&rule)?;
    Ok(rule)
}

fn parse_date_string_to_serial(s: &str, date_1904: bool) -> Option<f64> {
    let t = s.trim();
    if t.is_empty() {
        return None;
    }
    // Try YYYY-MM-DD or YYYY/MM/DD
    if let Some((y_s, rest)) = t.split_once(['-', '/']) {
        if let Some((m_s, d_s)) = rest.split_once(['-', '/']) {
            if y_s.len() == 4 {
                let y = y_s.parse::<i64>().ok()?;
                let m = m_s.parse::<i64>().ok()?;
                let d = d_s.split_whitespace().next()?.parse::<i64>().ok()?;
                return date_to_serial(y, m, d, date_1904).ok().map(|v| v as f64);
            }
            // M/D/YYYY
            if d_s.len() >= 4 {
                let m = y_s.parse::<i64>().ok()?;
                let d = m_s.parse::<i64>().ok()?;
                let y = d_s.split_whitespace().next()?.parse::<i64>().ok()?;
                return date_to_serial(y, m, d, date_1904).ok().map(|v| v as f64);
            }
        }
    }
    None
}

fn parse_time_string_to_fraction(s: &str) -> Option<f64> {
    let mut t = s.trim().to_ascii_uppercase();
    if t.is_empty() || !t.contains(':') {
        return None;
    }
    let mut pm_offset = 0i32;
    let mut has_ampm = false;
    if let Some(stripped) = t.strip_suffix("AM") {
        t = stripped.trim().to_string();
        has_ampm = true;
    } else if let Some(stripped) = t.strip_suffix("PM") {
        t = stripped.trim().to_string();
        pm_offset = 12;
        has_ampm = true;
    }
    let mut parts = t.split(':');
    let mut h: i32 = parts.next()?.trim().parse().ok()?;
    let m: i32 = parts.next()?.trim().parse().ok()?;
    let sec: f64 = match parts.next() {
        Some(sp) => sp.trim().parse().ok()?,
        None => 0.0,
    };
    if parts.next().is_some()
        || !(0..=24).contains(&h)
        || !(0..=59).contains(&m)
        || sec < 0.0
        || sec >= 60.0
    {
        return None;
    }
    if has_ampm {
        if !(1..=12).contains(&h) {
            return None;
        }
        if h == 12 {
            h = 0;
        }
        h += pm_offset;
    }
    if h == 24 && (m != 0 || sec != 0.0) {
        return None;
    }
    let total_secs = (h as f64) * 3600.0 + (m as f64) * 60.0 + sec;
    Some((total_secs / 86400.0).clamp(0.0, 1.0))
}

fn eval_bound_formula(
    wb: &Workbook,
    s_idx: usize,
    coord: CellCoord,
    anchor: CellCoord,
    raw_bound: &str,
    override_val: Option<&CellValue>,
) -> CellValue {
    let trimmed = raw_bound.trim();
    if trimmed.is_empty() {
        return CellValue::Empty;
    }
    if !trimmed.starts_with('=') {
        if let Ok(n) = trimmed.parse::<f64>() {
            if n.is_finite() {
                return CellValue::Number(if n == 0.0 { 0.0 } else { n });
            }
        }
        return CellValue::Text(trimmed.to_string());
    }
    let dr = coord.row as i32 - anchor.row as i32;
    let dc = coord.col as i32 - anchor.col as i32;
    let shifted = if dr == 0 && dc == 0 {
        trimmed.to_string()
    } else {
        shift_formula(trimmed, dr, dc)
    };
    let Ok(expr) = parse_formula(&shifted) else {
        return CellValue::Error(ExcelError::Value);
    };
    let mut ctx = EvalContext::new(wb, s_idx, coord);
    if let Some(ov) = override_val {
        ctx.override_cell = Some((s_idx, coord, ov.clone()));
    }
    eval_to_scalar(&expr, &ctx)
}

fn eval_bound_number(
    wb: &Workbook,
    s_idx: usize,
    coord: CellCoord,
    anchor: CellCoord,
    raw_bound: &str,
    dv_type: ValidationType,
    override_val: Option<&CellValue>,
) -> Option<f64> {
    let date_1904 = wb.date_1904();
    let val = eval_bound_formula(wb, s_idx, coord, anchor, raw_bound, override_val);
    match val {
        CellValue::Number(n) if n.is_finite() => Some(match dv_type {
            ValidationType::Time => {
                if n > 1.0 {
                    n.rem_euclid(1.0)
                } else {
                    n
                }
            }
            _ => n,
        }),
        CellValue::Text(s) => match dv_type {
            ValidationType::Date => parse_date_string_to_serial(&s, date_1904)
                .or_else(|| s.trim().parse::<f64>().ok().filter(|n| n.is_finite())),
            ValidationType::Time => parse_time_string_to_fraction(&s)
                .or_else(|| s.trim().parse::<f64>().ok().filter(|n| n.is_finite())),
            _ => s.trim().parse::<f64>().ok().filter(|n| n.is_finite()),
        },
        _ => None,
    }
}

fn compare_numeric_operator(op: CfOperator, val: f64, b1: f64, b2: Option<f64>) -> bool {
    const EPS: f64 = 1e-11;
    if op.needs_two_formulas() {
        let Some(b2v) = b2 else {
            return false;
        };
        let (lo, hi) = if b1 <= b2v { (b1, b2v) } else { (b2v, b1) };
        let in_range = val >= lo - EPS && val <= hi + EPS;
        return match op {
            CfOperator::Between => in_range,
            CfOperator::NotBetween => !in_range,
            _ => unreachable!(),
        };
    }
    match op {
        CfOperator::Equal => (val - b1).abs() <= EPS,
        CfOperator::NotEqual => (val - b1).abs() > EPS,
        CfOperator::Greater => val > b1 + EPS,
        CfOperator::Less => val < b1 - EPS,
        CfOperator::GreaterEqual => val >= b1 - EPS,
        CfOperator::LessEqual => val <= b1 + EPS,
        CfOperator::Between | CfOperator::NotBetween => unreachable!(),
    }
}

fn split_csv_list(raw: &str) -> Vec<String> {
    let mut s = raw.trim();
    if s.len() >= 2 && s.starts_with('"') && s.ends_with('"') {
        s = &s[1..s.len() - 1];
    }
    if s.is_empty() {
        return Vec::new();
    }
    s.split(',').map(|part| part.trim().to_string()).collect()
}

fn format_list_cell_value(_wb: &Workbook, val: &CellValue) -> Option<String> {
    match val {
        CellValue::Empty => None,
        CellValue::Number(n) => Some(format_general_number(*n)),
        CellValue::Text(s) => (!s.is_empty()).then(|| s.clone()),
        CellValue::Bool(b) => Some(if *b { "TRUE" } else { "FALSE" }.to_string()),
        CellValue::Error(e) => Some(e.as_str().to_string()),
    }
}

/// Resolves dropdown items for a `ValidationType::List` rule at `coord`.
/// Supports inline CSV (`"Yes,No,Maybe"`), A1 ranges (`=E1:E3` or `=$E$1:$E$3`),
/// Defined Names (`=Colors`), structured table columns (`=Tickets[Status]`), and spill refs (`=G1#`).
pub fn get_validation_dropdown_items(
    wb: &Workbook,
    sheet: &str,
    coord: CellCoord,
) -> Result<Vec<String>, GridError> {
    let s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let ws = wb.sheet_by_index(s_idx);
    let Some(rule) = ws.validation_rule_at(coord.row, coord.col) else {
        return Ok(Vec::new());
    };
    if rule.dv_type != ValidationType::List {
        return Ok(Vec::new());
    }
    let Some(raw_f1) = rule
        .formula1
        .as_deref()
        .map(str::trim)
        .filter(|s| !s.is_empty())
    else {
        return Ok(Vec::new());
    };

    // Formula list source (`=A1:A5`, `=MyName`, `=Table1[Col]`, `=G1#`) or unquoted OOXML range/name ref
    if raw_f1.starts_with('=') || (!raw_f1.starts_with('"') && !raw_f1.contains(',')) {
        let normalized_formula = if raw_f1.starts_with('=') {
            raw_f1.to_string()
        } else {
            format!("={raw_f1}")
        };
        let anchor = rule.anchor();
        let dr = coord.row as i32 - anchor.row as i32;
        let dc = coord.col as i32 - anchor.col as i32;
        let shifted = if dr == 0 && dc == 0 {
            normalized_formula
        } else {
            shift_formula(&normalized_formula, dr, dc)
        };
        if let Ok(expr) = parse_formula(&shifted) {
            let ctx = EvalContext::new(wb, s_idx, coord);
            let val = eval_expr(&expr, &ctx);
            if !matches!(val, EvalValue::Scalar(CellValue::Error(_))) {
                if let Ok(grid) = eval_to_array_grid(val, &ctx) {
                    let mut items = Vec::new();
                    for row in grid {
                        for cell in row {
                            if let Some(s) = format_list_cell_value(wb, &cell) {
                                items.push(s);
                            }
                        }
                    }
                    if !items.is_empty() || raw_f1.starts_with('=') {
                        return Ok(items);
                    }
                }
            }
        }
        if raw_f1.starts_with('=') {
            return Ok(Vec::new());
        }
    }

    // Inline CSV literal (`"Yes,No,Maybe"` or `Yes,No,Maybe`)
    Ok(split_csv_list(raw_f1))
}

fn parse_raw_input_for_validation(
    wb: &Workbook,
    s_idx: usize,
    coord: CellCoord,
    raw_input: &str,
) -> (CellValue, String) {
    if raw_input.is_empty() {
        return (CellValue::Empty, String::new());
    }
    if raw_input.starts_with('=') {
        if let Ok(expr) = parse_formula(raw_input) {
            let ctx = EvalContext::new(wb, s_idx, coord);
            let v = eval_to_scalar(&expr, &ctx);
            let disp = v.display_string();
            return (v, disp);
        }
        return (CellValue::Error(ExcelError::Value), raw_input.to_string());
    }
    let trimmed = raw_input.trim();
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return (CellValue::Bool(true), "TRUE".to_string());
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return (CellValue::Bool(false), "FALSE".to_string());
    }
    if let Some(err) = ExcelError::parse(trimmed) {
        return (CellValue::Error(err), err.as_str().to_string());
    }
    if let Ok(n) = trimmed.parse::<f64>() {
        if n.is_finite() {
            let norm = if n == 0.0 { 0.0 } else { n };
            return (CellValue::Number(norm), format_general_number(norm));
        }
    }
    (
        CellValue::Text(raw_input.to_string()),
        raw_input.to_string(),
    )
}

fn check_rule_against_value(
    wb: &Workbook,
    s_idx: usize,
    sheet_name: &str,
    coord: CellCoord,
    rule: &ValidationRule,
    cell_val: &CellValue,
    cell_disp: &str,
) -> Result<ValidationCheckResult, GridError> {
    let is_blank = match cell_val {
        CellValue::Empty => true,
        CellValue::Text(s) => s.is_empty(),
        _ => false,
    };
    if is_blank {
        if rule.allow_blank || rule.dv_type == ValidationType::Any {
            return Ok(ValidationCheckResult::pass(rule.dv_type));
        }
        return Ok(ValidationCheckResult::fail(rule));
    }

    let anchor = rule.anchor();
    let date_1904 = wb.date_1904();

    let passed = match rule.dv_type {
        ValidationType::Any => true,
        ValidationType::Whole => match cell_val {
            CellValue::Number(n) if n.is_finite() && (n - n.round()).abs() <= 1e-11 => {
                let Some(f1_raw) = rule.formula1.as_deref() else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let Some(b1) = eval_bound_number(
                    wb,
                    s_idx,
                    coord,
                    anchor,
                    f1_raw,
                    ValidationType::Whole,
                    Some(cell_val),
                ) else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let b2 = if rule.operator.needs_two_formulas() {
                    let Some(f2_raw) = rule.formula2.as_deref() else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    let Some(v2) = eval_bound_number(
                        wb,
                        s_idx,
                        coord,
                        anchor,
                        f2_raw,
                        ValidationType::Whole,
                        Some(cell_val),
                    ) else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    Some(v2)
                } else {
                    None
                };
                compare_numeric_operator(rule.operator, n.round(), b1, b2)
            }
            _ => false,
        },
        ValidationType::Decimal => match cell_val {
            CellValue::Number(n) if n.is_finite() => {
                let Some(f1_raw) = rule.formula1.as_deref() else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let Some(b1) = eval_bound_number(
                    wb,
                    s_idx,
                    coord,
                    anchor,
                    f1_raw,
                    ValidationType::Decimal,
                    Some(cell_val),
                ) else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let b2 = if rule.operator.needs_two_formulas() {
                    let Some(f2_raw) = rule.formula2.as_deref() else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    let Some(v2) = eval_bound_number(
                        wb,
                        s_idx,
                        coord,
                        anchor,
                        f2_raw,
                        ValidationType::Decimal,
                        Some(cell_val),
                    ) else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    Some(v2)
                } else {
                    None
                };
                compare_numeric_operator(rule.operator, *n, b1, b2)
            }
            _ => false,
        },
        ValidationType::List => {
            let items = get_validation_dropdown_items(wb, sheet_name, coord)?;
            if items.is_empty() {
                false
            } else {
                let cand = match cell_val {
                    CellValue::Number(n) => format_general_number(*n),
                    CellValue::Bool(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
                    CellValue::Text(s) => s.clone(),
                    CellValue::Error(e) => e.as_str().to_string(),
                    CellValue::Empty => String::new(),
                };
                items.iter().any(|item| item == &cand || item == cell_disp)
            }
        }
        ValidationType::Date => {
            let date_num = match cell_val {
                CellValue::Number(n) if n.is_finite() && *n >= 0.0 => Some(*n),
                CellValue::Text(s) => parse_date_string_to_serial(s, date_1904),
                _ => None,
            };
            if let Some(dn) = date_num {
                let Some(f1_raw) = rule.formula1.as_deref() else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let Some(b1) = eval_bound_number(
                    wb,
                    s_idx,
                    coord,
                    anchor,
                    f1_raw,
                    ValidationType::Date,
                    Some(cell_val),
                ) else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let b2 = if rule.operator.needs_two_formulas() {
                    let Some(f2_raw) = rule.formula2.as_deref() else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    let Some(v2) = eval_bound_number(
                        wb,
                        s_idx,
                        coord,
                        anchor,
                        f2_raw,
                        ValidationType::Date,
                        Some(cell_val),
                    ) else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    Some(v2)
                } else {
                    None
                };
                compare_numeric_operator(rule.operator, dn, b1, b2)
            } else {
                false
            }
        }
        ValidationType::Time => {
            let time_num = match cell_val {
                CellValue::Number(n) if n.is_finite() && *n >= 0.0 => {
                    Some(if *n > 1.0 { n.rem_euclid(1.0) } else { *n })
                }
                CellValue::Text(s) => parse_time_string_to_fraction(s),
                _ => None,
            };
            if let Some(tn) = time_num {
                let Some(f1_raw) = rule.formula1.as_deref() else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let Some(b1) = eval_bound_number(
                    wb,
                    s_idx,
                    coord,
                    anchor,
                    f1_raw,
                    ValidationType::Time,
                    Some(cell_val),
                ) else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let b2 = if rule.operator.needs_two_formulas() {
                    let Some(f2_raw) = rule.formula2.as_deref() else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    let Some(v2) = eval_bound_number(
                        wb,
                        s_idx,
                        coord,
                        anchor,
                        f2_raw,
                        ValidationType::Time,
                        Some(cell_val),
                    ) else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    Some(v2)
                } else {
                    None
                };
                compare_numeric_operator(rule.operator, tn, b1, b2)
            } else {
                false
            }
        }
        ValidationType::TextLength => {
            if matches!(cell_val, CellValue::Error(_)) {
                false
            } else {
                let text_len = match cell_val {
                    CellValue::Text(s) => s.chars().count(),
                    CellValue::Number(n) => format_general_number(*n).chars().count(),
                    CellValue::Bool(b) => {
                        if *b {
                            4
                        } else {
                            5
                        }
                    }
                    CellValue::Empty => 0,
                    CellValue::Error(_) => 0,
                } as f64;
                let Some(f1_raw) = rule.formula1.as_deref() else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let Some(b1) = eval_bound_number(
                    wb,
                    s_idx,
                    coord,
                    anchor,
                    f1_raw,
                    ValidationType::TextLength,
                    Some(cell_val),
                ) else {
                    return Ok(ValidationCheckResult::fail(rule));
                };
                let b2 = if rule.operator.needs_two_formulas() {
                    let Some(f2_raw) = rule.formula2.as_deref() else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    let Some(v2) = eval_bound_number(
                        wb,
                        s_idx,
                        coord,
                        anchor,
                        f2_raw,
                        ValidationType::TextLength,
                        Some(cell_val),
                    ) else {
                        return Ok(ValidationCheckResult::fail(rule));
                    };
                    Some(v2)
                } else {
                    None
                };
                compare_numeric_operator(rule.operator, text_len, b1, b2)
            }
        }
        ValidationType::Custom => {
            let Some(f1_raw) = rule
                .formula1
                .as_deref()
                .map(str::trim)
                .filter(|s| !s.is_empty())
            else {
                return Ok(ValidationCheckResult::fail(rule));
            };
            let eq_form = if f1_raw.starts_with('=') {
                f1_raw.to_string()
            } else {
                format!("={f1_raw}")
            };
            let res = eval_bound_formula(wb, s_idx, coord, anchor, &eq_form, Some(cell_val));
            match res {
                CellValue::Bool(b) => b,
                CellValue::Number(n) => n.is_finite() && n != 0.0,
                _ => false,
            }
        }
    };

    if passed {
        Ok(ValidationCheckResult::pass(rule.dv_type))
    } else {
        Ok(ValidationCheckResult::fail(rule))
    }
}

/// Validates prospective `raw_input` at `coord` on `sheet` against the active Data Validation rule.
pub fn validate_cell_input(
    wb: &Workbook,
    sheet: &str,
    coord: CellCoord,
    raw_input: &str,
) -> Result<ValidationCheckResult, GridError> {
    let _ = CellCoord::new(coord.row, coord.col)?;
    let s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let ws = wb.sheet_by_index(s_idx);
    let Some(rule) = ws.validation_rule_at(coord.row, coord.col) else {
        return Ok(ValidationCheckResult::pass(ValidationType::Any));
    };
    let (val, disp) = parse_raw_input_for_validation(wb, s_idx, coord, raw_input);
    check_rule_against_value(wb, s_idx, ws.name(), coord, rule, &val, &disp)
}

/// Scans populated cells covered by Data Validation rules on `sheet` and returns sorted coordinates
/// whose current value fails validation (matching Excel's "Circle Invalid Data").
pub fn find_invalid_cells(wb: &Workbook, sheet: &str) -> Result<Vec<CellCoord>, GridError> {
    let s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let ws = wb.sheet_by_index(s_idx);
    let rules = ws.validation_rules();
    if rules.is_empty() {
        return Ok(Vec::new());
    }
    let Some(((ur0, uc0), (ur1, uc1))) = ws.used_range() else {
        return Ok(Vec::new());
    };
    let mut seen: HashSet<CellCoord> = HashSet::new();
    let mut invalid: Vec<CellCoord> = Vec::new();
    let sheet_name = ws.name();

    for rule in rules {
        if rule.dv_type == ValidationType::Any {
            continue;
        }
        for &(tl, br) in &rule.sqref {
            let r0 = tl.row.max(ur0);
            let r1 = br.row.min(ur1);
            let c0 = tl.col.max(uc0);
            let c1 = br.col.min(uc1);
            if r0 > r1 || c0 > c1 {
                continue;
            }
            let _ = ws.visit_range_non_empty(r0, r1, c0, c1, |coord, rec| {
                if !seen.insert(coord) {
                    return ControlFlow::<()>::Continue(());
                }
                let val = wb.resolve_value(&rec.value);
                if matches!(val, CellValue::Empty) {
                    return ControlFlow::<()>::Continue(());
                }
                let disp = wb.record_display_and_color_at(ws, coord, rec).0;
                if let Ok(res) =
                    check_rule_against_value(wb, s_idx, sheet_name, coord, rule, &val, &disp)
                {
                    if !res.valid {
                        invalid.push(coord);
                    }
                }
                ControlFlow::<()>::Continue(())
            });
        }
    }

    invalid.sort_by_key(|c| (c.row, c.col));
    Ok(invalid)
}
