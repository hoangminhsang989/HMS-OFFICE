use std::fmt;

use serde::{Deserialize, Serialize};

/// Excel error literals matching display strings verbatim.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub enum ExcelError {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    Na,
    Spill,
    Calc,
}

impl ExcelError {
    pub fn as_str(&self) -> &'static str {
        match self {
            ExcelError::Null => "#NULL!",
            ExcelError::Div0 => "#DIV/0!",
            ExcelError::Value => "#VALUE!",
            ExcelError::Ref => "#REF!",
            ExcelError::Name => "#NAME?",
            ExcelError::Num => "#NUM!",
            ExcelError::Na => "#N/A",
            ExcelError::Spill => "#SPILL!",
            ExcelError::Calc => "#CALC!",
        }
    }

    /// Parses an Excel error literal case-insensitively.
    pub fn parse(s: &str) -> Option<Self> {
        match s.trim().to_ascii_uppercase().as_str() {
            "#NULL!" => Some(ExcelError::Null),
            "#DIV/0!" => Some(ExcelError::Div0),
            "#VALUE!" => Some(ExcelError::Value),
            "#REF!" => Some(ExcelError::Ref),
            "#NAME?" => Some(ExcelError::Name),
            "#NUM!" => Some(ExcelError::Num),
            "#N/A" => Some(ExcelError::Na),
            "#SPILL!" => Some(ExcelError::Spill),
            "#CALC!" => Some(ExcelError::Calc),
            _ => None,
        }
    }
}

impl fmt::Display for ExcelError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.as_str())
    }
}

/// Public cell value returned across Rust/formula boundaries.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum CellValue {
    Empty,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ExcelError),
}

impl CellValue {
    pub fn as_number(&self) -> Option<f64> {
        match self {
            CellValue::Number(n) => Some(*n),
            _ => None,
        }
    }

    pub fn display_string(&self) -> String {
        match self {
            CellValue::Empty => String::new(),
            CellValue::Number(n) => format_number(*n),
            CellValue::Text(s) => s.clone(),
            CellValue::Bool(b) => format_bool(*b).to_string(),
            CellValue::Error(e) => e.as_str().to_string(),
        }
    }
}

/// Index into `SharedStringTable`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct StringId(pub u32);

/// Compact internal cell storage value supporting workbook string interning.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum StoredValue {
    Empty,
    Number(f64),
    SharedText(StringId),
    InlineText(String),
    Bool(bool),
    Error(ExcelError),
}

/// Per-cell record stored inside sparse sheet tiles.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CellRecord {
    pub value: StoredValue,
    pub formula: Option<String>,
    pub style_id: u32,
}

impl CellRecord {
    pub fn new(value: StoredValue) -> Self {
        Self {
            value,
            formula: None,
            style_id: 0,
        }
    }

    pub fn new_formula(formula: String) -> Self {
        Self {
            value: StoredValue::Empty,
            formula: Some(formula),
            style_id: 0,
        }
    }

    pub fn empty_with_style(style_id: u32) -> Self {
        Self {
            value: StoredValue::Empty,
            formula: None,
            style_id,
        }
    }

    pub fn has_content(&self) -> bool {
        !matches!(self.value, StoredValue::Empty) || self.formula.is_some()
    }

    pub fn is_empty(&self) -> bool {
        matches!(self.value, StoredValue::Empty) && self.formula.is_none() && self.style_id == 0
    }
}

pub(crate) fn format_number(n: f64) -> String {
    let normalized = if n == 0.0 { 0.0 } else { n };
    normalized.to_string()
}

pub(crate) fn format_bool(b: bool) -> &'static str {
    if b {
        "TRUE"
    } else {
        "FALSE"
    }
}
