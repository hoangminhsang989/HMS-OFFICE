use std::cmp::Ordering;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::ControlFlow;

use serde::{Deserialize, Serialize};

use crate::format::{serial_to_date, today_serial, weekday_sun0};
use crate::formula::eval::{coerce_to_number, eval_to_scalar, excel_compare, EvalContext};
use crate::formula::{parse_formula, shift_formula, Expr};
use crate::{MAX_COLS, MAX_ROWS};

use super::cell::{CellValue, ExcelError};
use super::coord::{col_to_letters, letters_to_col, CellCoord};
use super::sheet::{ranges_overlap, Worksheet};
use super::style::{validate_rgb, DxfBorders, DxfStyle, FillPattern, UnderlineStyle};
use super::workbook::Workbook;
use super::GridError;

const fn default_true() -> bool {
    true
}

const fn default_rank_10() -> u32 {
    10
}

#[inline]
fn canonical_f64_bits(v: f64) -> u64 {
    (if v == 0.0 { 0.0 } else { v }).to_bits()
}

typelib_enum! {
    /// Conditional formatting rule kind matching Excel `XlFormatConditionType`.
    pub enum CfType (default = CellValue) {
        CellValue => ("cell_is", "xlCellValue", 1),
        Expression => ("expression", "xlExpression", 2),
        ColorScale => ("color_scale", "xlColorScale", 3),
        DataBar => ("data_bar", "xlDatabar", 4),
        Top10 => ("top10", "xlTop10", 5),
        IconSets => ("icon_set", "xlIconSets", 6),
        UniqueValues => ("unique_values", "xlUniqueValues", 8),
        TextString => ("contains_text", "xlTextString", 9),
        Blanks => ("contains_blanks", "xlBlanksCondition", 10),
        TimePeriod => ("time_period", "xlTimePeriod", 11),
        AboveAverage => ("above_average", "xlAboveAverageCondition", 12),
        NoBlanks => ("not_contains_blanks", "xlNoBlanksCondition", 13),
        Errors => ("contains_errors", "xlErrorsCondition", 16),
        NoErrors => ("not_contains_errors", "xlNoErrorsCondition", 17),
    }
}

typelib_enum! {
    /// Comparison operator for `CellIs` matching Excel `XlFormatConditionOperator`.
    pub enum CfOperator (default = Equal) {
        Between => ("between", "xlBetween", 1),
        NotBetween => ("not_between", "xlNotBetween", 2),
        Equal => ("equal", "xlEqual", 3),
        NotEqual => ("not_equal", "xlNotEqual", 4),
        Greater => ("greater_than", "xlGreater", 5),
        Less => ("less_than", "xlLess", 6),
        GreaterEqual => ("greater_than_or_equal", "xlGreaterEqual", 7),
        LessEqual => ("less_than_or_equal", "xlLessEqual", 8),
    }
}

impl CfOperator {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Between => "between",
            Self::NotBetween => "notBetween",
            Self::Equal => "equal",
            Self::NotEqual => "notEqual",
            Self::Greater => "greaterThan",
            Self::Less => "lessThan",
            Self::GreaterEqual => "greaterThanOrEqual",
            Self::LessEqual => "lessThanOrEqual",
        }
    }

    pub const fn needs_two_formulas(self) -> bool {
        matches!(self, Self::Between | Self::NotBetween)
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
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
            "between" => Some(Self::Between),
            "notbetween" | "not_between" => Some(Self::NotBetween),
            "equal" | "equals" | "eq" | "=" | "==" => Some(Self::Equal),
            "notequal" | "not_equal" | "ne" | "<>" | "!=" => Some(Self::NotEqual),
            "greater" | "greaterthan" | "greater_than" | "gt" | ">" => Some(Self::Greater),
            "less" | "lessthan" | "less_than" | "lt" | "<" => Some(Self::Less),
            "greaterequal"
            | "greaterthanorequal"
            | "greater_equal"
            | "greater_than_or_equal"
            | "gte"
            | "ge"
            | ">=" => Some(Self::GreaterEqual),
            "lessequal" | "lessthanorequal" | "less_equal" | "less_than_or_equal" | "lte"
            | "le" | "<=" => Some(Self::LessEqual),
            _ => None,
        };
        matched.ok_or_else(|| {
            GridError::InvalidConditionalFormat(format!("unknown CF operator '{s}'"))
        })
    }
}

typelib_enum! {
    /// Text matching operator matching Excel `XlContainsOperator`.
    pub enum CfTextOperator (default = ContainsText) {
        ContainsText => ("contains_text", "xlContains", 0),
        NotContains => ("not_contains", "xlDoesNotContain", 1),
        BeginsWith => ("begins_with", "xlBeginsWith", 2),
        EndsWith => ("ends_with", "xlEndsWith", 3),
    }
}

impl CfTextOperator {
    pub const fn as_ooxml_type_str(self) -> &'static str {
        match self {
            Self::ContainsText => "containsText",
            Self::NotContains => "notContainsText",
            Self::BeginsWith => "beginsWith",
            Self::EndsWith => "endsWith",
        }
    }

    pub const fn as_ooxml_operator_str(self) -> &'static str {
        match self {
            Self::ContainsText => "containsText",
            Self::NotContains => "notContains",
            Self::BeginsWith => "beginsWith",
            Self::EndsWith => "endsWith",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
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
            "contains" | "containstext" | "contains_text" => Some(Self::ContainsText),
            "notcontains" | "notcontainstext" | "not_contains" | "not_contains_text"
            | "doesnotcontain" | "does_not_contain" => Some(Self::NotContains),
            "beginswith" | "begins_with" | "startswith" | "starts_with" => Some(Self::BeginsWith),
            "endswith" | "ends_with" => Some(Self::EndsWith),
            _ => None,
        };
        matched.ok_or_else(|| {
            GridError::InvalidConditionalFormat(format!("unknown CF text operator '{s}'"))
        })
    }
}

typelib_enum! {
    /// Relative date period matching Excel `XlTimePeriods`.
    pub enum CfTimePeriod (default = Today) {
        Today => ("today", "xlToday", 0),
        Yesterday => ("yesterday", "xlYesterday", 1),
        Last7Days => ("last_7_days", "xlLast7Days", 2),
        ThisWeek => ("this_week", "xlThisWeek", 3),
        LastWeek => ("last_week", "xlLastWeek", 4),
        LastMonth => ("last_month", "xlLastMonth", 5),
        Tomorrow => ("tomorrow", "xlTomorrow", 6),
        NextWeek => ("next_week", "xlNextWeek", 7),
        NextMonth => ("next_month", "xlNextMonth", 8),
        ThisMonth => ("this_month", "xlThisMonth", 9),
    }
}

impl CfTimePeriod {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Today => "today",
            Self::Yesterday => "yesterday",
            Self::Last7Days => "last7Days",
            Self::ThisWeek => "thisWeek",
            Self::LastWeek => "lastWeek",
            Self::LastMonth => "lastMonth",
            Self::Tomorrow => "tomorrow",
            Self::NextWeek => "nextWeek",
            Self::NextMonth => "nextMonth",
            Self::ThisMonth => "thisMonth",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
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
            "today" => Some(Self::Today),
            "yesterday" => Some(Self::Yesterday),
            "last7days" | "last_7_days" => Some(Self::Last7Days),
            "thisweek" | "this_week" => Some(Self::ThisWeek),
            "lastweek" | "last_week" => Some(Self::LastWeek),
            "lastmonth" | "last_month" => Some(Self::LastMonth),
            "tomorrow" => Some(Self::Tomorrow),
            "nextweek" | "next_week" => Some(Self::NextWeek),
            "nextmonth" | "next_month" => Some(Self::NextMonth),
            "thismonth" | "this_month" => Some(Self::ThisMonth),
            _ => None,
        };
        matched.ok_or_else(|| {
            GridError::InvalidConditionalFormat(format!("unknown CF time period '{s}'"))
        })
    }
}

typelib_enum! {
    /// Conditional formatting value object (`<cfvo>`) type matching Excel `XlConditionValueTypes`.
    pub enum CfvoType (default = Num) {
        None => ("none", "xlConditionValueNone", -1),
        Num => ("num", "xlConditionValueNumber", 0),
        Min => ("min", "xlConditionValueLowestValue", 1),
        Max => ("max", "xlConditionValueHighestValue", 2),
        Percent => ("percent", "xlConditionValuePercent", 3),
        Formula => ("formula", "xlConditionValueFormula", 4),
        Percentile => ("percentile", "xlConditionValuePercentile", 5),
        AutoMin => ("auto_min", "xlConditionValueAutomaticMin", 6),
        AutoMax => ("auto_max", "xlConditionValueAutomaticMax", 7),
    }
}

impl CfvoType {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Num => "num",
            Self::Min => "min",
            Self::Max => "max",
            Self::Percent => "percent",
            Self::Formula => "formula",
            Self::Percentile => "percentile",
            Self::AutoMin => "autoMin",
            Self::AutoMax => "autoMax",
        }
    }

    pub const fn as_legacy_ooxml_str(self) -> &'static str {
        match self {
            Self::AutoMin => "min",
            Self::AutoMax => "max",
            other => other.as_ooxml_str(),
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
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
            "none" => Some(Self::None),
            "num" | "number" => Some(Self::Num),
            "min" | "lowest" | "lowestvalue" | "lowest_value" => Some(Self::Min),
            "max" | "highest" | "highestvalue" | "highest_value" => Some(Self::Max),
            "percent" => Some(Self::Percent),
            "formula" => Some(Self::Formula),
            "percentile" => Some(Self::Percentile),
            "automin" | "auto_min" | "automaticmin" | "automatic_min" => Some(Self::AutoMin),
            "automax" | "auto_max" | "automaticmax" | "automatic_max" => Some(Self::AutoMax),
            _ => None,
        };
        matched
            .ok_or_else(|| GridError::InvalidConditionalFormat(format!("unknown CFVO type '{s}'")))
    }
}

typelib_enum! {
    /// Icon set family matching Excel `XlIconSet`.
    pub enum CfIconSetType (default = TrafficLights1_3) {
        CustomSet => ("custom", "xlCustomSet", -1),
        Arrows3 => ("3Arrows", "xl3Arrows", 1),
        ArrowsGray3 => ("3ArrowsGray", "xl3ArrowsGray", 2),
        Flags3 => ("3Flags", "xl3Flags", 3),
        TrafficLights1_3 => ("3TrafficLights1", "xl3TrafficLights1", 4),
        TrafficLights2_3 => ("3TrafficLights2", "xl3TrafficLights2", 5),
        Signs3 => ("3Signs", "xl3Signs", 6),
        Symbols3 => ("3Symbols", "xl3Symbols", 7),
        Symbols2_3 => ("3Symbols2", "xl3Symbols2", 8),
        Arrows4 => ("4Arrows", "xl4Arrows", 9),
        ArrowsGray4 => ("4ArrowsGray", "xl4ArrowsGray", 10),
        RedToBlack4 => ("4RedToBlack", "xl4RedToBlack", 11),
        Rating4 => ("4Rating", "xl4CRV", 12),
        TrafficLights4 => ("4TrafficLights", "xl4TrafficLights", 13),
        Arrows5 => ("5Arrows", "xl5Arrows", 14),
        ArrowsGray5 => ("5ArrowsGray", "xl5ArrowsGray", 15),
        Rating5 => ("5Rating", "xl5CRV", 16),
        Quarters5 => ("5Quarters", "xl5Quarters", 17),
        Stars3 => ("3Stars", "xl3Stars", 18),
        Triangles3 => ("3Triangles", "xl3Triangles", 19),
        Boxes5 => ("5Boxes", "xl5Boxes", 20),
    }
}

impl CfIconSetType {
    pub const fn as_ooxml_str(self) -> &'static str {
        self.as_str()
    }

    /// Excel 2010+ icon sets (`3Stars`, `3Triangles`, `5Boxes`) MUST be written in
    /// `<extLst><x14:conditionalFormattings><x14:iconSet>` rather than legacy `<conditionalFormatting>`.
    pub const fn is_x14_only(self) -> bool {
        matches!(self, Self::Stars3 | Self::Triangles3 | Self::Boxes5)
    }

    pub const fn icon_count(self) -> usize {
        match self {
            Self::Arrows4
            | Self::ArrowsGray4
            | Self::RedToBlack4
            | Self::Rating4
            | Self::TrafficLights4 => 4,
            Self::Arrows5 | Self::ArrowsGray5 | Self::Rating5 | Self::Quarters5 | Self::Boxes5 => 5,
            _ => 3,
        }
    }

    pub fn default_thresholds(self) -> Vec<Cfvo> {
        match self.icon_count() {
            4 => vec![
                Cfvo::percent(0.0),
                Cfvo::percent(25.0),
                Cfvo::percent(50.0),
                Cfvo::percent(75.0),
            ],
            5 => vec![
                Cfvo::percent(0.0),
                Cfvo::percent(20.0),
                Cfvo::percent(40.0),
                Cfvo::percent(60.0),
                Cfvo::percent(80.0),
            ],
            _ => vec![Cfvo::percent(0.0), Cfvo::percent(33.0), Cfvo::percent(67.0)],
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if let Some(v) = Self::parse_str(norm) {
            return Ok(v);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let compact = norm.to_ascii_lowercase().replace(['_', '-', ' '], "");
        let matched = match compact.as_str() {
            "custom" | "customset" => Some(Self::CustomSet),
            "3arrows" => Some(Self::Arrows3),
            "3arrowsgray" | "3arrowsgrey" => Some(Self::ArrowsGray3),
            "3flags" => Some(Self::Flags3),
            "3trafficlights1" | "3trafficlights" => Some(Self::TrafficLights1_3),
            "3trafficlights2" => Some(Self::TrafficLights2_3),
            "3signs" => Some(Self::Signs3),
            "3symbols" => Some(Self::Symbols3),
            "3symbols2" => Some(Self::Symbols2_3),
            "4arrows" => Some(Self::Arrows4),
            "4arrowsgray" | "4arrowsgrey" => Some(Self::ArrowsGray4),
            "4redtoblack" => Some(Self::RedToBlack4),
            "4rating" | "4crv" => Some(Self::Rating4),
            "4trafficlights" => Some(Self::TrafficLights4),
            "5arrows" => Some(Self::Arrows5),
            "5arrowsgray" | "5arrowsgrey" => Some(Self::ArrowsGray5),
            "5rating" | "5crv" => Some(Self::Rating5),
            "5quarters" => Some(Self::Quarters5),
            "3stars" => Some(Self::Stars3),
            "3triangles" => Some(Self::Triangles3),
            "5boxes" => Some(Self::Boxes5),
            _ => None,
        };
        matched.ok_or_else(|| {
            GridError::InvalidConditionalFormat(format!("unknown CF icon set '{s}'"))
        })
    }
}

/// Conditional formatting threshold value object (`<cfvo>`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Cfvo {
    pub cfvo_type: CfvoType,
    #[serde(default)]
    pub val: Option<String>,
    #[serde(default = "default_true")]
    pub gte: bool,
}

impl Cfvo {
    pub fn min() -> Self {
        Self {
            cfvo_type: CfvoType::Min,
            val: None,
            gte: true,
        }
    }

    pub fn max() -> Self {
        Self {
            cfvo_type: CfvoType::Max,
            val: None,
            gte: true,
        }
    }

    pub fn auto_min() -> Self {
        Self {
            cfvo_type: CfvoType::AutoMin,
            val: None,
            gte: true,
        }
    }

    pub fn auto_max() -> Self {
        Self {
            cfvo_type: CfvoType::AutoMax,
            val: None,
            gte: true,
        }
    }

    pub fn num(v: f64) -> Self {
        Self {
            cfvo_type: CfvoType::Num,
            val: Some(if v == 0.0 { 0.0 } else { v }.to_string()),
            gte: true,
        }
    }

    pub fn percent(v: f64) -> Self {
        Self {
            cfvo_type: CfvoType::Percent,
            val: Some(if v == 0.0 { 0.0 } else { v }.to_string()),
            gte: true,
        }
    }

    pub fn percentile(v: f64) -> Self {
        Self {
            cfvo_type: CfvoType::Percentile,
            val: Some(if v == 0.0 { 0.0 } else { v }.to_string()),
            gte: true,
        }
    }

    pub fn formula(expr: impl Into<String>) -> Self {
        Self {
            cfvo_type: CfvoType::Formula,
            val: Some(expr.into()),
            gte: true,
        }
    }
}

/// Conditional formatting rule payload (`<cfRule>`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "snake_case")]
pub enum CfRuleKind {
    CellIs {
        operator: CfOperator,
        formula1: String,
        #[serde(default)]
        formula2: Option<String>,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    Expression {
        formula: String,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    TextRule {
        op: CfTextOperator,
        text: String,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    Blanks {
        #[serde(default)]
        invert: bool,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    Errors {
        #[serde(default)]
        invert: bool,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    TimePeriod {
        period: CfTimePeriod,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    TopBottom {
        #[serde(default)]
        bottom: bool,
        #[serde(default)]
        percent: bool,
        #[serde(default = "default_rank_10")]
        rank: u32,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    AboveAverage {
        #[serde(default = "default_true")]
        above: bool,
        #[serde(default)]
        equal_average: bool,
        #[serde(default)]
        std_dev: Option<u8>,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    UniqueDuplicate {
        #[serde(default)]
        unique: bool,
        #[serde(default)]
        dxf_id: Option<u32>,
    },
    DataBar {
        min_cfvo: Cfvo,
        max_cfvo: Cfvo,
        color_rgb: u32,
        #[serde(default)]
        negative_color_rgb: Option<u32>,
        #[serde(default = "default_true")]
        gradient: bool,
        #[serde(default = "default_true")]
        show_value: bool,
        #[serde(default)]
        border_color_rgb: Option<u32>,
    },
    ColorScale {
        points: Vec<(Cfvo, u32)>,
    },
    IconSet {
        icon_set: CfIconSetType,
        thresholds: Vec<Cfvo>,
        #[serde(default)]
        reverse: bool,
        #[serde(default = "default_true")]
        show_value: bool,
    },
}

impl CfRuleKind {
    pub fn cf_type(&self) -> CfType {
        match self {
            Self::CellIs { .. } => CfType::CellValue,
            Self::Expression { .. } => CfType::Expression,
            Self::TextRule { .. } => CfType::TextString,
            Self::Blanks { invert: false, .. } => CfType::Blanks,
            Self::Blanks { invert: true, .. } => CfType::NoBlanks,
            Self::Errors { invert: false, .. } => CfType::Errors,
            Self::Errors { invert: true, .. } => CfType::NoErrors,
            Self::TimePeriod { .. } => CfType::TimePeriod,
            Self::TopBottom { .. } => CfType::Top10,
            Self::AboveAverage { .. } => CfType::AboveAverage,
            Self::UniqueDuplicate { .. } => CfType::UniqueValues,
            Self::DataBar { .. } => CfType::DataBar,
            Self::ColorScale { .. } => CfType::ColorScale,
            Self::IconSet { .. } => CfType::IconSets,
        }
    }

    pub fn dxf_id(&self) -> Option<u32> {
        match self {
            Self::CellIs { dxf_id, .. }
            | Self::Expression { dxf_id, .. }
            | Self::TextRule { dxf_id, .. }
            | Self::Blanks { dxf_id, .. }
            | Self::Errors { dxf_id, .. }
            | Self::TimePeriod { dxf_id, .. }
            | Self::TopBottom { dxf_id, .. }
            | Self::AboveAverage { dxf_id, .. }
            | Self::UniqueDuplicate { dxf_id, .. } => *dxf_id,
            Self::DataBar { .. } | Self::ColorScale { .. } | Self::IconSet { .. } => None,
        }
    }

    pub fn set_dxf_id(&mut self, next: Option<u32>) {
        match self {
            Self::CellIs { dxf_id, .. }
            | Self::Expression { dxf_id, .. }
            | Self::TextRule { dxf_id, .. }
            | Self::Blanks { dxf_id, .. }
            | Self::Errors { dxf_id, .. }
            | Self::TimePeriod { dxf_id, .. }
            | Self::TopBottom { dxf_id, .. }
            | Self::AboveAverage { dxf_id, .. }
            | Self::UniqueDuplicate { dxf_id, .. } => *dxf_id = next,
            Self::DataBar { .. } | Self::ColorScale { .. } | Self::IconSet { .. } => {}
        }
    }

    pub fn remap_dxf_id(&mut self, map: &[u32]) {
        let remap = |slot: &mut Option<u32>| {
            if let Some(id) = *slot {
                *slot = map.get(id as usize).copied();
            }
        };
        match self {
            Self::CellIs { dxf_id, .. }
            | Self::Expression { dxf_id, .. }
            | Self::TextRule { dxf_id, .. }
            | Self::Blanks { dxf_id, .. }
            | Self::Errors { dxf_id, .. }
            | Self::TimePeriod { dxf_id, .. }
            | Self::TopBottom { dxf_id, .. }
            | Self::AboveAverage { dxf_id, .. }
            | Self::UniqueDuplicate { dxf_id, .. } => remap(dxf_id),
            Self::DataBar { .. } | Self::ColorScale { .. } | Self::IconSet { .. } => {}
        }
    }
}

/// Worksheet conditional formatting rule bound to one or more rectangular cell ranges (`sqref`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ConditionalFormatRule {
    pub id: u32,
    pub sqref: Vec<(CellCoord, CellCoord)>,
    pub priority: u32,
    #[serde(default)]
    pub stop_if_true: bool,
    pub kind: CfRuleKind,
}

impl ConditionalFormatRule {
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

    /// Top-left anchor cell across all ranges in `sqref`, matching Excel's relative CF anchor.
    pub fn anchor(&self) -> CellCoord {
        let min_r = self.sqref.iter().map(|(tl, _)| tl.row).min().unwrap_or(0);
        let min_c = self.sqref.iter().map(|(tl, _)| tl.col).min().unwrap_or(0);
        CellCoord {
            row: min_r,
            col: min_c,
        }
    }
}

/// Evaluated Data Bar rendering parameters for a single cell.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DataBarVisual {
    pub ratio: f64,
    pub axis_ratio: f64,
    pub is_negative: bool,
    pub color_rgb: u32,
    pub gradient: bool,
    pub border_color_rgb: Option<u32>,
}

/// Evaluated Icon Set icon selection for a single cell.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct IconSetVisual {
    pub icon_set: CfIconSetType,
    pub icon_index: usize,
}

/// Combined conditional formatting visual overrides evaluated for a single viewport cell.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CfCellVisual {
    pub font_bold: Option<bool>,
    pub font_italic: Option<bool>,
    pub font_underline: Option<UnderlineStyle>,
    pub font_strikethrough: Option<bool>,
    pub font_color_rgb: Option<u32>,
    pub fill_pattern: Option<FillPattern>,
    pub fill_fg_rgb: Option<u32>,
    pub fill_bg_rgb: Option<u32>,
    pub borders: Option<DxfBorders>,
    pub num_fmt: Option<String>,
    pub data_bar: Option<DataBarVisual>,
    pub color_scale_rgb: Option<u32>,
    pub icon_set: Option<IconSetVisual>,
    pub show_value: bool,
}

impl Default for CfCellVisual {
    fn default() -> Self {
        Self {
            font_bold: None,
            font_italic: None,
            font_underline: None,
            font_strikethrough: None,
            font_color_rgb: None,
            fill_pattern: None,
            fill_fg_rgb: None,
            fill_bg_rgb: None,
            borders: None,
            num_fmt: None,
            data_bar: None,
            color_scale_rgb: None,
            icon_set: None,
            show_value: true,
        }
    }
}

impl CfCellVisual {
    fn apply_dxf(&mut self, dxf: &DxfStyle) {
        if let Some(font) = &dxf.font {
            if self.font_bold.is_none() {
                self.font_bold = font.bold;
            }
            if self.font_italic.is_none() {
                self.font_italic = font.italic;
            }
            if self.font_underline.is_none() {
                self.font_underline = font.underline;
            }
            if self.font_strikethrough.is_none() {
                self.font_strikethrough = font.strikethrough;
            }
            if self.font_color_rgb.is_none() {
                self.font_color_rgb = font.color_rgb;
            }
        }
        if let Some(fill) = &dxf.fill {
            if self.fill_pattern.is_none() {
                self.fill_pattern = fill.pattern;
            }
            if self.fill_fg_rgb.is_none() {
                self.fill_fg_rgb = fill.fg_rgb.or(fill.bg_rgb);
            }
            if self.fill_bg_rgb.is_none() {
                self.fill_bg_rgb = fill.bg_rgb;
            }
        }
        if let Some(bd) = &dxf.borders {
            match &mut self.borders {
                None => self.borders = Some(*bd),
                Some(existing) => {
                    if existing.left.is_none() {
                        existing.left = bd.left;
                    }
                    if existing.right.is_none() {
                        existing.right = bd.right;
                    }
                    if existing.top.is_none() {
                        existing.top = bd.top;
                    }
                    if existing.bottom.is_none() {
                        existing.bottom = bd.bottom;
                    }
                    if existing.diagonal_down.is_none() {
                        existing.diagonal_down = bd.diagonal_down;
                    }
                    if existing.diagonal_up.is_none() {
                        existing.diagonal_up = bd.diagonal_up;
                    }
                }
            }
        }
        if self.num_fmt.is_none() {
            if let Some(fmt) = &dxf.num_fmt {
                self.num_fmt = Some(fmt.clone());
            }
        }
    }
}

/// Normalizes rectangular ranges in `sqref` (`tl <= br`) and rejects empty lists.
pub fn normalize_sqref(
    ranges: Vec<(CellCoord, CellCoord)>,
) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
    if ranges.is_empty() {
        return Err(GridError::InvalidConditionalFormat(
            "conditional formatting sqref cannot be empty".to_string(),
        ));
    }
    let mut out = Vec::with_capacity(ranges.len());
    for (a, b) in ranges {
        let _ = CellCoord::new(a.row, a.col)?;
        let _ = CellCoord::new(b.row, b.col)?;
        out.push((
            CellCoord {
                row: a.row.min(b.row),
                col: a.col.min(b.col),
            },
            CellCoord {
                row: a.row.max(b.row),
                col: a.col.max(b.col),
            },
        ));
    }
    Ok(out)
}

fn parse_col_letters_only(tok: &str) -> Option<u16> {
    let clean = tok.trim().trim_start_matches('$');
    if clean.is_empty() || !clean.bytes().all(|b| b.is_ascii_alphabetic()) {
        return None;
    }
    letters_to_col(clean).ok()
}

fn parse_row_1based_only(tok: &str) -> Option<u32> {
    let clean = tok.trim().trim_start_matches('$');
    if clean.is_empty() || !clean.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let r1: u32 = clean.parse().ok()?;
    if r1 == 0 || r1 > MAX_ROWS {
        return None;
    }
    Some(r1 - 1)
}

pub fn parse_sqref_token(tok: &str) -> Result<(CellCoord, CellCoord), GridError> {
    let trimmed = tok.trim();
    if trimmed.is_empty() {
        return Err(GridError::InvalidConditionalFormat(
            "empty sqref range token".to_string(),
        ));
    }
    let pair = match trimmed.split_once(':') {
        Some((left, right)) => {
            if let (Some(c0), Some(c1)) =
                (parse_col_letters_only(left), parse_col_letters_only(right))
            {
                (
                    CellCoord { row: 0, col: c0 },
                    CellCoord {
                        row: MAX_ROWS - 1,
                        col: c1,
                    },
                )
            } else if let (Some(r0), Some(r1)) =
                (parse_row_1based_only(left), parse_row_1based_only(right))
            {
                (
                    CellCoord { row: r0, col: 0 },
                    CellCoord {
                        row: r1,
                        col: MAX_COLS - 1,
                    },
                )
            } else {
                (
                    CellCoord::from_a1(left.trim())?,
                    CellCoord::from_a1(right.trim())?,
                )
            }
        }
        None => {
            let single = CellCoord::from_a1(trimmed)?;
            (single, single)
        }
    };
    Ok((
        CellCoord {
            row: pair.0.row.min(pair.1.row),
            col: pair.0.col.min(pair.1.col),
        },
        CellCoord {
            row: pair.0.row.max(pair.1.row),
            col: pair.0.col.max(pair.1.col),
        },
    ))
}

/// Parses space-separated OOXML `sqref` string (e.g. `"A1:A5 C1:C5"` or `"A:A"`).
pub fn parse_sqref_str(s: &str) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
    let mut ranges = Vec::new();
    for tok in s.split_whitespace() {
        ranges.push(parse_sqref_token(tok)?);
    }
    normalize_sqref(ranges)
}

/// Formats `sqref` ranges as a space-separated OOXML `sqref` attribute string.
pub fn format_sqref_str(ranges: &[(CellCoord, CellCoord)]) -> String {
    ranges
        .iter()
        .map(|&(tl, br)| format_single_sqref_range(tl, br))
        .collect::<Vec<_>>()
        .join(" ")
}

fn format_single_sqref_range(tl: CellCoord, br: CellCoord) -> String {
    if tl.row == 0 && br.row == MAX_ROWS - 1 {
        format!("{}:{}", col_to_letters(tl.col), col_to_letters(br.col))
    } else if tl.col == 0 && br.col == MAX_COLS - 1 {
        format!("{}:{}", tl.row + 1, br.row + 1)
    } else if tl == br {
        tl.to_a1()
    } else {
        format!("{}:{}", tl.to_a1(), br.to_a1())
    }
}

/// Subtracts rectangular region `(cut_tl, cut_br)` from `sqref` (used by partial `ClearCfRulesCommand`).
pub fn subtract_rect_from_sqref(
    sqref: &[(CellCoord, CellCoord)],
    cut_tl: CellCoord,
    cut_br: CellCoord,
) -> Vec<(CellCoord, CellCoord)> {
    let c_tl = CellCoord {
        row: cut_tl.row.min(cut_br.row),
        col: cut_tl.col.min(cut_br.col),
    };
    let c_br = CellCoord {
        row: cut_tl.row.max(cut_br.row),
        col: cut_tl.col.max(cut_br.col),
    };
    let mut out = Vec::new();
    for &(tl, br) in sqref {
        if !ranges_overlap((tl, br), (c_tl, c_br)) {
            out.push((tl, br));
            continue;
        }
        let ir0 = tl.row.max(c_tl.row);
        let ir1 = br.row.min(c_br.row);
        let ic0 = tl.col.max(c_tl.col);
        let ic1 = br.col.min(c_br.col);
        if tl.row < ir0 {
            out.push((
                tl,
                CellCoord {
                    row: ir0 - 1,
                    col: br.col,
                },
            ));
        }
        if ir1 < br.row {
            out.push((
                CellCoord {
                    row: ir1 + 1,
                    col: tl.col,
                },
                br,
            ));
        }
        if tl.col < ic0 {
            out.push((
                CellCoord {
                    row: ir0,
                    col: tl.col,
                },
                CellCoord {
                    row: ir1,
                    col: ic0 - 1,
                },
            ));
        }
        if ic1 < br.col {
            out.push((
                CellCoord {
                    row: ir0,
                    col: ic1 + 1,
                },
                CellCoord {
                    row: ir1,
                    col: br.col,
                },
            ));
        }
    }
    out
}

/// Validates structural invariants of a `ConditionalFormatRule` against `wb`.
pub fn validate_cf_rule(wb: &Workbook, rule: &ConditionalFormatRule) -> Result<(), GridError> {
    if rule.sqref.is_empty() {
        return Err(GridError::InvalidConditionalFormat(
            "conditional formatting rule requires non-empty sqref".to_string(),
        ));
    }
    for &(tl, br) in &rule.sqref {
        let _ = CellCoord::new(tl.row, tl.col)?;
        let _ = CellCoord::new(br.row, br.col)?;
        if tl.row > br.row || tl.col > br.col {
            return Err(GridError::InvalidConditionalFormat(
                "sqref range top-left exceeds bottom-right".to_string(),
            ));
        }
    }
    if let Some(dxf_id) = rule.kind.dxf_id() {
        if wb.get_dxf(dxf_id).is_none() {
            return Err(GridError::InvalidConditionalFormat(format!(
                "unknown dxf_id {dxf_id}"
            )));
        }
    }
    match &rule.kind {
        CfRuleKind::CellIs {
            operator,
            formula1,
            formula2,
            ..
        } => {
            if formula1.trim().is_empty() {
                return Err(GridError::InvalidConditionalFormat(
                    "cellIs rule requires formula1".to_string(),
                ));
            }
            if operator.needs_two_formulas()
                && formula2.as_deref().map(str::trim).unwrap_or("").is_empty()
            {
                return Err(GridError::InvalidConditionalFormat(format!(
                    "cellIs {:?} requires formula2",
                    operator
                )));
            }
        }
        CfRuleKind::Expression { formula, .. } => {
            if formula.trim().is_empty() {
                return Err(GridError::InvalidConditionalFormat(
                    "expression rule requires formula".to_string(),
                ));
            }
        }
        CfRuleKind::TopBottom { rank, .. } => {
            if *rank == 0 {
                return Err(GridError::InvalidConditionalFormat(
                    "topBottom rank must be >= 1".to_string(),
                ));
            }
        }
        CfRuleKind::AboveAverage { std_dev, .. } => {
            if let Some(sd) = std_dev {
                if *sd > 3 {
                    return Err(GridError::InvalidConditionalFormat(format!(
                        "aboveAverage std_dev {sd} out of range (0..=3)"
                    )));
                }
            }
        }
        CfRuleKind::DataBar {
            color_rgb,
            negative_color_rgb,
            border_color_rgb,
            ..
        } => {
            validate_rgb(*color_rgb)?;
            if let Some(c) = negative_color_rgb {
                validate_rgb(*c)?;
            }
            if let Some(c) = border_color_rgb {
                validate_rgb(*c)?;
            }
        }
        CfRuleKind::ColorScale { points } => {
            if points.len() < 2 {
                return Err(GridError::InvalidConditionalFormat(
                    "colorScale requires at least 2 stop points".to_string(),
                ));
            }
            for &(_, rgb) in points {
                validate_rgb(rgb)?;
            }
        }
        CfRuleKind::IconSet { thresholds, .. } => {
            if thresholds.len() < 2 {
                return Err(GridError::InvalidConditionalFormat(
                    "iconSet requires at least 2 thresholds".to_string(),
                ));
            }
        }
        CfRuleKind::TextRule { .. }
        | CfRuleKind::Blanks { .. }
        | CfRuleKind::Errors { .. }
        | CfRuleKind::TimePeriod { .. }
        | CfRuleKind::UniqueDuplicate { .. } => {}
    }
    Ok(())
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum UniqueKey {
    Number(u64),
    Text(String),
    Bool(bool),
    Error(ExcelError),
}

enum PrecomputedRule {
    Direct,
    TopBottom {
        bottom: bool,
        cutoff: Option<f64>,
    },
    AboveAverage {
        above: bool,
        equal_average: bool,
        threshold: Option<f64>,
    },
    UniqueDuplicate {
        unique: bool,
        counts: HashMap<UniqueKey, usize>,
    },
    DataBar {
        min_bound: Option<f64>,
        max_bound: Option<f64>,
        color_rgb: u32,
        negative_color_rgb: Option<u32>,
        gradient: bool,
        show_value: bool,
        border_color_rgb: Option<u32>,
    },
    ColorScale {
        points: Vec<(f64, u32)>,
    },
    IconSet {
        icon_set: CfIconSetType,
        thresholds: Vec<(f64, bool)>,
        reverse: bool,
        show_value: bool,
    },
}

fn visit_sqref_clipped_non_empty<F>(
    wb: &Workbook,
    ws: &Worksheet,
    sqref: &[(CellCoord, CellCoord)],
    mut f: F,
) where
    F: FnMut(CellCoord, CellValue),
{
    let Some(((ur0, uc0), (ur1, uc1))) = ws.used_range() else {
        return;
    };
    let mut seen: HashSet<CellCoord> = HashSet::new();
    let multi = sqref.len() > 1;
    for &(tl, br) in sqref {
        let r0 = tl.row.max(ur0);
        let r1 = br.row.min(ur1);
        let c0 = tl.col.max(uc0);
        let c1 = br.col.min(uc1);
        if r0 > r1 || c0 > c1 {
            continue;
        }
        let _ = ws.visit_range_non_empty(r0, r1, c0, c1, |coord, rec| {
            if multi && !seen.insert(coord) {
                return ControlFlow::<()>::Continue(());
            }
            let val = wb.resolve_value(&rec.value);
            f(coord, val);
            ControlFlow::<()>::Continue(())
        });
    }
}

fn collect_sorted_numbers(
    wb: &Workbook,
    ws: &Worksheet,
    sqref: &[(CellCoord, CellCoord)],
) -> Vec<f64> {
    let mut nums = Vec::new();
    visit_sqref_clipped_non_empty(wb, ws, sqref, |_coord, val| {
        if let CellValue::Number(n) = val {
            if n.is_finite() {
                nums.push(if n == 0.0 { 0.0 } else { n });
            }
        }
    });
    nums.sort_by(f64::total_cmp);
    nums
}

fn ensure_leading_eq(raw: &str) -> String {
    let trimmed = raw.trim();
    if trimmed.starts_with('=') {
        trimmed.to_string()
    } else {
        format!("={trimmed}")
    }
}

fn shift_expr_with(raw: &str, shift_eq: impl Fn(&str) -> String) -> String {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return raw.to_string();
    }
    let has_eq = trimmed.starts_with('=');
    let eq_form = ensure_leading_eq(trimmed);
    let shifted = shift_eq(&eq_form);
    if has_eq {
        shifted
    } else {
        shifted.strip_prefix('=').unwrap_or(&shifted).to_string()
    }
}

fn shift_cell_is_with(raw: &str, shift_eq: impl Fn(&str) -> String) -> String {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return raw.to_string();
    }
    if trimmed.starts_with('=') {
        return shift_eq(trimmed);
    }
    let eq_form = format!("={trimmed}");
    match parse_formula(&eq_form) {
        Ok(Expr::Number(_)) | Ok(Expr::Text(_)) | Ok(Expr::Bool(_)) | Ok(Expr::Name(_))
        | Err(_) => raw.to_string(),
        Ok(_) => {
            let shifted = shift_eq(&eq_form);
            shifted.strip_prefix('=').unwrap_or(&shifted).to_string()
        }
    }
}

pub(crate) fn shift_cf_expr_preserving_eq(raw: &str, dr: i32, dc: i32) -> String {
    if dr == 0 && dc == 0 {
        return raw.to_string();
    }
    shift_expr_with(raw, |eq| shift_formula(eq, dr, dc))
}

fn map_cf_rule_formulas(
    kind: &mut CfRuleKind,
    map_cell_is: &impl Fn(&str) -> String,
    map_expr: &impl Fn(&str) -> String,
) {
    match kind {
        CfRuleKind::CellIs {
            formula1, formula2, ..
        } => {
            *formula1 = map_cell_is(formula1);
            if let Some(ref mut f2) = formula2 {
                *f2 = map_cell_is(f2);
            }
        }
        CfRuleKind::Expression { formula, .. } => {
            *formula = map_expr(formula);
        }
        CfRuleKind::DataBar {
            min_cfvo, max_cfvo, ..
        } => {
            for cfvo in [min_cfvo, max_cfvo] {
                if cfvo.cfvo_type == CfvoType::Formula {
                    if let Some(ref mut v) = cfvo.val {
                        *v = map_expr(v);
                    }
                }
            }
        }
        CfRuleKind::ColorScale { points } => {
            for (cfvo, _) in points {
                if cfvo.cfvo_type == CfvoType::Formula {
                    if let Some(ref mut v) = cfvo.val {
                        *v = map_expr(v);
                    }
                }
            }
        }
        CfRuleKind::IconSet { thresholds, .. } => {
            for cfvo in thresholds {
                if cfvo.cfvo_type == CfvoType::Formula {
                    if let Some(ref mut v) = cfvo.val {
                        *v = map_expr(v);
                    }
                }
            }
        }
        CfRuleKind::TextRule { .. }
        | CfRuleKind::Blanks { .. }
        | CfRuleKind::Errors { .. }
        | CfRuleKind::TimePeriod { .. }
        | CfRuleKind::TopBottom { .. }
        | CfRuleKind::AboveAverage { .. }
        | CfRuleKind::UniqueDuplicate { .. } => {}
    }
}

/// Shifts relative formula references in a `CfRuleKind` when its `sqref` anchor moves by `(dr, dc)`.
pub(crate) fn shift_rule_relative_formulas(kind: &mut CfRuleKind, dr: i32, dc: i32) {
    if dr == 0 && dc == 0 {
        return;
    }
    map_cf_rule_formulas(
        kind,
        &|raw| shift_cell_is_with(raw, |eq| shift_formula(eq, dr, dc)),
        &|raw| shift_expr_with(raw, |eq| shift_formula(eq, dr, dc)),
    );
}

/// Follows a renamed sheet in the formulas of a rule.
pub(crate) fn rename_sheet_in_rule(kind: &mut CfRuleKind, old_sheet: &str, new_sheet: &str) {
    let rename =
        |raw: &str| super::chart::rewrite_sheet_prefix_in_formula(raw, old_sheet, new_sheet);
    map_cf_rule_formulas(kind, &rename, &rename);
}

/// Shifts formula references in a `CfRuleKind` structurally across rows/columns for `target_sheet`.
pub(crate) fn shift_rule_formulas_structural(
    kind: &mut CfRuleKind,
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
    let structural = |eq: &str| {
        crate::formula::shift_formula_structural(
            eq,
            formula_sheet,
            target_sheet,
            min_row,
            min_col,
            delta,
            scope,
        )
    };
    map_cf_rule_formulas(kind, &|raw| shift_cell_is_with(raw, structural), &|raw| {
        shift_expr_with(raw, structural)
    });
}

fn eval_cf_formula_at(
    wb: &Workbook,
    s_idx: usize,
    sheet_name: &str,
    target: CellCoord,
    anchor: CellCoord,
    raw: &str,
    allow_bare_text_ident: bool,
) -> CellValue {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return CellValue::Empty;
    }
    let has_eq = trimmed.starts_with('=');
    let formula = ensure_leading_eq(trimmed);
    let Ok(parsed_orig) = parse_formula(&formula) else {
        return if allow_bare_text_ident && !has_eq {
            CellValue::Text(trimmed.to_string())
        } else {
            CellValue::Error(ExcelError::Value)
        };
    };

    if allow_bare_text_ident && !has_eq {
        if let Expr::Name(ref name) = parsed_orig {
            if wb.lookup_defined_name(name, sheet_name).is_none() {
                return CellValue::Text(trimmed.to_string());
            }
        }
    }

    let dr = target.row as i32 - anchor.row as i32;
    let dc = target.col as i32 - anchor.col as i32;
    let shifted = if dr == 0 && dc == 0 {
        formula
    } else {
        shift_formula(&formula, dr, dc)
    };
    let Ok(expr) = parse_formula(&shifted) else {
        return CellValue::Error(ExcelError::Ref);
    };
    let ctx = EvalContext::new(wb, s_idx, target);
    eval_to_scalar(&expr, &ctx)
}

#[derive(Clone, Copy)]
enum CfvoBoundRole {
    General,
    DataBarMin,
    DataBarMax,
}

fn resolve_cfvo_value(
    wb: &Workbook,
    s_idx: usize,
    sheet_name: &str,
    anchor: CellCoord,
    sorted_nums: &[f64],
    cfvo: &Cfvo,
    role: CfvoBoundRole,
) -> Option<f64> {
    let min_v = sorted_nums.first().copied();
    let max_v = sorted_nums.last().copied();
    match cfvo.cfvo_type {
        CfvoType::None => None,
        CfvoType::Min => min_v,
        CfvoType::Max => max_v,
        CfvoType::AutoMin => {
            if matches!(role, CfvoBoundRole::DataBarMin) {
                Some(min_v.map_or(0.0, |m| m.min(0.0)))
            } else {
                min_v
            }
        }
        CfvoType::AutoMax => {
            if matches!(role, CfvoBoundRole::DataBarMax) {
                Some(max_v.map_or(0.0, |m| m.max(0.0)))
            } else {
                max_v
            }
        }
        CfvoType::Num => cfvo
            .val
            .as_deref()
            .and_then(|s| s.trim().parse::<f64>().ok())
            .filter(|n| n.is_finite()),
        CfvoType::Percent => {
            let p = cfvo
                .val
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok())
                .filter(|n| n.is_finite())?
                / 100.0;
            let (lo, hi) = (min_v?, max_v?);
            Some(lo + p * (hi - lo))
        }
        CfvoType::Percentile => {
            let p = cfvo
                .val
                .as_deref()
                .and_then(|s| s.trim().parse::<f64>().ok())
                .filter(|n| n.is_finite())?
                / 100.0;
            if sorted_nums.is_empty() {
                return None;
            }
            if sorted_nums.len() == 1 {
                return Some(sorted_nums[0]);
            }
            let idx_f = p.clamp(0.0, 1.0) * (sorted_nums.len() - 1) as f64;
            let lo = idx_f.floor() as usize;
            let hi = idx_f.ceil() as usize;
            let frac = idx_f - lo as f64;
            Some(sorted_nums[lo] + frac * (sorted_nums[hi] - sorted_nums[lo]))
        }
        CfvoType::Formula => {
            let raw = cfvo.val.as_deref()?;
            let val = eval_cf_formula_at(wb, s_idx, sheet_name, anchor, anchor, raw, false);
            coerce_to_number(&val).ok().filter(|n| n.is_finite())
        }
    }
}

fn precompute_rule(
    wb: &Workbook,
    s_idx: usize,
    ws: &Worksheet,
    rule: &ConditionalFormatRule,
) -> PrecomputedRule {
    let sheet_name = ws.name();
    let anchor = rule.anchor();
    match &rule.kind {
        CfRuleKind::TopBottom {
            bottom,
            percent,
            rank,
            ..
        } => {
            let mut nums = collect_sorted_numbers(wb, ws, &rule.sqref);
            let cutoff = if nums.is_empty() || *rank == 0 {
                None
            } else {
                if !*bottom {
                    nums.reverse();
                }
                let k = if *percent {
                    ((nums.len() as f64) * (*rank as f64 / 100.0))
                        .floor()
                        .max(1.0) as usize
                } else {
                    *rank as usize
                };
                Some(nums[k.min(nums.len()) - 1])
            };
            PrecomputedRule::TopBottom {
                bottom: *bottom,
                cutoff,
            }
        }
        CfRuleKind::AboveAverage {
            above,
            equal_average,
            std_dev,
            ..
        } => {
            let nums = collect_sorted_numbers(wb, ws, &rule.sqref);
            let threshold = if nums.is_empty() {
                None
            } else {
                let n = nums.len() as f64;
                let mean = nums.iter().sum::<f64>() / n;
                let k = std_dev.unwrap_or(0);
                if k == 0 {
                    Some(mean)
                } else {
                    let sd = if nums.len() > 1 {
                        let var = nums
                            .iter()
                            .map(|x| {
                                let d = x - mean;
                                d * d
                            })
                            .sum::<f64>()
                            / (nums.len() - 1) as f64;
                        var.sqrt()
                    } else {
                        0.0
                    };
                    Some(if *above {
                        mean + (k as f64) * sd
                    } else {
                        mean - (k as f64) * sd
                    })
                }
            };
            PrecomputedRule::AboveAverage {
                above: *above,
                equal_average: *equal_average,
                threshold,
            }
        }
        CfRuleKind::UniqueDuplicate { unique, .. } => {
            let mut counts: HashMap<UniqueKey, usize> = HashMap::new();
            visit_sqref_clipped_non_empty(wb, ws, &rule.sqref, |_coord, val| {
                if let Some(key) = cell_unique_key(&val) {
                    *counts.entry(key).or_insert(0) += 1;
                }
            });
            PrecomputedRule::UniqueDuplicate {
                unique: *unique,
                counts,
            }
        }
        CfRuleKind::DataBar {
            min_cfvo,
            max_cfvo,
            color_rgb,
            negative_color_rgb,
            gradient,
            show_value,
            border_color_rgb,
        } => {
            let nums = collect_sorted_numbers(wb, ws, &rule.sqref);
            let min_bound = resolve_cfvo_value(
                wb,
                s_idx,
                sheet_name,
                anchor,
                &nums,
                min_cfvo,
                CfvoBoundRole::DataBarMin,
            );
            let max_bound = resolve_cfvo_value(
                wb,
                s_idx,
                sheet_name,
                anchor,
                &nums,
                max_cfvo,
                CfvoBoundRole::DataBarMax,
            );
            PrecomputedRule::DataBar {
                min_bound,
                max_bound,
                color_rgb: *color_rgb,
                negative_color_rgb: *negative_color_rgb,
                gradient: *gradient,
                show_value: *show_value,
                border_color_rgb: *border_color_rgb,
            }
        }
        CfRuleKind::ColorScale { points } => {
            let nums = collect_sorted_numbers(wb, ws, &rule.sqref);
            let mut resolved = Vec::with_capacity(points.len());
            for (cfvo, rgb) in points {
                if let Some(t) = resolve_cfvo_value(
                    wb,
                    s_idx,
                    sheet_name,
                    anchor,
                    &nums,
                    cfvo,
                    CfvoBoundRole::General,
                ) {
                    resolved.push((t, *rgb));
                }
            }
            resolved.sort_by(|a, b| a.0.total_cmp(&b.0));
            PrecomputedRule::ColorScale { points: resolved }
        }
        CfRuleKind::IconSet {
            icon_set,
            thresholds,
            reverse,
            show_value,
        } => {
            let nums = collect_sorted_numbers(wb, ws, &rule.sqref);
            let mut resolved = Vec::with_capacity(thresholds.len());
            for cfvo in thresholds {
                if let Some(t) = resolve_cfvo_value(
                    wb,
                    s_idx,
                    sheet_name,
                    anchor,
                    &nums,
                    cfvo,
                    CfvoBoundRole::General,
                ) {
                    resolved.push((t, cfvo.gte));
                }
            }
            PrecomputedRule::IconSet {
                icon_set: *icon_set,
                thresholds: resolved,
                reverse: *reverse,
                show_value: *show_value,
            }
        }
        CfRuleKind::CellIs { .. }
        | CfRuleKind::Expression { .. }
        | CfRuleKind::TextRule { .. }
        | CfRuleKind::Blanks { .. }
        | CfRuleKind::Errors { .. }
        | CfRuleKind::TimePeriod { .. } => PrecomputedRule::Direct,
    }
}

fn cell_unique_key(val: &CellValue) -> Option<UniqueKey> {
    match val {
        CellValue::Empty => None,
        CellValue::Number(n) if n.is_finite() => Some(UniqueKey::Number(canonical_f64_bits(*n))),
        CellValue::Number(_) => None,
        CellValue::Text(s) => {
            if s.is_empty() {
                None
            } else {
                Some(UniqueKey::Text(s.to_lowercase()))
            }
        }
        CellValue::Bool(b) => Some(UniqueKey::Bool(*b)),
        CellValue::Error(e) => Some(UniqueKey::Error(*e)),
    }
}

fn prev_month(y: i32, m: u32) -> (i32, u32) {
    if m <= 1 {
        (y - 1, 12)
    } else {
        (y, m - 1)
    }
}

fn next_month(y: i32, m: u32) -> (i32, u32) {
    if m >= 12 {
        (y + 1, 1)
    } else {
        (y, m + 1)
    }
}

fn matches_time_period(serial_f64: f64, period: CfTimePeriod, today: i64, date_1904: bool) -> bool {
    if !serial_f64.is_finite() || serial_f64 < 0.0 {
        return false;
    }
    let serial = serial_f64.floor() as i64;
    let Ok((y, m, _)) = serial_to_date(serial, date_1904) else {
        return false;
    };
    let Ok((ty, tm, _)) = serial_to_date(today, date_1904) else {
        return false;
    };
    let wd = weekday_sun0(today, date_1904).unwrap_or(0);
    let week_start = today - wd;
    let week_end = week_start + 6;
    match period {
        CfTimePeriod::Today => serial == today,
        CfTimePeriod::Yesterday => serial == today - 1,
        CfTimePeriod::Tomorrow => serial == today + 1,
        CfTimePeriod::Last7Days => (today - 6..=today).contains(&serial),
        CfTimePeriod::ThisWeek => (week_start..=week_end).contains(&serial),
        CfTimePeriod::LastWeek => ((week_start - 7)..=(week_start - 1)).contains(&serial),
        CfTimePeriod::NextWeek => ((week_end + 1)..=(week_end + 7)).contains(&serial),
        CfTimePeriod::ThisMonth => y == ty && m == tm,
        CfTimePeriod::LastMonth => {
            let (py, pm) = prev_month(ty, tm);
            y == py && m == pm
        }
        CfTimePeriod::NextMonth => {
            let (ny, nm) = next_month(ty, tm);
            y == ny && m == nm
        }
    }
}

fn lerp_rgb(c0: u32, c1: u32, frac: f64) -> u32 {
    let t = frac.clamp(0.0, 1.0);
    let r0 = ((c0 >> 16) & 0xFF) as f64;
    let g0 = ((c0 >> 8) & 0xFF) as f64;
    let b0 = (c0 & 0xFF) as f64;
    let r1 = ((c1 >> 16) & 0xFF) as f64;
    let g1 = ((c1 >> 8) & 0xFF) as f64;
    let b1 = (c1 & 0xFF) as f64;
    let r = (r0 + t * (r1 - r0)).round().clamp(0.0, 255.0) as u32;
    let g = (g0 + t * (g1 - g0)).round().clamp(0.0, 255.0) as u32;
    let b = (b0 + t * (b1 - b0)).round().clamp(0.0, 255.0) as u32;
    (r << 16) | (g << 8) | b
}

fn interpolate_color_scale(v: f64, points: &[(f64, u32)]) -> Option<u32> {
    if points.len() < 2 || !v.is_finite() {
        return None;
    }
    if v <= points[0].0 {
        return Some(points[0].1);
    }
    let last = points.len() - 1;
    if v >= points[last].0 {
        return Some(points[last].1);
    }
    for win in points.windows(2) {
        let (t0, c0) = win[0];
        let (t1, c1) = win[1];
        if v >= t0 && v <= t1 {
            let span = t1 - t0;
            let frac = if span.abs() <= 1e-12 {
                0.0
            } else {
                (v - t0) / span
            };
            return Some(lerp_rgb(c0, c1, frac));
        }
    }
    Some(points[last].1)
}

struct CfCellPos<'a> {
    wb: &'a Workbook,
    s_idx: usize,
    sheet_name: &'a str,
    coord: CellCoord,
    anchor: CellCoord,
}

fn eval_cell_is_rule(
    pos: &CfCellPos<'_>,
    cell_val: &CellValue,
    operator: CfOperator,
    formula1: &str,
    formula2: Option<&str>,
) -> bool {
    if matches!(cell_val, CellValue::Error(_)) {
        return false;
    }
    let v1 = eval_cf_formula_at(
        pos.wb,
        pos.s_idx,
        pos.sheet_name,
        pos.coord,
        pos.anchor,
        formula1,
        true,
    );
    if matches!(v1, CellValue::Error(_)) {
        return false;
    }
    if operator.needs_two_formulas() {
        let Some(f2) = formula2 else {
            return false;
        };
        let v2 = eval_cf_formula_at(
            pos.wb,
            pos.s_idx,
            pos.sheet_name,
            pos.coord,
            pos.anchor,
            f2,
            true,
        );
        if matches!(v2, CellValue::Error(_)) {
            return false;
        }
        let Ok(ord12) = excel_compare(&v1, &v2) else {
            return false;
        };
        let (lo, hi) = if ord12 == Ordering::Greater {
            (&v2, &v1)
        } else {
            (&v1, &v2)
        };
        let (Ok(c_lo), Ok(c_hi)) = (excel_compare(cell_val, lo), excel_compare(cell_val, hi))
        else {
            return false;
        };
        let in_range = c_lo != Ordering::Less && c_hi != Ordering::Greater;
        return match operator {
            CfOperator::Between => in_range,
            CfOperator::NotBetween => !in_range,
            _ => unreachable!(),
        };
    }

    let Ok(ord) = excel_compare(cell_val, &v1) else {
        return false;
    };
    match operator {
        CfOperator::Equal => ord == Ordering::Equal,
        CfOperator::NotEqual => ord != Ordering::Equal,
        CfOperator::Greater => ord == Ordering::Greater,
        CfOperator::Less => ord == Ordering::Less,
        CfOperator::GreaterEqual => ord != Ordering::Less,
        CfOperator::LessEqual => ord != Ordering::Greater,
        CfOperator::Between | CfOperator::NotBetween => unreachable!(),
    }
}

/// Evaluates all conditional formatting rules intersecting `[vr0..=vr1, vc0..=vc1]` on `sheet`,
/// applying rules in ascending `priority` order and honoring `stop_if_true`.
pub fn evaluate_cf_viewport(
    wb: &Workbook,
    sheet: &str,
    vr0: u32,
    vc0: u16,
    vr1: u32,
    vc1: u16,
) -> Result<BTreeMap<(u32, u16), CfCellVisual>, GridError> {
    let _ = CellCoord::new(vr0, vc0)?;
    let _ = CellCoord::new(vr1, vc1)?;
    let s_idx = wb
        .sheet_index(sheet)
        .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
    let ws = wb.sheet_by_index(s_idx);
    if vr0 > vr1 || vc0 > vc1 || ws.cf_rules().is_empty() {
        return Ok(BTreeMap::new());
    }

    let mut active: Vec<&ConditionalFormatRule> = ws
        .cf_rules()
        .iter()
        .filter(|r| r.intersects(vr0, vc0, vr1, vc1))
        .collect();
    if active.is_empty() {
        return Ok(BTreeMap::new());
    }
    active.sort_by_key(|r| (r.priority, r.id));

    let precomputed: Vec<PrecomputedRule> = active
        .iter()
        .map(|r| precompute_rule(wb, s_idx, ws, r))
        .collect();

    let today = today_serial(wb.date_1904());
    let date_1904 = wb.date_1904();
    let sheet_name = ws.name();

    // Bound pathological huge viewport requests to used_range while keeping small/normal viewports exact.
    let area = (vr1 - vr0 + 1) as u64 * (vc1 - vc0 + 1) as u64;
    let (eff_r0, eff_c0, eff_r1, eff_c1) = if area > 65_536 {
        let Some(((ur0, uc0), (ur1, uc1))) = ws.used_range() else {
            return Ok(BTreeMap::new());
        };
        let nr0 = vr0.max(ur0);
        let nr1 = vr1.min(ur1);
        let nc0 = vc0.max(uc0);
        let nc1 = vc1.min(uc1);
        if nr0 > nr1 || nc0 > nc1 {
            return Ok(BTreeMap::new());
        }
        (nr0, nc0, nr1, nc1)
    } else {
        (vr0, vc0, vr1, vc1)
    };

    let mut out = BTreeMap::new();
    for r in eff_r0..=eff_r1 {
        for c in eff_c0..=eff_c1 {
            let coord = CellCoord { row: r, col: c };
            let rec_opt = ws.get_record(coord);
            let cell_val = match rec_opt {
                Some(rec) => wb.resolve_value(&rec.value),
                None => CellValue::Empty,
            };
            let mut cell_display_cache: Option<String> = None;
            let mut visual = CfCellVisual::default();
            let mut matched_any = false;

            for (rule, pre) in active.iter().zip(precomputed.iter()) {
                if !rule.contains(r, c) {
                    continue;
                }
                let anchor = rule.anchor();
                let mut matched_this = false;

                match (&rule.kind, pre) {
                    (
                        CfRuleKind::CellIs {
                            operator,
                            formula1,
                            formula2,
                            dxf_id,
                        },
                        _,
                    ) => {
                        let pos = CfCellPos {
                            wb,
                            s_idx,
                            sheet_name,
                            coord,
                            anchor,
                        };
                        if eval_cell_is_rule(
                            &pos,
                            &cell_val,
                            *operator,
                            formula1,
                            formula2.as_deref(),
                        ) {
                            if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                visual.apply_dxf(dxf);
                            }
                            matched_this = true;
                        }
                    }
                    (CfRuleKind::Expression { formula, dxf_id }, _) => {
                        let res = eval_cf_formula_at(
                            wb, s_idx, sheet_name, coord, anchor, formula, false,
                        );
                        let pass = match res {
                            CellValue::Bool(b) => b,
                            CellValue::Number(n) => n.is_finite() && n != 0.0,
                            _ => false,
                        };
                        if pass {
                            if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                visual.apply_dxf(dxf);
                            }
                            matched_this = true;
                        }
                    }
                    (CfRuleKind::TextRule { op, text, dxf_id }, _) => {
                        let disp = cell_display_cache.get_or_insert_with(|| match rec_opt {
                            Some(rec) => wb.record_display_and_color_at(ws, coord, rec).0,
                            None => String::new(),
                        });
                        let hay = disp.to_lowercase();
                        let needle = text.to_lowercase();
                        let pass = match op {
                            CfTextOperator::ContainsText => {
                                !needle.is_empty() && hay.contains(&needle)
                            }
                            CfTextOperator::NotContains => {
                                needle.is_empty() || !hay.contains(&needle)
                            }
                            CfTextOperator::BeginsWith => {
                                !needle.is_empty() && hay.starts_with(&needle)
                            }
                            CfTextOperator::EndsWith => {
                                !needle.is_empty() && hay.ends_with(&needle)
                            }
                        };
                        if pass {
                            if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                visual.apply_dxf(dxf);
                            }
                            matched_this = true;
                        }
                    }
                    (CfRuleKind::Blanks { invert, dxf_id }, _) => {
                        let is_blank = match &cell_val {
                            CellValue::Empty => true,
                            CellValue::Text(s) => s.trim().is_empty(),
                            _ => false,
                        };
                        let pass = if *invert { !is_blank } else { is_blank };
                        if pass {
                            if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                visual.apply_dxf(dxf);
                            }
                            matched_this = true;
                        }
                    }
                    (CfRuleKind::Errors { invert, dxf_id }, _) => {
                        let is_err = matches!(cell_val, CellValue::Error(_));
                        let pass = if *invert { !is_err } else { is_err };
                        if pass {
                            if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                visual.apply_dxf(dxf);
                            }
                            matched_this = true;
                        }
                    }
                    (CfRuleKind::TimePeriod { period, dxf_id }, _) => {
                        if let CellValue::Number(n) = cell_val {
                            if matches_time_period(n, *period, today, date_1904) {
                                if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                    visual.apply_dxf(dxf);
                                }
                                matched_this = true;
                            }
                        }
                    }
                    (
                        CfRuleKind::TopBottom { dxf_id, .. },
                        PrecomputedRule::TopBottom { bottom, cutoff },
                    ) => {
                        if let (CellValue::Number(n), Some(cut)) = (cell_val.clone(), *cutoff) {
                            if n.is_finite() && (if *bottom { n <= cut } else { n >= cut }) {
                                if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                    visual.apply_dxf(dxf);
                                }
                                matched_this = true;
                            }
                        }
                    }
                    (
                        CfRuleKind::AboveAverage { dxf_id, .. },
                        PrecomputedRule::AboveAverage {
                            above,
                            equal_average,
                            threshold,
                        },
                    ) => {
                        if let (CellValue::Number(n), Some(thr)) = (cell_val.clone(), *threshold) {
                            if n.is_finite() {
                                let pass = match (*above, *equal_average) {
                                    (true, true) => n >= thr,
                                    (true, false) => n > thr,
                                    (false, true) => n <= thr,
                                    (false, false) => n < thr,
                                };
                                if pass {
                                    if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                        visual.apply_dxf(dxf);
                                    }
                                    matched_this = true;
                                }
                            }
                        }
                    }
                    (
                        CfRuleKind::UniqueDuplicate { dxf_id, .. },
                        PrecomputedRule::UniqueDuplicate { unique, counts },
                    ) => {
                        if let Some(key) = cell_unique_key(&cell_val) {
                            let cnt = counts.get(&key).copied().unwrap_or(0);
                            let pass = if *unique { cnt == 1 } else { cnt > 1 };
                            if pass {
                                if let Some(dxf) = dxf_id.and_then(|id| wb.get_dxf(id)) {
                                    visual.apply_dxf(dxf);
                                }
                                matched_this = true;
                            }
                        }
                    }
                    (
                        CfRuleKind::DataBar { .. },
                        PrecomputedRule::DataBar {
                            min_bound,
                            max_bound,
                            color_rgb,
                            negative_color_rgb,
                            gradient,
                            show_value,
                            border_color_rgb,
                        },
                    ) => {
                        if let (CellValue::Number(v), Some(min_b), Some(max_b)) =
                            (cell_val.clone(), *min_bound, *max_bound)
                        {
                            if v.is_finite() {
                                let (axis_ratio, is_negative, ratio) = if min_b >= 0.0 {
                                    if v < 0.0 && min_b == 0.0 {
                                        (0.0, true, 0.0)
                                    } else {
                                        let r = if max_b > min_b {
                                            ((v - min_b) / (max_b - min_b)).clamp(0.0, 1.0)
                                        } else if v >= max_b && v > 0.0 {
                                            1.0
                                        } else {
                                            0.0
                                        };
                                        (0.0, false, r)
                                    }
                                } else if max_b <= 0.0 {
                                    let is_neg = v <= 0.0;
                                    let r = if max_b > min_b {
                                        ((max_b - v) / (max_b - min_b)).clamp(0.0, 1.0)
                                    } else if v <= min_b && v < 0.0 {
                                        1.0
                                    } else {
                                        0.0
                                    };
                                    (1.0, is_neg, r)
                                } else {
                                    let span = max_b - min_b;
                                    let ax = (-min_b / span).clamp(0.0, 1.0);
                                    if v < 0.0 {
                                        let r = ((-v) / (-min_b)).clamp(0.0, 1.0);
                                        (ax, true, r)
                                    } else {
                                        let r = (v / max_b).clamp(0.0, 1.0);
                                        (ax, false, r)
                                    }
                                };
                                let eff_color = if is_negative {
                                    negative_color_rgb.unwrap_or(0xFF0000)
                                } else {
                                    *color_rgb
                                };
                                if visual.data_bar.is_none() {
                                    visual.data_bar = Some(DataBarVisual {
                                        ratio,
                                        axis_ratio,
                                        is_negative,
                                        color_rgb: eff_color,
                                        gradient: *gradient,
                                        border_color_rgb: *border_color_rgb,
                                    });
                                    if !*show_value {
                                        visual.show_value = false;
                                    }
                                }
                                matched_this = true;
                            }
                        }
                    }
                    (CfRuleKind::ColorScale { .. }, PrecomputedRule::ColorScale { points }) => {
                        if let CellValue::Number(v) = cell_val {
                            if let Some(rgb) = interpolate_color_scale(v, points) {
                                if visual.color_scale_rgb.is_none() {
                                    visual.color_scale_rgb = Some(rgb);
                                }
                                matched_this = true;
                            }
                        }
                    }
                    (
                        CfRuleKind::IconSet { .. },
                        PrecomputedRule::IconSet {
                            icon_set,
                            thresholds,
                            reverse,
                            show_value,
                        },
                    ) => {
                        if let CellValue::Number(v) = cell_val {
                            if v.is_finite() && !thresholds.is_empty() {
                                let n = thresholds.len();
                                let mut raw_idx = 0usize;
                                for i in (1..n).rev() {
                                    let (thr, gte) = thresholds[i];
                                    let pass = if gte { v >= thr } else { v > thr };
                                    if pass {
                                        raw_idx = i;
                                        break;
                                    }
                                }
                                let icon_index = if *reverse { n - 1 - raw_idx } else { raw_idx };
                                if visual.icon_set.is_none() {
                                    visual.icon_set = Some(IconSetVisual {
                                        icon_set: *icon_set,
                                        icon_index,
                                    });
                                    if !*show_value {
                                        visual.show_value = false;
                                    }
                                }
                                matched_this = true;
                            }
                        }
                    }
                    _ => {}
                }

                if matched_this {
                    matched_any = true;
                    if rule.stop_if_true {
                        break;
                    }
                }
            }

            if matched_any {
                out.insert((r, c), visual);
            }
        }
    }

    Ok(out)
}
