use std::collections::{BTreeMap, HashMap, HashSet};

use serde::{Deserialize, Serialize};

use crate::format::parser::{parse_format, SectionKind};
use crate::format::{date_to_serial, format_general_number, serial_to_date};
use crate::formula::eval::{eval_expr, EvalContext, EvalValue};
use crate::formula::functions_stats::{sample_median, sample_stdev_var};
use crate::formula::lexer::{tokenize, TokenKind};
use crate::formula::parser::parse_formula;

use super::cell::{CellRecord, CellValue, ExcelError, StoredValue};
use super::coord::CellCoord;
use super::filter_sort::SortOrder;
use super::sheet::ranges_overlap;
use super::style::{
    BorderEdge, BorderLineStyle, BorderWeight, BordersStyle, CellStyle, FillPattern, FillStyle,
    FontStyle, HorizontalAlign,
};
use super::table::{disambiguate_header_names, resolve_table_style_palette};
use super::workbook::Workbook;
use super::{AnchorKind, GridError};

mod layout;
mod looks;
pub use layout::{
    pivot_manner, set_pivot_manner, PivotColumn, PivotLine, PivotManner, PivotPlan, PivotWords,
    PIVOT_ENGLISH, PIVOT_VIETNAMESE,
};
pub use looks::{pivot_style_names, PivotLook};

const MONTH_ABBR: [&str; 12] = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];

// ============================================================================
// TypeLib Enums
// ============================================================================

typelib_enum! {
    /// Pivot data consolidation function matching Excel `XlConsolidationFunction`.
    pub enum ConsolidationFunction (default = Sum) {
        Sum => ("sum", "xlSum", -4157),
        Count => ("count", "xlCount", -4112),
        Average => ("average", "xlAverage", -4106),
        Max => ("max", "xlMax", -4136),
        Min => ("min", "xlMin", -4139),
        Product => ("product", "xlProduct", -4149),
        CountNums => ("count_nums", "xlCountNums", -4113),
        StDev => ("stdev", "xlStDev", -4155),
        StDevP => ("stdevp", "xlStDevP", -4156),
        Var => ("var", "xlVar", -4164),
        VarP => ("varp", "xlVarP", -4165),
        DistinctCount => ("distinct_count", "xlDistinctCount", 11),
        Median => ("median", "xlMedian", 12),
    }
}

impl ConsolidationFunction {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Sum => "sum",
            Self::Count => "count",
            Self::Average => "average",
            Self::Max => "max",
            Self::Min => "min",
            Self::Product => "product",
            Self::CountNums => "countNums",
            Self::StDev => "stdDev",
            Self::StDevP => "stdDevp",
            Self::Var => "var",
            Self::VarP => "varp",
            Self::DistinctCount => "distinctCount",
            Self::Median => "median",
        }
    }

    pub const fn display_prefix(self) -> &'static str {
        match self {
            Self::Sum => "Sum",
            Self::Count => "Count",
            Self::Average => "Average",
            Self::Max => "Max",
            Self::Min => "Min",
            Self::Product => "Product",
            Self::CountNums => "Count Numbers",
            Self::StDev => "StdDev",
            Self::StDevP => "StdDevP",
            Self::Var => "Var",
            Self::VarP => "VarP",
            Self::DistinctCount => "Distinct Count",
            Self::Median => "Median",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let norm = trimmed.to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "countnums" => Ok(Self::CountNums),
            "stddev" => Ok(Self::StDev),
            "stddevp" => Ok(Self::StDevP),
            "distinctcount" => Ok(Self::DistinctCount),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown consolidation function '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Pivot field axis orientation matching Excel `XlPivotFieldOrientation`.
    pub enum PivotFieldOrientation (default = Hidden) {
        Hidden => ("hidden", "xlHidden", 0),
        RowField => ("row", "xlRowField", 1),
        ColumnField => ("column", "xlColumnField", 2),
        PageField => ("page", "xlPageField", 3),
        DataField => ("data", "xlDataField", 4),
    }
}

impl PivotFieldOrientation {
    pub const fn as_ooxml_axis(self) -> Option<&'static str> {
        match self {
            Self::Hidden => None,
            Self::RowField => Some("axisRow"),
            Self::ColumnField => Some("axisCol"),
            Self::PageField => Some("axisPage"),
            Self::DataField => Some("axisValues"),
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let norm = trimmed.to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "row_field" | "axisrow" | "rows" => Ok(Self::RowField),
            "col" | "column_field" | "col_field" | "axiscol" | "columns" | "cols" => {
                Ok(Self::ColumnField)
            }
            "page_field" | "axispage" | "filter" | "filters" => Ok(Self::PageField),
            "data_field" | "axisvalues" | "values" => Ok(Self::DataField),
            "none" => Ok(Self::Hidden),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown pivot field orientation '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// PivotTable report layout form matching Excel `XlLayoutRowType`.
    pub enum PivotReportLayout (default = Tabular) {
        Compact => ("compact", "xlCompactRow", 0),
        Tabular => ("tabular", "xlTabularRow", 1),
        Outline => ("outline", "xlOutlineRow", 2),
    }
}

impl PivotReportLayout {
    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let norm = trimmed.to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "compact_form" | "compact_row" => Ok(Self::Compact),
            "tabular_form" | "tabular_row" => Ok(Self::Tabular),
            "outline_form" | "outline_row" => Ok(Self::Outline),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown pivot report layout '{s}'"
            ))),
        }
    }
}

/// Filter rule type for PivotField filters matching Excel `XlPivotFilterType`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum PivotFilterType {
    LabelEquals,
    LabelNotEquals,
    LabelBeginsWith,
    LabelEndsWith,
    LabelContains,
    LabelNotContains,
    LabelGreaterThan,
    LabelLessThan,
    LabelBetween,
    ValueEquals,
    ValueNotEquals,
    ValueGreaterThan,
    ValueGreaterOrEqual,
    ValueLessThan,
    ValueLessOrEqual,
    ValueBetween,
    TopCount,
    BottomCount,
    TopPercent,
    BottomPercent,
}

impl PivotFilterType {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::LabelEquals => "label_equals",
            Self::LabelNotEquals => "label_not_equals",
            Self::LabelBeginsWith => "label_begins_with",
            Self::LabelEndsWith => "label_ends_with",
            Self::LabelContains => "label_contains",
            Self::LabelNotContains => "label_not_contains",
            Self::LabelGreaterThan => "label_greater_than",
            Self::LabelLessThan => "label_less_than",
            Self::LabelBetween => "label_between",
            Self::ValueEquals => "value_equals",
            Self::ValueNotEquals => "value_not_equals",
            Self::ValueGreaterThan => "value_greater_than",
            Self::ValueGreaterOrEqual => "value_greater_or_equal",
            Self::ValueLessThan => "value_less_than",
            Self::ValueLessOrEqual => "value_less_or_equal",
            Self::ValueBetween => "value_between",
            Self::TopCount => "top_count",
            Self::BottomCount => "bottom_count",
            Self::TopPercent => "top_percent",
            Self::BottomPercent => "bottom_percent",
        }
    }

    pub const fn to_typelib_i32(self) -> i32 {
        match self {
            Self::TopCount => 1,
            Self::BottomCount => 2,
            Self::TopPercent => 3,
            Self::BottomPercent => 4,
            Self::ValueEquals => 7,
            Self::ValueNotEquals => 8,
            Self::ValueGreaterThan => 9,
            Self::ValueGreaterOrEqual => 10,
            Self::ValueLessThan => 11,
            Self::ValueLessOrEqual => 12,
            Self::ValueBetween => 13,
            Self::LabelEquals => 15,
            Self::LabelNotEquals => 16,
            Self::LabelBeginsWith => 17,
            Self::LabelEndsWith => 19,
            Self::LabelContains => 21,
            Self::LabelNotContains => 22,
            Self::LabelGreaterThan => 23,
            Self::LabelLessThan => 25,
            Self::LabelBetween => 27,
        }
    }

    pub fn from_typelib_i32(code: i32) -> Option<Self> {
        match code {
            1 => Some(Self::TopCount),
            2 => Some(Self::BottomCount),
            3 => Some(Self::TopPercent),
            4 => Some(Self::BottomPercent),
            7 => Some(Self::ValueEquals),
            8 => Some(Self::ValueNotEquals),
            9 => Some(Self::ValueGreaterThan),
            10 => Some(Self::ValueGreaterOrEqual),
            11 => Some(Self::ValueLessThan),
            12 => Some(Self::ValueLessOrEqual),
            13 => Some(Self::ValueBetween),
            15 => Some(Self::LabelEquals),
            16 => Some(Self::LabelNotEquals),
            17 => Some(Self::LabelBeginsWith),
            19 => Some(Self::LabelEndsWith),
            21 => Some(Self::LabelContains),
            22 => Some(Self::LabelNotContains),
            23 => Some(Self::LabelGreaterThan),
            25 => Some(Self::LabelLessThan),
            27 => Some(Self::LabelBetween),
            _ => None,
        }
    }

    pub const fn is_label_filter(self) -> bool {
        matches!(
            self,
            Self::LabelEquals
                | Self::LabelNotEquals
                | Self::LabelBeginsWith
                | Self::LabelEndsWith
                | Self::LabelContains
                | Self::LabelNotContains
                | Self::LabelGreaterThan
                | Self::LabelLessThan
                | Self::LabelBetween
        )
    }

    pub const fn as_ooxml_type(self) -> &'static str {
        match self {
            Self::LabelEquals => "captionEqual",
            Self::LabelNotEquals => "captionNotEqual",
            Self::LabelBeginsWith => "captionBeginsWith",
            Self::LabelEndsWith => "captionEndsWith",
            Self::LabelContains => "captionContains",
            Self::LabelNotContains => "captionNotContains",
            Self::LabelGreaterThan => "captionGreaterThan",
            Self::LabelLessThan => "captionLessThan",
            Self::LabelBetween => "captionBetween",
            Self::ValueEquals => "valueEqual",
            Self::ValueNotEquals => "valueNotEqual",
            Self::ValueGreaterThan => "valueGreaterThan",
            Self::ValueGreaterOrEqual => "valueGreaterThanOrEqual",
            Self::ValueLessThan => "valueLessThan",
            Self::ValueLessOrEqual => "valueLessThanOrEqual",
            Self::ValueBetween => "valueBetween",
            Self::TopCount | Self::BottomCount => "count",
            Self::TopPercent | Self::BottomPercent => "percent",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let norm = trimmed.to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "label_equals" | "captionequal" | "xlcaptionequals" => Ok(Self::LabelEquals),
            "label_not_equals" | "captionnotequal" | "xlcaptiondoesnotequal" => {
                Ok(Self::LabelNotEquals)
            }
            "label_begins_with" | "captionbeginswith" | "xlcaptionbeginswith" => {
                Ok(Self::LabelBeginsWith)
            }
            "label_ends_with" | "captionendswith" | "xlcaptionendswith" => Ok(Self::LabelEndsWith),
            "label_contains" | "captioncontains" | "xlcaptioncontains" => Ok(Self::LabelContains),
            "label_not_contains" | "captionnotcontains" | "xlcaptiondoesnotcontain" => {
                Ok(Self::LabelNotContains)
            }
            "label_greater_than" | "captiongreaterthan" | "xlcaptionisgreaterthan" => {
                Ok(Self::LabelGreaterThan)
            }
            "label_less_than" | "captionlessthan" | "xlcaptionislessthan" => {
                Ok(Self::LabelLessThan)
            }
            "label_between" | "captionbetween" | "xlcaptionisbetween" => Ok(Self::LabelBetween),
            "value_equals" | "valueequal" | "xlvalueequals" => Ok(Self::ValueEquals),
            "value_not_equals" | "valuenotequal" | "xlvaluedoesnotequal" => {
                Ok(Self::ValueNotEquals)
            }
            "value_greater_than" | "valuegreaterthan" | "xlvalueisgreaterthan" => {
                Ok(Self::ValueGreaterThan)
            }
            "value_greater_or_equal"
            | "valuegreaterthanorequal"
            | "xlvalueisgreaterthanorequalto" => Ok(Self::ValueGreaterOrEqual),
            "value_less_than" | "valuelessthan" | "xlvalueislessthan" => Ok(Self::ValueLessThan),
            "value_less_or_equal" | "valuelessthanorequal" | "xlvalueislessthanorequalto" => {
                Ok(Self::ValueLessOrEqual)
            }
            "value_between" | "valuebetween" | "xlvalueisbetween" => Ok(Self::ValueBetween),
            "top_count" | "xltopcount" => Ok(Self::TopCount),
            "bottom_count" | "xlbottomcount" => Ok(Self::BottomCount),
            "top_percent" | "xltoppercent" => Ok(Self::TopPercent),
            "bottom_percent" | "xlbottompercent" => Ok(Self::BottomPercent),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown pivot filter type '{s}'"
            ))),
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotFieldFilter {
    pub filter_type: PivotFilterType,
    #[serde(default)]
    pub data_field: Option<String>,
    pub value1: String,
    #[serde(default)]
    pub value2: Option<String>,
}

impl PivotFieldFilter {
    pub fn matches_label(&self, label: &str) -> bool {
        let low = label.to_ascii_lowercase();
        let v1 = self.value1.to_ascii_lowercase();
        let v2 = self.value2.as_deref().unwrap_or("").to_ascii_lowercase();
        match self.filter_type {
            PivotFilterType::LabelEquals => low == v1,
            PivotFilterType::LabelNotEquals => low != v1,
            PivotFilterType::LabelBeginsWith => low.starts_with(&v1),
            PivotFilterType::LabelEndsWith => low.ends_with(&v1),
            PivotFilterType::LabelContains => low.contains(&v1),
            PivotFilterType::LabelNotContains => !low.contains(&v1),
            PivotFilterType::LabelGreaterThan => low > v1,
            PivotFilterType::LabelLessThan => low < v1,
            PivotFilterType::LabelBetween => low >= v1 && low <= v2,
            _ => true,
        }
    }

    pub fn matches_value(&self, val: f64) -> bool {
        let Ok(n1) = self.value1.trim().parse::<f64>() else {
            return true;
        };
        let n2 = self
            .value2
            .as_deref()
            .and_then(|s| s.trim().parse::<f64>().ok())
            .unwrap_or(n1);
        match self.filter_type {
            PivotFilterType::ValueEquals => (val - n1).abs() < 1e-9,
            PivotFilterType::ValueNotEquals => (val - n1).abs() >= 1e-9,
            PivotFilterType::ValueGreaterThan => val > n1,
            PivotFilterType::ValueGreaterOrEqual => val >= n1,
            PivotFilterType::ValueLessThan => val < n1,
            PivotFilterType::ValueLessOrEqual => val <= n1,
            PivotFilterType::ValueBetween => {
                let (lo, hi) = if n1 <= n2 { (n1, n2) } else { (n2, n1) };
                val >= lo && val <= hi
            }
            _ => true,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotCalculatedItem {
    pub field_name: String,
    pub name: String,
    pub formula: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotExpandButton {
    pub coord: CellCoord,
    pub axis: PivotFieldOrientation,
    pub field_name: String,
    pub item_label: String,
    pub path: Vec<String>,
    pub depth: usize,
    pub collapsed: bool,
}

#[derive(Debug, Clone, PartialEq)]
pub struct PivotDrillDownResult {
    pub sheet_name: String,
    pub headers: Vec<String>,
    pub rows: Vec<Vec<PivotCacheValue>>,
    pub num_formats: Vec<Option<String>>,
    pub record_count: usize,
}

typelib_enum! {
    /// Pivot Show Values As calculation mode matching Excel `XlPivotFieldCalculation`.
    pub enum PivotFieldCalculation (default = Normal) {
        Normal => ("normal", "xlNoAdditionalCalculation", -4143),
        DifferenceFrom => ("difference_from", "xlDifferenceFrom", 2),
        PercentOf => ("percent_of", "xlPercentOf", 3),
        PercentDifferenceFrom => ("percent_difference_from", "xlPercentDifferenceFrom", 4),
        RunningTotal => ("running_total", "xlRunningTotal", 5),
        PercentOfRow => ("percent_of_row", "xlPercentOfRow", 6),
        PercentOfColumn => ("percent_of_column", "xlPercentOfColumn", 7),
        PercentOfTotal => ("percent_of_total", "xlPercentOfTotal", 8),
        Index => ("index", "xlIndex", 9),
        PercentOfParentRow => ("percent_of_parent_row", "xlPercentOfParentRow", 10),
        PercentOfParentColumn => ("percent_of_parent_column", "xlPercentOfParentColumn", 11),
        PercentOfParent => ("percent_of_parent", "xlPercentOfParent", 12),
        PercentRunningTotal => ("percent_running_total", "xlPercentRunningTotal", 13),
        RankAscending => ("rank_ascending", "xlRankAscending", 14),
        RankDescending => ("rank_descending", "xlRankDecending", 15),
    }
}

impl PivotFieldCalculation {
    pub const fn as_ooxml_show_data_as(self) -> Option<&'static str> {
        match self {
            Self::Normal => None,
            Self::DifferenceFrom => Some("difference"),
            Self::PercentOf => Some("percent"),
            Self::PercentDifferenceFrom => Some("percentDiff"),
            Self::RunningTotal => Some("runTotal"),
            Self::PercentOfRow => Some("percentOfRow"),
            Self::PercentOfColumn => Some("percentOfCol"),
            Self::PercentOfTotal => Some("percentOfTotal"),
            Self::Index => Some("index"),
            Self::PercentOfParentRow
            | Self::PercentOfParentColumn
            | Self::PercentOfParent
            | Self::PercentRunningTotal
            | Self::RankAscending
            | Self::RankDescending => None,
        }
    }

    pub const fn as_x14_pivot_show_as(self) -> Option<&'static str> {
        match self {
            Self::PercentOfParentRow => Some("percentOfParentRow"),
            Self::PercentOfParentColumn => Some("percentOfParentCol"),
            Self::PercentOfParent => Some("percentOfParent"),
            Self::PercentRunningTotal => Some("percentOfRunningTotal"),
            Self::RankAscending => Some("rankAscending"),
            Self::RankDescending => Some("rankDescending"),
            _ => None,
        }
    }

    pub const fn is_percent_mode(self) -> bool {
        matches!(
            self,
            Self::PercentOf
                | Self::PercentDifferenceFrom
                | Self::PercentOfRow
                | Self::PercentOfColumn
                | Self::PercentOfTotal
                | Self::PercentOfParentRow
                | Self::PercentOfParentColumn
                | Self::PercentOfParent
                | Self::PercentRunningTotal
        )
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let norm = trimmed.to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "noadditionalcalculation" | "none" => Ok(Self::Normal),
            "difference" | "diff" => Ok(Self::DifferenceFrom),
            "percent" => Ok(Self::PercentOf),
            "percentdiff" | "percent_diff" => Ok(Self::PercentDifferenceFrom),
            "runtotal" | "run_total" => Ok(Self::RunningTotal),
            "percentofrow" => Ok(Self::PercentOfRow),
            "percentofcol" | "percentofcolumn" => Ok(Self::PercentOfColumn),
            "percentoftotal" => Ok(Self::PercentOfTotal),
            "percentofparentrow" => Ok(Self::PercentOfParentRow),
            "percentofparentcol" | "percentofparentcolumn" => Ok(Self::PercentOfParentColumn),
            "percentofparent" => Ok(Self::PercentOfParent),
            "percentofrunningtotal" | "percentruntotal" => Ok(Self::PercentRunningTotal),
            "rankascending" => Ok(Self::RankAscending),
            "rankdescending" | "rank_decending" | "rankdecending" | "xlrankdescending" => {
                Ok(Self::RankDescending)
            }
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown Show Values As calculation '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Pivot cache source type matching Excel `XlPivotTableSourceType`.
    pub enum PivotTableSourceType (default = Database) {
        Database => ("database", "xlDatabase", 1),
        External => ("external", "xlExternal", 2),
        Consolidation => ("consolidation", "xlConsolidation", 3),
        Scenario => ("scenario", "xlScenario", 4),
        PivotTable => ("pivot_table", "xlPivotTable", -4148),
    }
}

impl PivotTableSourceType {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Database | Self::PivotTable => "worksheet",
            Self::External => "external",
            Self::Consolidation => "consolidation",
            Self::Scenario => "scenario",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        match trimmed.to_ascii_lowercase().as_str() {
            "worksheet" | "range" | "table" => Ok(Self::Database),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown pivot source type '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Slicer cross-filter mode matching Excel `XlSlicerCrossFilterType`.
    pub enum SlicerCrossFilterType (default = ShowItemsWithDataAtTop) {
        NoCrossFilter => ("no_cross_filter", "xlSlicerNoCrossFilter", 1),
        ShowItemsWithDataAtTop => ("show_items_with_data_at_top", "xlSlicerCrossFilterShowItemsWithDataAtTop", 2),
        ShowItemsWithNoData => ("show_items_with_no_data", "xlSlicerCrossFilterShowItemsWithNoData", 3),
        HideButtonsWithNoData => ("hide_buttons_with_no_data", "xlSlicerCrossFilterHideButtonsWithNoData", 4),
    }
}

impl SlicerCrossFilterType {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::NoCrossFilter => "none",
            Self::ShowItemsWithDataAtTop => "showItemsWithDataAtTop",
            Self::ShowItemsWithNoData => "showItemsWithNoData",
            Self::HideButtonsWithNoData => "hideButtonsWithNoData",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        let norm = trimmed.to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "none" => Ok(Self::NoCrossFilter),
            "showitemswithdataattop" => Ok(Self::ShowItemsWithDataAtTop),
            "showitemswithnodata" => Ok(Self::ShowItemsWithNoData),
            "hidebuttonswithnodata" => Ok(Self::HideButtonsWithNoData),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown slicer cross-filter '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Slicer item sorting matching Excel `XlSlicerSort`.
    pub enum SlicerSort (default = DataSourceOrder) {
        DataSourceOrder => ("data_source_order", "xlSlicerSortDataSourceOrder", 1),
        Ascending => ("ascending", "xlSlicerSortAscending", 2),
        Descending => ("descending", "xlSlicerSortDescending", 3),
    }
}

impl SlicerSort {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::DataSourceOrder => "dataSourceOrder",
            Self::Ascending => "ascending",
            Self::Descending => "descending",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        match trimmed.to_ascii_lowercase().as_str() {
            "datasourceorder" | "source" | "none" => Ok(Self::DataSourceOrder),
            "asc" => Ok(Self::Ascending),
            "desc" => Ok(Self::Descending),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown slicer sort '{s}'"
            ))),
        }
    }
}

/// Date grouping granularity for PivotFields.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub enum PivotDateGroupingKind {
    Year,
    Quarter,
    Month,
    Day,
}

impl PivotDateGroupingKind {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Year => "year",
            Self::Quarter => "quarter",
            Self::Month => "month",
            Self::Day => "day",
        }
    }

    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Year => "years",
            Self::Quarter => "quarters",
            Self::Month => "months",
            Self::Day => "days",
        }
    }

    pub const fn level_plural_alias(self) -> &'static str {
        match self {
            Self::Year => "Years",
            Self::Quarter => "Quarters",
            Self::Month => "Months",
            Self::Day => "Days",
        }
    }

    pub const fn level_singular_alias(self) -> &'static str {
        match self {
            Self::Year => "Year",
            Self::Quarter => "Quarter",
            Self::Month => "Month",
            Self::Day => "Day",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "year" | "years" => Ok(Self::Year),
            "quarter" | "quarters" | "qtr" => Ok(Self::Quarter),
            "month" | "months" => Ok(Self::Month),
            "day" | "days" => Ok(Self::Day),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown date grouping level '{s}'"
            ))),
        }
    }
}

/// Grouping specification for Date or Numeric PivotFields.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum PivotGroupingSpec {
    Date {
        levels: Vec<PivotDateGroupingKind>,
        start_serial: Option<f64>,
        end_serial: Option<f64>,
    },
    Numeric {
        start: Option<f64>,
        end: Option<f64>,
        by: f64,
    },
}

impl PivotGroupingSpec {
    pub fn validate(&self) -> Result<(), GridError> {
        match self {
            Self::Date {
                levels,
                start_serial,
                end_serial,
            } => {
                if levels.is_empty() {
                    return Err(GridError::InvalidPivotTable(
                        "date grouping requires at least one level".to_string(),
                    ));
                }
                if let (Some(s), Some(e)) = (start_serial, end_serial) {
                    if !s.is_finite() || !e.is_finite() || s > e {
                        return Err(GridError::InvalidPivotTable(
                            "date grouping start_serial must be <= end_serial".to_string(),
                        ));
                    }
                }
            }
            Self::Numeric { start, end, by } => {
                if !by.is_finite() || *by <= 0.0 {
                    return Err(GridError::InvalidPivotTable(
                        "numeric grouping interval 'by' must be > 0".to_string(),
                    ));
                }
                if let (Some(s), Some(e)) = (start, end) {
                    if !s.is_finite() || !e.is_finite() || s > e {
                        return Err(GridError::InvalidPivotTable(
                            "numeric grouping start must be <= end".to_string(),
                        ));
                    }
                }
            }
        }
        Ok(())
    }
}

// ============================================================================
// PivotCache Models
// ============================================================================

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum PivotCacheValue {
    Missing,
    String(String),
    Number(f64),
    Boolean(bool),
    Error(ExcelError),
    DateTime(f64),
}

impl PivotCacheValue {
    pub fn display_string(&self, date_1904: bool) -> String {
        match self {
            Self::Missing => "(blank)".to_string(),
            Self::String(s) => {
                if s.is_empty() {
                    "(blank)".to_string()
                } else {
                    s.clone()
                }
            }
            Self::Number(n) => format_general_number(*n),
            Self::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
            Self::Error(e) => e.as_str().to_string(),
            Self::DateTime(serial) => {
                if let Ok((y, m, d)) = serial_to_date(serial.floor() as i64, date_1904) {
                    format!("{y:04}-{m:02}-{d:02}")
                } else {
                    format_general_number(*serial)
                }
            }
        }
    }

    pub fn as_f64(&self) -> Option<f64> {
        match self {
            Self::Number(n) | Self::DateTime(n) if n.is_finite() => Some(*n),
            _ => None,
        }
    }

    pub fn as_date_serial(&self, date_1904: bool) -> Option<f64> {
        match self {
            Self::DateTime(n) | Self::Number(n) if n.is_finite() => Some(*n),
            Self::String(s) => parse_iso_date_serial(s, date_1904),
            _ => None,
        }
    }

    fn canonical_eq_key(&self) -> String {
        match self {
            Self::Missing => "\0missing".to_string(),
            Self::String(s) => format!("s:{}", s.to_lowercase()),
            Self::Number(n) => format!("n:{}", format_general_number(*n)),
            Self::Boolean(b) => format!("b:{b}"),
            Self::Error(e) => format!("e:{}", e.as_str()),
            Self::DateTime(d) => format!("d:{}", format_general_number(*d)),
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotCacheField {
    pub name: String,
    pub num_fmt_id: u32,
    pub num_format: Option<String>,
    pub shared_items: Vec<PivotCacheValue>,
    pub contains_date: bool,
    pub contains_number: bool,
    pub contains_string: bool,
    pub contains_blank: bool,
    pub min_value: Option<f64>,
    pub max_value: Option<f64>,
    pub formula: Option<String>,
    pub database_field: bool,
    pub grouping: Option<PivotGroupingSpec>,
}

impl PivotCacheField {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            num_fmt_id: 0,
            num_format: None,
            shared_items: Vec::new(),
            contains_date: false,
            contains_number: false,
            contains_string: false,
            contains_blank: false,
            min_value: None,
            max_value: None,
            formula: None,
            database_field: true,
            grouping: None,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotCache {
    pub id: u32,
    pub source_type: PivotTableSourceType,
    pub source_sheet: String,
    pub source_range: Option<(CellCoord, CellCoord)>,
    pub source_table: Option<String>,
    #[serde(default)]
    pub source_model_table: Option<String>,
    pub fields: Vec<PivotCacheField>,
    pub records: Vec<Vec<PivotCacheValue>>,
    pub refreshed_by: String,
    pub refreshed_date_serial: Option<f64>,
}

impl PivotCache {
    pub fn new_range(
        id: u32,
        source_sheet: impl Into<String>,
        tl: CellCoord,
        br: CellCoord,
    ) -> Self {
        Self {
            id,
            source_type: PivotTableSourceType::Database,
            source_sheet: source_sheet.into(),
            source_range: Some((tl, br)),
            source_table: None,
            source_model_table: None,
            fields: Vec::new(),
            records: Vec::new(),
            refreshed_by: "HMS-ECELL".to_string(),
            refreshed_date_serial: None,
        }
    }

    pub fn new_table(id: u32, table_name: impl Into<String>) -> Self {
        Self {
            id,
            source_type: PivotTableSourceType::Database,
            source_sheet: String::new(),
            source_range: None,
            source_table: Some(table_name.into()),
            source_model_table: None,
            fields: Vec::new(),
            records: Vec::new(),
            refreshed_by: "HMS-ECELL".to_string(),
            refreshed_date_serial: None,
        }
    }

    pub fn new_data_model(id: u32, model_table: impl Into<String>) -> Self {
        Self {
            id,
            source_type: PivotTableSourceType::External,
            source_sheet: String::new(),
            source_range: None,
            source_table: None,
            source_model_table: Some(model_table.into()),
            fields: Vec::new(),
            records: Vec::new(),
            refreshed_by: "HMS-ECELL".to_string(),
            refreshed_date_serial: None,
        }
    }

    pub fn field_index(&self, name: &str) -> Option<usize> {
        self.fields
            .iter()
            .position(|f| f.name.eq_ignore_ascii_case(name.trim()))
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if self.id == 0 {
            return Err(GridError::InvalidPivotTable(
                "pivot cache id must be >= 1".to_string(),
            ));
        }
        if self.source_table.is_none()
            && self.source_range.is_none()
            && self.source_model_table.is_none()
        {
            return Err(GridError::InvalidPivotTable(
                "pivot cache requires source_range, source_table, or source_model_table"
                    .to_string(),
            ));
        }
        Ok(())
    }
}

// ============================================================================
// PivotTable & Slicer Models
// ============================================================================

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotFieldSpec {
    pub name: String,
    pub orientation: PivotFieldOrientation,
    pub position: usize,
    pub custom_name: Option<String>,
    pub show_subtotals: bool,
    pub subtotal_functions: Vec<ConsolidationFunction>,
    pub hidden_items: HashSet<String>,
    pub selected_items: Option<HashSet<String>>,
    pub sort_order: Option<SortOrder>,
    pub sort_by_data_field: Option<String>,
    pub num_format: Option<String>,
    pub repeat_labels: bool,
    pub grouping: Option<PivotGroupingSpec>,
    #[serde(default)]
    pub collapsed_items: HashSet<String>,
    #[serde(default)]
    pub insert_blank_line: bool,
    /// Totals of its items stand under their lines, also where they could stand beside the name.
    #[serde(default)]
    pub subtotals_below: bool,
    #[serde(default)]
    pub filters: Vec<PivotFieldFilter>,
    /// Items in the order a person gave them; it counts while nothing sorts them.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub item_order: Vec<String>,
}

impl PivotFieldSpec {
    pub fn new(name: impl Into<String>, orientation: PivotFieldOrientation) -> Self {
        Self {
            name: name.into(),
            orientation,
            position: 0,
            custom_name: None,
            show_subtotals: true,
            subtotal_functions: Vec::new(),
            hidden_items: HashSet::new(),
            selected_items: None,
            sort_order: None,
            sort_by_data_field: None,
            num_format: None,
            repeat_labels: false,
            grouping: None,
            collapsed_items: HashSet::new(),
            insert_blank_line: false,
            subtotals_below: false,
            filters: Vec::new(),
            item_order: Vec::new(),
        }
    }

    pub fn allows_item(&self, item: &str) -> bool {
        if let Some(ref sel) = self.selected_items {
            return sel.iter().any(|x| x.eq_ignore_ascii_case(item));
        }
        !self
            .hidden_items
            .iter()
            .any(|x| x.eq_ignore_ascii_case(item))
    }

    pub fn is_item_collapsed(&self, item: &str) -> bool {
        self.collapsed_items
            .iter()
            .any(|x| x.eq_ignore_ascii_case(item))
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotDataField {
    pub field_name: String,
    pub caption: String,
    pub function: ConsolidationFunction,
    pub calculation: PivotFieldCalculation,
    pub base_field: Option<String>,
    pub base_item: Option<String>,
    pub num_format: Option<String>,
    #[serde(default)]
    pub measure_name: Option<String>,
}

impl PivotDataField {
    pub fn new(field_name: impl Into<String>, function: ConsolidationFunction) -> Self {
        let fname = field_name.into();
        let caption = format!("{} of {}", function.display_prefix(), fname);
        Self {
            field_name: fname,
            caption,
            function,
            calculation: PivotFieldCalculation::Normal,
            base_field: None,
            base_item: None,
            num_format: None,
            measure_name: None,
        }
    }

    pub fn new_measure(measure_name: impl Into<String>) -> Self {
        let mname = measure_name.into();
        Self {
            field_name: mname.clone(),
            caption: mname.clone(),
            function: ConsolidationFunction::Sum,
            calculation: PivotFieldCalculation::Normal,
            base_field: None,
            base_item: None,
            num_format: None,
            measure_name: Some(mname),
        }
    }

    pub fn effective_num_format(&self, cache_field_fmt: Option<&str>) -> Option<String> {
        if let Some(ref fmt) = self.num_format {
            return Some(fmt.clone());
        }
        if self.calculation.is_percent_mode() {
            return Some("0.00%".to_string());
        }
        if matches!(
            self.calculation,
            PivotFieldCalculation::RankAscending | PivotFieldCalculation::RankDescending
        ) {
            return Some("0".to_string());
        }
        if matches!(self.calculation, PivotFieldCalculation::Index) {
            return Some("0.00".to_string());
        }
        cache_field_fmt
            .filter(|f| !is_date_num_format(f))
            .map(str::to_string)
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotCalculatedField {
    pub name: String,
    pub formula: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotTableStyleInfo {
    pub name: String,
    pub show_row_headers: bool,
    pub show_col_headers: bool,
    pub show_row_stripes: bool,
    pub show_col_stripes: bool,
    pub show_last_column: bool,
}

impl Default for PivotTableStyleInfo {
    fn default() -> Self {
        Self {
            name: "PivotStyleMedium2".to_string(),
            show_row_headers: true,
            show_col_headers: true,
            show_row_stripes: true,
            show_col_stripes: false,
            show_last_column: true,
        }
    }
}

#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct PivotTableUpdate {
    pub name: Option<String>,
    pub top_left: Option<CellCoord>,
    pub fields: Option<Vec<PivotFieldSpec>>,
    pub data_fields: Option<Vec<PivotDataField>>,
    pub calculated_fields: Option<Vec<PivotCalculatedField>>,
    #[serde(default)]
    pub calculated_items: Option<Vec<PivotCalculatedItem>>,
    pub row_grand_totals: Option<bool>,
    pub col_grand_totals: Option<bool>,
    pub style: Option<PivotTableStyleInfo>,
    pub compact_layout: Option<bool>,
    #[serde(default)]
    pub report_layout: Option<PivotReportLayout>,
    #[serde(default)]
    pub repeat_all_labels: Option<bool>,
    #[serde(default)]
    pub insert_blank_rows: Option<bool>,
    pub values_in_rows: Option<bool>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotCellEntry {
    /// `(canonical_axis_key, item_label)` for each row level leading to this cell.
    pub row_items: Vec<(String, String)>,
    /// `(canonical_axis_key, item_label)` for each col level leading to this cell.
    pub col_items: Vec<(String, String)>,
    pub data_field_idx: usize,
    pub is_row_subtotal: bool,
    pub is_col_subtotal: bool,
    pub is_row_grand_total: bool,
    pub is_col_grand_total: bool,
    #[serde(default)]
    pub is_row_blank_parent: bool,
    pub value: CellValue,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotTable {
    pub id: u32,
    pub name: String,
    pub cache_id: u32,
    pub sheet: String,
    pub top_left: CellCoord,
    pub fields: Vec<PivotFieldSpec>,
    pub data_fields: Vec<PivotDataField>,
    pub calculated_fields: Vec<PivotCalculatedField>,
    #[serde(default)]
    pub calculated_items: Vec<PivotCalculatedItem>,
    /// Grand total column at the right of each row (`rowGrandTotals` in OOXML).
    pub row_grand_totals: bool,
    /// Grand total row at the bottom of each column (`colGrandTotals` in OOXML).
    pub col_grand_totals: bool,
    pub style: PivotTableStyleInfo,
    pub compact_layout: bool,
    #[serde(default)]
    pub report_layout: PivotReportLayout,
    #[serde(default)]
    pub repeat_all_labels: bool,
    #[serde(default)]
    pub insert_blank_rows: bool,
    pub values_in_rows: bool,
    /// Table body bounding box (excluding Page filter rows).
    pub location_bounds: Option<(CellCoord, CellCoord)>,
    /// Full occupied bounding box (Page filter rows + Table body).
    pub occupied_bounds: Option<(CellCoord, CellCoord)>,
    pub first_header_row: u32,
    pub first_data_row: u32,
    pub first_data_col: u16,
    /// Materialized data cells indexed by sheet coordinate for O(1) `GETPIVOTDATA`.
    pub cell_entries: HashMap<CellCoord, PivotCellEntry>,
    /// Effective active Page filters `(field_name, single_or_multi_allowed, display_str)`.
    pub page_filters: Vec<(String, Option<HashSet<String>>, String)>,
    /// Maps axis keys (including synthetic grouped level keys) to accepted field aliases.
    pub axis_aliases: HashMap<String, Vec<String>>,
    /// Expand/collapse `+/-` buttons materialized on label cells.
    #[serde(default)]
    pub expand_buttons: Vec<PivotExpandButton>,
    /// What stands where, for painting and for the buttons of the fields.
    #[serde(default)]
    pub plan: PivotPlan,
}

impl PivotTable {
    pub fn new(
        id: u32,
        name: impl Into<String>,
        cache_id: u32,
        sheet: impl Into<String>,
        top_left: CellCoord,
    ) -> Self {
        Self {
            id,
            name: name.into(),
            cache_id,
            sheet: sheet.into(),
            top_left,
            fields: Vec::new(),
            data_fields: Vec::new(),
            calculated_fields: Vec::new(),
            calculated_items: Vec::new(),
            row_grand_totals: true,
            col_grand_totals: true,
            style: PivotTableStyleInfo::default(),
            compact_layout: false,
            report_layout: PivotReportLayout::Tabular,
            repeat_all_labels: true,
            insert_blank_rows: false,
            values_in_rows: false,
            location_bounds: None,
            occupied_bounds: None,
            first_header_row: 0,
            first_data_row: 1,
            first_data_col: 1,
            cell_entries: HashMap::new(),
            page_filters: Vec::new(),
            axis_aliases: HashMap::new(),
            expand_buttons: Vec::new(),
            plan: PivotPlan::default(),
        }
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if self.name.trim().is_empty() {
            return Err(GridError::InvalidPivotTable(
                "pivot table name must not be empty".to_string(),
            ));
        }
        if self.sheet.trim().is_empty() {
            return Err(GridError::InvalidPivotTable(
                "pivot table sheet must not be empty".to_string(),
            ));
        }
        for f in &self.fields {
            if let Some(ref g) = f.grouping {
                g.validate()?;
            }
        }
        for cf in &self.calculated_fields {
            if cf.name.trim().is_empty() || cf.formula.trim().is_empty() {
                return Err(GridError::InvalidPivotTable(
                    "calculated field name and formula must not be empty".to_string(),
                ));
            }
        }
        for ci in &self.calculated_items {
            if ci.field_name.trim().is_empty()
                || ci.name.trim().is_empty()
                || ci.formula.trim().is_empty()
            {
                return Err(GridError::InvalidPivotTable(
                    "calculated item field_name, name, and formula must not be empty".to_string(),
                ));
            }
        }
        Ok(())
    }

    pub fn field_spec(&self, name: &str) -> Option<&PivotFieldSpec> {
        self.fields
            .iter()
            .find(|f| f.name.eq_ignore_ascii_case(name.trim()))
    }

    pub fn field_spec_mut(&mut self, name: &str) -> Option<&mut PivotFieldSpec> {
        self.fields
            .iter_mut()
            .find(|f| f.name.eq_ignore_ascii_case(name.trim()))
    }

    pub fn contains_coord(&self, coord: CellCoord) -> bool {
        if let Some((tl, br)) = self.occupied_bounds {
            return coord.row >= tl.row
                && coord.row <= br.row
                && coord.col >= tl.col
                && coord.col <= br.col;
        }
        coord == self.top_left
    }

    pub fn apply_update(&mut self, upd: &PivotTableUpdate) {
        if let Some(ref name) = upd.name {
            self.name = name.clone();
        }
        if let Some(tl) = upd.top_left {
            self.top_left = tl;
        }
        if let Some(ref fields) = upd.fields {
            self.fields = fields.clone();
        }
        if let Some(ref dfs) = upd.data_fields {
            self.data_fields = dfs.clone();
        }
        if let Some(ref cfs) = upd.calculated_fields {
            self.calculated_fields = cfs.clone();
        }
        if let Some(ref cis) = upd.calculated_items {
            self.calculated_items = cis.clone();
        }
        if let Some(rg) = upd.row_grand_totals {
            self.row_grand_totals = rg;
        }
        if let Some(cg) = upd.col_grand_totals {
            self.col_grand_totals = cg;
        }
        if let Some(ref st) = upd.style {
            self.style = st.clone();
        }
        if let Some(rl) = upd.report_layout {
            self.report_layout = rl;
            self.compact_layout = rl == PivotReportLayout::Compact;
        } else if let Some(compact) = upd.compact_layout {
            self.compact_layout = compact;
            if compact {
                self.report_layout = PivotReportLayout::Compact;
            } else if self.report_layout == PivotReportLayout::Compact {
                self.report_layout = PivotReportLayout::Tabular;
            }
        }
        if let Some(rep) = upd.repeat_all_labels {
            self.repeat_all_labels = rep;
        }
        if let Some(blank) = upd.insert_blank_rows {
            self.insert_blank_rows = blank;
        }
        if let Some(vir) = upd.values_in_rows {
            self.values_in_rows = vir;
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotSlicer {
    pub id: u32,
    pub name: String,
    pub caption: String,
    pub cache_name: String,
    pub pivot_cache_id: u32,
    pub field_name: String,
    pub target_pivot_ids: Vec<u32>,
    pub selected_items: Option<HashSet<String>>,
    pub cross_filter: SlicerCrossFilterType,
    pub sort_order: SlicerSort,
    pub sheet: String,
    pub anchor: AnchorKind,
    pub style_name: Option<String>,
    pub column_count: u32,
    pub row_height_emu: u32,
}

impl PivotSlicer {
    pub fn allows_item(&self, item: &str) -> bool {
        match &self.selected_items {
            None => true,
            Some(set) => set.iter().any(|x| x.eq_ignore_ascii_case(item)),
        }
    }

    pub fn targets_pivot(&self, pt: &PivotTable) -> bool {
        if pt.cache_id != self.pivot_cache_id {
            return false;
        }
        self.target_pivot_ids.is_empty() || self.target_pivot_ids.contains(&pt.id)
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if self.name.trim().is_empty() {
            return Err(GridError::InvalidPivotTable(
                "slicer name must not be empty".to_string(),
            ));
        }
        if self.field_name.trim().is_empty() {
            return Err(GridError::InvalidPivotTable(
                "slicer field_name must not be empty".to_string(),
            ));
        }
        self.anchor.validate()?;
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotSlicerItemState {
    pub value: String,
    pub selected: bool,
    pub has_data: bool,
}

/// Partial update specification for `UpdatePivotSlicerCommand`.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct PivotSlicerUpdate {
    pub caption: Option<String>,
    pub anchor: Option<AnchorKind>,
    pub column_count: Option<u32>,
    pub row_height_emu: Option<u32>,
    pub cross_filter: Option<SlicerCrossFilterType>,
    pub sort_order: Option<SlicerSort>,
    pub style_name: Option<Option<String>>,
    pub target_pivot_ids: Option<Vec<u32>>,
}

impl PivotSlicerUpdate {
    pub fn apply(&self, slicer: &mut PivotSlicer) -> Result<(), GridError> {
        let mut candidate = slicer.clone();
        if let Some(ref c) = self.caption {
            candidate.caption = c.clone();
        }
        if let Some(ref a) = self.anchor {
            candidate.anchor = a.clone();
        }
        if let Some(cols) = self.column_count {
            candidate.column_count = cols.max(1);
        }
        if let Some(rh) = self.row_height_emu {
            candidate.row_height_emu = rh.max(1);
        }
        if let Some(cf) = self.cross_filter {
            candidate.cross_filter = cf;
        }
        if let Some(so) = self.sort_order {
            candidate.sort_order = so;
        }
        if let Some(ref st) = self.style_name {
            candidate.style_name = st.clone();
        }
        if let Some(ref tp) = self.target_pivot_ids {
            candidate.target_pivot_ids = tp.clone();
        }
        candidate.validate()?;
        *slicer = candidate;
        Ok(())
    }
}

typelib_enum! {
    /// Time granularity level for `PivotTimeline` matching Excel `XlTimelineLevel`.
    pub enum TimelineGranularity (default = Months) {
        Years => ("years", "xlTimelineLevelYears", 0),
        Quarters => ("quarters", "xlTimelineLevelQuarters", 1),
        Months => ("months", "xlTimelineLevelMonths", 2),
        Days => ("days", "xlTimelineLevelDays", 3),
    }
}

impl TimelineGranularity {
    pub const fn as_ooxml_level(self) -> u32 {
        match self {
            Self::Years => 0,
            Self::Quarters => 1,
            Self::Months => 2,
            Self::Days => 3,
        }
    }

    pub const fn from_ooxml_level(level: u32) -> Self {
        match level {
            0 => Self::Years,
            1 => Self::Quarters,
            3 => Self::Days,
            _ => Self::Months,
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let trimmed = s.trim();
        if let Some(v) = Self::parse_str(trimmed) {
            return Ok(v);
        }
        if let Ok(code) = trimmed.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        match trimmed.to_ascii_lowercase().as_str() {
            "y" | "year" => Ok(Self::Years),
            "q" | "quarter" => Ok(Self::Quarters),
            "m" | "month" => Ok(Self::Months),
            "d" | "day" => Ok(Self::Days),
            _ => Err(GridError::InvalidPivotTable(format!(
                "unknown timeline granularity '{s}'"
            ))),
        }
    }
}

/// Interactive floating date-range Timeline filter bound to a `PivotCache` date field.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotTimeline {
    pub id: u32,
    pub name: String,
    pub caption: String,
    pub cache_name: String,
    pub pivot_cache_id: u32,
    pub field_name: String,
    pub target_pivot_ids: Vec<u32>,
    pub granularity: TimelineGranularity,
    pub start_date: Option<(i32, u32, u32)>,
    pub end_date: Option<(i32, u32, u32)>,
    pub sheet: String,
    pub anchor: AnchorKind,
    pub style_name: Option<String>,
}

impl PivotTimeline {
    pub fn targets_pivot(&self, pt: &PivotTable) -> bool {
        if self.pivot_cache_id != pt.cache_id {
            return false;
        }
        self.target_pivot_ids.is_empty() || self.target_pivot_ids.contains(&pt.id)
    }

    pub fn allows_ymd(&self, ymd: Option<(i32, u32, u32)>) -> bool {
        if self.start_date.is_none() && self.end_date.is_none() {
            return true;
        }
        let Some(d) = ymd else {
            return false;
        };
        if let Some(s) = self.start_date {
            if d < s {
                return false;
            }
        }
        if let Some(e) = self.end_date {
            if d > e {
                return false;
            }
        }
        true
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if self.name.trim().is_empty() {
            return Err(GridError::InvalidPivotTable(
                "timeline name cannot be empty".to_string(),
            ));
        }
        if self.field_name.trim().is_empty() {
            return Err(GridError::InvalidPivotTable(
                "timeline field_name cannot be empty".to_string(),
            ));
        }
        if let (Some(s), Some(e)) = (self.start_date, self.end_date) {
            if s > e {
                return Err(GridError::InvalidPivotTable(format!(
                    "timeline start_date {:?} cannot follow end_date {:?}",
                    s, e
                )));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Default)]
pub struct PivotTimelineUpdate {
    pub caption: Option<String>,
    pub granularity: Option<TimelineGranularity>,
    pub start_date: Option<Option<(i32, u32, u32)>>,
    pub end_date: Option<Option<(i32, u32, u32)>>,
    pub anchor: Option<AnchorKind>,
    pub style_name: Option<Option<String>>,
    pub target_pivot_ids: Option<Vec<u32>>,
}

impl PivotTimelineUpdate {
    pub fn apply(&self, timeline: &mut PivotTimeline) -> Result<(), GridError> {
        let mut candidate = timeline.clone();
        if let Some(ref c) = self.caption {
            candidate.caption = c.clone();
        }
        if let Some(g) = self.granularity {
            candidate.granularity = g;
        }
        if let Some(sd) = self.start_date {
            candidate.start_date = sd;
        }
        if let Some(ed) = self.end_date {
            candidate.end_date = ed;
        }
        if let Some(ref a) = self.anchor {
            candidate.anchor = a.clone();
        }
        if let Some(ref st) = self.style_name {
            candidate.style_name = st.clone();
        }
        if let Some(ref tp) = self.target_pivot_ids {
            candidate.target_pivot_ids = tp.clone();
        }
        candidate.validate()?;
        *timeline = candidate;
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotTimelineBucket {
    pub label: String,
    pub start_date: String,
    pub end_date: String,
    pub selected: bool,
    pub has_data: bool,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PivotTimelineSnapshot {
    pub timeline_id: u32,
    pub granularity: TimelineGranularity,
    pub min_date: Option<String>,
    pub max_date: Option<String>,
    pub start_date: Option<String>,
    pub end_date: Option<String>,
    pub buckets: Vec<PivotTimelineBucket>,
}

pub fn format_ymd_iso(ymd: (i32, u32, u32)) -> String {
    format!("{:04}-{:02}-{:02}", ymd.0, ymd.1, ymd.2)
}

pub fn parse_ymd_iso(raw: &str) -> Result<(i32, u32, u32), GridError> {
    let t = raw.trim();
    let date_part = t.split(['T', ' ']).next().unwrap_or(t);
    let mut parts = date_part.split(['-', '/']);
    let p0 = parts
        .next()
        .ok_or_else(|| GridError::InvalidPivotTable(format!("invalid date '{raw}'")))?;
    let p1 = parts
        .next()
        .ok_or_else(|| GridError::InvalidPivotTable(format!("invalid date '{raw}'")))?;
    let p2 = parts
        .next()
        .ok_or_else(|| GridError::InvalidPivotTable(format!("invalid date '{raw}'")))?;
    if parts.next().is_some() {
        return Err(GridError::InvalidPivotTable(format!(
            "invalid date '{raw}'"
        )));
    }
    let (y, m, d) = if p0.len() == 4 {
        (
            p0.parse::<i32>()
                .map_err(|_| GridError::InvalidPivotTable(format!("invalid year in '{raw}'")))?,
            p1.parse::<u32>()
                .map_err(|_| GridError::InvalidPivotTable(format!("invalid month in '{raw}'")))?,
            p2.parse::<u32>()
                .map_err(|_| GridError::InvalidPivotTable(format!("invalid day in '{raw}'")))?,
        )
    } else if p2.len() == 4 {
        (
            p2.parse::<i32>()
                .map_err(|_| GridError::InvalidPivotTable(format!("invalid year in '{raw}'")))?,
            p0.parse::<u32>()
                .map_err(|_| GridError::InvalidPivotTable(format!("invalid month in '{raw}'")))?,
            p1.parse::<u32>()
                .map_err(|_| GridError::InvalidPivotTable(format!("invalid day in '{raw}'")))?,
        )
    } else {
        return Err(GridError::InvalidPivotTable(format!(
            "invalid date '{raw}'"
        )));
    };
    date_to_serial(y as i64, m as i64, d as i64, false)
        .map_err(|_| GridError::InvalidPivotTable(format!("invalid calendar date '{raw}'")))?;
    Ok((y, m, d))
}

/// Extracts `(year, month, day)` from a cached Pivot item (`DateSerial`, valid Excel numeric serial, or text date).
pub fn parse_pivot_item_date_ymd(
    val: &PivotCacheValue,
    date_1904: bool,
) -> Option<(i32, u32, u32)> {
    match val {
        PivotCacheValue::DateTime(s) => {
            if !s.is_finite() {
                return None;
            }
            serial_to_date(s.floor() as i64, date_1904).ok()
        }
        PivotCacheValue::Number(n) => {
            if !n.is_finite() || *n < 0.0 || *n > 2_958_465.0 {
                return None;
            }
            serial_to_date(n.floor() as i64, date_1904).ok()
        }
        PivotCacheValue::String(s) => parse_ymd_iso(s).ok(),
        _ => None,
    }
}

// ============================================================================
// Date & Numeric Formatting Helpers
// ============================================================================

pub fn is_date_num_format(fmt: &str) -> bool {
    let trimmed = fmt.trim();
    if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("general") {
        return false;
    }
    parse_format(trimmed)
        .map(|parsed| {
            parsed
                .sections
                .first()
                .is_some_and(|s| s.kind == SectionKind::DateTime)
        })
        .unwrap_or(false)
}

fn parse_iso_date_serial(s: &str, date_1904: bool) -> Option<f64> {
    let t = s.trim();
    if t.len() < 8 {
        return None;
    }
    let date_part = t.split(['T', ' ']).next().unwrap_or(t);
    let sep = if date_part.contains('-') {
        '-'
    } else if date_part.contains('/') {
        '/'
    } else {
        return None;
    };
    let parts: Vec<&str> = date_part.split(sep).collect();
    if parts.len() != 3 {
        return None;
    }
    if parts[0].len() == 4 {
        let y: i64 = parts[0].parse().ok()?;
        let m: i64 = parts[1].parse().ok()?;
        let d: i64 = parts[2].parse().ok()?;
        let serial = date_to_serial(y, m, d, date_1904).ok()?;
        return Some(serial as f64);
    }
    None
}

// ============================================================================
// PivotCache Refresh
// ============================================================================

/// Refreshes a `PivotCache`'s fields and source records from the `Workbook`.
pub fn refresh_pivot_cache(wb: &Workbook, cache: &mut PivotCache) -> Result<(), GridError> {
    cache.validate()?;
    if let Some(ref model_tbl_name) = cache.source_model_table.clone() {
        let dm = wb.data_model();
        let base_tbl = dm.table(model_tbl_name).ok_or_else(|| {
            GridError::InvalidPivotTable(format!("Data Model table '{model_tbl_name}' not found"))
        })?;
        let old_calc_fields: Vec<PivotCacheField> = cache
            .fields
            .iter()
            .filter(|f| !f.database_field)
            .cloned()
            .collect();
        let old_groupings: HashMap<String, PivotGroupingSpec> = cache
            .fields
            .iter()
            .filter_map(|f| {
                f.grouping
                    .as_ref()
                    .map(|g| (f.name.to_ascii_lowercase(), g.clone()))
            })
            .collect();
        let field_map = dm.expand_related_field_map(&base_tbl.name);
        let mut fields: Vec<PivotCacheField> = field_map
            .iter()
            .map(|(fname, _, _)| {
                let mut cf = PivotCacheField::new(fname.clone());
                cf.grouping = old_groupings.get(&fname.to_ascii_lowercase()).cloned();
                cf
            })
            .collect();
        let mut seen_shared: Vec<HashMap<String, PivotCacheValue>> =
            vec![HashMap::new(); fields.len()];
        let mut records = Vec::with_capacity(base_tbl.row_count);
        for r in 0..base_tbl.row_count {
            let mut row_vals = Vec::with_capacity(fields.len());
            for (ci, (_, src_tbl, src_col)) in field_map.iter().enumerate() {
                let dv = dm
                    .lookup_related_value(&base_tbl.name, r, src_tbl, src_col)
                    .unwrap_or(super::data_model::DataModelValue::Blank);
                let pval = dv.to_pivot_value();
                match &pval {
                    PivotCacheValue::Missing => fields[ci].contains_blank = true,
                    PivotCacheValue::Number(n) | PivotCacheValue::DateTime(n) => {
                        fields[ci].contains_number = true;
                        fields[ci].min_value = Some(fields[ci].min_value.map_or(*n, |m| m.min(*n)));
                        fields[ci].max_value = Some(fields[ci].max_value.map_or(*n, |m| m.max(*n)));
                    }
                    PivotCacheValue::String(_)
                    | PivotCacheValue::Boolean(_)
                    | PivotCacheValue::Error(_) => {
                        fields[ci].contains_string = true;
                    }
                }
                // The same words in other letters are one item, spelled as first met.
                let key = pval.canonical_eq_key();
                let item = seen_shared[ci].entry(key).or_insert_with(|| {
                    fields[ci].shared_items.push(pval.clone());
                    pval
                });
                row_vals.push(item.clone());
            }
            records.push(row_vals);
        }
        for calc_f in old_calc_fields {
            if !fields
                .iter()
                .any(|f| f.name.eq_ignore_ascii_case(&calc_f.name))
            {
                fields.push(calc_f);
            }
        }
        cache.fields = fields;
        cache.records = records;
        return Ok(());
    }

    let (sheet_idx, tl, br, header_row_opt, data_rows, explicit_headers) =
        if let Some(ref tbl_name) = cache.source_table {
            let (s_idx, tbl) = wb
                .find_table_by_name(tbl_name)
                .ok_or_else(|| GridError::TableNotFound(tbl_name.clone()))?;
            let (d0, d1) = tbl
                .data_row_range()
                .unwrap_or((tbl.range.1.row + 1, tbl.range.1.row));
            let hdr_names: Vec<String> = tbl.columns.iter().map(|c| c.name.clone()).collect();
            (
                s_idx,
                tbl.range.0,
                tbl.range.1,
                tbl.header_row(),
                (d0, d1),
                Some(hdr_names),
            )
        } else if let Some((raw_tl, raw_br)) = cache.source_range {
            let s_idx = wb
                .sheet_index(&cache.source_sheet)
                .ok_or_else(|| GridError::SheetNotFound(cache.source_sheet.clone()))?;
            let tl = CellCoord {
                row: raw_tl.row.min(raw_br.row),
                col: raw_tl.col.min(raw_br.col),
            };
            let br = CellCoord {
                row: raw_tl.row.max(raw_br.row),
                col: raw_tl.col.max(raw_br.col),
            };
            (s_idx, tl, br, Some(tl.row), (tl.row + 1, br.row), None)
        } else {
            return Err(GridError::InvalidPivotTable(
                "pivot cache missing source".to_string(),
            ));
        };

    let ws = wb.sheet_by_index(sheet_idx);
    cache.source_sheet = ws.name().to_string();
    let _date_1904 = wb.date_1904();

    // Preserve previous calculated fields & groupings by lowercased field name
    let old_calc_fields: Vec<PivotCacheField> = cache
        .fields
        .iter()
        .filter(|f| !f.database_field)
        .cloned()
        .collect();
    let old_groupings: HashMap<String, PivotGroupingSpec> = cache
        .fields
        .iter()
        .filter_map(|f| {
            f.grouping
                .as_ref()
                .map(|g| (f.name.to_ascii_lowercase(), g.clone()))
        })
        .collect();

    let raw_headers: Vec<String> = if let Some(hdrs) = explicit_headers {
        hdrs
    } else if let Some(h_row) = header_row_opt {
        (tl.col..=br.col)
            .map(|c| {
                let coord = CellCoord { row: h_row, col: c };
                ws.get_record(coord)
                    .map(|rec| wb.record_display_and_color_at(ws, coord, rec).0)
                    .unwrap_or_default()
            })
            .collect()
    } else {
        (tl.col..=br.col)
            .enumerate()
            .map(|(i, _)| format!("Column{}", i + 1))
            .collect()
    };

    let field_names = disambiguate_header_names(&raw_headers);
    let col_count = field_names.len();

    let mut fields: Vec<PivotCacheField> = field_names
        .into_iter()
        .map(|name| {
            let mut cf = PivotCacheField::new(name.clone());
            cf.grouping = old_groupings.get(&name.to_ascii_lowercase()).cloned();
            cf
        })
        .collect();

    let mut seen_shared: Vec<HashMap<String, PivotCacheValue>> = vec![HashMap::new(); col_count];
    let mut records = Vec::new();
    let (d0, d1) = data_rows;
    if d0 <= d1 {
        for r in d0..=d1 {
            let mut row_vals = Vec::with_capacity(col_count);
            for (ci, col) in (tl.col..=br.col).enumerate() {
                let coord = CellCoord { row: r, col };
                let sid = ws.effective_style_id(coord);
                let num_fmt = wb.styles().get(sid).num_format.as_str();
                let is_date_col = is_date_num_format(num_fmt);
                if fields[ci].num_format.is_none()
                    && !num_fmt.is_empty()
                    && !num_fmt.eq_ignore_ascii_case("general")
                {
                    fields[ci].num_format = Some(num_fmt.to_string());
                }

                let cell_val = match ws.get_record(coord) {
                    Some(rec) => wb.resolve_value(&rec.value),
                    None => CellValue::Empty,
                };
                let pval = match cell_val {
                    CellValue::Empty => {
                        fields[ci].contains_blank = true;
                        PivotCacheValue::Missing
                    }
                    CellValue::Number(n) => {
                        let norm = if n == 0.0 { 0.0 } else { n };
                        fields[ci].min_value =
                            Some(fields[ci].min_value.map_or(norm, |cur| cur.min(norm)));
                        fields[ci].max_value =
                            Some(fields[ci].max_value.map_or(norm, |cur| cur.max(norm)));
                        if is_date_col {
                            fields[ci].contains_date = true;
                            PivotCacheValue::DateTime(norm)
                        } else {
                            fields[ci].contains_number = true;
                            PivotCacheValue::Number(norm)
                        }
                    }
                    CellValue::Text(s) => {
                        if s.is_empty() {
                            fields[ci].contains_blank = true;
                            PivotCacheValue::Missing
                        } else {
                            fields[ci].contains_string = true;
                            PivotCacheValue::String(s)
                        }
                    }
                    CellValue::Bool(b) => {
                        fields[ci].contains_string = true;
                        PivotCacheValue::Boolean(b)
                    }
                    CellValue::Error(e) => {
                        fields[ci].contains_string = true;
                        PivotCacheValue::Error(e)
                    }
                };

                // The same words in other letters are one item, spelled as first met.
                let key = pval.canonical_eq_key();
                let item = seen_shared[ci].entry(key).or_insert_with(|| {
                    fields[ci].shared_items.push(pval.clone());
                    pval
                });
                row_vals.push(item.clone());
            }
            records.push(row_vals);
        }
    }

    for calc_f in old_calc_fields {
        if !fields
            .iter()
            .any(|f| f.name.eq_ignore_ascii_case(&calc_f.name))
        {
            fields.push(calc_f);
        }
    }

    cache.fields = fields;
    cache.records = records;
    Ok(())
}

// ============================================================================
// Grouping & Axis Level Expansion
// ============================================================================

#[derive(Debug, Clone)]
struct AxisLevel {
    /// Unique canonical key for this level, e.g. `"OrderDate::Year"` or `"Region"`.
    key: String,
    /// Original field spec name on `PivotTable.fields` (used for collapse/expand toggles).
    spec_name: String,
    /// Display header label on the PivotTable.
    header: String,
    /// Accepted alias names (for `GETPIVOTDATA` lookup).
    aliases: Vec<String>,
    /// Index into `cache.fields`.
    cache_field_idx: usize,
    /// Grouping rule active on this level.
    level_kind: AxisLevelKind,
    /// Field spec settings.
    show_subtotals: bool,
    subtotals_below: bool,
    sort_order: Option<SortOrder>,
    sort_by_data_field: Option<String>,
    hidden_items: HashSet<String>,
    selected_items: Option<HashSet<String>>,
    repeat_labels: bool,
    collapsed_items: HashSet<String>,
    insert_blank_line: bool,
    filters: Vec<PivotFieldFilter>,
    allow_calc_items: bool,
    item_order: Vec<String>,
    /// What the labels of a field without groups stand for.
    faces: HashMap<String, PivotCacheValue>,
    date_format: Option<String>,
}

#[derive(Debug, Clone)]
enum AxisLevelKind {
    Raw,
    Date(PivotDateGroupingKind, Option<f64>, Option<f64>),
    Numeric { start: f64, end: f64, by: f64 },
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum SortBucketKey {
    Numeric(i64, u64),
    Text(String),
    /// Truth values, then errors, then what was left empty.
    Last(u8, String),
}

impl Ord for SortBucketKey {
    fn cmp(&self, other: &Self) -> std::cmp::Ordering {
        use SortBucketKey::{Last, Numeric, Text};
        match (self, other) {
            (Numeric(a, b), Numeric(c, d)) => (a, b).cmp(&(c, d)),
            // The order of the language of the computer, as in Excel.
            (Text(a), Text(b)) => {
                crate::win_locale::compare_text_excel(a, b, false).then_with(|| a.cmp(b))
            }
            (Last(a, b), Last(c, d)) => (a, b).cmp(&(c, d)),
            (Numeric(..), _) | (Text(_), Last(..)) => std::cmp::Ordering::Less,
            _ => std::cmp::Ordering::Greater,
        }
    }
}

impl PartialOrd for SortBucketKey {
    fn partial_cmp(&self, other: &Self) -> Option<std::cmp::Ordering> {
        Some(self.cmp(other))
    }
}

/// The items of a field without groups as a PivotTable lists them: places in
/// `shared_items`.
pub(crate) fn pivot_item_order(
    spec: &PivotFieldSpec,
    shared: &[PivotCacheValue],
    date_1904: bool,
) -> Vec<usize> {
    let mut all: Vec<(usize, SortBucketKey, usize)> = shared
        .iter()
        .enumerate()
        .map(|(i, v)| {
            let (label, key) = eval_field_item(v, &AxisLevelKind::Raw, date_1904);
            let at = spec.item_order.iter().position(|o| *o == label);
            let at = at.filter(|_| spec.sort_order.is_none());
            (at.unwrap_or(usize::MAX), key, i)
        })
        .collect();
    all.sort();
    if spec.sort_order == Some(SortOrder::Descending) {
        all.reverse();
    }
    all.into_iter().map(|(_, _, i)| i).collect()
}

fn eval_field_item(
    val: &PivotCacheValue,
    kind: &AxisLevelKind,
    date_1904: bool,
) -> (String, SortBucketKey) {
    match kind {
        AxisLevelKind::Raw => {
            let disp = val.display_string(date_1904);
            let sort = match val {
                PivotCacheValue::Number(n) | PivotCacheValue::DateTime(n) => {
                    let bits = if *n == 0.0 { 0.0f64 } else { *n }.to_bits();
                    // Numbers below zero count backwards.
                    let bits = if *n < 0.0 { !bits } else { bits | 1 << 63 };
                    SortBucketKey::Numeric(0, bits)
                }
                PivotCacheValue::Missing => SortBucketKey::Last(3, String::new()),
                PivotCacheValue::String(s) if s.is_empty() => SortBucketKey::Last(3, String::new()),
                PivotCacheValue::Boolean(b) => SortBucketKey::Last(u8::from(*b), String::new()),
                PivotCacheValue::Error(_) => SortBucketKey::Last(2, disp.clone()),
                _ => SortBucketKey::Text(disp.clone()),
            };
            (disp, sort)
        }
        AxisLevelKind::Date(dk, start_ser, end_ser) => {
            let Some(serial) = val.as_date_serial(date_1904) else {
                let d = val.display_string(date_1904);
                return (d.clone(), SortBucketKey::Text(d.to_ascii_lowercase()));
            };
            if let Some(s) = start_ser {
                if serial < *s {
                    let lbl = serial_to_date(s.floor() as i64, date_1904).map_or_else(
                        |_| format!("<{s}"),
                        |(y, m, d)| format!("<{y:04}-{m:02}-{d:02}"),
                    );
                    return (lbl, SortBucketKey::Numeric(-1, 0));
                }
            }
            if let Some(e) = end_ser {
                if serial > *e {
                    let lbl = serial_to_date(e.floor() as i64, date_1904).map_or_else(
                        |_| format!(">{e}"),
                        |(y, m, d)| format!(">{y:04}-{m:02}-{d:02}"),
                    );
                    return (lbl, SortBucketKey::Numeric(1_000_000_000, 0));
                }
            }
            let Ok((y, m, d)) = serial_to_date(serial.floor() as i64, date_1904) else {
                let txt = val.display_string(date_1904);
                return (txt.clone(), SortBucketKey::Text(txt.to_ascii_lowercase()));
            };
            match dk {
                PivotDateGroupingKind::Year => (y.to_string(), SortBucketKey::Numeric(y as i64, 0)),
                PivotDateGroupingKind::Quarter => {
                    let q = ((m - 1) / 3) + 1;
                    (format!("Qtr{q}"), SortBucketKey::Numeric(q as i64, 0))
                }
                PivotDateGroupingKind::Month => {
                    let name = MONTH_ABBR[(m as usize).saturating_sub(1).min(11)];
                    (name.to_string(), SortBucketKey::Numeric(m as i64, 0))
                }
                PivotDateGroupingKind::Day => {
                    let lbl = format!("{y:04}-{m:02}-{d:02}");
                    let ord = (y as i64) * 10_000 + (m as i64) * 100 + (d as i64);
                    (lbl, SortBucketKey::Numeric(ord, 0))
                }
            }
        }
        AxisLevelKind::Numeric { start, end, by } => {
            let Some(v) = val.as_f64() else {
                let d = val.display_string(date_1904);
                return (d.clone(), SortBucketKey::Text(d.to_ascii_lowercase()));
            };
            if v < *start {
                return (
                    format!("<{}", format_general_number(*start)),
                    SortBucketKey::Numeric(-1, 0),
                );
            }
            if v > *end {
                return (
                    format!(">{}", format_general_number(*end)),
                    SortBucketKey::Numeric(1_000_000_000, 0),
                );
            }
            let n_bins = ((*end - *start) / *by).ceil().max(1.0) as usize;
            let idx = (((v - *start) / *by).floor().max(0.0) as usize).min(n_bins - 1);
            let label = format_numeric_group_item_label(*start, *end, *by, idx, n_bins);
            (label, SortBucketKey::Numeric(idx as i64, 0))
        }
    }
}

pub(crate) fn format_numeric_group_item_label(
    start: f64,
    end: f64,
    by: f64,
    idx: usize,
    n_bins: usize,
) -> String {
    let lo = start + (idx as f64) * by;
    let hi_raw = (start + ((idx + 1) as f64) * by).min(end);
    let all_ints = start.fract() == 0.0 && end.fract() == 0.0 && by.fract() == 0.0;
    if all_ints && by == 1.0 {
        format_general_number(lo)
    } else if all_ints {
        let hi = if idx + 1 < n_bins { hi_raw - 1.0 } else { end };
        format!(
            "{}-{}",
            format_general_number(lo),
            format_general_number(hi)
        )
    } else {
        format!(
            "{}-{}",
            format_general_number(lo),
            format_general_number(hi_raw)
        )
    }
}

pub(crate) fn resolve_numeric_bounds(
    cache: &PivotCache,
    field_idx: usize,
    start: Option<f64>,
    end: Option<f64>,
) -> (f64, f64) {
    let mut mn = f64::INFINITY;
    let mut mx = f64::NEG_INFINITY;
    for rec in &cache.records {
        if let Some(v) = rec.get(field_idx).and_then(PivotCacheValue::as_f64) {
            mn = mn.min(v);
            mx = mx.max(v);
        }
    }
    if !mn.is_finite() {
        if let Some(cf) = cache.fields.get(field_idx) {
            for v in &cf.shared_items {
                if let Some(n) = v.as_f64() {
                    mn = mn.min(n);
                    mx = mx.max(n);
                }
            }
        }
    }
    if !mn.is_finite() {
        mn = 0.0;
        mx = 0.0;
    }
    let s = start.unwrap_or(mn);
    let e = end.unwrap_or(mx).max(s);
    (s, e)
}

pub(crate) fn resolve_date_bounds(
    cache: &PivotCache,
    field_idx: usize,
    start_serial: Option<f64>,
    end_serial: Option<f64>,
    date_1904: bool,
) -> (f64, f64) {
    let mut mn = f64::INFINITY;
    let mut mx = f64::NEG_INFINITY;
    for rec in &cache.records {
        if let Some(v) = rec.get(field_idx).and_then(|v| v.as_date_serial(date_1904)) {
            mn = mn.min(v);
            mx = mx.max(v);
        }
    }
    if !mn.is_finite() {
        if let Some(cf) = cache.fields.get(field_idx) {
            for v in &cf.shared_items {
                if let Some(s) = v.as_date_serial(date_1904) {
                    mn = mn.min(s);
                    mx = mx.max(s);
                }
            }
        }
    }
    if !mn.is_finite() {
        mn = 0.0;
        mx = 0.0;
    }
    let s = start_serial.unwrap_or(mn);
    let e = end_serial.unwrap_or(mx).max(s);
    (s, e)
}

pub(crate) fn compute_numeric_group_items(
    cache: &PivotCache,
    field_idx: usize,
    start: Option<f64>,
    end: Option<f64>,
    by: f64,
) -> (f64, f64, Vec<String>) {
    let (s, e) = resolve_numeric_bounds(cache, field_idx, start, end);
    let step = if by.is_finite() && by > 0.0 { by } else { 1.0 };
    let n_bins = (((e - s) / step).ceil().max(1.0) as usize).min(10_000);
    let mut items = Vec::with_capacity(n_bins + 2);
    items.push(format!("<{}", format_general_number(s)));
    for idx in 0..n_bins {
        items.push(format_numeric_group_item_label(s, e, step, idx, n_bins));
    }
    items.push(format!(">{}", format_general_number(e)));
    (s, e, items)
}

pub(crate) fn compute_date_group_items(
    cache: &PivotCache,
    field_idx: usize,
    kind: PivotDateGroupingKind,
    start_serial: Option<f64>,
    end_serial: Option<f64>,
    date_1904: bool,
) -> (f64, f64, Vec<String>) {
    let (s, e) = resolve_date_bounds(cache, field_idx, start_serial, end_serial, date_1904);
    let fmt_bound = |prefix: char, ser: f64| -> String {
        serial_to_date(ser.floor() as i64, date_1904).map_or_else(
            |_| format!("{prefix}{ser}"),
            |(y, m, d)| format!("{prefix}{y:04}-{m:02}-{d:02}"),
        )
    };
    let mut items = Vec::new();
    items.push(fmt_bound('<', s));
    match kind {
        PivotDateGroupingKind::Year => {
            let y0 = serial_to_date(s.floor() as i64, date_1904).map_or(1900, |(y, _, _)| y);
            let y1 = serial_to_date(e.floor() as i64, date_1904)
                .map_or(y0, |(y, _, _)| y)
                .max(y0);
            for y in y0..=(y1.min(y0 + 1000)) {
                items.push(y.to_string());
            }
        }
        PivotDateGroupingKind::Quarter => {
            for q in 1..=4 {
                items.push(format!("Qtr{q}"));
            }
        }
        PivotDateGroupingKind::Month => {
            for name in MONTH_ABBR {
                items.push((*name).to_string());
            }
        }
        PivotDateGroupingKind::Day => {
            let s_day = s.floor() as i64;
            let e_day = (e.floor() as i64).max(s_day);
            if e_day - s_day <= 2000 {
                for d_ser in s_day..=e_day {
                    if let Ok((y, m, d)) = serial_to_date(d_ser, date_1904) {
                        items.push(format!("{y:04}-{m:02}-{d:02}"));
                    }
                }
            } else {
                let mut uniq = std::collections::BTreeSet::new();
                for rec in &cache.records {
                    if let Some(ser) = rec.get(field_idx).and_then(|v| v.as_date_serial(date_1904))
                    {
                        if ser >= s && ser <= e {
                            if let Ok((y, m, d)) = serial_to_date(ser.floor() as i64, date_1904) {
                                uniq.insert((y, m, d));
                            }
                        }
                    }
                }
                for (y, m, d) in uniq {
                    items.push(format!("{y:04}-{m:02}-{d:02}"));
                }
            }
        }
    }
    items.push(fmt_bound('>', e));
    (s, e, items)
}

fn build_axis_levels(
    date_1904: bool,
    cache: &PivotCache,
    pt: &PivotTable,
    orientation: PivotFieldOrientation,
) -> Result<Vec<AxisLevel>, GridError> {
    let mut specs: Vec<(usize, &PivotFieldSpec)> = pt
        .fields
        .iter()
        .enumerate()
        .filter(|(_, f)| f.orientation == orientation)
        .collect();
    specs.sort_by_key(|(orig_idx, f)| (f.position, *orig_idx));

    let mut out = Vec::new();
    for (_, fspec) in specs {
        let f_idx = cache.field_index(&fspec.name).ok_or_else(|| {
            GridError::InvalidPivotTable(format!(
                "field '{}' not found in pivot cache {}",
                fspec.name, cache.id
            ))
        })?;
        if !cache.fields[f_idx].database_field {
            return Err(GridError::InvalidPivotTable(format!(
                "calculated field '{}' cannot be placed on a row, column, or page axis",
                cache.fields[f_idx].name
            )));
        }
        let eff_grouping = fspec
            .grouping
            .as_ref()
            .or_else(|| cache.fields[f_idx].grouping.as_ref());

        let (mut faces, mut date_format) = (HashMap::new(), None);
        if eff_grouping.is_none() {
            for v in &cache.fields[f_idx].shared_items {
                faces
                    .entry(v.display_string(date_1904))
                    .or_insert_with(|| v.clone());
            }
            date_format = fspec
                .num_format
                .clone()
                .or_else(|| cache.fields[f_idx].num_format.clone())
                .filter(|f| is_date_num_format(f));
        }

        match eff_grouping {
            None => {
                let header = fspec
                    .custom_name
                    .clone()
                    .unwrap_or_else(|| cache.fields[f_idx].name.clone());
                let mut aliases = vec![cache.fields[f_idx].name.clone()];
                if let Some(ref cn) = fspec.custom_name {
                    aliases.push(cn.clone());
                }
                out.push(AxisLevel {
                    key: cache.fields[f_idx].name.clone(),
                    spec_name: fspec.name.clone(),
                    header,
                    aliases,
                    cache_field_idx: f_idx,
                    level_kind: AxisLevelKind::Raw,
                    show_subtotals: fspec.show_subtotals,
                    subtotals_below: fspec.subtotals_below,
                    sort_order: fspec.sort_order,
                    sort_by_data_field: fspec.sort_by_data_field.clone(),
                    hidden_items: fspec.hidden_items.clone(),
                    selected_items: fspec.selected_items.clone(),
                    repeat_labels: fspec.repeat_labels,
                    collapsed_items: fspec.collapsed_items.clone(),
                    insert_blank_line: fspec.insert_blank_line,
                    filters: fspec.filters.clone(),
                    item_order: fspec.item_order.clone(),
                    allow_calc_items: true,
                    faces: faces.clone(),
                    date_format: date_format.clone(),
                });
            }
            Some(PivotGroupingSpec::Numeric { start, end, by }) => {
                let (s, e) = resolve_numeric_bounds(cache, f_idx, *start, *end);
                let header = fspec
                    .custom_name
                    .clone()
                    .unwrap_or_else(|| cache.fields[f_idx].name.clone());
                let mut aliases = vec![cache.fields[f_idx].name.clone()];
                if let Some(ref cn) = fspec.custom_name {
                    aliases.push(cn.clone());
                }
                out.push(AxisLevel {
                    key: cache.fields[f_idx].name.clone(),
                    spec_name: fspec.name.clone(),
                    header,
                    aliases,
                    cache_field_idx: f_idx,
                    level_kind: AxisLevelKind::Numeric {
                        start: s,
                        end: e,
                        by: *by,
                    },
                    show_subtotals: fspec.show_subtotals,
                    subtotals_below: fspec.subtotals_below,
                    sort_order: fspec.sort_order,
                    sort_by_data_field: fspec.sort_by_data_field.clone(),
                    hidden_items: fspec.hidden_items.clone(),
                    selected_items: fspec.selected_items.clone(),
                    repeat_labels: fspec.repeat_labels,
                    collapsed_items: fspec.collapsed_items.clone(),
                    insert_blank_line: fspec.insert_blank_line,
                    filters: fspec.filters.clone(),
                    item_order: fspec.item_order.clone(),
                    allow_calc_items: false,
                    faces: HashMap::new(),
                    date_format: None,
                });
            }
            Some(PivotGroupingSpec::Date {
                levels,
                start_serial,
                end_serial,
            }) => {
                let base_name = &cache.fields[f_idx].name;
                let single = levels.len() == 1;
                for (li, &dk) in levels.iter().enumerate() {
                    let is_last = li + 1 == levels.len();
                    let header = if single {
                        fspec
                            .custom_name
                            .clone()
                            .unwrap_or_else(|| base_name.clone())
                    } else if is_last {
                        base_name.clone()
                    } else {
                        dk.level_plural_alias().to_string()
                    };
                    let mut aliases = vec![
                        format!("{base_name}:{}", dk.as_str()),
                        format!("{base_name} ({})", dk.level_singular_alias()),
                        format!("{} ({base_name})", dk.level_plural_alias()),
                        dk.level_plural_alias().to_string(),
                        dk.level_singular_alias().to_string(),
                    ];
                    if single || is_last {
                        aliases.push(base_name.clone());
                    }
                    out.push(AxisLevel {
                        key: format!("{base_name}::{}", dk.as_str()),
                        spec_name: fspec.name.clone(),
                        header,
                        aliases,
                        cache_field_idx: f_idx,
                        level_kind: AxisLevelKind::Date(dk, *start_serial, *end_serial),
                        show_subtotals: fspec.show_subtotals,
                        subtotals_below: fspec.subtotals_below,
                        sort_order: fspec.sort_order,
                        sort_by_data_field: fspec.sort_by_data_field.clone(),
                        hidden_items: if is_last {
                            fspec.hidden_items.clone()
                        } else {
                            HashSet::new()
                        },
                        selected_items: if is_last {
                            fspec.selected_items.clone()
                        } else {
                            None
                        },
                        repeat_labels: fspec.repeat_labels,
                        collapsed_items: fspec.collapsed_items.clone(),
                        insert_blank_line: is_last && fspec.insert_blank_line,
                        filters: if is_last {
                            fspec.filters.clone()
                        } else {
                            Vec::new()
                        },
                        allow_calc_items: is_last,
                        item_order: Vec::new(),
                        faces: HashMap::new(),
                        date_format: None,
                    });
                }
            }
        }
    }
    Ok(out)
}

// ============================================================================
// Calculated Field Evaluation & Aggregations
// ============================================================================

struct CalcFieldEvalCtx<'a> {
    wb: &'a Workbook,
    sheet_idx: usize,
    calc_map: &'a HashMap<String, String>,
    base_sums: &'a HashMap<String, f64>,
    allow_ref_and_bracket: bool,
    memo: HashMap<String, CellValue>,
    active_stack: HashSet<String>,
}

impl<'a> CalcFieldEvalCtx<'a> {
    fn resolve_field_value(&mut self, name: &str) -> Result<CellValue, ExcelError> {
        let key = name.to_ascii_lowercase();
        if let Some(&v) = self.base_sums.get(&key) {
            return Ok(CellValue::Number(v));
        }
        if self.calc_map.contains_key(&key) {
            return Ok(self.eval_group(&key));
        }
        Err(ExcelError::Name)
    }

    fn eval_group(&mut self, target_name: &str) -> CellValue {
        let key = target_name.to_ascii_lowercase();
        if let Some(&cached) = self.base_sums.get(&key) {
            return CellValue::Number(cached);
        }
        if let Some(cv) = self.memo.get(&key) {
            return cv.clone();
        }
        if !self.active_stack.insert(key.clone()) {
            return CellValue::Error(ExcelError::Ref);
        }
        let Some(formula_str) = self.calc_map.get(&key).cloned() else {
            self.active_stack.remove(&key);
            return CellValue::Error(ExcelError::Name);
        };

        let res = match preprocess_calc_field_formula(&formula_str, self) {
            Ok((rewritten, sym_vals)) => match parse_formula(&rewritten) {
                Ok(ast) => {
                    let mut ctx =
                        EvalContext::new(self.wb, self.sheet_idx, CellCoord { row: 0, col: 0 });
                    for (sym, cv) in sym_vals {
                        ctx.locals.insert(sym, EvalValue::Scalar(cv));
                    }
                    match eval_expr(&ast, &ctx) {
                        EvalValue::Scalar(cv) => cv,
                        _ => CellValue::Error(ExcelError::Value),
                    }
                }
                Err(_) => CellValue::Error(ExcelError::Value),
            },
            Err(e) => CellValue::Error(e),
        };
        self.active_stack.remove(&key);
        self.memo.insert(key, res.clone());
        res
    }
}

fn preprocess_calc_field_formula(
    raw: &str,
    eval_ctx: &mut CalcFieldEvalCtx<'_>,
) -> Result<(String, HashMap<String, CellValue>), ExcelError> {
    let trimmed = raw.trim().strip_prefix('=').unwrap_or(raw.trim());
    let tokens = tokenize(trimmed).map_err(|_| ExcelError::Name)?;
    let mut out = String::with_capacity(trimmed.len() + 16);
    let mut locals: HashMap<String, CellValue> = HashMap::new();
    let mut next_sym_idx = 0usize;

    let mut i = 0usize;
    while i < tokens.len() {
        let tok = &tokens[i];
        match &tok.kind {
            TokenKind::QuotedIdent(q) => {
                // Worksheet sheet prefixes like `'Sheet1'!A1` are forbidden inside calculated fields.
                let mut j = i + 1;
                while j < tokens.len() && matches!(tokens[j].kind, TokenKind::Whitespace) {
                    j += 1;
                }
                if tokens
                    .get(j)
                    .is_some_and(|t| matches!(t.kind, TokenKind::Bang))
                {
                    return Err(ExcelError::Name);
                }
                if eval_ctx.allow_ref_and_bracket {
                    if let Some(TokenKind::BracketGroup(inner)) = tokens.get(j).map(|t| &t.kind) {
                        let val = eval_ctx.resolve_field_value(inner.trim())?;
                        let sym = format!("__pcf_{next_sym_idx}");
                        next_sym_idx += 1;
                        locals.insert(sym.clone(), val);
                        out.push_str(&sym);
                        i = j + 1;
                        continue;
                    }
                }
                let val = eval_ctx.resolve_field_value(q)?;
                let sym = format!("__pcf_{next_sym_idx}");
                next_sym_idx += 1;
                locals.insert(sym.clone(), val);
                out.push_str(&sym);
            }
            TokenKind::Ident(ident) => {
                let mut j = i + 1;
                while j < tokens.len() && matches!(tokens[j].kind, TokenKind::Whitespace) {
                    j += 1;
                }
                let next_kind = tokens.get(j).map(|t| &t.kind);
                if matches!(next_kind, Some(TokenKind::LParen)) {
                    out.push_str(ident);
                } else if matches!(next_kind, Some(TokenKind::Bang)) {
                    return Err(ExcelError::Name);
                } else if eval_ctx.allow_ref_and_bracket
                    && matches!(next_kind, Some(TokenKind::BracketGroup(_)))
                {
                    if let Some(TokenKind::BracketGroup(inner)) = next_kind {
                        let val = eval_ctx.resolve_field_value(inner.trim())?;
                        let sym = format!("__pcf_{next_sym_idx}");
                        next_sym_idx += 1;
                        locals.insert(sym.clone(), val);
                        out.push_str(&sym);
                        i = j + 1;
                        continue;
                    }
                } else if let Ok(val) = eval_ctx.resolve_field_value(ident) {
                    let sym = format!("__pcf_{next_sym_idx}");
                    next_sym_idx += 1;
                    locals.insert(sym.clone(), val);
                    out.push_str(&sym);
                } else if ident.eq_ignore_ascii_case("TRUE") || ident.eq_ignore_ascii_case("FALSE")
                {
                    out.push_str(ident);
                } else {
                    return Err(ExcelError::Name);
                }
            }
            TokenKind::BracketGroup(inner) => {
                if eval_ctx.allow_ref_and_bracket {
                    let val = eval_ctx.resolve_field_value(inner.trim())?;
                    let sym = format!("__pcf_{next_sym_idx}");
                    next_sym_idx += 1;
                    locals.insert(sym.clone(), val);
                    out.push_str(&sym);
                } else {
                    return Err(ExcelError::Name);
                }
            }
            TokenKind::RefIdent(r) => {
                if eval_ctx.allow_ref_and_bracket {
                    let val = eval_ctx.resolve_field_value(r.trim())?;
                    let sym = format!("__pcf_{next_sym_idx}");
                    next_sym_idx += 1;
                    locals.insert(sym.clone(), val);
                    out.push_str(&sym);
                } else {
                    return Err(ExcelError::Name);
                }
            }
            TokenKind::Bang => {
                return Err(ExcelError::Name);
            }
            _ => {
                out.push_str(&trimmed[tok.span.start..tok.span.end]);
            }
        }
        i += 1;
    }

    Ok((out, locals))
}

fn split_model_field_name(base_table: &str, field_name: &str) -> (String, String) {
    let s = field_name.trim();
    if let Some(open) = s.find('[') {
        if s.ends_with(']') && open > 0 {
            let tbl = s[..open].trim().trim_matches('\'').to_string();
            let col = s[open + 1..s.len() - 1].trim().to_string();
            if !tbl.is_empty() && !col.is_empty() {
                return (tbl, col);
            }
        }
    }
    (base_table.to_string(), s.to_string())
}

fn resolve_level_model_values(
    cache: &PivotCache,
    field_idx: usize,
    kind: &AxisLevelKind,
    target_label: &str,
    date_1904: bool,
) -> Vec<super::data_model::DataModelValue> {
    use super::data_model::DataModelValue;
    if matches!(kind, AxisLevelKind::Raw) {
        return vec![DataModelValue::from_pivot_label(target_label)];
    }
    let mut seen = HashSet::new();
    let mut vals = Vec::new();
    for pv in &cache.fields[field_idx].shared_items {
        let (grp_lbl, _) = eval_field_item(pv, kind, date_1904);
        if grp_lbl.eq_ignore_ascii_case(target_label) {
            let (raw_lbl, _) = eval_field_item(pv, &AxisLevelKind::Raw, date_1904);
            let mv = DataModelValue::from_pivot_label(&raw_lbl);
            if seen.insert(mv.canonical_key()) {
                vals.push(mv);
            }
        }
    }
    vals
}

type DaxAxisFilterSet = (
    Vec<(String, String, Vec<super::data_model::DataModelValue>)>,
    Vec<(String, String)>,
);

#[allow(clippy::too_many_arguments)]
fn build_dax_axis_filters(
    base_table: &str,
    cache: &PivotCache,
    row_axis: (&[AxisLevel], &[String]),
    col_axis: (&[AxisLevel], &[String]),
    hidden_field_filters: &[(usize, AxisLevelKind, &PivotFieldSpec)],
    slicer_filters: &[(usize, &PivotSlicer)],
    timeline_filters: &[(usize, &PivotTimeline)],
    extra_axis_allowed: &[(usize, AxisLevelKind, HashSet<String>)],
    date_1904: bool,
) -> DaxAxisFilterSet {
    use super::data_model::DataModelValue;
    let (row_levels, row_path) = row_axis;
    let (col_levels, col_path) = col_axis;
    let mut col_order: Vec<(String, String)> = Vec::new();
    let mut col_map: HashMap<(String, String), Vec<DataModelValue>> = HashMap::new();
    let mut push_constraint = |t: String, c: String, vals: Vec<DataModelValue>| {
        let key = (t.to_ascii_lowercase(), c.to_ascii_lowercase());
        if let Some(prev) = col_map.get_mut(&key) {
            let keep: HashSet<String> = vals.iter().map(|v| v.canonical_key()).collect();
            prev.retain(|v| keep.contains(&v.canonical_key()));
        } else {
            col_order.push((t, c));
            col_map.insert(key, vals);
        }
    };
    let mut scope_cols = Vec::new();
    for (lvl, lbl) in row_levels.iter().zip(row_path.iter()) {
        let (t, c) = split_model_field_name(base_table, &cache.fields[lvl.cache_field_idx].name);
        scope_cols.push((t.clone(), c.clone()));
        let vals =
            resolve_level_model_values(cache, lvl.cache_field_idx, &lvl.level_kind, lbl, date_1904);
        push_constraint(t, c, vals);
    }
    for (lvl, lbl) in col_levels.iter().zip(col_path.iter()) {
        let (t, c) = split_model_field_name(base_table, &cache.fields[lvl.cache_field_idx].name);
        scope_cols.push((t.clone(), c.clone()));
        let vals =
            resolve_level_model_values(cache, lvl.cache_field_idx, &lvl.level_kind, lbl, date_1904);
        push_constraint(t, c, vals);
    }
    for (fi, kind, fspec) in hidden_field_filters {
        let fname = &cache.fields[*fi].name;
        let mut seen = HashSet::new();
        let allowed: Vec<DataModelValue> = cache.fields[*fi]
            .shared_items
            .iter()
            .filter_map(|pv| {
                let (lbl, _) = eval_field_item(pv, kind, date_1904);
                if !fspec.allows_item(&lbl) {
                    return None;
                }
                if !fspec
                    .filters
                    .iter()
                    .filter(|flt| flt.filter_type.is_label_filter())
                    .all(|flt| flt.matches_label(&lbl))
                {
                    return None;
                }
                let (raw_lbl, _) = eval_field_item(pv, &AxisLevelKind::Raw, date_1904);
                let mv = DataModelValue::from_pivot_label(&raw_lbl);
                seen.insert(mv.canonical_key()).then_some(mv)
            })
            .collect();
        let (t, c) = split_model_field_name(base_table, fname);
        push_constraint(t, c, allowed);
    }
    for (fi, kind, kept_labels) in extra_axis_allowed {
        let fname = &cache.fields[*fi].name;
        let mut seen = HashSet::new();
        let allowed: Vec<DataModelValue> = cache.fields[*fi]
            .shared_items
            .iter()
            .filter_map(|pv| {
                let (lbl, _) = eval_field_item(pv, kind, date_1904);
                if !kept_labels.contains(&lbl.to_ascii_lowercase()) {
                    return None;
                }
                let (raw_lbl, _) = eval_field_item(pv, &AxisLevelKind::Raw, date_1904);
                let mv = DataModelValue::from_pivot_label(&raw_lbl);
                seen.insert(mv.canonical_key()).then_some(mv)
            })
            .collect();
        let (t, c) = split_model_field_name(base_table, fname);
        push_constraint(t, c, allowed);
    }
    for (fi, sl) in slicer_filters {
        let mut seen = HashSet::new();
        let allowed: Vec<DataModelValue> = cache.fields[*fi]
            .shared_items
            .iter()
            .filter_map(|pv| {
                let (lbl, _) = eval_field_item(pv, &AxisLevelKind::Raw, date_1904);
                if !sl.allows_item(&lbl) {
                    return None;
                }
                let mv = DataModelValue::from_pivot_label(&lbl);
                seen.insert(mv.canonical_key()).then_some(mv)
            })
            .collect();
        let (t, c) = split_model_field_name(base_table, &cache.fields[*fi].name);
        push_constraint(t, c, allowed);
    }
    for (fi, tl) in timeline_filters {
        let mut seen = HashSet::new();
        let allowed: Vec<DataModelValue> = cache.fields[*fi]
            .shared_items
            .iter()
            .filter_map(|pv| {
                if !tl.allows_ymd(parse_pivot_item_date_ymd(pv, date_1904)) {
                    return None;
                }
                let (raw_lbl, _) = eval_field_item(pv, &AxisLevelKind::Raw, date_1904);
                let mv = DataModelValue::from_pivot_label(&raw_lbl);
                seen.insert(mv.canonical_key()).then_some(mv)
            })
            .collect();
        let (t, c) = split_model_field_name(base_table, &cache.fields[*fi].name);
        push_constraint(t, c, allowed);
    }
    let out = col_order
        .into_iter()
        .map(|(t, c)| {
            let vals = col_map
                .remove(&(t.to_ascii_lowercase(), c.to_ascii_lowercase()))
                .unwrap_or_default();
            (t, c, vals)
        })
        .collect();
    (out, scope_cols)
}

fn evaluate_dax_measure_for_cell(
    wb: &Workbook,
    measure_name: &str,
    filters: &[(String, String, Vec<super::data_model::DataModelValue>)],
    scope_cols: &[(String, String)],
) -> CellValue {
    match wb
        .data_model()
        .evaluate_measure_with_scope(measure_name, filters, scope_cols)
    {
        Ok(v) => v.to_cell_value(),
        Err(_) => CellValue::Error(ExcelError::Value),
    }
}

fn aggregate_records(
    wb: &Workbook,
    sheet_idx: usize,
    cache: &PivotCache,
    rec_indices: &[usize],
    df: &PivotDataField,
    calc_map: &HashMap<String, String>,
) -> CellValue {
    if rec_indices.is_empty() {
        return CellValue::Empty;
    }

    let df_key = df.field_name.to_ascii_lowercase();
    if calc_map.contains_key(&df_key) {
        let mut base_sums: HashMap<String, f64> = HashMap::new();
        for (fi, cf) in cache.fields.iter().enumerate() {
            if !cf.database_field {
                continue;
            }
            let mut sum = 0.0;
            for &ri in rec_indices {
                if let Some(v) = cache.records[ri].get(fi).and_then(PivotCacheValue::as_f64) {
                    sum += v;
                }
            }
            base_sums.insert(cf.name.to_ascii_lowercase(), sum);
        }
        let mut ctx = CalcFieldEvalCtx {
            wb,
            sheet_idx,
            calc_map,
            base_sums: &base_sums,
            allow_ref_and_bracket: false,
            memo: HashMap::new(),
            active_stack: HashSet::new(),
        };
        return ctx.eval_group(&df_key);
    }

    let Some(f_idx) = cache.field_index(&df.field_name) else {
        return CellValue::Error(ExcelError::Ref);
    };

    match df.function {
        ConsolidationFunction::Count => {
            let cnt = rec_indices
                .iter()
                .filter(|&&ri| {
                    cache.records[ri]
                        .get(f_idx)
                        .is_some_and(|v| !matches!(v, PivotCacheValue::Missing))
                })
                .count();
            // Items without anything to count stay empty.
            if cnt == 0 {
                CellValue::Empty
            } else {
                CellValue::Number(cnt as f64)
            }
        }
        ConsolidationFunction::CountNums => {
            let cnt = rec_indices
                .iter()
                .filter(|&&ri| {
                    cache.records[ri]
                        .get(f_idx)
                        .and_then(PivotCacheValue::as_f64)
                        .is_some()
                })
                .count();
            CellValue::Number(cnt as f64)
        }
        ConsolidationFunction::DistinctCount => {
            let mut set = HashSet::new();
            for &ri in rec_indices {
                if let Some(v) = cache.records[ri].get(f_idx) {
                    if !matches!(v, PivotCacheValue::Missing) {
                        set.insert(v.canonical_eq_key());
                    }
                }
            }
            CellValue::Number(set.len() as f64)
        }
        _ => {
            let nums: Vec<f64> = rec_indices
                .iter()
                .filter_map(|&ri| {
                    cache.records[ri]
                        .get(f_idx)
                        .and_then(PivotCacheValue::as_f64)
                })
                .collect();
            if nums.is_empty() {
                return CellValue::Empty;
            }
            match df.function {
                ConsolidationFunction::Sum => CellValue::Number(nums.iter().sum()),
                ConsolidationFunction::Average => {
                    CellValue::Number(nums.iter().sum::<f64>() / nums.len() as f64)
                }
                ConsolidationFunction::Max => {
                    let m = nums.iter().copied().fold(f64::NEG_INFINITY, f64::max);
                    CellValue::Number(m)
                }
                ConsolidationFunction::Min => {
                    let m = nums.iter().copied().fold(f64::INFINITY, f64::min);
                    CellValue::Number(m)
                }
                ConsolidationFunction::Product => {
                    let p: f64 = nums.iter().product();
                    if p.is_finite() {
                        CellValue::Number(p)
                    } else {
                        CellValue::Error(ExcelError::Num)
                    }
                }
                ConsolidationFunction::Median => match sample_median(&nums) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::StDev => match sample_stdev_var(&nums, true, true) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::StDevP => match sample_stdev_var(&nums, false, true) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::Var => match sample_stdev_var(&nums, true, false) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::VarP => match sample_stdev_var(&nums, false, false) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::Count
                | ConsolidationFunction::CountNums
                | ConsolidationFunction::DistinctCount => unreachable!(),
            }
        }
    }
}

/// Shared consolidation aggregator for `Consolidate`, `GROUPBY`, and `PIVOTBY`.
pub(crate) fn aggregate_consolidation_values(
    function: ConsolidationFunction,
    values: &[CellValue],
) -> CellValue {
    match function {
        ConsolidationFunction::Count => {
            let cnt = values
                .iter()
                .filter(|v| !matches!(v, CellValue::Empty))
                .count();
            CellValue::Number(cnt as f64)
        }
        ConsolidationFunction::CountNums => {
            let cnt = values
                .iter()
                .filter(|v| matches!(v, CellValue::Number(n) if n.is_finite()))
                .count();
            CellValue::Number(cnt as f64)
        }
        ConsolidationFunction::DistinctCount => {
            let mut set: HashSet<String> = HashSet::new();
            for v in values {
                match v {
                    CellValue::Empty => {}
                    CellValue::Number(n) => {
                        set.insert(format!("N:{}", if *n == 0.0 { 0.0 } else { *n }.to_bits()));
                    }
                    CellValue::Bool(b) => {
                        set.insert(format!("B:{b}"));
                    }
                    CellValue::Text(s) => {
                        set.insert(format!("T:{}", s.to_lowercase()));
                    }
                    CellValue::Error(e) => {
                        set.insert(format!("E:{}", e.as_str()));
                    }
                }
            }
            CellValue::Number(set.len() as f64)
        }
        _ => {
            for v in values {
                if let CellValue::Error(e) = v {
                    return CellValue::Error(*e);
                }
            }
            let nums: Vec<f64> = values
                .iter()
                .filter_map(|v| match v {
                    CellValue::Number(n) if n.is_finite() => Some(*n),
                    _ => None,
                })
                .collect();
            if nums.is_empty() {
                return CellValue::Empty;
            }
            match function {
                ConsolidationFunction::Sum => {
                    let s: f64 = nums.iter().sum();
                    if s.is_finite() {
                        CellValue::Number(if s == 0.0 { 0.0 } else { s })
                    } else {
                        CellValue::Error(ExcelError::Num)
                    }
                }
                ConsolidationFunction::Average => {
                    let avg = nums.iter().sum::<f64>() / nums.len() as f64;
                    if avg.is_finite() {
                        CellValue::Number(if avg == 0.0 { 0.0 } else { avg })
                    } else {
                        CellValue::Error(ExcelError::Num)
                    }
                }
                ConsolidationFunction::Max => {
                    let m = nums.iter().copied().fold(f64::NEG_INFINITY, f64::max);
                    CellValue::Number(if m == 0.0 { 0.0 } else { m })
                }
                ConsolidationFunction::Min => {
                    let m = nums.iter().copied().fold(f64::INFINITY, f64::min);
                    CellValue::Number(if m == 0.0 { 0.0 } else { m })
                }
                ConsolidationFunction::Product => {
                    let p: f64 = nums.iter().product();
                    if p.is_finite() {
                        CellValue::Number(if p == 0.0 { 0.0 } else { p })
                    } else {
                        CellValue::Error(ExcelError::Num)
                    }
                }
                ConsolidationFunction::Median => match sample_median(&nums) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::StDev => match sample_stdev_var(&nums, true, true) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::StDevP => match sample_stdev_var(&nums, false, true) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::Var => match sample_stdev_var(&nums, true, false) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::VarP => match sample_stdev_var(&nums, false, false) {
                    Ok(v) => CellValue::Number(v),
                    Err(e) => CellValue::Error(e),
                },
                ConsolidationFunction::Count
                | ConsolidationFunction::CountNums
                | ConsolidationFunction::DistinctCount => unreachable!(),
            }
        }
    }
}

// ============================================================================
// Hierarchy Builder & Show Values As Engine
// ============================================================================

#[derive(Debug, Clone)]
struct AxisEntry {
    /// Path of `(label, sort_key)` for this row/col entry.
    /// Length `== levels.len()` for leaf entries; `< levels.len()` for subtotal; `0` for grand total.
    path: Vec<String>,
    is_subtotal: bool,
    is_grand_total: bool,
    is_parent_header: bool,
    is_blank_separator: bool,
    expand_level: Option<usize>,
    collapsed_parent: bool,
    indent: u8,
    calc_item: Option<(usize, String)>,
    /// Record indices belonging to this entry (filtered by cache + page/slicer filters).
    record_indices: Vec<usize>,
}

impl AxisEntry {
    /// A heading or a gap, that has no numbers beside it.
    fn holds_no_value(&self) -> bool {
        self.is_blank_separator
            || (self.is_parent_header
                && !self.is_subtotal
                && !self.collapsed_parent
                && self.calc_item.is_none())
    }
}

type AxisSortEval<'a> = &'a dyn Fn(&[usize], &[AxisLevel], &[String], bool, &str) -> f64;

type AxisItemGroup = (
    String,
    SortBucketKey,
    Vec<(usize, Vec<(String, SortBucketKey)>)>,
);

#[allow(clippy::too_many_arguments)]
fn apply_axis_level_filters(
    lvl: &AxisLevel,
    depth: usize,
    prefix: &[String],
    levels: &[AxisLevel],
    is_row_axis: bool,
    default_df_name: Option<&str>,
    raw_eval_for_sort: AxisSortEval<'_>,
    items: Vec<AxisItemGroup>,
) -> Vec<AxisItemGroup> {
    if lvl.filters.is_empty() {
        return items;
    }
    let mut kept: Vec<_> = items
        .into_iter()
        .filter(|(lbl, _, _)| lvl.filters.iter().all(|f| f.matches_label(lbl)))
        .collect();

    let needs_val = lvl.filters.iter().any(|f| !f.filter_type.is_label_filter());
    if !needs_val || kept.is_empty() {
        return kept;
    }

    for f in &lvl.filters {
        if f.filter_type.is_label_filter() {
            continue;
        }
        let target_df = f.data_field.as_deref().or(default_df_name).unwrap_or("");
        if target_df.is_empty() {
            continue;
        }
        let mut scores: Vec<(usize, f64)> = kept
            .iter()
            .enumerate()
            .map(|(idx, (lbl, _, sub_recs))| {
                let mut p = prefix.to_vec();
                p.push(lbl.clone());
                let rec_ids: Vec<usize> = sub_recs.iter().map(|(ri, _)| *ri).collect();
                let v = raw_eval_for_sort(&rec_ids, &levels[..=depth], &p, is_row_axis, target_df);
                (idx, v)
            })
            .collect();

        match f.filter_type {
            PivotFilterType::TopCount
            | PivotFilterType::BottomCount
            | PivotFilterType::TopPercent
            | PivotFilterType::BottomPercent => {
                let is_top = matches!(
                    f.filter_type,
                    PivotFilterType::TopCount | PivotFilterType::TopPercent
                );
                let is_pct = matches!(
                    f.filter_type,
                    PivotFilterType::TopPercent | PivotFilterType::BottomPercent
                );
                scores.sort_by(|a, b| {
                    if is_top {
                        b.1.total_cmp(&a.1)
                    } else {
                        a.1.total_cmp(&b.1)
                    }
                });
                let param = f.value1.trim().parse::<f64>().unwrap_or(10.0).max(0.0);
                let allow_idx: HashSet<usize> = if is_pct {
                    let total: f64 = scores.iter().map(|(_, v)| v.max(0.0)).sum();
                    let target = total * (param.min(100.0) / 100.0);
                    let mut acc = 0.0;
                    let mut set = HashSet::new();
                    for (idx, v) in &scores {
                        if param <= 0.0 {
                            break;
                        }
                        set.insert(*idx);
                        acc += v.max(0.0);
                        if acc >= target - 1e-9 {
                            break;
                        }
                    }
                    set
                } else {
                    let n = param.floor() as usize;
                    scores.iter().take(n).map(|(idx, _)| *idx).collect()
                };
                // Those as good as the last one stay too.
                let last = scores[..allow_idx.len()].last().map(|s| s.1);
                let allow_idx: HashSet<usize> = scores
                    .iter()
                    .filter(|s| allow_idx.contains(&s.0) || Some(s.1) == last)
                    .map(|s| s.0)
                    .collect();
                let mut filtered = Vec::new();
                for (idx, it) in kept.into_iter().enumerate() {
                    if allow_idx.contains(&idx) {
                        filtered.push(it);
                    }
                }
                kept = filtered;
            }
            _ => {
                let allow_idx: HashSet<usize> = scores
                    .iter()
                    .filter(|(_, v)| f.matches_value(*v))
                    .map(|(idx, _)| *idx)
                    .collect();
                let mut filtered = Vec::new();
                for (idx, it) in kept.into_iter().enumerate() {
                    if allow_idx.contains(&idx) {
                        filtered.push(it);
                    }
                }
                kept = filtered;
            }
        }
    }
    kept
}

/// The records of the items that the filters of an axis leave.
#[allow(clippy::too_many_arguments)]
fn records_left(
    levels: &[AxisLevel],
    depth: usize,
    prefix: &[String],
    records: Vec<(usize, Vec<(String, SortBucketKey)>)>,
    is_row_axis: bool,
    default_df_name: Option<&str>,
    eval: AxisSortEval<'_>,
    left: &mut HashSet<usize>,
) {
    let Some(lvl) = levels.get(depth) else {
        left.extend(records.into_iter().map(|r| r.0));
        return;
    };
    let mut groups: BTreeMap<String, AxisItemGroup> = BTreeMap::new();
    for r in records {
        let (label, key) = r.1[depth].clone();
        groups
            .entry(label.clone())
            .or_insert_with(|| (label, key, Vec::new()))
            .2
            .push(r);
    }
    let items = groups.into_values().collect();
    for (label, _, records) in apply_axis_level_filters(
        lvl,
        depth,
        prefix,
        levels,
        is_row_axis,
        default_df_name,
        eval,
        items,
    ) {
        let mut path = prefix.to_vec();
        path.push(label);
        let next = depth + 1;
        records_left(
            levels,
            next,
            &path,
            records,
            is_row_axis,
            default_df_name,
            eval,
            left,
        );
    }
}

#[allow(clippy::too_many_arguments)]
fn build_axis_entries(
    levels: &[AxisLevel],
    record_tuples: &[(usize, Vec<(String, SortBucketKey)>)],
    all_records: &[usize],
    include_grand_total: bool,
    is_row_axis: bool,
    report_layout: PivotReportLayout,
    calculated_items: &[PivotCalculatedItem],
    insert_blank_rows: bool,
    totals_below: bool,
    default_df_name: Option<&str>,
    raw_eval_for_sort: AxisSortEval<'_>,
) -> Vec<AxisEntry> {
    if levels.is_empty() {
        let mut out = vec![AxisEntry {
            path: Vec::new(),
            is_subtotal: false,
            is_grand_total: is_row_axis,
            is_parent_header: false,
            is_blank_separator: false,
            expand_level: None,
            collapsed_parent: false,
            indent: 0,
            calc_item: None,
            record_indices: all_records.to_vec(),
        }];
        if !include_grand_total && !out.is_empty() {
            // Keep at least one synthetic slot when axis has 0 fields so values still render
            out[0].is_grand_total = false;
        }
        return out;
    }

    type RecordSortTuple = (usize, Vec<(String, SortBucketKey)>);
    type SortGroupMap = BTreeMap<String, (SortBucketKey, Vec<RecordSortTuple>)>;
    type SortGroupItem = (String, SortBucketKey, Vec<RecordSortTuple>, Option<String>);

    #[allow(clippy::too_many_arguments)]
    fn build_recursive(
        depth: usize,
        prefix: &[String],
        levels: &[AxisLevel],
        is_row_axis: bool,
        report_layout: PivotReportLayout,
        calculated_items: &[PivotCalculatedItem],
        insert_blank_rows: bool,
        totals_below: bool,
        default_df_name: Option<&str>,
        recs: &[RecordSortTuple],
        raw_eval_for_sort: AxisSortEval<'_>,
        out: &mut Vec<AxisEntry>,
    ) {
        let lvl = &levels[depth];
        let below = totals_below || lvl.subtotals_below;
        let mut groups: SortGroupMap = BTreeMap::new();
        for (ri, tuple) in recs {
            let (ref lbl, ref skey) = tuple[depth];
            let entry = groups
                .entry(lbl.clone())
                .or_insert_with(|| (skey.clone(), Vec::new()));
            entry.1.push((*ri, tuple.clone()));
        }

        let base_items: Vec<(String, SortBucketKey, Vec<RecordSortTuple>)> = groups
            .into_iter()
            .map(|(lbl, (sk, sub))| (lbl, sk, sub))
            .collect();

        let filtered_base = apply_axis_level_filters(
            lvl,
            depth,
            prefix,
            levels,
            is_row_axis,
            default_df_name,
            raw_eval_for_sort,
            base_items,
        );

        let mut items: Vec<SortGroupItem> = filtered_base
            .into_iter()
            .map(|(lbl, sk, sub)| (lbl, sk, sub, None))
            .collect();

        if lvl.allow_calc_items {
            for ci in calculated_items {
                let matches_field = ci.field_name.eq_ignore_ascii_case(&lvl.spec_name)
                    || ci.field_name.eq_ignore_ascii_case(&lvl.key)
                    || ci.field_name.eq_ignore_ascii_case(&lvl.header)
                    || lvl
                        .aliases
                        .iter()
                        .any(|a| a.eq_ignore_ascii_case(&ci.field_name));
                if !matches_field {
                    continue;
                }
                if !lvl
                    .hidden_items
                    .iter()
                    .all(|h| !h.eq_ignore_ascii_case(&ci.name))
                {
                    continue;
                }
                if let Some(ref sel) = lvl.selected_items {
                    if !sel.iter().any(|s| s.eq_ignore_ascii_case(&ci.name)) {
                        continue;
                    }
                }
                if !lvl.filters.iter().all(|f| f.matches_label(&ci.name)) {
                    continue;
                }
                if !items
                    .iter()
                    .any(|(lbl, _, _, _)| lbl.eq_ignore_ascii_case(&ci.name))
                {
                    items.push((
                        ci.name.clone(),
                        SortBucketKey::Text(format!("zzz_calc_{}", ci.name.to_ascii_lowercase())),
                        Vec::new(),
                        Some(ci.formula.clone()),
                    ));
                }
            }
        }

        let by_hand = lvl.sort_order.is_none() && lvl.sort_by_data_field.is_none();
        let place = |label: &str| {
            let at = lvl.item_order.iter().position(|o| o == label);
            at.filter(|_| by_hand).unwrap_or(usize::MAX)
        };
        items.sort_by(|a, b| {
            let (pa, pb) = (place(&a.0), place(&b.0));
            if pa != pb {
                return pa.cmp(&pb);
            }
            let ord = if let Some(ref df_name) = lvl.sort_by_data_field {
                if a.3.is_some() || b.3.is_some() {
                    a.1.cmp(&b.1)
                } else {
                    let mut path_a = prefix.to_vec();
                    path_a.push(a.0.clone());
                    let mut path_b = prefix.to_vec();
                    path_b.push(b.0.clone());
                    let va = raw_eval_for_sort(
                        &a.2.iter().map(|(ri, _)| *ri).collect::<Vec<_>>(),
                        &levels[..=depth],
                        &path_a,
                        is_row_axis,
                        df_name,
                    );
                    let vb = raw_eval_for_sort(
                        &b.2.iter().map(|(ri, _)| *ri).collect::<Vec<_>>(),
                        &levels[..=depth],
                        &path_b,
                        is_row_axis,
                        df_name,
                    );
                    va.total_cmp(&vb)
                }
            } else {
                a.1.cmp(&b.1)
            };
            match lvl.sort_order {
                Some(SortOrder::Descending) => ord.reverse(),
                _ => ord,
            }
        });

        let is_last_level = depth + 1 == levels.len();
        let is_compact_or_outline = is_row_axis
            && matches!(
                report_layout,
                PivotReportLayout::Compact | PivotReportLayout::Outline
            );

        for (item_lbl, _, sub_recs, calc_formula) in items {
            let mut cur_path = prefix.to_vec();
            cur_path.push(item_lbl.clone());
            let rec_ids: Vec<usize> = sub_recs.iter().map(|(ri, _)| *ri).collect();

            if let Some(formula) = calc_formula {
                out.push(AxisEntry {
                    path: cur_path,
                    is_subtotal: false,
                    is_grand_total: false,
                    is_parent_header: !is_last_level,
                    is_blank_separator: false,
                    expand_level: None,
                    collapsed_parent: false,
                    indent: if is_row_axis && report_layout == PivotReportLayout::Compact {
                        depth as u8
                    } else {
                        0
                    },
                    calc_item: Some((depth, formula)),
                    record_indices: Vec::new(),
                });
                continue;
            }

            if is_last_level {
                out.push(AxisEntry {
                    path: cur_path,
                    is_subtotal: false,
                    is_grand_total: false,
                    is_parent_header: false,
                    is_blank_separator: false,
                    expand_level: None,
                    collapsed_parent: false,
                    indent: if is_row_axis && report_layout == PivotReportLayout::Compact {
                        depth as u8
                    } else {
                        0
                    },
                    calc_item: None,
                    record_indices: rec_ids,
                });
            } else {
                let is_collapsed = lvl
                    .collapsed_items
                    .iter()
                    .any(|c| c.eq_ignore_ascii_case(&item_lbl));

                if is_collapsed {
                    out.push(AxisEntry {
                        path: cur_path,
                        is_subtotal: false,
                        is_grand_total: false,
                        is_parent_header: true,
                        is_blank_separator: false,
                        expand_level: is_row_axis.then_some(depth),
                        collapsed_parent: true,
                        indent: if is_row_axis && report_layout == PivotReportLayout::Compact {
                            depth as u8
                        } else {
                            0
                        },
                        calc_item: None,
                        record_indices: rec_ids,
                    });
                } else if is_compact_or_outline {
                    out.push(AxisEntry {
                        path: cur_path.clone(),
                        is_subtotal: lvl.show_subtotals && !below,
                        is_grand_total: false,
                        is_parent_header: true,
                        is_blank_separator: false,
                        expand_level: Some(depth),
                        collapsed_parent: false,
                        indent: if report_layout == PivotReportLayout::Compact {
                            depth as u8
                        } else {
                            0
                        },
                        calc_item: None,
                        record_indices: rec_ids.clone(),
                    });
                    build_recursive(
                        depth + 1,
                        &cur_path,
                        levels,
                        is_row_axis,
                        report_layout,
                        calculated_items,
                        insert_blank_rows,
                        totals_below,
                        default_df_name,
                        &sub_recs,
                        raw_eval_for_sort,
                        out,
                    );
                    if below && lvl.show_subtotals {
                        out.push(AxisEntry {
                            path: cur_path,
                            is_subtotal: true,
                            is_grand_total: false,
                            is_parent_header: false,
                            is_blank_separator: false,
                            expand_level: None,
                            collapsed_parent: false,
                            indent: 0,
                            calc_item: None,
                            record_indices: rec_ids,
                        });
                    }
                } else {
                    let child_start = out.len();
                    build_recursive(
                        depth + 1,
                        &cur_path,
                        levels,
                        is_row_axis,
                        report_layout,
                        calculated_items,
                        insert_blank_rows,
                        totals_below,
                        default_df_name,
                        &sub_recs,
                        raw_eval_for_sort,
                        out,
                    );
                    if is_row_axis {
                        if let Some(first_child) = out.get_mut(child_start) {
                            if first_child.expand_level.is_none() {
                                first_child.expand_level = Some(depth);
                            }
                        }
                    }
                    if lvl.show_subtotals {
                        out.push(AxisEntry {
                            path: cur_path,
                            is_subtotal: true,
                            is_grand_total: false,
                            is_parent_header: false,
                            is_blank_separator: false,
                            expand_level: None,
                            collapsed_parent: false,
                            indent: 0,
                            calc_item: None,
                            record_indices: rec_ids,
                        });
                    }
                }

                if is_row_axis && (insert_blank_rows || lvl.insert_blank_line) {
                    out.push(AxisEntry {
                        path: Vec::new(),
                        is_subtotal: false,
                        is_grand_total: false,
                        is_parent_header: false,
                        is_blank_separator: true,
                        expand_level: None,
                        collapsed_parent: false,
                        indent: 0,
                        calc_item: None,
                        record_indices: Vec::new(),
                    });
                }
            }
        }
    }

    let mut out = Vec::new();
    build_recursive(
        0,
        &[],
        levels,
        is_row_axis,
        report_layout,
        calculated_items,
        insert_blank_rows,
        totals_below,
        default_df_name,
        record_tuples,
        raw_eval_for_sort,
        &mut out,
    );

    if include_grand_total {
        out.push(AxisEntry {
            path: Vec::new(),
            is_subtotal: false,
            is_grand_total: true,
            is_parent_header: false,
            is_blank_separator: false,
            expand_level: None,
            collapsed_parent: false,
            indent: 0,
            calc_item: None,
            record_indices: all_records.to_vec(),
        });
    }
    out
}

fn intersect_sorted_indices(a: &[usize], b: &[usize]) -> Vec<usize> {
    let mut out = Vec::new();
    let mut i = 0;
    let mut j = 0;
    while i < a.len() && j < b.len() {
        match a[i].cmp(&b[j]) {
            std::cmp::Ordering::Less => i += 1,
            std::cmp::Ordering::Greater => j += 1,
            std::cmp::Ordering::Equal => {
                out.push(a[i]);
                i += 1;
                j += 1;
            }
        }
    }
    out
}

fn find_axis_level_by_name(levels: &[AxisLevel], name: &str) -> Option<usize> {
    let target = name.trim();
    levels.iter().position(|lvl| {
        lvl.key.eq_ignore_ascii_case(target)
            || lvl.header.eq_ignore_ascii_case(target)
            || lvl.aliases.iter().any(|a| a.eq_ignore_ascii_case(target))
    })
}

fn cell_as_f64(cv: &CellValue) -> Result<Option<f64>, ExcelError> {
    match cv {
        CellValue::Empty => Ok(None),
        CellValue::Number(n) if n.is_finite() => Ok(Some(*n)),
        CellValue::Error(e) => Err(*e),
        _ => Ok(None),
    }
}

struct ShowValuesCtx<'a> {
    raw_grid: &'a [Vec<Vec<CellValue>>], // [r][c][df_idx]
    row_entries: &'a [AxisEntry],
    col_entries: &'a [AxisEntry],
    row_levels: &'a [AxisLevel],
    col_levels: &'a [AxisLevel],
    row_path_map: &'a HashMap<Vec<String>, usize>,
    col_path_map: &'a HashMap<Vec<String>, usize>,
}

fn compute_show_values_as(
    ctx: &ShowValuesCtx<'_>,
    r_idx: usize,
    c_idx: usize,
    df_idx: usize,
    df: &PivotDataField,
) -> CellValue {
    let raw_val = &ctx.raw_grid[r_idx][c_idx][df_idx];
    if matches!(df.calculation, PivotFieldCalculation::Normal) {
        return raw_val.clone();
    }
    // Without records a cell counts as nothing, only its rank stays away.
    let (val_num, no_value) = match cell_as_f64(raw_val) {
        Ok(Some(v)) => (v, false),
        Ok(None)
            if matches!(
                df.calculation,
                PivotFieldCalculation::RankAscending | PivotFieldCalculation::RankDescending
            ) || ctx.row_entries[r_idx].holds_no_value() =>
        {
            return CellValue::Empty;
        }
        Ok(None) => (0.0, true),
        Err(e) => return CellValue::Error(e),
    };

    let row_path = &ctx.row_entries[r_idx].path;
    let col_path = &ctx.col_entries[c_idx].path;

    let get_raw_num = |rp: &[String], cp: &[String]| -> Result<Option<f64>, ExcelError> {
        let Some(&ri) = ctx.row_path_map.get(rp) else {
            return Ok(None);
        };
        let Some(&ci) = ctx.col_path_map.get(cp) else {
            return Ok(None);
        };
        cell_as_f64(&ctx.raw_grid[ri][ci][df_idx])
    };

    let get_or_sum_raw_num = |rp: &[String], cp: &[String]| -> Result<Option<f64>, ExcelError> {
        match (
            ctx.row_path_map.get(rp).copied(),
            ctx.col_path_map.get(cp).copied(),
        ) {
            (Some(ri), Some(ci)) => cell_as_f64(&ctx.raw_grid[ri][ci][df_idx]),
            (Some(ri), None) => {
                let mut sum = 0.0;
                let mut found = false;
                for (ci, ce) in ctx.col_entries.iter().enumerate() {
                    if ce.path.len() == ctx.col_levels.len() && ce.path.starts_with(cp) {
                        if let Some(v) = cell_as_f64(&ctx.raw_grid[ri][ci][df_idx])? {
                            sum += v;
                            found = true;
                        }
                    }
                }
                Ok(found.then_some(sum))
            }
            (None, Some(ci)) => {
                let mut sum = 0.0;
                let mut found = false;
                for (ri, re) in ctx.row_entries.iter().enumerate() {
                    if re.path.len() == ctx.row_levels.len() && re.path.starts_with(rp) {
                        if let Some(v) = cell_as_f64(&ctx.raw_grid[ri][ci][df_idx])? {
                            sum += v;
                            found = true;
                        }
                    }
                }
                Ok(found.then_some(sum))
            }
            (None, None) => {
                let mut sum = 0.0;
                let mut found = false;
                for (ri, re) in ctx.row_entries.iter().enumerate() {
                    if re.path.len() != ctx.row_levels.len() || !re.path.starts_with(rp) {
                        continue;
                    }
                    for (ci, ce) in ctx.col_entries.iter().enumerate() {
                        if ce.path.len() == ctx.col_levels.len() && ce.path.starts_with(cp) {
                            if let Some(v) = cell_as_f64(&ctx.raw_grid[ri][ci][df_idx])? {
                                sum += v;
                                found = true;
                            }
                        }
                    }
                }
                Ok(found.then_some(sum))
            }
        }
    };

    let grand_row_path: Vec<String> = Vec::new();
    let grand_col_path: Vec<String> = Vec::new();
    let itself = |gone: bool| {
        if gone {
            CellValue::Empty
        } else {
            CellValue::Number(1.0)
        }
    };

    match df.calculation {
        PivotFieldCalculation::Normal => unreachable!(),
        PivotFieldCalculation::PercentOfRow => {
            // Divide by row's grand total column (or sum leaf col entries when grand totals disabled)
            let tot = match get_or_sum_raw_num(row_path, &grand_col_path) {
                Ok(Some(t)) => t,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            if tot == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number(val_num / tot)
            }
        }
        PivotFieldCalculation::PercentOfColumn => {
            let tot = match get_or_sum_raw_num(&grand_row_path, col_path) {
                Ok(Some(t)) => t,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            if tot == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number(val_num / tot)
            }
        }
        PivotFieldCalculation::PercentOfTotal => {
            let tot = match get_or_sum_raw_num(&grand_row_path, &grand_col_path) {
                Ok(Some(t)) => t,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            if tot == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number(val_num / tot)
            }
        }
        PivotFieldCalculation::Index => {
            let grand = match get_or_sum_raw_num(&grand_row_path, &grand_col_path) {
                Ok(Some(g)) => g,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            let row_tot = match get_or_sum_raw_num(row_path, &grand_col_path) {
                Ok(Some(v)) => v,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            let col_tot = match get_or_sum_raw_num(&grand_row_path, col_path) {
                Ok(Some(v)) => v,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            let denom = row_tot * col_tot;
            if denom == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number((val_num * grand) / denom)
            }
        }
        PivotFieldCalculation::PercentOfParentRow => {
            if row_path.is_empty() {
                // The grand total is all of itself, where the axis has fields at all.
                return itself(ctx.row_levels.is_empty());
            }
            let parent_rp = &row_path[..row_path.len() - 1];
            let par = match get_or_sum_raw_num(parent_rp, col_path) {
                Ok(Some(v)) => v,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            if par == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number(val_num / par)
            }
        }
        PivotFieldCalculation::PercentOfParentColumn => {
            if col_path.is_empty() {
                return itself(ctx.col_levels.is_empty());
            }
            let parent_cp = &col_path[..col_path.len() - 1];
            let par = match get_or_sum_raw_num(row_path, parent_cp) {
                Ok(Some(v)) => v,
                Ok(None) => return CellValue::Empty,
                Err(e) => return CellValue::Error(e),
            };
            if par == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number(val_num / par)
            }
        }
        PivotFieldCalculation::PercentOfParent => {
            let base_name = df.base_field.as_deref().unwrap_or("");
            if let Some(rl) = find_axis_level_by_name(ctx.row_levels, base_name) {
                if row_path.len() <= rl {
                    return CellValue::Empty;
                }
                if row_path.len() == rl + 1 {
                    return itself(no_value);
                }
                let parent_rp = &row_path[..=rl];
                let par = match get_or_sum_raw_num(parent_rp, col_path) {
                    Ok(Some(v)) => v,
                    Ok(None) => return CellValue::Empty,
                    Err(e) => return CellValue::Error(e),
                };
                if par == 0.0 {
                    CellValue::Error(ExcelError::Div0)
                } else {
                    CellValue::Number(val_num / par)
                }
            } else if let Some(cl) = find_axis_level_by_name(ctx.col_levels, base_name) {
                if col_path.len() <= cl {
                    return CellValue::Empty;
                }
                if col_path.len() == cl + 1 {
                    return itself(no_value);
                }
                let parent_cp = &col_path[..=cl];
                let par = match get_or_sum_raw_num(row_path, parent_cp) {
                    Ok(Some(v)) => v,
                    Ok(None) => return CellValue::Empty,
                    Err(e) => return CellValue::Error(e),
                };
                if par == 0.0 {
                    CellValue::Error(ExcelError::Div0)
                } else {
                    CellValue::Number(val_num / par)
                }
            } else {
                CellValue::Error(ExcelError::Na)
            }
        }
        PivotFieldCalculation::DifferenceFrom
        | PivotFieldCalculation::PercentOf
        | PivotFieldCalculation::PercentDifferenceFrom => {
            let base_name = match df.base_field.as_deref() {
                Some(n) => n,
                None => {
                    if let Some(last) = ctx.row_levels.last() {
                        &last.key
                    } else if let Some(last) = ctx.col_levels.last() {
                        &last.key
                    } else {
                        return CellValue::Error(ExcelError::Na);
                    }
                }
            };
            let base_item_str = df.base_item.as_deref().unwrap_or("(previous)");
            let (is_row, lvl_idx) =
                if let Some(rl) = find_axis_level_by_name(ctx.row_levels, base_name) {
                    (true, rl)
                } else if let Some(cl) = find_axis_level_by_name(ctx.col_levels, base_name) {
                    (false, cl)
                } else {
                    return CellValue::Error(ExcelError::Na);
                };

            let cur_path = if is_row { row_path } else { col_path };
            if cur_path.len() <= lvl_idx {
                return CellValue::Empty;
            }
            let prefix = &cur_path[..lvl_idx];
            let cur_item = &cur_path[lvl_idx];

            // Collect ordered sibling items sharing `prefix` at `lvl_idx`
            let entries = if is_row {
                ctx.row_entries
            } else {
                ctx.col_entries
            };
            let mut siblings: Vec<String> = Vec::new();
            for e in entries {
                // Those that have the same items below.
                if e.path.len() == cur_path.len()
                    && e.path[..lvl_idx] == *prefix
                    && e.path[lvl_idx + 1..] == cur_path[lvl_idx + 1..]
                {
                    let s = &e.path[lvl_idx];
                    if siblings.last() != Some(s) && !siblings.contains(s) {
                        siblings.push(s.clone());
                    }
                }
            }
            let target_item: Option<String> = if base_item_str.eq_ignore_ascii_case("(previous)") {
                siblings
                    .iter()
                    .position(|s| s == cur_item)
                    .and_then(|pos| pos.checked_sub(1))
                    .map(|pos| siblings[pos].clone())
            } else if base_item_str.eq_ignore_ascii_case("(next)") {
                siblings
                    .iter()
                    .position(|s| s == cur_item)
                    .and_then(|pos| siblings.get(pos + 1).cloned())
            } else {
                siblings
                    .iter()
                    .find(|s| s.eq_ignore_ascii_case(base_item_str))
                    .cloned()
            };

            // What is measured by itself: the first has none before it, for one.
            let part = matches!(df.calculation, PivotFieldCalculation::PercentOf);
            let Some(ref b_item) = target_item else {
                return itself(!part || no_value || !base_item_str.starts_with('('));
            };
            if b_item == cur_item {
                return itself(!part || no_value);
            }

            let mut base_path = cur_path.to_vec();
            base_path[lvl_idx] = b_item.clone();
            let base_num = if is_row {
                get_raw_num(&base_path, col_path)
            } else {
                get_raw_num(row_path, &base_path)
            };
            let b_val = match base_num {
                Ok(Some(v)) => v,
                Ok(None) if matches!(df.calculation, PivotFieldCalculation::DifferenceFrom) => 0.0,
                Ok(None) if !no_value => return CellValue::Empty,
                Ok(None) => return CellValue::Error(ExcelError::Null),
                Err(e) => return CellValue::Error(e),
            };

            if no_value && !matches!(df.calculation, PivotFieldCalculation::DifferenceFrom) {
                return CellValue::Error(ExcelError::Null);
            }
            match df.calculation {
                PivotFieldCalculation::DifferenceFrom => CellValue::Number(val_num - b_val),
                PivotFieldCalculation::PercentOf => {
                    if b_val == 0.0 {
                        CellValue::Error(ExcelError::Div0)
                    } else {
                        CellValue::Number(val_num / b_val)
                    }
                }
                PivotFieldCalculation::PercentDifferenceFrom => {
                    if b_val == 0.0 {
                        CellValue::Error(ExcelError::Div0)
                    } else {
                        CellValue::Number((val_num - b_val) / b_val)
                    }
                }
                _ => unreachable!(),
            }
        }
        PivotFieldCalculation::RunningTotal | PivotFieldCalculation::PercentRunningTotal => {
            let base_name = match df.base_field.as_deref() {
                Some(n) => n,
                None => {
                    if let Some(last) = ctx.row_levels.last() {
                        &last.key
                    } else if let Some(last) = ctx.col_levels.last() {
                        &last.key
                    } else {
                        return CellValue::Error(ExcelError::Na);
                    }
                }
            };
            let (is_row, lvl_idx) =
                if let Some(rl) = find_axis_level_by_name(ctx.row_levels, base_name) {
                    (true, rl)
                } else if let Some(cl) = find_axis_level_by_name(ctx.col_levels, base_name) {
                    (false, cl)
                } else {
                    return CellValue::Error(ExcelError::Na);
                };
            let cur_path = if is_row { row_path } else { col_path };
            if cur_path.len() <= lvl_idx {
                return CellValue::Empty;
            }
            let prefix = &cur_path[..lvl_idx];
            let suffix = &cur_path[lvl_idx + 1..];
            let cur_item = &cur_path[lvl_idx];

            let entries = if is_row {
                ctx.row_entries
            } else {
                ctx.col_entries
            };
            let mut siblings: Vec<String> = Vec::new();
            for e in entries {
                if e.path.len() > lvl_idx && e.path[..lvl_idx] == *prefix {
                    let s = &e.path[lvl_idx];
                    if !siblings.contains(s) {
                        siblings.push(s.clone());
                    }
                }
            }
            let Some(cur_pos) = siblings.iter().position(|s| s == cur_item) else {
                return CellValue::Empty;
            };
            let mut run_sum = 0.0;
            let (mut total_sum, mut any) = (0.0, false);
            for (pos, sib) in siblings.iter().enumerate() {
                let mut p = Vec::with_capacity(cur_path.len());
                p.extend_from_slice(prefix);
                p.push(sib.clone());
                p.extend_from_slice(suffix);
                let v = if is_row {
                    get_raw_num(&p, col_path)
                } else {
                    get_raw_num(row_path, &p)
                };
                if let Ok(Some(n)) = v {
                    any = true;
                    total_sum += n;
                    if pos <= cur_pos {
                        run_sum += n;
                    }
                }
            }
            if matches!(df.calculation, PivotFieldCalculation::RunningTotal) {
                CellValue::Number(run_sum)
            } else if !any {
                CellValue::Empty
            } else if total_sum == 0.0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                CellValue::Number(run_sum / total_sum)
            }
        }
        PivotFieldCalculation::RankAscending | PivotFieldCalculation::RankDescending => {
            let base_name = match df.base_field.as_deref() {
                Some(n) => n,
                None => {
                    if let Some(last) = ctx.row_levels.last() {
                        &last.key
                    } else if let Some(last) = ctx.col_levels.last() {
                        &last.key
                    } else {
                        return CellValue::Error(ExcelError::Na);
                    }
                }
            };
            let (is_row, lvl_idx) =
                if let Some(rl) = find_axis_level_by_name(ctx.row_levels, base_name) {
                    (true, rl)
                } else if let Some(cl) = find_axis_level_by_name(ctx.col_levels, base_name) {
                    (false, cl)
                } else {
                    return CellValue::Error(ExcelError::Na);
                };
            let cur_path = if is_row { row_path } else { col_path };
            if cur_path.len() <= lvl_idx {
                return CellValue::Empty;
            }
            let prefix = &cur_path[..lvl_idx];
            let suffix = &cur_path[lvl_idx + 1..];

            let entries = if is_row {
                ctx.row_entries
            } else {
                ctx.col_entries
            };
            let mut siblings: Vec<String> = Vec::new();
            for e in entries {
                if e.path.len() > lvl_idx && e.path[..lvl_idx] == *prefix {
                    let s = &e.path[lvl_idx];
                    if !siblings.contains(s) {
                        siblings.push(s.clone());
                    }
                }
            }
            let ascending = matches!(df.calculation, PivotFieldCalculation::RankAscending);
            // Equal values share a place, and the next one takes the place after it.
            let mut ahead: Vec<f64> = Vec::new();
            for sib in &siblings {
                let mut p = Vec::with_capacity(cur_path.len());
                p.extend_from_slice(prefix);
                p.push(sib.clone());
                p.extend_from_slice(suffix);
                let v = if is_row {
                    get_raw_num(&p, col_path)
                } else {
                    get_raw_num(row_path, &p)
                };
                if let Ok(Some(other)) = v {
                    let before = if ascending {
                        other < val_num
                    } else {
                        other > val_num
                    };
                    if before && !ahead.contains(&other) {
                        ahead.push(other);
                    }
                }
            }
            CellValue::Number((ahead.len() + 1) as f64)
        }
    }
}

// ============================================================================
// Materialization, Styling & Footprint Overlap Safety
// ============================================================================

fn check_pivot_overlap(
    wb: &Workbook,
    dest_sheet: &str,
    pivot_id: u32,
    tl: CellCoord,
    br: CellCoord,
) -> Result<(), GridError> {
    let ws = wb.sheet(dest_sheet)?;
    for tbl in ws.tables() {
        if ranges_overlap((tl, br), tbl.range) {
            return Err(GridError::PivotOverlap {
                existing: (tbl.range.0.as_tuple(), tbl.range.1.as_tuple()),
                requested: (tl.as_tuple(), br.as_tuple()),
            });
        }
    }
    for &(mtl, mbr) in ws.merged_ranges() {
        if ranges_overlap((tl, br), (mtl, mbr)) {
            return Err(GridError::PivotOverlap {
                existing: (mtl.as_tuple(), mbr.as_tuple()),
                requested: (tl.as_tuple(), br.as_tuple()),
            });
        }
    }
    for other in wb.pivot_tables() {
        if other.id == pivot_id || !other.sheet.eq_ignore_ascii_case(dest_sheet) {
            continue;
        }
        if let Some(obs) = other.occupied_bounds {
            if ranges_overlap((tl, br), obs) {
                return Err(GridError::PivotOverlap {
                    existing: (obs.0.as_tuple(), obs.1.as_tuple()),
                    requested: (tl.as_tuple(), br.as_tuple()),
                });
            }
        }
    }
    Ok(())
}

/// Evaluates `PivotTable` against its `PivotCache` and active `PivotSlicer`s, checks overlap,
/// clears its previous footprint, writes materialized cells + styling, and returns dirty coords.
pub fn refresh_pivot_table(
    wb: &mut Workbook,
    pivot_id: u32,
    should_refresh_cache: bool,
) -> Result<Vec<(String, CellCoord)>, GridError> {
    let pt_idx = wb
        .pivot_tables()
        .iter()
        .position(|p| p.id == pivot_id)
        .ok_or(GridError::PivotTableNotFound(pivot_id))?;
    let mut pt = wb.pivot_tables()[pt_idx].clone();
    pt.validate()?;

    let cache_idx = wb
        .pivot_caches()
        .iter()
        .position(|c| c.id == pt.cache_id)
        .ok_or(GridError::PivotCacheNotFound(pt.cache_id))?;

    if should_refresh_cache {
        let mut cache_clone = wb.pivot_caches()[cache_idx].clone();
        refresh_pivot_cache(wb, &mut cache_clone)?;
        wb.restore_pivot_cache_direct(cache_clone);
    }

    let cache = wb.pivot_caches()[cache_idx].clone();
    let dest_sheet_idx = wb
        .sheet_index(&pt.sheet)
        .ok_or_else(|| GridError::SheetNotFound(pt.sheet.clone()))?;
    pt.sheet = wb.sheet_by_index(dest_sheet_idx).name().to_string();
    let date_1904 = wb.date_1904();

    // Sync any PivotTable-level DataField orientation fields into pt.data_fields if data_fields was empty
    if pt.data_fields.is_empty() {
        for f in &pt.fields {
            if f.orientation == PivotFieldOrientation::DataField {
                pt.data_fields.push(PivotDataField::new(
                    f.name.clone(),
                    ConsolidationFunction::Sum,
                ));
            }
        }
    }

    let row_levels = build_axis_levels(date_1904, &cache, &pt, PivotFieldOrientation::RowField)?;
    let col_levels = build_axis_levels(date_1904, &cache, &pt, PivotFieldOrientation::ColumnField)?;
    let page_levels = build_axis_levels(date_1904, &cache, &pt, PivotFieldOrientation::PageField)?;

    // Gather active slicers targeting this PivotTable
    let active_slicers: Vec<PivotSlicer> = wb
        .pivot_slicers()
        .iter()
        .filter(|s| s.targets_pivot(&pt))
        .cloned()
        .collect();

    // Also include hidden/selected item and label/value filters on ANY hidden/row/col/page field specs
    let mut hidden_field_filters: Vec<(usize, AxisLevelKind, &PivotFieldSpec)> = Vec::new();
    for fspec in &pt.fields {
        if fspec.selected_items.is_some()
            || !fspec.hidden_items.is_empty()
            || !fspec.filters.is_empty()
        {
            if let Some(fi) = cache.field_index(&fspec.name) {
                if !cache.fields[fi].database_field {
                    return Err(GridError::InvalidPivotTable(format!(
                        "calculated field '{}' cannot be filtered",
                        cache.fields[fi].name
                    )));
                }
                let eff_g = fspec
                    .grouping
                    .as_ref()
                    .or_else(|| cache.fields[fi].grouping.as_ref());
                let kind = match eff_g {
                    Some(PivotGroupingSpec::Date {
                        levels,
                        start_serial,
                        end_serial,
                    }) => levels.last().map_or(AxisLevelKind::Raw, |&dk| {
                        AxisLevelKind::Date(dk, *start_serial, *end_serial)
                    }),
                    Some(PivotGroupingSpec::Numeric { start, end, by }) => {
                        let (s, e) = resolve_numeric_bounds(&cache, fi, *start, *end);
                        AxisLevelKind::Numeric {
                            start: s,
                            end: e,
                            by: *by,
                        }
                    }
                    None => AxisLevelKind::Raw,
                };
                hidden_field_filters.push((fi, kind, fspec));
            }
        }
    }

    let mut slicer_filters: Vec<(usize, &PivotSlicer)> = Vec::new();
    for sl in &active_slicers {
        if let Some(fi) = cache.field_index(&sl.field_name) {
            if !cache.fields[fi].database_field {
                return Err(GridError::InvalidPivotTable(format!(
                    "slicer cannot use calculated field '{}'",
                    cache.fields[fi].name
                )));
            }
            slicer_filters.push((fi, sl));
        }
    }

    let active_timelines: Vec<PivotTimeline> = wb
        .pivot_timelines()
        .iter()
        .filter(|tl| tl.targets_pivot(&pt))
        .cloned()
        .collect();
    let mut timeline_filters: Vec<(usize, &PivotTimeline)> = Vec::new();
    for tl in &active_timelines {
        if let Some(fi) = cache.field_index(&tl.field_name) {
            if !cache.fields[fi].database_field {
                return Err(GridError::InvalidPivotTable(format!(
                    "timeline cannot use calculated field '{}'",
                    cache.fields[fi].name
                )));
            }
            timeline_filters.push((fi, tl));
        }
    }

    // Filter records and precompute row/col tuples
    let mut filtered_indices: Vec<usize> = Vec::new();
    let mut row_tuples: Vec<(usize, Vec<(String, SortBucketKey)>)> = Vec::new();
    let mut col_tuples: Vec<(usize, Vec<(String, SortBucketKey)>)> = Vec::new();

    for (ri, rec) in cache.records.iter().enumerate() {
        let mut pass = true;

        // 1. PivotField item filters (covers Page, Row, Col, Hidden)
        for (fi, kind, fspec) in &hidden_field_filters {
            let val = rec.get(*fi).unwrap_or(&PivotCacheValue::Missing);
            let (lbl, _) = eval_field_item(val, kind, date_1904);
            if !fspec.allows_item(&lbl) {
                pass = false;
                break;
            }
        }
        if !pass {
            continue;
        }

        // 2. Slicers
        for (fi, sl) in &slicer_filters {
            let val = rec.get(*fi).unwrap_or(&PivotCacheValue::Missing);
            let (lbl, _) = eval_field_item(val, &AxisLevelKind::Raw, date_1904);
            if !sl.allows_item(&lbl) {
                pass = false;
                break;
            }
        }
        if !pass {
            continue;
        }

        // 2b. Timelines
        for (fi, tl) in &timeline_filters {
            let val = rec.get(*fi).unwrap_or(&PivotCacheValue::Missing);
            let ymd = parse_pivot_item_date_ymd(val, date_1904);
            if !tl.allows_ymd(ymd) {
                pass = false;
                break;
            }
        }
        if !pass {
            continue;
        }

        // 3. Expanded Row & Col levels (including multi-level date filters)
        let mut r_tup = Vec::with_capacity(row_levels.len());
        for lvl in &row_levels {
            let val = rec
                .get(lvl.cache_field_idx)
                .unwrap_or(&PivotCacheValue::Missing);
            let pair = eval_field_item(val, &lvl.level_kind, date_1904);
            if !lvl.hidden_items.is_empty()
                && lvl
                    .hidden_items
                    .iter()
                    .any(|x| x.eq_ignore_ascii_case(&pair.0))
            {
                pass = false;
                break;
            }
            if let Some(ref sel) = lvl.selected_items {
                if !sel.iter().any(|x| x.eq_ignore_ascii_case(&pair.0)) {
                    pass = false;
                    break;
                }
            }
            if !lvl.filters.iter().all(|f| f.matches_label(&pair.0)) {
                pass = false;
                break;
            }
            r_tup.push(pair);
        }
        if !pass {
            continue;
        }

        let mut c_tup = Vec::with_capacity(col_levels.len());
        for lvl in &col_levels {
            let val = rec
                .get(lvl.cache_field_idx)
                .unwrap_or(&PivotCacheValue::Missing);
            let pair = eval_field_item(val, &lvl.level_kind, date_1904);
            if !lvl.hidden_items.is_empty()
                && lvl
                    .hidden_items
                    .iter()
                    .any(|x| x.eq_ignore_ascii_case(&pair.0))
            {
                pass = false;
                break;
            }
            if let Some(ref sel) = lvl.selected_items {
                if !sel.iter().any(|x| x.eq_ignore_ascii_case(&pair.0)) {
                    pass = false;
                    break;
                }
            }
            if !lvl.filters.iter().all(|f| f.matches_label(&pair.0)) {
                pass = false;
                break;
            }
            c_tup.push(pair);
        }
        if !pass {
            continue;
        }

        filtered_indices.push(ri);
        row_tuples.push((ri, r_tup));
        col_tuples.push((ri, c_tup));
    }

    // Build Calculated Field map (cache-level + pivot-level, pivot-level overrides)
    let mut calc_map: HashMap<String, String> = HashMap::new();
    for cf in &cache.fields {
        if !cf.database_field {
            if let Some(ref f) = cf.formula {
                calc_map.insert(cf.name.to_ascii_lowercase(), f.clone());
            }
        }
    }
    for cf in &pt.calculated_fields {
        calc_map.insert(cf.name.to_ascii_lowercase(), cf.formula.clone());
    }

    // Disambiguate data field captions
    let mut used_captions = HashSet::new();
    for df in &mut pt.data_fields {
        if df.caption.trim().is_empty() {
            df.caption = format!("{} of {}", df.function.display_prefix(), df.field_name);
        }
        let base = df.caption.clone();
        let mut cand = base.clone();
        let mut suffix = 2usize;
        while !used_captions.insert(cand.to_ascii_lowercase()) {
            cand = format!("{base}{suffix}");
            suffix += 1;
        }
        df.caption = cand;
    }

    let base_model_tbl = cache.source_model_table.as_deref();
    let raw_eval_for_sort = |rec_ids: &[usize],
                             axis_levels: &[AxisLevel],
                             path: &[String],
                             is_row_axis: bool,
                             df_name: &str|
     -> f64 {
        let df_opt = pt.data_fields.iter().find(|d| {
            d.caption.eq_ignore_ascii_case(df_name)
                || d.field_name.eq_ignore_ascii_case(df_name)
                || d.measure_name
                    .as_deref()
                    .is_some_and(|m| m.eq_ignore_ascii_case(df_name))
        });
        let Some(df) = df_opt else {
            return 0.0;
        };
        if let (Some(mname), Some(base_tbl)) = (&df.measure_name, base_model_tbl) {
            let (r_lvls, r_p, c_lvls, c_p): (&[AxisLevel], &[String], &[AxisLevel], &[String]) =
                if is_row_axis {
                    (axis_levels, path, &[], &[])
                } else {
                    (&[], &[], axis_levels, path)
                };
            let (filters, scope_cols) = build_dax_axis_filters(
                base_tbl,
                &cache,
                (r_lvls, r_p),
                (c_lvls, c_p),
                &hidden_field_filters,
                &slicer_filters,
                &timeline_filters,
                &[],
                date_1904,
            );
            return match evaluate_dax_measure_for_cell(wb, mname, &filters, &scope_cols) {
                CellValue::Number(n) => n,
                _ => 0.0,
            };
        }
        match aggregate_records(wb, dest_sheet_idx, &cache, rec_ids, df, &calc_map) {
            CellValue::Number(n) => n,
            _ => 0.0,
        }
    };

    let default_df_name = pt.data_fields.first().map(|d| d.caption.clone());
    let eff_layout = if pt.compact_layout {
        PivotReportLayout::Compact
    } else {
        pt.report_layout
    };
    // What a filter by values leaves out counts in no total, on neither side.
    let by_values = |l: &[AxisLevel]| {
        l.iter()
            .flat_map(|l| &l.filters)
            .any(|f| !f.filter_type.is_label_filter())
    };
    let (mut shown_rows, mut shown_cols) = (row_levels.clone(), col_levels.clone());
    for (levels, tuples, is_row) in [
        (&row_levels, &row_tuples, true),
        (&col_levels, &col_tuples, false),
    ]
    .map(|(l, t, is_row)| (l, t.clone(), is_row))
    {
        if !by_values(levels) {
            continue;
        }
        let mut left = HashSet::new();
        let name = default_df_name.as_deref();
        records_left(
            levels,
            0,
            &[],
            tuples,
            is_row,
            name,
            &raw_eval_for_sort,
            &mut left,
        );
        // The items of the other side stay, even without numbers.
        if is_row {
            row_tuples.retain(|t| left.contains(&t.0));
        } else {
            col_tuples.retain(|t| left.contains(&t.0));
        }
    }
    let of = |t: &[(usize, Vec<(String, SortBucketKey)>)]| t.iter().map(|t| t.0).collect();
    let (row_records, col_records): (Vec<usize>, Vec<usize>) = (of(&row_tuples), of(&col_tuples));
    for l in shown_rows.iter_mut().chain(&mut shown_cols) {
        l.filters.retain(|f| f.filter_type.is_label_filter());
    }
    // As in Excel, no total is left where a filter of an inner field took all items.
    let emptied = |t: &[(usize, Vec<(String, SortBucketKey)>)], l: &[AxisLevel]| {
        t.is_empty() && l.len() > 1 && by_values(&l[1..])
    };
    let row_entries = build_axis_entries(
        &shown_rows,
        &row_tuples,
        &row_records,
        pt.col_grand_totals && !emptied(&row_tuples, &row_levels),
        true,
        eff_layout,
        &pt.calculated_items,
        pt.insert_blank_rows,
        pt.values_in_rows && pt.data_fields.len() > 1,
        default_df_name.as_deref(),
        &raw_eval_for_sort,
    );
    let col_entries = build_axis_entries(
        &shown_cols,
        &col_tuples,
        &col_records,
        pt.row_grand_totals && !emptied(&col_tuples, &col_levels),
        false,
        PivotReportLayout::Tabular,
        &pt.calculated_items,
        false,
        false,
        default_df_name.as_deref(),
        &raw_eval_for_sort,
    );

    let mut extra_axis_allowed: Vec<(usize, AxisLevelKind, HashSet<String>)> = Vec::new();
    for (di, lvl) in row_levels.iter().enumerate() {
        if lvl.filters.iter().any(|f| !f.filter_type.is_label_filter()) {
            let mut kept: HashSet<String> = HashSet::new();
            for re in &row_entries {
                if re.calc_item.is_none() {
                    if let Some(lbl) = re.path.get(di) {
                        kept.insert(lbl.to_ascii_lowercase());
                    }
                }
            }
            extra_axis_allowed.push((lvl.cache_field_idx, lvl.level_kind.clone(), kept));
        }
    }
    for (di, lvl) in col_levels.iter().enumerate() {
        if lvl.filters.iter().any(|f| !f.filter_type.is_label_filter()) {
            let mut kept: HashSet<String> = HashSet::new();
            for ce in &col_entries {
                if ce.calc_item.is_none() {
                    if let Some(lbl) = ce.path.get(di) {
                        kept.insert(lbl.to_ascii_lowercase());
                    }
                }
            }
            extra_axis_allowed.push((lvl.cache_field_idx, lvl.level_kind.clone(), kept));
        }
    }

    // Compute raw aggregation cube (pass 1: base/record aggregations)
    let d_count = pt.data_fields.len();
    let mut raw_grid: Vec<Vec<Vec<CellValue>>> = Vec::with_capacity(row_entries.len());
    for re in &row_entries {
        let mut r_vec = Vec::with_capacity(col_entries.len());
        for ce in &col_entries {
            if re.holds_no_value() || ce.is_blank_separator {
                r_vec.push(vec![CellValue::Empty; d_count]);
                continue;
            }
            if re.calc_item.is_some() || ce.calc_item.is_some() {
                r_vec.push(vec![CellValue::Empty; d_count]);
                continue;
            }
            let intersection = intersect_sorted_indices(&re.record_indices, &ce.record_indices);
            let mut d_vec = Vec::with_capacity(d_count);
            for df in &pt.data_fields {
                if let Some(ref mname) = df.measure_name {
                    if let Some(base_tbl) = base_model_tbl {
                        let (filters, scope_cols) = build_dax_axis_filters(
                            base_tbl,
                            &cache,
                            (&row_levels, &re.path),
                            (&col_levels, &ce.path),
                            &hidden_field_filters,
                            &slicer_filters,
                            &timeline_filters,
                            &extra_axis_allowed,
                            date_1904,
                        );
                        d_vec.push(evaluate_dax_measure_for_cell(
                            wb,
                            mname,
                            &filters,
                            &scope_cols,
                        ));
                    } else if intersection.is_empty() {
                        d_vec.push(CellValue::Empty);
                    } else {
                        d_vec.push(evaluate_dax_measure_for_cell(wb, mname, &[], &[]));
                    }
                } else {
                    d_vec.push(aggregate_records(
                        wb,
                        dest_sheet_idx,
                        &cache,
                        &intersection,
                        df,
                        &calc_map,
                    ));
                }
            }
            r_vec.push(d_vec);
        }
        raw_grid.push(r_vec);
    }

    // Pass 2: Evaluate PivotCalculatedItem entries against sibling aggregate cells
    for (ri, re) in row_entries.iter().enumerate() {
        if let Some((lvl_depth, _)) = &re.calc_item {
            let prefix = &re.path[..*lvl_depth];
            let target_item = &re.path[*lvl_depth];
            let mut item_calc_map: HashMap<String, String> = HashMap::new();
            for other in &row_entries {
                if let Some((d2, ref f2)) = other.calc_item {
                    if d2 == *lvl_depth && other.path.len() > d2 && other.path[..d2] == *prefix {
                        item_calc_map.insert(other.path[d2].to_ascii_lowercase(), f2.clone());
                    }
                }
            }
            for (ci, _) in col_entries.iter().enumerate() {
                let mut next_vals = vec![CellValue::Empty; d_count];
                for (di, slot) in next_vals.iter_mut().enumerate() {
                    let mut base_sums: HashMap<String, f64> = HashMap::new();
                    for (rj, other) in row_entries.iter().enumerate() {
                        if other.calc_item.is_some()
                            || other.is_subtotal
                            || other.is_grand_total
                            || other.is_blank_separator
                        {
                            continue;
                        }
                        if other.path.len() > *lvl_depth && other.path[..*lvl_depth] == *prefix {
                            if let CellValue::Number(n) = raw_grid[rj][ci][di] {
                                *base_sums
                                    .entry(other.path[*lvl_depth].to_ascii_lowercase())
                                    .or_insert(0.0) += n;
                            }
                        }
                    }
                    let mut ctx = CalcFieldEvalCtx {
                        wb,
                        sheet_idx: dest_sheet_idx,
                        calc_map: &item_calc_map,
                        base_sums: &base_sums,
                        allow_ref_and_bracket: true,
                        memo: HashMap::new(),
                        active_stack: HashSet::new(),
                    };
                    *slot = ctx.eval_group(&target_item.to_ascii_lowercase());
                }
                raw_grid[ri][ci] = next_vals;
            }
        }
    }
    for (ci, ce) in col_entries.iter().enumerate() {
        if let Some((lvl_depth, _)) = &ce.calc_item {
            let prefix = &ce.path[..*lvl_depth];
            let target_item = &ce.path[*lvl_depth];
            let mut item_calc_map: HashMap<String, String> = HashMap::new();
            for other in &col_entries {
                if let Some((d2, ref f2)) = other.calc_item {
                    if d2 == *lvl_depth && other.path.len() > d2 && other.path[..d2] == *prefix {
                        item_calc_map.insert(other.path[d2].to_ascii_lowercase(), f2.clone());
                    }
                }
            }
            for (ri, re) in row_entries.iter().enumerate() {
                if re.calc_item.is_some()
                    || re.is_blank_separator
                    || (re.is_parent_header && !re.is_subtotal && !re.collapsed_parent)
                {
                    continue;
                }
                let mut next_vals = vec![CellValue::Empty; d_count];
                for (di, slot) in next_vals.iter_mut().enumerate() {
                    let mut base_sums: HashMap<String, f64> = HashMap::new();
                    for (cj, other) in col_entries.iter().enumerate() {
                        if other.calc_item.is_some() || other.is_subtotal || other.is_grand_total {
                            continue;
                        }
                        if other.path.len() > *lvl_depth && other.path[..*lvl_depth] == *prefix {
                            if let CellValue::Number(n) = raw_grid[ri][cj][di] {
                                *base_sums
                                    .entry(other.path[*lvl_depth].to_ascii_lowercase())
                                    .or_insert(0.0) += n;
                            }
                        }
                    }
                    let mut ctx = CalcFieldEvalCtx {
                        wb,
                        sheet_idx: dest_sheet_idx,
                        calc_map: &item_calc_map,
                        base_sums: &base_sums,
                        allow_ref_and_bracket: true,
                        memo: HashMap::new(),
                        active_stack: HashSet::new(),
                    };
                    *slot = ctx.eval_group(&target_item.to_ascii_lowercase());
                }
                raw_grid[ri][ci] = next_vals;
            }
        }
    }

    let mut row_path_map = HashMap::with_capacity(row_entries.len());
    for (i, re) in row_entries.iter().enumerate() {
        row_path_map.entry(re.path.clone()).or_insert(i);
    }
    let mut col_path_map = HashMap::with_capacity(col_entries.len());
    for (i, ce) in col_entries.iter().enumerate() {
        col_path_map.entry(ce.path.clone()).or_insert(i);
    }

    let sv_ctx = ShowValuesCtx {
        raw_grid: &raw_grid,
        row_entries: &row_entries,
        col_entries: &col_entries,
        row_levels: &row_levels,
        col_levels: &col_levels,
        row_path_map: &row_path_map,
        col_path_map: &col_path_map,
    };

    let manner = pivot_manner();
    let value = |ri: usize, ci: usize, di: usize| {
        let df = &pt.data_fields[di];
        let format = df
            .measure_name
            .as_deref()
            .and_then(|mn| wb.data_model().measure(mn))
            .and_then(|m| m.num_format.as_deref())
            .or_else(|| {
                // Counting a date gives no date, and Excel gives no value the format
                // of its source.
                cache
                    .field_index(&df.field_name)
                    .and_then(|fi| cache.fields[fi].num_format.as_deref())
                    .filter(|_| manner.baked)
            });
        (
            compute_show_values_as(&sv_ctx, ri, ci, di, df),
            df.effective_num_format(format),
        )
    };
    let empty = row_levels.is_empty()
        && col_levels.is_empty()
        && page_levels.is_empty()
        && pt.data_fields.is_empty();
    let laid = layout::lay(
        &layout::Given {
            pt: &pt,
            layout: eff_layout,
            row_levels: &row_levels,
            col_levels: &col_levels,
            page_levels: &page_levels,
            rows: &row_entries,
            cols: &col_entries,
            words: manner.words,
        },
        &value,
    );

    // Compute new bounding boxes & verify overlap BEFORE touching Worksheet
    let page_offset_rows = match laid.pages.len() {
        0 => 0,
        n => n as u32 + 1,
    };
    let table_top = CellCoord::new(pt.top_left.row + page_offset_rows, pt.top_left.col)?;
    let (tall, wide) = if empty {
        // The place Excel keeps for a table without fields.
        (18, 3)
    } else {
        ((laid.head.len() + laid.lines.len()) as u32, laid.cols)
    };
    let table_br = CellCoord::new(table_top.row + tall - 1, table_top.col + wide - 1)?;
    let full_tl = pt.top_left;
    let full_br = CellCoord::new(
        table_br.row,
        if laid.pages.is_empty() {
            table_br.col
        } else {
            table_br.col.max(full_tl.col + 1)
        },
    )?;

    check_pivot_overlap(wb, &pt.sheet, pt.id, full_tl, full_br)?;

    let mut dirty_coords: Vec<(String, CellCoord)> = Vec::new();

    // A table that keeps its size keeps the looks given to its cells by hand.
    let mut worn: HashMap<CellCoord, u32> = HashMap::new();
    if !manner.baked && pt.occupied_bounds == Some((full_tl, full_br)) {
        let ws = wb.sheet_by_index(dest_sheet_idx);
        for row in full_tl.row..=full_br.row {
            for col in full_tl.col..=full_br.col {
                let at = CellCoord { row, col };
                if let Some(rec) = ws.get_record(at) {
                    worn.insert(at, rec.style_id);
                }
            }
        }
    }

    // Clear previous footprint cleanly
    if let Some((prev_tl, prev_br)) = pt.occupied_bounds {
        let prev_sheet = pt.sheet.clone();
        if let Ok(ws) = wb.sheet_mut(&prev_sheet) {
            for r in prev_tl.row..=prev_br.row {
                for c in prev_tl.col..=prev_br.col {
                    let coord = CellCoord { row: r, col: c };
                    if ws.table_at(r, c).is_some() {
                        continue;
                    }
                    if ws.get_record(coord).is_some() {
                        ws.set_record(coord, None);
                        dirty_coords.push((prev_sheet.clone(), coord));
                    }
                }
            }
        }
    }

    // Prepare PivotTable visual styles
    let mapped_style_name = pt.style.name.replace("PivotStyle", "TableStyle");
    let accents = wb.theme_accents();
    let palette = resolve_table_style_palette(&mapped_style_name, accents.as_ref());
    let hdr_fill_rgb = palette.header_fill.or(Some(0xD9E1F2));
    let hdr_fg_rgb = palette.header_fg.or(Some(0x000000));
    let tot_fill_rgb = palette.totals_fill.or(Some(0xEAEEF7));
    let tot_fg_rgb = palette.totals_fg.or(Some(0x000000));
    let stripe2_rgb = palette.stripe2_fill.or(Some(0xF9FAFC));
    let border_rgb = palette.border_rgb.unwrap_or(0xBFBFBF);

    let intern_pivot_style = |wb: &mut Workbook,
                              bold: bool,
                              fill_rgb: Option<u32>,
                              fg_rgb: Option<u32>,
                              num_format: Option<&str>,
                              top_thin: bool,
                              bottom_double: bool,
                              h_align: HorizontalAlign,
                              indent: u8|
     -> u32 {
        let mut st = CellStyle {
            font: FontStyle {
                bold,
                color_rgb: fg_rgb,
                ..FontStyle::default()
            },
            ..CellStyle::default()
        };
        if let Some(rgb) = fill_rgb {
            st.fill = FillStyle {
                pattern: FillPattern::Solid,
                fg_rgb: Some(rgb),
                bg_rgb: None,
                gradient_degree: 0,
            };
        }
        if let Some(nf) = num_format {
            st.num_format = nf.to_string();
        }
        if top_thin || bottom_double {
            let mut bds = BordersStyle::default();
            if top_thin {
                bds.top = BorderEdge {
                    line_style: BorderLineStyle::Continuous,
                    weight: BorderWeight::Thin,
                    color_rgb: Some(border_rgb),
                };
            }
            if bottom_double {
                bds.bottom = BorderEdge {
                    line_style: BorderLineStyle::Double,
                    weight: BorderWeight::Thin,
                    color_rgb: Some(border_rgb),
                };
            }
            st.borders = bds;
        }
        st.alignment.horizontal = h_align;
        st.alignment.indent = indent;
        wb.styles_mut().intern(st)
    };

    let hdr_style_id = intern_pivot_style(
        wb,
        true,
        hdr_fill_rgb,
        hdr_fg_rgb,
        None,
        false,
        false,
        HorizontalAlign::Left,
        0,
    );
    let page_lbl_style_id = intern_pivot_style(
        wb,
        true,
        Some(0xEDEDED),
        Some(0x000000),
        None,
        false,
        false,
        HorizontalAlign::Left,
        0,
    );
    let page_val_style_id = intern_pivot_style(
        wb,
        false,
        Some(0xFFFFFF),
        Some(0x000000),
        None,
        true,
        false,
        HorizontalAlign::Left,
        0,
    );

    let mut write_cell = |wb: &mut Workbook, coord: CellCoord, cv: CellValue, style_id: u32| {
        let stored = match cv {
            CellValue::Empty => StoredValue::Empty,
            CellValue::Number(n) => StoredValue::Number(if n == 0.0 { 0.0 } else { n }),
            CellValue::Text(ref s) => {
                if s.is_empty() {
                    StoredValue::Empty
                } else {
                    StoredValue::SharedText(wb.shared_strings_mut().intern(s))
                }
            }
            CellValue::Bool(b) => StoredValue::Bool(b),
            CellValue::Error(e) => StoredValue::Error(e),
        };
        let rec = if matches!(stored, StoredValue::Empty) && style_id == 0 {
            None
        } else {
            Some(CellRecord {
                value: stored,
                formula: None,
                style_id,
                array: Default::default(),
            })
        };
        wb.sheet_by_index_mut(dest_sheet_idx).set_record(coord, rec);
        dirty_coords.push((pt.sheet.clone(), coord));
    };

    // The format of a cell: the colours of the style, or only what belongs to the value.
    let wear = |wb: &mut Workbook,
                at: CellCoord,
                baked: Option<u32>,
                format: Option<&str>,
                label: Option<u8>|
     -> u32 {
        if let Some(id) = baked {
            let Some(f) = format else { return id };
            let mut st = wb.styles().get(id).clone();
            st.num_format = f.to_string();
            return wb.styles_mut().intern(st);
        }
        let mut st = worn
            .get(&at)
            .map(|&id| wb.styles().get(id).clone())
            .unwrap_or_default();
        st.num_format = format.unwrap_or("General").to_string();
        st.alignment.indent = label.unwrap_or(0);
        if label.is_some() && eff_layout == PivotReportLayout::Compact {
            st.alignment.horizontal = HorizontalAlign::Left;
        } else if !worn.contains_key(&at) {
            st.alignment.horizontal = HorizontalAlign::General;
        }
        wb.styles_mut().intern(st)
    };

    // Materialize Page filter rows
    for (pi, (name, shown)) in laid.pages.iter().enumerate() {
        for (i, (f, id)) in [(name, page_lbl_style_id), (shown, page_val_style_id)]
            .into_iter()
            .enumerate()
        {
            let at = CellCoord {
                row: full_tl.row + pi as u32,
                col: full_tl.col + i as u16,
            };
            let sid = wear(
                wb,
                at,
                manner.baked.then_some(id),
                f.format.as_deref(),
                None,
            );
            write_cell(wb, at, f.value.clone(), sid);
        }
    }

    // Materialize Header rows
    if !empty {
        for (hi, row) in laid.head.iter().enumerate() {
            for (ci, f) in row.iter().enumerate() {
                let at = CellCoord {
                    row: table_top.row + hi as u32,
                    col: table_top.col + ci as u16,
                };
                let sid = wear(
                    wb,
                    at,
                    manner.baked.then_some(hdr_style_id),
                    f.format.as_deref(),
                    None,
                );
                write_cell(wb, at, f.value.clone(), sid);
            }
        }
    }

    // Materialize Body rows + record cell_entries & expand/collapse buttons
    pt.cell_entries.clear();
    pt.expand_buttons.clear();
    let on_sheet = |c: CellCoord, row: u32| CellCoord {
        row: row + c.row,
        col: table_top.col + c.col,
    };
    for b in &laid.expands {
        let mut b = b.clone();
        b.coord = on_sheet(b.coord, table_top.row);
        pt.expand_buttons.push(b);
    }
    let body_start_row = table_top.row + laid.head.len() as u32;
    for (bi, line) in laid.lines.iter().enumerate() {
        let r = body_start_row + bi as u32;
        if empty || line.kind == PivotLine::Blank {
            continue;
        }
        let grand = line.kind == PivotLine::Grand;
        let is_summary = match line.kind {
            PivotLine::Grand | PivotLine::Total(_) => true,
            PivotLine::Head(_) => line.cells.iter().any(|c| c.1.is_row_subtotal),
            _ => false,
        };
        let stripe_fill = if is_summary {
            tot_fill_rgb
        } else if matches!(line.kind, PivotLine::Head(_)) {
            // Its colours are those of the style: white names would be lost on a white stripe.
            None
        } else if pt.style.show_row_stripes && bi % 2 == 1 {
            stripe2_rgb
        } else {
            None
        };
        let fg = if is_summary { tot_fg_rgb } else { None };
        let lbl_sid = manner.baked.then(|| {
            intern_pivot_style(
                wb,
                is_summary || pt.style.show_row_headers,
                stripe_fill,
                fg,
                None,
                is_summary,
                grand,
                HorizontalAlign::Left,
                line.indent,
            )
        });
        for (li, f) in line.labels.iter().enumerate() {
            let at = CellCoord {
                row: r,
                col: table_top.col + li as u16,
            };
            let sid = wear(wb, at, lbl_sid, f.format.as_deref(), Some(line.indent));
            write_cell(wb, at, f.value.clone(), sid);
        }
        for b in &line.expand {
            let mut b = b.clone();
            b.coord = on_sheet(b.coord, r);
            pt.expand_buttons.push(b);
        }
        for (di, (cv, entry, num_fmt)) in line.cells.iter().enumerate() {
            let coord = CellCoord {
                row: r,
                col: table_top.col + laid.label_cols + di as u16,
            };
            let last = pt.style.show_last_column && entry.is_row_grand_total;
            let baked = manner.baked.then(|| {
                intern_pivot_style(
                    wb,
                    is_summary || last,
                    if is_summary || last {
                        tot_fill_rgb
                    } else {
                        stripe_fill
                    },
                    fg,
                    num_fmt.as_deref(),
                    is_summary,
                    grand,
                    HorizontalAlign::Right,
                    0,
                )
            });
            let sid = wear(wb, coord, baked, num_fmt.as_deref(), None);
            write_cell(wb, coord, cv.clone(), sid);
            pt.cell_entries.insert(coord, entry.clone());
        }
    }

    // Store lookup metadata for GETPIVOTDATA & OOXML location
    pt.location_bounds = Some((table_top, table_br));
    pt.occupied_bounds = Some((full_tl, full_br));
    pt.first_header_row = laid.first_header_row;
    pt.first_data_row = laid.head.len() as u32;
    pt.first_data_col = laid.label_cols;
    pt.plan = if empty {
        PivotPlan::default()
    } else {
        laid.plan
    };
    pt.page_filters = page_levels
        .iter()
        .zip(laid.pages.iter())
        .map(|(pl, (_, shown))| {
            let disp = match &shown.value {
                CellValue::Text(t) => t.clone(),
                _ => pl
                    .selected_items
                    .as_ref()
                    .and_then(|s| s.iter().next().cloned())
                    .unwrap_or_default(),
            };
            let allowed = if let Some(ref sel) = pl.selected_items {
                Some(sel.clone())
            } else if !pl.hidden_items.is_empty() {
                let mut set = HashSet::new();
                for rec in &cache.records {
                    let val = rec
                        .get(pl.cache_field_idx)
                        .unwrap_or(&PivotCacheValue::Missing);
                    let (lbl, _) = eval_field_item(val, &pl.level_kind, date_1904);
                    if !pl.hidden_items.iter().any(|h| h.eq_ignore_ascii_case(&lbl)) {
                        set.insert(lbl);
                    }
                }
                Some(set)
            } else {
                None
            };
            (pl.key.clone(), allowed, disp)
        })
        .collect();
    pt.axis_aliases.clear();
    for lvl in row_levels
        .iter()
        .chain(col_levels.iter())
        .chain(page_levels.iter())
    {
        let mut all_names = vec![lvl.key.clone(), lvl.header.clone()];
        all_names.extend(lvl.aliases.iter().cloned());
        pt.axis_aliases.insert(lvl.key.clone(), all_names);
    }

    wb.restore_pivot_table_direct(pt);
    Ok(dirty_coords)
}

/// An item of a field: its label, and how a cell shows it.
#[derive(Debug, Clone, PartialEq)]
pub struct PivotItem {
    pub label: String,
    pub value: CellValue,
    pub format: Option<String>,
}

/// The items of a field in the order a PivotTable lists them, also of one it does not
/// use. Of a date in several groups, the innermost counts.
pub fn pivot_field_items(wb: &Workbook, pivot_id: u32, field: &str) -> Vec<PivotItem> {
    let Some(pt) = wb.get_pivot_table(pivot_id) else {
        return Vec::new();
    };
    let Some(cache) = wb.get_pivot_cache(pt.cache_id) else {
        return Vec::new();
    };
    let mut one = pt.clone();
    one.fields.retain(|f| f.name.eq_ignore_ascii_case(field));
    match one.fields.first_mut() {
        Some(f) => f.orientation = PivotFieldOrientation::RowField,
        None => one
            .fields
            .push(PivotFieldSpec::new(field, PivotFieldOrientation::RowField)),
    }
    let date_1904 = wb.date_1904();
    let levels = build_axis_levels(date_1904, cache, &one, PivotFieldOrientation::RowField);
    let Some(level) = levels.ok().and_then(|mut l| l.pop()) else {
        return Vec::new();
    };
    let mut keys: HashMap<String, SortBucketKey> = HashMap::new();
    for v in cache
        .records
        .iter()
        .filter_map(|r| r.get(level.cache_field_idx))
    {
        let (label, key) = eval_field_item(v, &level.level_kind, date_1904);
        keys.entry(label).or_insert(key);
    }
    let mut all: Vec<(usize, SortBucketKey, String)> = keys
        .into_iter()
        .map(|(label, key)| {
            let at = level.item_order.iter().position(|o| *o == label);
            (at.unwrap_or(usize::MAX), key, label)
        })
        .collect();
    all.sort();
    let words = pivot_manner().words;
    all.into_iter()
        .map(|(_, _, label)| {
            let f = layout::face(&level, &label, &words);
            PivotItem {
                label,
                value: f.value,
                format: f.format,
            }
        })
        .collect()
}

/// Rebuilds a PivotTable's `cell_entries` and `axis_aliases` after OOXML load without altering
/// loaded worksheet cell contents.
pub(crate) fn rebuild_loaded_pivot_index(
    wb: &mut Workbook,
    pivot_id: u32,
) -> Result<(), GridError> {
    let pt_idx = wb
        .pivot_tables()
        .iter()
        .position(|p| p.id == pivot_id)
        .ok_or(GridError::PivotTableNotFound(pivot_id))?;
    let pt_snapshot = wb.pivot_tables()[pt_idx].clone();
    let prev_bounds = pt_snapshot.occupied_bounds;
    let _ = prev_bounds;
    let mut tmp_wb = wb.clone();
    // Temporarily clear occupied_bounds in tmp_wb so overlap check ignores self, then refresh into tmp_wb
    let _ = refresh_pivot_table(&mut tmp_wb, pivot_id, false)?;
    if let Some(rebuilt) = tmp_wb.get_pivot_table(pivot_id).cloned() {
        if let Some(dst) = wb.get_pivot_table_mut(pivot_id) {
            dst.cell_entries = rebuilt.cell_entries;
            dst.axis_aliases = rebuilt.axis_aliases;
            dst.page_filters = rebuilt.page_filters;
            dst.expand_buttons = rebuilt.expand_buttons;
            dst.plan = rebuilt.plan;
            if dst.location_bounds.is_none() {
                dst.location_bounds = rebuilt.location_bounds;
            }
            if dst.occupied_bounds.is_none() {
                dst.occupied_bounds = rebuilt.occupied_bounds;
            }
        }
    }
    Ok(())
}

// ============================================================================
// GETPIVOTDATA Evaluation
// ============================================================================

fn format_getpivotdata_item(val: &CellValue, date_1904: bool) -> Vec<String> {
    match val {
        CellValue::Text(s) => vec![s.clone()],
        CellValue::Number(n) => {
            let mut cands = vec![format_general_number(*n)];
            if let Ok((y, m, d)) = serial_to_date(n.floor() as i64, date_1904) {
                cands.push(format!("{y:04}-{m:02}-{d:02}"));
            }
            cands
        }
        CellValue::Bool(b) => vec![if *b { "TRUE" } else { "FALSE" }.to_string()],
        CellValue::Empty => vec!["(blank)".to_string(), String::new()],
        CellValue::Error(e) => vec![e.as_str().to_string()],
    }
}

/// Evaluates `GETPIVOTDATA(data_field, pivot_table_coord, [field_i, item_i], ...)`.
pub fn resolve_getpivotdata(
    wb: &Workbook,
    sheet_idx: usize,
    coord: CellCoord,
    data_field: &str,
    constraints: &[(String, CellValue)],
) -> CellValue {
    let Some(ws) = wb.sheets().get(sheet_idx) else {
        return CellValue::Error(ExcelError::Ref);
    };
    let sheet_name = ws.name();
    let Some(pt) = wb
        .pivot_tables()
        .iter()
        .find(|p| p.sheet.eq_ignore_ascii_case(sheet_name) && p.contains_coord(coord))
    else {
        return CellValue::Error(ExcelError::Ref);
    };

    let df_needle = data_field.trim();
    let df_idx = if let Some(pos) = pt
        .data_fields
        .iter()
        .position(|d| d.caption.eq_ignore_ascii_case(df_needle))
    {
        pos
    } else if let Some(pos) = pt
        .data_fields
        .iter()
        .position(|d| d.field_name.eq_ignore_ascii_case(df_needle))
    {
        pos
    } else {
        return CellValue::Error(ExcelError::Ref);
    };

    let date_1904 = wb.date_1904();

    // Map each constraint field name -> (canonical_axis_key or Page match, accepted_items)
    let mut required_axis_items: HashMap<String, Vec<String>> = HashMap::new();
    for (fname, item_val) in constraints {
        if let CellValue::Error(e) = item_val {
            return CellValue::Error(*e);
        }
        let item_cands = format_getpivotdata_item(item_val, date_1904);
        let needle = fname.trim();

        // Check active page filters first (matching key, custom_name/header, or level aliases)
        let page_hit = pt
            .page_filters
            .iter()
            .find(|(pname, _, _)| {
                pname.eq_ignore_ascii_case(needle)
                    || pt.axis_aliases.get(pname).is_some_and(|aliases| {
                        aliases
                            .iter()
                            .take(2)
                            .any(|a| a.eq_ignore_ascii_case(needle))
                    })
            })
            .or_else(|| {
                pt.page_filters.iter().find(|(pname, _, _)| {
                    pt.axis_aliases.get(pname).is_some_and(|aliases| {
                        aliases.iter().any(|a| a.eq_ignore_ascii_case(needle))
                    })
                })
            });
        if let Some((_, allowed_opt, _disp)) = page_hit {
            let matches_page = match allowed_opt {
                Some(set) if set.len() == 1 => set
                    .iter()
                    .any(|x| item_cands.iter().any(|c| c.eq_ignore_ascii_case(x))),
                _ => false,
            };
            if matches_page {
                continue;
            }
            // If it's NOT matched as single-item page filter, check if also present on row/col axes below
        }

        // Match against row/col axis keys + aliases (prefer exact key/header match over generic alias)
        let mut matched_key: Option<String> = None;
        for (axis_key, aliases) in &pt.axis_aliases {
            if axis_key.eq_ignore_ascii_case(needle)
                || aliases
                    .first()
                    .is_some_and(|a| a.eq_ignore_ascii_case(needle))
            {
                matched_key = Some(axis_key.clone());
                break;
            }
        }
        if matched_key.is_none() {
            for (axis_key, aliases) in &pt.axis_aliases {
                if aliases.iter().any(|a| a.eq_ignore_ascii_case(needle)) {
                    matched_key = Some(axis_key.clone());
                    break;
                }
            }
        }

        let Some(axis_key) = matched_key else {
            return CellValue::Error(ExcelError::Ref);
        };
        if required_axis_items.contains_key(&axis_key) {
            return CellValue::Error(ExcelError::Ref);
        }
        required_axis_items.insert(axis_key, item_cands);
    }

    // Match cell_entries where:
    // - Every specified constraint matches `(axis_key, item_label)`
    // - No unspecified finer row/col level is pinned (so Grand Total has 0 row_items & 0 col_items;
    //   a subtotal on Region has exact row_items=[(Region, "East")] and 0 col_items!)
    let mut best_match: Option<&PivotCellEntry> = None;
    for entry in pt.cell_entries.values() {
        if entry.data_field_idx != df_idx || entry.is_row_blank_parent {
            continue;
        }
        let mut all_entry_items: HashMap<&str, &str> = HashMap::new();
        for (k, v) in &entry.row_items {
            all_entry_items.insert(k.as_str(), v.as_str());
        }
        for (k, v) in &entry.col_items {
            all_entry_items.insert(k.as_str(), v.as_str());
        }

        if all_entry_items.len() != required_axis_items.len() {
            continue;
        }
        let matches = required_axis_items.iter().all(|(rk, cands)| {
            all_entry_items
                .get(rk.as_str())
                .is_some_and(|actual| cands.iter().any(|c| c.eq_ignore_ascii_case(actual)))
        });
        if matches {
            best_match = Some(entry);
            break;
        }
    }

    match best_match {
        Some(entry) => entry.value.clone(),
        None => CellValue::Error(ExcelError::Ref),
    }
}

// ============================================================================
// Slicers Snapshot & Cascading Filter Helpers
// ============================================================================

/// Returns all items for `slicer_id` with selection state and cross-filter `has_data` availability.
pub fn slicer_items_snapshot(
    wb: &Workbook,
    slicer_id: u32,
) -> Result<Vec<PivotSlicerItemState>, GridError> {
    slicer_items_snapshot_inner(wb, slicer_id, true)
}

/// Returns all distinct items for `slicer_id` (including `has_data == false` items) for OOXML serialization.
pub(crate) fn slicer_items_all_states(
    wb: &Workbook,
    slicer_id: u32,
) -> Result<Vec<PivotSlicerItemState>, GridError> {
    slicer_items_snapshot_inner(wb, slicer_id, false)
}

fn slicer_items_snapshot_inner(
    wb: &Workbook,
    slicer_id: u32,
    apply_hide_no_data: bool,
) -> Result<Vec<PivotSlicerItemState>, GridError> {
    let slicer = wb
        .get_pivot_slicer(slicer_id)
        .ok_or(GridError::PivotSlicerNotFound(slicer_id))?;
    let cache = wb
        .get_pivot_cache(slicer.pivot_cache_id)
        .ok_or(GridError::PivotCacheNotFound(slicer.pivot_cache_id))?;
    let f_idx = cache.field_index(&slicer.field_name).ok_or_else(|| {
        GridError::InvalidPivotTable(format!(
            "slicer field '{}' not found in cache {}",
            slicer.field_name, cache.id
        ))
    })?;
    if !cache.fields[f_idx].database_field {
        return Err(GridError::InvalidPivotTable(format!(
            "slicer cannot use calculated field '{}'",
            cache.fields[f_idx].name
        )));
    }
    let date_1904 = wb.date_1904();

    // Collect other slicers on the same cache for cross-filtering `has_data`
    let other_slicers: Vec<(usize, &PivotSlicer)> = wb
        .pivot_slicers()
        .iter()
        .filter(|other| other.id != slicer.id && other.pivot_cache_id == slicer.pivot_cache_id)
        .filter_map(|other| {
            cache
                .field_index(&other.field_name)
                .filter(|&ofi| cache.fields[ofi].database_field)
                .map(|ofi| (ofi, other))
        })
        .collect();

    let other_timelines: Vec<(usize, &PivotTimeline)> = wb
        .pivot_timelines()
        .iter()
        .filter(|other| other.pivot_cache_id == slicer.pivot_cache_id)
        .filter_map(|other| {
            cache
                .field_index(&other.field_name)
                .filter(|&ofi| cache.fields[ofi].database_field)
                .map(|ofi| (ofi, other))
        })
        .collect();

    let mut ordered_items: Vec<String> = Vec::new();
    let mut seen: HashSet<String> = HashSet::new();
    let mut has_data_set: HashSet<String> = HashSet::new();

    for rec in &cache.records {
        let val = rec.get(f_idx).unwrap_or(&PivotCacheValue::Missing);
        let (lbl, _) = eval_field_item(val, &AxisLevelKind::Raw, date_1904);
        let key = lbl.to_ascii_lowercase();
        if seen.insert(key.clone()) {
            ordered_items.push(lbl.clone());
        }
        let passes_others = other_slicers.iter().all(|(ofi, osl)| {
            let oval = rec.get(*ofi).unwrap_or(&PivotCacheValue::Missing);
            let (olbl, _) = eval_field_item(oval, &AxisLevelKind::Raw, date_1904);
            osl.allows_item(&olbl)
        }) && other_timelines.iter().all(|(ofi, otl)| {
            let oval = rec.get(*ofi).unwrap_or(&PivotCacheValue::Missing);
            let oymd = parse_pivot_item_date_ymd(oval, date_1904);
            otl.allows_ymd(oymd)
        });
        if passes_others {
            has_data_set.insert(key);
        }
    }

    let mut items: Vec<PivotSlicerItemState> = ordered_items
        .into_iter()
        .map(|val| {
            let has_data = has_data_set.contains(&val.to_ascii_lowercase());
            let selected = slicer.allows_item(&val);
            PivotSlicerItemState {
                value: val,
                selected,
                has_data,
            }
        })
        .collect();

    match slicer.sort_order {
        SlicerSort::DataSourceOrder => {}
        SlicerSort::Ascending => {
            items.sort_by_key(|a| a.value.to_ascii_lowercase());
        }
        SlicerSort::Descending => {
            items.sort_by_key(|a| std::cmp::Reverse(a.value.to_ascii_lowercase()));
        }
    }

    match slicer.cross_filter {
        SlicerCrossFilterType::HideButtonsWithNoData if apply_hide_no_data => {
            items.retain(|it| it.has_data);
        }
        SlicerCrossFilterType::HideButtonsWithNoData
        | SlicerCrossFilterType::ShowItemsWithDataAtTop => {
            items.sort_by_key(|it| !it.has_data);
        }
        SlicerCrossFilterType::NoCrossFilter | SlicerCrossFilterType::ShowItemsWithNoData => {}
    }

    Ok(items)
}

fn days_in_month(year: i32, month: u32) -> u32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            let leap = (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0);
            if leap {
                29
            } else {
                28
            }
        }
        _ => 30,
    }
}

/// Computes sorted contiguous timeline buckets (`Years`/`Quarters`/`Months`/`Days`) and selection state.
pub fn timeline_snapshot(
    wb: &Workbook,
    timeline_id: u32,
) -> Result<PivotTimelineSnapshot, GridError> {
    let tl = wb
        .get_pivot_timeline(timeline_id)
        .ok_or(GridError::PivotTimelineNotFound(timeline_id))?;
    let cache = wb
        .get_pivot_cache(tl.pivot_cache_id)
        .ok_or(GridError::PivotCacheNotFound(tl.pivot_cache_id))?;
    let f_idx = cache.field_index(&tl.field_name).ok_or_else(|| {
        GridError::InvalidPivotTable(format!(
            "timeline field '{}' not found in cache {}",
            tl.field_name, cache.id
        ))
    })?;
    if !cache.fields[f_idx].database_field {
        return Err(GridError::InvalidPivotTable(format!(
            "timeline cannot use calculated field '{}'",
            cache.fields[f_idx].name
        )));
    }
    let date_1904 = wb.date_1904();

    let other_slicers: Vec<(usize, &PivotSlicer)> = wb
        .pivot_slicers()
        .iter()
        .filter(|other| other.pivot_cache_id == tl.pivot_cache_id)
        .filter_map(|other| {
            cache
                .field_index(&other.field_name)
                .filter(|&ofi| cache.fields[ofi].database_field)
                .map(|ofi| (ofi, other))
        })
        .collect();
    let other_timelines: Vec<(usize, &PivotTimeline)> = wb
        .pivot_timelines()
        .iter()
        .filter(|other| other.id != tl.id && other.pivot_cache_id == tl.pivot_cache_id)
        .filter_map(|other| {
            cache
                .field_index(&other.field_name)
                .filter(|&ofi| cache.fields[ofi].database_field)
                .map(|ofi| (ofi, other))
        })
        .collect();

    let mut min_ymd: Option<(i32, u32, u32)> = None;
    let mut max_ymd: Option<(i32, u32, u32)> = None;
    let mut data_dates: Vec<(i32, u32, u32)> = Vec::new();
    for rec in &cache.records {
        let val = rec.get(f_idx).unwrap_or(&PivotCacheValue::Missing);
        let Some(ymd) = parse_pivot_item_date_ymd(val, date_1904) else {
            continue;
        };
        min_ymd = Some(min_ymd.map_or(ymd, |cur| cur.min(ymd)));
        max_ymd = Some(max_ymd.map_or(ymd, |cur| cur.max(ymd)));
        let passes = other_slicers.iter().all(|(ofi, osl)| {
            let oval = rec.get(*ofi).unwrap_or(&PivotCacheValue::Missing);
            let (olbl, _) = eval_field_item(oval, &AxisLevelKind::Raw, date_1904);
            osl.allows_item(&olbl)
        }) && other_timelines.iter().all(|(ofi, otl)| {
            let oval = rec.get(*ofi).unwrap_or(&PivotCacheValue::Missing);
            let oymd = parse_pivot_item_date_ymd(oval, date_1904);
            otl.allows_ymd(oymd)
        });
        if passes {
            data_dates.push(ymd);
        }
    }

    let (Some(lo), Some(hi)) = (min_ymd, max_ymd) else {
        return Ok(PivotTimelineSnapshot {
            timeline_id,
            granularity: tl.granularity,
            min_date: None,
            max_date: None,
            start_date: tl.start_date.map(format_ymd_iso),
            end_date: tl.end_date.map(format_ymd_iso),
            buckets: Vec::new(),
        });
    };

    let has_filter = tl.start_date.is_some() || tl.end_date.is_some();
    let eff_s = tl.start_date.unwrap_or(lo);
    let eff_e = tl.end_date.unwrap_or(hi);
    let mut buckets: Vec<PivotTimelineBucket> = Vec::new();
    const MAX_TIMELINE_BUCKETS: usize = 512;

    match tl.granularity {
        TimelineGranularity::Years => {
            for y in lo.0..=hi.0 {
                if buckets.len() >= MAX_TIMELINE_BUCKETS {
                    break;
                }
                let bs = (y, 1, 1);
                let be = (y, 12, 31);
                buckets.push(PivotTimelineBucket {
                    label: y.to_string(),
                    start_date: format_ymd_iso(bs),
                    end_date: format_ymd_iso(be),
                    selected: has_filter && be >= eff_s && bs <= eff_e,
                    has_data: data_dates.iter().any(|&d| d >= bs && d <= be),
                });
            }
        }
        TimelineGranularity::Quarters => {
            let mut y = lo.0;
            let mut q = ((lo.1 - 1) / 3) + 1;
            let end_q = (hi.0, ((hi.1 - 1) / 3) + 1);
            while (y, q) <= end_q && buckets.len() < MAX_TIMELINE_BUCKETS {
                let m0 = (q - 1) * 3 + 1;
                let m1 = m0 + 2;
                let bs = (y, m0, 1);
                let be = (y, m1, days_in_month(y, m1));
                buckets.push(PivotTimelineBucket {
                    label: format!("{y} Q{q}"),
                    start_date: format_ymd_iso(bs),
                    end_date: format_ymd_iso(be),
                    selected: has_filter && be >= eff_s && bs <= eff_e,
                    has_data: data_dates.iter().any(|&d| d >= bs && d <= be),
                });
                if q == 4 {
                    y += 1;
                    q = 1;
                } else {
                    q += 1;
                }
            }
        }
        TimelineGranularity::Months => {
            let mut y = lo.0;
            let mut m = lo.1;
            while (y, m) <= (hi.0, hi.1) && buckets.len() < MAX_TIMELINE_BUCKETS {
                let bs = (y, m, 1);
                let be = (y, m, days_in_month(y, m));
                let m_lbl = MONTH_ABBR.get((m - 1) as usize).copied().unwrap_or("?");
                buckets.push(PivotTimelineBucket {
                    label: format!("{m_lbl} {y}"),
                    start_date: format_ymd_iso(bs),
                    end_date: format_ymd_iso(be),
                    selected: has_filter && be >= eff_s && bs <= eff_e,
                    has_data: data_dates.iter().any(|&d| d >= bs && d <= be),
                });
                if m == 12 {
                    y += 1;
                    m = 1;
                } else {
                    m += 1;
                }
            }
        }
        TimelineGranularity::Days => {
            let s0 = date_to_serial(lo.0 as i64, lo.1 as i64, lo.2 as i64, false).unwrap_or(1);
            let s1 = date_to_serial(hi.0 as i64, hi.1 as i64, hi.2 as i64, false).unwrap_or(s0);
            let mut cur = s0;
            while cur <= s1 && buckets.len() < MAX_TIMELINE_BUCKETS {
                if let Ok(ymd) = serial_to_date(cur, false) {
                    let iso = format_ymd_iso(ymd);
                    buckets.push(PivotTimelineBucket {
                        label: format!("{:02}/{:02}", ymd.1, ymd.2),
                        start_date: iso.clone(),
                        end_date: iso,
                        selected: has_filter && ymd >= eff_s && ymd <= eff_e,
                        has_data: data_dates.contains(&ymd),
                    });
                }
                cur += 1;
            }
        }
    }

    Ok(PivotTimelineSnapshot {
        timeline_id,
        granularity: tl.granularity,
        min_date: Some(format_ymd_iso(lo)),
        max_date: Some(format_ymd_iso(hi)),
        start_date: tl.start_date.map(format_ymd_iso),
        end_date: tl.end_date.map(format_ymd_iso),
        buckets,
    })
}

/// Extracts all matching underlying `PivotCache` records for a PivotTable cell (or summary cell)
/// for Excel Double-Click Drill-Down / "Show Details".
pub fn extract_pivot_drilldown(
    wb: &Workbook,
    pivot_id: u32,
    coord: CellCoord,
) -> Result<PivotDrillDownResult, GridError> {
    let pt = wb
        .get_pivot_table(pivot_id)
        .ok_or(GridError::PivotTableNotFound(pivot_id))?;
    let cache = wb
        .get_pivot_cache(pt.cache_id)
        .ok_or(GridError::PivotCacheNotFound(pt.cache_id))?;
    let date_1904 = wb.date_1904();

    let loc_tl = pt.location_bounds.map(|(tl, _)| tl).unwrap_or(pt.top_left);
    let data_start_row = loc_tl.row + pt.first_data_row;
    let data_start_col = loc_tl.col + pt.first_data_col;
    let entry = if let Some(direct) = pt.cell_entries.get(&coord) {
        direct.clone()
    } else if coord.row >= data_start_row && coord.col < data_start_col {
        let mut e = pt
            .cell_entries
            .iter()
            .filter(|(c, _)| c.row == coord.row)
            .min_by_key(|(c, _)| c.col)
            .map(|(_, e)| e.clone())
            .ok_or_else(|| {
                GridError::InvalidPivotTable(format!(
                    "cell ({}, {}) is not a drillable PivotTable cell",
                    coord.row, coord.col
                ))
            })?;
        e.col_items.clear();
        e
    } else if coord.col >= data_start_col && coord.row >= loc_tl.row && coord.row < data_start_row {
        let mut e = pt
            .cell_entries
            .iter()
            .filter(|(c, _)| c.col == coord.col)
            .min_by_key(|(c, _)| c.row)
            .map(|(_, e)| e.clone())
            .ok_or_else(|| {
                GridError::InvalidPivotTable(format!(
                    "cell ({}, {}) is not a drillable PivotTable cell",
                    coord.row, coord.col
                ))
            })?;
        e.row_items.clear();
        e
    } else {
        return Err(GridError::InvalidPivotTable(format!(
            "cell ({}, {}) is not a drillable PivotTable data cell",
            coord.row, coord.col
        )));
    };

    let row_levels = build_axis_levels(wb.date_1904(), cache, pt, PivotFieldOrientation::RowField)?;
    let col_levels = build_axis_levels(
        wb.date_1904(),
        cache,
        pt,
        PivotFieldOrientation::ColumnField,
    )?;
    let active_slicers: Vec<&PivotSlicer> = wb
        .pivot_slicers()
        .iter()
        .filter(|s| s.targets_pivot(pt))
        .collect();
    let active_timelines: Vec<&PivotTimeline> = wb
        .pivot_timelines()
        .iter()
        .filter(|tl| tl.targets_pivot(pt))
        .collect();

    let mut hidden_field_filters: Vec<(usize, AxisLevelKind, &PivotFieldSpec)> = Vec::new();
    for fspec in &pt.fields {
        if fspec.selected_items.is_some()
            || !fspec.hidden_items.is_empty()
            || !fspec.filters.is_empty()
        {
            if let Some(fi) = cache
                .field_index(&fspec.name)
                .filter(|&i| cache.fields[i].database_field)
            {
                let eff_g = fspec
                    .grouping
                    .as_ref()
                    .or_else(|| cache.fields[fi].grouping.as_ref());
                let kind = match eff_g {
                    Some(PivotGroupingSpec::Date {
                        levels,
                        start_serial,
                        end_serial,
                    }) => levels.last().map_or(AxisLevelKind::Raw, |&dk| {
                        AxisLevelKind::Date(dk, *start_serial, *end_serial)
                    }),
                    Some(PivotGroupingSpec::Numeric { start, end, by }) => {
                        let (s, e) = resolve_numeric_bounds(cache, fi, *start, *end);
                        AxisLevelKind::Numeric {
                            start: s,
                            end: e,
                            by: *by,
                        }
                    }
                    None => AxisLevelKind::Raw,
                };
                hidden_field_filters.push((fi, kind, fspec));
            }
        }
    }

    fn find_axis_level<'a>(key: &str, levels: &'a [AxisLevel]) -> Option<&'a AxisLevel> {
        levels.iter().find(|l| {
            l.key.eq_ignore_ascii_case(key)
                || l.header.eq_ignore_ascii_case(key)
                || l.aliases.iter().any(|a| a.eq_ignore_ascii_case(key))
        })
    }

    // Collect surviving labels per axis level that has non-label (Value / TopN) filters so
    // Grand Total / Subtotal drill-down honors active TopN/Value filters too.
    let mut visible_axis_allowed: Vec<(&AxisLevel, HashSet<String>)> = Vec::new();
    for (di, lvl) in row_levels.iter().enumerate() {
        if di >= entry.row_items.len()
            && lvl.filters.iter().any(|f| !f.filter_type.is_label_filter())
        {
            let mut kept: HashSet<String> = HashSet::new();
            for ce in pt.cell_entries.values() {
                if !ce.is_row_grand_total {
                    if let Some((_, lbl)) = ce.row_items.get(di) {
                        kept.insert(lbl.to_ascii_lowercase());
                    }
                }
            }
            visible_axis_allowed.push((lvl, kept));
        }
    }
    for (di, lvl) in col_levels.iter().enumerate() {
        if di >= entry.col_items.len()
            && lvl.filters.iter().any(|f| !f.filter_type.is_label_filter())
        {
            let mut kept: HashSet<String> = HashSet::new();
            for ce in pt.cell_entries.values() {
                if !ce.is_col_grand_total {
                    if let Some((_, lbl)) = ce.col_items.get(di) {
                        kept.insert(lbl.to_ascii_lowercase());
                    }
                }
            }
            visible_axis_allowed.push((lvl, kept));
        }
    }

    let db_cols: Vec<(usize, String, Option<String>)> = cache
        .fields
        .iter()
        .enumerate()
        .filter(|(_, f)| f.database_field)
        .map(|(idx, f)| (idx, f.name.clone(), f.num_format.clone()))
        .collect();
    let headers: Vec<String> = db_cols.iter().map(|(_, n, _)| n.clone()).collect();
    if headers.is_empty() {
        return Err(GridError::InvalidPivotTable(
            "PivotCache has no database columns for drill-down".into(),
        ));
    }
    // A file does not keep the formats of the source: its first record has them.
    let first = match cache.source_table.as_deref() {
        Some(name) => wb
            .find_table_by_name(name)
            .map(|(i, t)| (wb.sheet_by_index(i), t.range.0)),
        None => cache
            .source_range
            .and_then(|(tl, _)| Some((wb.sheet(&cache.source_sheet).ok()?, tl))),
    };
    let of_source = |i: usize| {
        let (ws, tl) = first?;
        let at = CellCoord {
            row: tl.row + 1,
            col: tl.col.checked_add(i as u16)?,
        };
        let id = ws.effective_style_id(at);
        let f = &wb.styles().get(id).num_format;
        (!f.is_empty() && !f.eq_ignore_ascii_case("general")).then(|| f.clone())
    };
    let num_formats: Vec<Option<String>> = db_cols
        .iter()
        .map(|(i, _, nf)| nf.clone().or_else(|| of_source(*i)))
        .collect();

    let mut rows: Vec<Vec<PivotCacheValue>> = Vec::new();
    for rec in &cache.records {
        let mut pass = true;
        for (fi, kind, fspec) in &hidden_field_filters {
            let val = rec.get(*fi).unwrap_or(&PivotCacheValue::Missing);
            let (lbl, _) = eval_field_item(val, kind, date_1904);
            if !fspec.allows_item(&lbl)
                || !fspec
                    .filters
                    .iter()
                    .filter(|fl| fl.filter_type.is_label_filter())
                    .all(|fl| fl.matches_label(&lbl))
            {
                pass = false;
                break;
            }
        }
        if !pass {
            continue;
        }
        for (lvl, kept_set) in &visible_axis_allowed {
            let val = rec
                .get(lvl.cache_field_idx)
                .unwrap_or(&PivotCacheValue::Missing);
            let (lbl, _) = eval_field_item(val, &lvl.level_kind, date_1904);
            if !kept_set.contains(&lbl.to_ascii_lowercase()) {
                pass = false;
                break;
            }
        }
        if !pass {
            continue;
        }
        for sl in &active_slicers {
            if let Some(fi) = cache.field_index(&sl.field_name) {
                let val = rec.get(fi).unwrap_or(&PivotCacheValue::Missing);
                let (lbl, _) = eval_field_item(val, &AxisLevelKind::Raw, date_1904);
                if !sl.allows_item(&lbl) {
                    pass = false;
                    break;
                }
            }
        }
        if !pass {
            continue;
        }
        for tl in &active_timelines {
            if let Some(fi) = cache.field_index(&tl.field_name) {
                let val = rec.get(fi).unwrap_or(&PivotCacheValue::Missing);
                if !tl.allows_ymd(parse_pivot_item_date_ymd(val, date_1904)) {
                    pass = false;
                    break;
                }
            }
        }
        if !pass {
            continue;
        }
        for (axis_key, expected_item) in &entry.row_items {
            if let Some(lvl) = find_axis_level(axis_key, &row_levels) {
                let val = rec
                    .get(lvl.cache_field_idx)
                    .unwrap_or(&PivotCacheValue::Missing);
                let (lbl, _) = eval_field_item(val, &lvl.level_kind, date_1904);
                if !lbl.eq_ignore_ascii_case(expected_item) {
                    pass = false;
                    break;
                }
            }
        }
        if !pass {
            continue;
        }
        for (axis_key, expected_item) in &entry.col_items {
            if let Some(lvl) = find_axis_level(axis_key, &col_levels) {
                let val = rec
                    .get(lvl.cache_field_idx)
                    .unwrap_or(&PivotCacheValue::Missing);
                let (lbl, _) = eval_field_item(val, &lvl.level_kind, date_1904);
                if !lbl.eq_ignore_ascii_case(expected_item) {
                    pass = false;
                    break;
                }
            }
        }
        if !pass {
            continue;
        }
        rows.push(
            db_cols
                .iter()
                .map(|(ci, _, _)| rec.get(*ci).cloned().unwrap_or(PivotCacheValue::Missing))
                .collect(),
        );
    }

    let mut idx = 1usize;
    let mut sheet_name = format!("Detail{idx}");
    while wb.sheet(&sheet_name).is_ok() {
        idx += 1;
        sheet_name = format!("Detail{idx}");
    }

    let record_count = rows.len();
    Ok(PivotDrillDownResult {
        sheet_name,
        headers,
        rows,
        num_formats,
        record_count,
    })
}

/// Derives dynamic live `ChartSeries` from a linked `PivotTable` for `PivotChart`.
pub fn build_pivot_chart_series(
    wb: &Workbook,
    ps: &super::chart::PivotChartSource,
    style_overrides: &[super::chart::ChartSeries],
) -> Vec<super::chart::ChartSeries> {
    use super::chart::ChartSeries;

    let pt = wb.get_pivot_table(ps.pivot_table_id).or_else(|| {
        let bare = ps
            .pivot_name
            .trim()
            .rsplit('!')
            .next()
            .unwrap_or(ps.pivot_name.trim())
            .trim();
        wb.pivot_tables()
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(bare))
    });
    let Some(pt) = pt else {
        return Vec::new();
    };
    let Some((loc_tl, loc_br)) = pt.location_bounds else {
        return Vec::new();
    };
    let data_start_r = loc_tl.row + pt.first_data_row;
    let data_start_c = loc_tl.col + pt.first_data_col;
    if data_start_r > loc_br.row || data_start_c > loc_br.col {
        return Vec::new();
    }

    let collapsed_rows: HashSet<u32> = pt
        .expand_buttons
        .iter()
        .filter(|b| b.collapsed)
        .map(|b| b.coord.row)
        .collect();

    // Collect candidate rows (exclude grand totals, blank separators, and non-collapsed subtotals if detail rows exist)
    let mut all_valid_rows: Vec<(u32, String, bool)> = Vec::new();
    for r in data_start_r..=loc_br.row {
        let Some(first_e) = pt.cell_entries.get(&CellCoord {
            row: r,
            col: data_start_c,
        }) else {
            continue;
        };
        if first_e.is_row_grand_total || first_e.is_row_blank_parent {
            continue;
        }
        let cat = if first_e.row_items.is_empty() {
            "Total".to_string()
        } else {
            first_e
                .row_items
                .iter()
                .map(|(_, lbl)| lbl.as_str())
                .collect::<Vec<_>>()
                .join(" - ")
        };
        let skip_sub = first_e.is_row_subtotal && !collapsed_rows.contains(&r);
        all_valid_rows.push((r, cat, skip_sub));
    }
    let has_non_sub = all_valid_rows.iter().any(|(_, _, skip)| !*skip);
    let kept_rows: Vec<(u32, String)> = all_valid_rows
        .into_iter()
        .filter(|(_, _, skip)| !has_non_sub || !*skip)
        .map(|(r, cat, _)| (r, cat))
        .collect();
    if kept_rows.is_empty() {
        return Vec::new();
    }

    let sample_row = kept_rows[0].0;
    let mut kept_cols: Vec<(u16, String)> = Vec::new();
    for c in data_start_c..=loc_br.col {
        let Some(e) = pt.cell_entries.get(&CellCoord {
            row: sample_row,
            col: c,
        }) else {
            continue;
        };
        if e.is_col_grand_total || e.is_col_subtotal {
            continue;
        }
        let df_cap = pt.data_fields.get(e.data_field_idx).map_or_else(
            || format!("Series {}", kept_cols.len() + 1),
            |df| df.caption.clone(),
        );
        let col_lbl = e
            .col_items
            .iter()
            .map(|(_, v)| v.as_str())
            .collect::<Vec<_>>()
            .join(" - ");
        let ser_name = if col_lbl.is_empty() {
            df_cap
        } else if pt.data_fields.len() <= 1 {
            col_lbl
        } else {
            format!("{col_lbl} - {df_cap}")
        };
        kept_cols.push((c, ser_name));
    }
    if kept_cols.is_empty() {
        return Vec::new();
    }

    let categories: Vec<String> = kept_rows.iter().map(|(_, cat)| cat.clone()).collect();
    let mut out = Vec::with_capacity(kept_cols.len());
    for (idx, (c, ser_name)) in kept_cols.into_iter().enumerate() {
        let mut ser = style_overrides
            .get(idx)
            .cloned()
            .unwrap_or_else(ChartSeries::default);
        ser.name = Some(ser_name);
        ser.name_formula = None;
        ser.categories_formula = None;
        ser.values_formula = String::new();
        ser.cached_categories = categories.clone();
        ser.cached_values = kept_rows
            .iter()
            .map(|(r, _)| {
                pt.cell_entries
                    .get(&CellCoord { row: *r, col: c })
                    .and_then(|e| match e.value {
                        CellValue::Number(n) if n.is_finite() => Some(n),
                        _ => None,
                    })
            })
            .collect();
        out.push(ser);
    }
    out
}
