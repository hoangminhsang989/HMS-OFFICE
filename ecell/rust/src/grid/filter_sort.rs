use std::cmp::Ordering;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::ops::ControlFlow;

use serde::{Deserialize, Serialize};

use crate::format::parser::{parse_format, SectionKind};
use crate::format::{serial_to_date, serial_to_hms, today_serial, weekday_sun0};
use crate::{MAX_COLS, MAX_ROWS};

use super::cell::{CellRecord, CellValue, StoredValue};
use super::coord::CellCoord;
use super::search::wildcard_matches;
use super::sheet::Worksheet;
use super::style::{FillPattern, StyleTable};
use super::workbook::{format_record_display_at, SharedStringTable, Workbook, WorkbookOptions};
use super::GridError;

const MONTH_NAMES: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];

const fn default_true() -> bool {
    true
}

typelib_enum! {
    /// AutoFilter operator matching Excel `XlAutoFilterOperator`.
    pub enum AutoFilterOperator (default = And) {
        And => ("and", "xlAnd", 1),
        Or => ("or", "xlOr", 2),
        Top10Items => ("top10_items", "xlTop10Items", 3),
        Bottom10Items => ("bottom10_items", "xlBottom10Items", 4),
        Top10Percent => ("top10_percent", "xlTop10Percent", 5),
        Bottom10Percent => ("bottom10_percent", "xlBottom10Percent", 6),
        FilterValues => ("filter_values", "xlFilterValues", 7),
        FilterCellColor => ("filter_cell_color", "xlFilterCellColor", 8),
        FilterFontColor => ("filter_font_color", "xlFilterFontColor", 9),
        FilterIcon => ("filter_icon", "xlFilterIcon", 10),
        FilterDynamic => ("filter_dynamic", "xlFilterDynamic", 11),
        FilterNoFill => ("filter_no_fill", "xlFilterNoFill", 12),
        FilterAutomaticFontColor => ("filter_automatic_font_color", "xlFilterAutomaticFontColor", 13),
        FilterNoIcon => ("filter_no_icon", "xlFilterNoIcon", 14),
    }
}

typelib_enum! {
    /// Dynamic AutoFilter criteria matching Excel `XlDynamicFilterCriteria`.
    pub enum DynamicFilterCriteria (default = AboveAverage) {
        Today => ("today", "xlFilterToday", 1),
        Yesterday => ("yesterday", "xlFilterYesterday", 2),
        Tomorrow => ("tomorrow", "xlFilterTomorrow", 3),
        ThisWeek => ("this_week", "xlFilterThisWeek", 4),
        LastWeek => ("last_week", "xlFilterLastWeek", 5),
        NextWeek => ("next_week", "xlFilterNextWeek", 6),
        ThisMonth => ("this_month", "xlFilterThisMonth", 7),
        LastMonth => ("last_month", "xlFilterLastMonth", 8),
        NextMonth => ("next_month", "xlFilterNextMonth", 9),
        ThisQuarter => ("this_quarter", "xlFilterThisQuarter", 10),
        LastQuarter => ("last_quarter", "xlFilterLastQuarter", 11),
        NextQuarter => ("next_quarter", "xlFilterNextQuarter", 12),
        ThisYear => ("this_year", "xlFilterThisYear", 13),
        LastYear => ("last_year", "xlFilterLastYear", 14),
        NextYear => ("next_year", "xlFilterNextYear", 15),
        YearToDate => ("year_to_date", "xlFilterYearToDate", 16),
        AllDatesInPeriodQuarter1 => ("all_dates_in_period_quarter1", "xlFilterAllDatesInPeriodQuarter1", 17),
        AllDatesInPeriodQuarter2 => ("all_dates_in_period_quarter2", "xlFilterAllDatesInPeriodQuarter2", 18),
        AllDatesInPeriodQuarter3 => ("all_dates_in_period_quarter3", "xlFilterAllDatesInPeriodQuarter3", 19),
        AllDatesInPeriodQuarter4 => ("all_dates_in_period_quarter4", "xlFilterAllDatesInPeriodQuarter4", 20),
        AllDatesInPeriodJanuary => ("all_dates_in_period_january", "xlFilterAllDatesInPeriodJanuary", 21),
        AllDatesInPeriodFebruary => ("all_dates_in_period_february", "xlFilterAllDatesInPeriodFebruray", 22),
        AllDatesInPeriodMarch => ("all_dates_in_period_march", "xlFilterAllDatesInPeriodMarch", 23),
        AllDatesInPeriodApril => ("all_dates_in_period_april", "xlFilterAllDatesInPeriodApril", 24),
        AllDatesInPeriodMay => ("all_dates_in_period_may", "xlFilterAllDatesInPeriodMay", 25),
        AllDatesInPeriodJune => ("all_dates_in_period_june", "xlFilterAllDatesInPeriodJune", 26),
        AllDatesInPeriodJuly => ("all_dates_in_period_july", "xlFilterAllDatesInPeriodJuly", 27),
        AllDatesInPeriodAugust => ("all_dates_in_period_august", "xlFilterAllDatesInPeriodAugust", 28),
        AllDatesInPeriodSeptember => ("all_dates_in_period_september", "xlFilterAllDatesInPeriodSeptember", 29),
        AllDatesInPeriodOctober => ("all_dates_in_period_october", "xlFilterAllDatesInPeriodOctober", 30),
        AllDatesInPeriodNovember => ("all_dates_in_period_november", "xlFilterAllDatesInPeriodNovember", 31),
        AllDatesInPeriodDecember => ("all_dates_in_period_december", "xlFilterAllDatesInPeriodDecember", 32),
        AboveAverage => ("above_average", "xlFilterAboveAverage", 33),
        BelowAverage => ("below_average", "xlFilterBelowAverage", 34),
    }
}

impl DynamicFilterCriteria {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Today => "today",
            Self::Yesterday => "yesterday",
            Self::Tomorrow => "tomorrow",
            Self::ThisWeek => "thisWeek",
            Self::LastWeek => "lastWeek",
            Self::NextWeek => "nextWeek",
            Self::ThisMonth => "thisMonth",
            Self::LastMonth => "lastMonth",
            Self::NextMonth => "nextMonth",
            Self::ThisQuarter => "thisQuarter",
            Self::LastQuarter => "lastQuarter",
            Self::NextQuarter => "nextQuarter",
            Self::ThisYear => "thisYear",
            Self::LastYear => "lastYear",
            Self::NextYear => "nextYear",
            Self::YearToDate => "yearToDate",
            Self::AllDatesInPeriodQuarter1 => "Q1",
            Self::AllDatesInPeriodQuarter2 => "Q2",
            Self::AllDatesInPeriodQuarter3 => "Q3",
            Self::AllDatesInPeriodQuarter4 => "Q4",
            Self::AllDatesInPeriodJanuary => "M1",
            Self::AllDatesInPeriodFebruary => "M2",
            Self::AllDatesInPeriodMarch => "M3",
            Self::AllDatesInPeriodApril => "M4",
            Self::AllDatesInPeriodMay => "M5",
            Self::AllDatesInPeriodJune => "M6",
            Self::AllDatesInPeriodJuly => "M7",
            Self::AllDatesInPeriodAugust => "M8",
            Self::AllDatesInPeriodSeptember => "M9",
            Self::AllDatesInPeriodOctober => "M10",
            Self::AllDatesInPeriodNovember => "M11",
            Self::AllDatesInPeriodDecember => "M12",
            Self::AboveAverage => "aboveAverage",
            Self::BelowAverage => "belowAverage",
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
            "tomorrow" => Some(Self::Tomorrow),
            "thisweek" => Some(Self::ThisWeek),
            "lastweek" => Some(Self::LastWeek),
            "nextweek" => Some(Self::NextWeek),
            "thismonth" => Some(Self::ThisMonth),
            "lastmonth" => Some(Self::LastMonth),
            "nextmonth" => Some(Self::NextMonth),
            "thisquarter" => Some(Self::ThisQuarter),
            "lastquarter" => Some(Self::LastQuarter),
            "nextquarter" => Some(Self::NextQuarter),
            "thisyear" => Some(Self::ThisYear),
            "lastyear" => Some(Self::LastYear),
            "nextyear" => Some(Self::NextYear),
            "yeartodate" => Some(Self::YearToDate),
            "q1" => Some(Self::AllDatesInPeriodQuarter1),
            "q2" => Some(Self::AllDatesInPeriodQuarter2),
            "q3" => Some(Self::AllDatesInPeriodQuarter3),
            "q4" => Some(Self::AllDatesInPeriodQuarter4),
            "m1" => Some(Self::AllDatesInPeriodJanuary),
            "m2" | "xlfilteralldatesinperiodfebruary" => Some(Self::AllDatesInPeriodFebruary),
            "m3" => Some(Self::AllDatesInPeriodMarch),
            "m4" => Some(Self::AllDatesInPeriodApril),
            "m5" => Some(Self::AllDatesInPeriodMay),
            "m6" => Some(Self::AllDatesInPeriodJune),
            "m7" => Some(Self::AllDatesInPeriodJuly),
            "m8" => Some(Self::AllDatesInPeriodAugust),
            "m9" => Some(Self::AllDatesInPeriodSeptember),
            "m10" => Some(Self::AllDatesInPeriodOctober),
            "m11" => Some(Self::AllDatesInPeriodNovember),
            "m12" => Some(Self::AllDatesInPeriodDecember),
            "aboveaverage" => Some(Self::AboveAverage),
            "belowaverage" => Some(Self::BelowAverage),
            _ => None,
        };
        matched.ok_or_else(|| GridError::InvalidFilterRule(format!("unknown dynamic filter '{s}'")))
    }
}

typelib_enum! {
    /// Date grouping level matching Excel `XlFilterAllDatesInPeriod`.
    pub enum FilterDateGroup (default = Day) {
        Year => ("year", "xlFilterAllDatesInPeriodYear", 0),
        Month => ("month", "xlFilterAllDatesInPeriodMonth", 1),
        Day => ("day", "xlFilterAllDatesInPeriodDay", 2),
        Hour => ("hour", "xlFilterAllDatesInPeriodHour", 3),
        Minute => ("minute", "xlFilterAllDatesInPeriodMinute", 4),
        Second => ("second", "xlFilterAllDatesInPeriodSecond", 5),
    }
}

impl FilterDateGroup {
    pub const fn as_ooxml_str(self) -> &'static str {
        self.as_str()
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
        Err(GridError::InvalidFilterRule(format!(
            "unknown date grouping '{s}'"
        )))
    }
}

typelib_enum! {
    /// Sort direction matching Excel `XlSortOrder`.
    pub enum SortOrder (default = Ascending) {
        Ascending => ("ascending", "xlAscending", 1),
        Descending => ("descending", "xlDescending", 2),
    }
}

impl SortOrder {
    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if let Some(v) = Self::parse_str(norm) {
            return Ok(v);
        }
        if norm.eq_ignore_ascii_case("asc") {
            return Ok(Self::Ascending);
        }
        if norm.eq_ignore_ascii_case("desc") {
            return Ok(Self::Descending);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        Err(GridError::InvalidSortSpec(format!(
            "unknown SortOrder '{s}'"
        )))
    }
}

typelib_enum! {
    /// Sort criterion kind matching Excel `XlSortOn`.
    pub enum SortOn (default = Values) {
        Values => ("values", "xlSortOnValues", 0),
        CellColor => ("cell_color", "xlSortOnCellColor", 1),
        FontColor => ("font_color", "xlSortOnFontColor", 2),
        Icon => ("icon", "xlSortOnIcon", 3),
    }
}

impl SortOn {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Values => "value",
            Self::CellColor => "cellColor",
            Self::FontColor => "fontColor",
            Self::Icon => "icon",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if let Some(v) = Self::parse_str(norm) {
            return Ok(v);
        }
        if norm.eq_ignore_ascii_case("value") {
            return Ok(Self::Values);
        }
        if norm.eq_ignore_ascii_case("cellcolor") {
            return Ok(Self::CellColor);
        }
        if norm.eq_ignore_ascii_case("fontcolor") {
            return Ok(Self::FontColor);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        Err(GridError::InvalidSortSpec(format!("unknown SortOn '{s}'")))
    }
}

/// Date hierarchy item inside `<filters><dateGroupItem .../></filters>`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DateGroupItem {
    #[serde(default)]
    pub grouping: FilterDateGroup,
    pub year: i32,
    #[serde(default)]
    pub month: Option<u32>,
    #[serde(default)]
    pub day: Option<u32>,
    #[serde(default)]
    pub hour: Option<u32>,
    #[serde(default)]
    pub minute: Option<u32>,
    #[serde(default)]
    pub second: Option<u32>,
}

impl DateGroupItem {
    pub fn matches_serial(&self, serial_f64: f64, date_1904: bool) -> bool {
        if !serial_f64.is_finite() || serial_f64 < 0.0 {
            return false;
        }
        let Ok((y, m, d)) = serial_to_date(serial_f64.floor() as i64, date_1904) else {
            return false;
        };
        if y != self.year {
            return false;
        }
        match self.grouping {
            FilterDateGroup::Year => true,
            FilterDateGroup::Month => self.month == Some(m),
            FilterDateGroup::Day => self.month == Some(m) && self.day == Some(d),
            FilterDateGroup::Hour | FilterDateGroup::Minute | FilterDateGroup::Second => {
                if self.month != Some(m) || self.day != Some(d) {
                    return false;
                }
                let Ok((hh, mm, ss)) = serial_to_hms(serial_f64, date_1904) else {
                    return false;
                };
                match self.grouping {
                    FilterDateGroup::Hour => self.hour == Some(hh),
                    FilterDateGroup::Minute => self.hour == Some(hh) && self.minute == Some(mm),
                    FilterDateGroup::Second => {
                        self.hour == Some(hh) && self.minute == Some(mm) && self.second == Some(ss)
                    }
                    _ => false,
                }
            }
        }
    }
}

/// Comparison operator for `<customFilter operator="..." val="..."/>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub enum CustomFilterOp {
    #[default]
    Equals,
    NotEquals,
    Greater,
    GreaterEqual,
    Less,
    LessEqual,
}

impl CustomFilterOp {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Equals => "equals",
            Self::NotEquals => "not_equals",
            Self::Greater => "greater",
            Self::GreaterEqual => "greater_equal",
            Self::Less => "less",
            Self::LessEqual => "less_equal",
        }
    }

    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Equals => "equal",
            Self::NotEquals => "notEqual",
            Self::Greater => "greaterThan",
            Self::GreaterEqual => "greaterThanOrEqual",
            Self::Less => "lessThan",
            Self::LessEqual => "lessThanOrEqual",
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "=" | "==" | "eq" | "equal" | "equals" => Ok(Self::Equals),
            "<>" | "!=" | "ne" | "notequal" | "not_equal" | "not_equals" => Ok(Self::NotEquals),
            ">" | "gt" | "greater" | "greaterthan" | "greater_than" => Ok(Self::Greater),
            ">=" | "ge" | "gte" | "greaterequal" | "greater_equal" | "greaterthanorequal" => {
                Ok(Self::GreaterEqual)
            }
            "<" | "lt" | "less" | "lessthan" | "less_than" => Ok(Self::Less),
            "<=" | "le" | "lte" | "lessequal" | "less_equal" | "lessthanorequal" => {
                Ok(Self::LessEqual)
            }
            _ => Err(GridError::InvalidFilterRule(format!(
                "unknown custom filter operator '{s}'"
            ))),
        }
    }
}

/// Single condition inside a custom AutoFilter.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct CustomFilterCriterion {
    #[serde(default)]
    pub op: CustomFilterOp,
    pub val: String,
}

impl CustomFilterCriterion {
    /// Parses a custom criterion from operator string and value, expanding Excel text shorthands
    /// (`begins_with`, `ends_with`, `contains`, and negated forms) into wildcard `Equals`/`NotEquals`.
    pub fn from_shorthand(op_str: &str, val: &str) -> Result<Self, GridError> {
        let low = op_str.trim().to_ascii_lowercase();
        let (op, norm_val) = match low.as_str() {
            "begins_with" | "starts_with" => (CustomFilterOp::Equals, format!("{val}*")),
            "does_not_begin_with" | "not_starts_with" => {
                (CustomFilterOp::NotEquals, format!("{val}*"))
            }
            "ends_with" => (CustomFilterOp::Equals, format!("*{val}")),
            "does_not_end_with" | "not_ends_with" => (CustomFilterOp::NotEquals, format!("*{val}")),
            "contains" => (CustomFilterOp::Equals, format!("*{val}*")),
            "does_not_contain" | "not_contains" => (CustomFilterOp::NotEquals, format!("*{val}*")),
            _ => (CustomFilterOp::parse_flexible(op_str)?, val.to_string()),
        };
        Ok(Self { op, val: norm_val })
    }
}

/// Per-column filter rule inside an `AutoFilterState`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
pub enum FilterColumnRule {
    Values {
        #[serde(default)]
        values: Vec<String>,
        #[serde(default)]
        include_blank: bool,
        #[serde(default)]
        date_groups: Vec<DateGroupItem>,
    },
    Custom {
        criteria: Vec<CustomFilterCriterion>,
        #[serde(default)]
        and_mode: bool,
    },
    Top10 {
        #[serde(default = "default_true")]
        top: bool,
        #[serde(default)]
        percent: bool,
        val: f64,
        #[serde(default)]
        filter_val: Option<f64>,
    },
    Dynamic {
        criteria: DynamicFilterCriteria,
        #[serde(default)]
        val: Option<f64>,
        #[serde(default)]
        max_val: Option<f64>,
    },
    Color {
        #[serde(default)]
        target_rgb: Option<u32>,
        #[serde(default)]
        is_font: bool,
    },
}

impl FilterColumnRule {
    pub fn operator(&self) -> AutoFilterOperator {
        match self {
            Self::Values { .. } => AutoFilterOperator::FilterValues,
            Self::Custom { and_mode, .. } => {
                if *and_mode {
                    AutoFilterOperator::And
                } else {
                    AutoFilterOperator::Or
                }
            }
            Self::Top10 { top, percent, .. } => match (*top, *percent) {
                (true, false) => AutoFilterOperator::Top10Items,
                (false, false) => AutoFilterOperator::Bottom10Items,
                (true, true) => AutoFilterOperator::Top10Percent,
                (false, true) => AutoFilterOperator::Bottom10Percent,
            },
            Self::Dynamic { .. } => AutoFilterOperator::FilterDynamic,
            Self::Color {
                target_rgb,
                is_font,
            } => match (*is_font, *target_rgb) {
                (false, Some(_)) => AutoFilterOperator::FilterCellColor,
                (false, None) => AutoFilterOperator::FilterNoFill,
                (true, Some(_)) => AutoFilterOperator::FilterFontColor,
                (true, None) => AutoFilterOperator::FilterAutomaticFontColor,
            },
        }
    }
}

/// Single key inside a multi-column `SortSpec`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SortKey {
    pub col_offset: u16,
    #[serde(default)]
    pub order: SortOrder,
    #[serde(default)]
    pub sort_on: SortOn,
    #[serde(default)]
    pub target_rgb: Option<u32>,
    #[serde(default)]
    pub case_sensitive: bool,
    #[serde(default)]
    pub custom_list: Option<Vec<String>>,
}

/// Multi-column sort specification (`<sortState>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SortSpec {
    pub range: (CellCoord, CellCoord),
    pub keys: Vec<SortKey>,
    #[serde(default = "default_true")]
    pub has_header: bool,
    #[serde(default)]
    pub case_sensitive: bool,
}

/// Active AutoFilter state stored on a `Worksheet` or `ExcelTable`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct AutoFilterState {
    pub range: (CellCoord, CellCoord),
    #[serde(default)]
    pub columns: HashMap<u16, FilterColumnRule>,
    #[serde(default)]
    pub sort_state: Option<SortSpec>,
}

impl AutoFilterState {
    pub fn new(tl: CellCoord, br: CellCoord) -> Self {
        Self {
            range: (
                CellCoord {
                    row: tl.row.min(br.row),
                    col: tl.col.min(br.col),
                },
                CellCoord {
                    row: tl.row.max(br.row),
                    col: tl.col.max(br.col),
                },
            ),
            columns: HashMap::new(),
            sort_state: None,
        }
    }

    pub fn col_count(&self) -> u16 {
        self.range.1.col.saturating_sub(self.range.0.col) + 1
    }

    pub fn data_row_range(&self) -> Option<(u32, u32)> {
        let start = self.range.0.row.checked_add(1)?;
        (start <= self.range.1.row).then_some((start, self.range.1.row))
    }

    pub fn has_active_filters(&self) -> bool {
        !self.columns.is_empty()
    }
}

/// Unique value checklist entry returned by `get_column_filter_options`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ColumnUniqueValueOption {
    pub value: String,
    pub count: usize,
    pub checked: bool,
    #[serde(default)]
    pub is_date: bool,
}

/// Day node inside `ColumnFilterOptions::date_tree`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FilterDateDayOption {
    pub day: u32,
    pub count: usize,
    pub checked: bool,
}

/// Month node inside `ColumnFilterOptions::date_tree`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FilterDateMonthOption {
    pub month: u32,
    pub name: String,
    pub count: usize,
    pub checked: bool,
    pub days: Vec<FilterDateDayOption>,
}

/// Year node inside `ColumnFilterOptions::date_tree`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FilterDateYearOption {
    pub year: i32,
    pub count: usize,
    pub checked: bool,
    pub months: Vec<FilterDateMonthOption>,
}

/// Header dropdown metadata returned by `get_column_filter_options`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ColumnFilterOptions {
    pub col_id: u16,
    pub abs_col: u16,
    pub header: String,
    pub total_rows: usize,
    pub blank_count: usize,
    pub blank_checked: bool,
    pub unique_values: Vec<ColumnUniqueValueOption>,
    pub date_tree: Vec<FilterDateYearOption>,
    pub fill_colors: Vec<u32>,
    pub font_colors: Vec<u32>,
    pub has_no_fill: bool,
    pub has_auto_font: bool,
    pub active_rule: Option<FilterColumnRule>,
}

/// Returns `true` if `num_format` formats numbers as dates/times (`SectionKind::DateTime`).
pub fn is_date_num_format(num_format: &str) -> bool {
    if num_format.is_empty() || num_format.eq_ignore_ascii_case("general") {
        return false;
    }
    parse_format(num_format)
        .map(|parsed| {
            parsed
                .sections
                .iter()
                .any(|s| s.kind == SectionKind::DateTime)
        })
        .unwrap_or(false)
}

#[derive(Clone)]
struct CellFilterSample {
    value: CellValue,
    display: String,
    is_blank: bool,
    is_date_fmt: bool,
    fill_rgb: Option<u32>,
    font_rgb: Option<u32>,
}

fn resolve_cell_value(rec: Option<&CellRecord>, sst: &SharedStringTable) -> CellValue {
    let Some(r) = rec else {
        return CellValue::Empty;
    };
    match &r.value {
        StoredValue::Empty => CellValue::Empty,
        StoredValue::Number(n) => CellValue::Number(*n),
        StoredValue::SharedText(id) => {
            CellValue::Text(sst.get(*id).map(str::to_owned).unwrap_or_default())
        }
        StoredValue::InlineText(s) => CellValue::Text(s.clone()),
        StoredValue::Bool(b) => CellValue::Bool(*b),
        StoredValue::Error(e) => CellValue::Error(*e),
    }
}

fn sample_cell_for_filter(
    ws: &Worksheet,
    row: u32,
    col: u16,
    styles: &StyleTable,
    sst: &SharedStringTable,
    date_1904: bool,
) -> CellFilterSample {
    let coord = CellCoord { row, col };
    let rec_opt = ws.get_record(coord);
    let value = resolve_cell_value(rec_opt, sst);
    let sid = rec_opt
        .map(|r| r.style_id)
        .filter(|&id| id != 0)
        .unwrap_or_else(|| ws.effective_style_id(coord));
    let style = styles.get(sid);
    let fill_rgb = if style.fill.pattern == FillPattern::None {
        None
    } else {
        style.fill.fg_rgb
    };
    let font_rgb = style.font.color_rgb;
    let is_date_fmt = is_date_num_format(&style.num_format);
    let display = match rec_opt {
        Some(rec) => format_record_display_at(ws, coord, rec, styles, sst, date_1904).0,
        None => String::new(),
    };
    let is_blank = match &value {
        CellValue::Empty => true,
        CellValue::Text(s) => s.is_empty(),
        _ => false,
    };
    CellFilterSample {
        value,
        display,
        is_blank,
        is_date_fmt,
        fill_rgb,
        font_rgb,
    }
}

fn parse_iso_date_serial(text: &str, date_1904: bool) -> Option<f64> {
    let trimmed = text.trim();
    let parts: Vec<&str> = trimmed.split('-').collect();
    if parts.len() != 3 {
        return None;
    }
    let y = parts[0].parse::<i64>().ok()?;
    let m = parts[1].parse::<i64>().ok()?;
    let d = parts[2].parse::<i64>().ok()?;
    if !(1..=12).contains(&m) || !(1..=31).contains(&d) {
        return None;
    }
    crate::format::date_to_serial(y, m, d, date_1904)
        .ok()
        .map(|s| s as f64)
}

fn matches_custom_criterion(
    sample: &CellFilterSample,
    crit: &CustomFilterCriterion,
    date_1904: bool,
) -> bool {
    let target_trim = crit.val.trim();
    let target_num = target_trim.parse::<f64>().ok().filter(|n| n.is_finite());

    if crit.op == CustomFilterOp::Equals || crit.op == CustomFilterOp::NotEquals {
        let eq_match = if crit.val.is_empty() {
            sample.is_blank
        } else if sample.is_blank {
            false
        } else if let (CellValue::Number(cn), Some(tn)) = (&sample.value, target_num) {
            (*cn - tn).abs() <= 1e-12 || sample.display.eq_ignore_ascii_case(target_trim)
        } else if sample.is_date_fmt {
            if let (CellValue::Number(cn), Some(ds)) =
                (&sample.value, parse_iso_date_serial(target_trim, date_1904))
            {
                (cn.floor() - ds).abs() <= 1e-9
                    || wildcard_matches(&sample.display, &crit.val, false, true)
            } else {
                wildcard_matches(&sample.display, &crit.val, false, true)
            }
        } else {
            wildcard_matches(&sample.display, &crit.val, false, true)
        };
        return if crit.op == CustomFilterOp::Equals {
            eq_match
        } else {
            !eq_match
        };
    }

    if sample.is_blank {
        return false;
    }

    let cmp_opt = match &sample.value {
        CellValue::Number(cn) => {
            if let Some(tn) = target_num {
                cn.partial_cmp(&tn)
            } else if sample.is_date_fmt {
                parse_iso_date_serial(target_trim, date_1904).and_then(|ds| cn.partial_cmp(&ds))
            } else {
                None
            }
        }
        CellValue::Text(_) => {
            if target_num.is_some() {
                None
            } else {
                Some(sample.display.to_lowercase().cmp(&crit.val.to_lowercase()))
            }
        }
        CellValue::Bool(_) | CellValue::Error(_) | CellValue::Empty => None,
    };

    let Some(ord) = cmp_opt else {
        return false;
    };
    match crit.op {
        CustomFilterOp::Greater => ord == Ordering::Greater,
        CustomFilterOp::GreaterEqual => ord != Ordering::Less,
        CustomFilterOp::Less => ord == Ordering::Less,
        CustomFilterOp::LessEqual => ord != Ordering::Greater,
        CustomFilterOp::Equals | CustomFilterOp::NotEquals => unreachable!(),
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

fn prev_quarter(y: i32, q0: u32) -> (i32, u32) {
    if q0 == 0 {
        (y - 1, 3)
    } else {
        (y, q0 - 1)
    }
}

fn next_quarter(y: i32, q0: u32) -> (i32, u32) {
    if q0 >= 3 {
        (y + 1, 0)
    } else {
        (y, q0 + 1)
    }
}

fn matches_dynamic_date(
    serial_f64: f64,
    criteria: DynamicFilterCriteria,
    today: i64,
    date_1904: bool,
) -> bool {
    if !serial_f64.is_finite() || serial_f64 < 0.0 {
        return false;
    }
    let serial = serial_f64.floor() as i64;
    let Ok((y, m, _d)) = serial_to_date(serial, date_1904) else {
        return false;
    };
    let Ok((ty, tm, _td)) = serial_to_date(today, date_1904) else {
        return false;
    };
    let wd = weekday_sun0(today, date_1904).unwrap_or(0);
    let week_start = today - wd;
    let week_end = week_start + 6;
    let q0 = (m - 1) / 3;
    let tq0 = (tm - 1) / 3;

    match criteria {
        DynamicFilterCriteria::Today => serial == today,
        DynamicFilterCriteria::Yesterday => serial == today - 1,
        DynamicFilterCriteria::Tomorrow => serial == today + 1,
        DynamicFilterCriteria::ThisWeek => (week_start..=week_end).contains(&serial),
        DynamicFilterCriteria::LastWeek => ((week_start - 7)..=(week_start - 1)).contains(&serial),
        DynamicFilterCriteria::NextWeek => ((week_end + 1)..=(week_end + 7)).contains(&serial),
        DynamicFilterCriteria::ThisMonth => y == ty && m == tm,
        DynamicFilterCriteria::LastMonth => {
            let (py, pm) = prev_month(ty, tm);
            y == py && m == pm
        }
        DynamicFilterCriteria::NextMonth => {
            let (ny, nm) = next_month(ty, tm);
            y == ny && m == nm
        }
        DynamicFilterCriteria::ThisQuarter => y == ty && q0 == tq0,
        DynamicFilterCriteria::LastQuarter => {
            let (py, pq) = prev_quarter(ty, tq0);
            y == py && q0 == pq
        }
        DynamicFilterCriteria::NextQuarter => {
            let (ny, nq) = next_quarter(ty, tq0);
            y == ny && q0 == nq
        }
        DynamicFilterCriteria::ThisYear => y == ty,
        DynamicFilterCriteria::LastYear => y == ty - 1,
        DynamicFilterCriteria::NextYear => y == ty + 1,
        DynamicFilterCriteria::YearToDate => y == ty && serial <= today,
        DynamicFilterCriteria::AllDatesInPeriodQuarter1 => q0 == 0,
        DynamicFilterCriteria::AllDatesInPeriodQuarter2 => q0 == 1,
        DynamicFilterCriteria::AllDatesInPeriodQuarter3 => q0 == 2,
        DynamicFilterCriteria::AllDatesInPeriodQuarter4 => q0 == 3,
        DynamicFilterCriteria::AllDatesInPeriodJanuary => m == 1,
        DynamicFilterCriteria::AllDatesInPeriodFebruary => m == 2,
        DynamicFilterCriteria::AllDatesInPeriodMarch => m == 3,
        DynamicFilterCriteria::AllDatesInPeriodApril => m == 4,
        DynamicFilterCriteria::AllDatesInPeriodMay => m == 5,
        DynamicFilterCriteria::AllDatesInPeriodJune => m == 6,
        DynamicFilterCriteria::AllDatesInPeriodJuly => m == 7,
        DynamicFilterCriteria::AllDatesInPeriodAugust => m == 8,
        DynamicFilterCriteria::AllDatesInPeriodSeptember => m == 9,
        DynamicFilterCriteria::AllDatesInPeriodOctober => m == 10,
        DynamicFilterCriteria::AllDatesInPeriodNovember => m == 11,
        DynamicFilterCriteria::AllDatesInPeriodDecember => m == 12,
        DynamicFilterCriteria::AboveAverage | DynamicFilterCriteria::BelowAverage => false,
    }
}

fn evaluate_column_samples(
    samples: &[CellFilterSample],
    rule: &FilterColumnRule,
    date_1904: bool,
) -> Vec<bool> {
    match rule {
        FilterColumnRule::Values {
            values,
            include_blank,
            date_groups,
        } => {
            let val_set: HashSet<String> = values.iter().map(|v| v.to_lowercase()).collect();
            samples
                .iter()
                .map(|s| {
                    if s.is_blank {
                        return *include_blank;
                    }
                    if val_set.contains(&s.display.to_lowercase()) {
                        return true;
                    }
                    if !date_groups.is_empty() {
                        if let CellValue::Number(n) = s.value {
                            if date_groups.iter().any(|dg| dg.matches_serial(n, date_1904)) {
                                return true;
                            }
                        }
                    }
                    false
                })
                .collect()
        }
        FilterColumnRule::Custom { criteria, and_mode } => {
            if criteria.is_empty() {
                return vec![true; samples.len()];
            }
            samples
                .iter()
                .map(|s| {
                    if criteria.len() == 1 {
                        matches_custom_criterion(s, &criteria[0], date_1904)
                    } else if *and_mode {
                        matches_custom_criterion(s, &criteria[0], date_1904)
                            && matches_custom_criterion(s, &criteria[1], date_1904)
                    } else {
                        matches_custom_criterion(s, &criteria[0], date_1904)
                            || matches_custom_criterion(s, &criteria[1], date_1904)
                    }
                })
                .collect()
        }
        FilterColumnRule::Top10 {
            top, percent, val, ..
        } => {
            let mut nums: Vec<f64> = samples
                .iter()
                .filter_map(|s| match s.value {
                    CellValue::Number(n) if n.is_finite() => Some(n),
                    _ => None,
                })
                .collect();
            if nums.is_empty() || *val <= 0.0 {
                return vec![false; samples.len()];
            }
            if *top {
                nums.sort_by(|a, b| b.total_cmp(a));
            } else {
                nums.sort_by(f64::total_cmp);
            }
            let count = if *percent {
                ((nums.len() as f64) * (*val / 100.0)).floor().max(1.0) as usize
            } else {
                (*val).floor().max(1.0) as usize
            };
            let cutoff = nums[count.min(nums.len()) - 1];
            samples
                .iter()
                .map(|s| match s.value {
                    CellValue::Number(n) if n.is_finite() => {
                        if *top {
                            n >= cutoff
                        } else {
                            n <= cutoff
                        }
                    }
                    _ => false,
                })
                .collect()
        }
        FilterColumnRule::Dynamic { criteria, .. } => match criteria {
            DynamicFilterCriteria::AboveAverage | DynamicFilterCriteria::BelowAverage => {
                let mut sum = 0.0;
                let mut count = 0usize;
                for s in samples {
                    if let CellValue::Number(n) = s.value {
                        if n.is_finite() {
                            sum += n;
                            count += 1;
                        }
                    }
                }
                if count == 0 {
                    return vec![false; samples.len()];
                }
                let avg = sum / count as f64;
                let want_above = *criteria == DynamicFilterCriteria::AboveAverage;
                samples
                    .iter()
                    .map(|s| match s.value {
                        CellValue::Number(n) if n.is_finite() => {
                            if want_above {
                                n > avg
                            } else {
                                n < avg
                            }
                        }
                        _ => false,
                    })
                    .collect()
            }
            other => {
                let today = today_serial(date_1904);
                samples
                    .iter()
                    .map(|s| match s.value {
                        CellValue::Number(n) => matches_dynamic_date(n, *other, today, date_1904),
                        _ => false,
                    })
                    .collect()
            }
        },
        FilterColumnRule::Color {
            target_rgb,
            is_font,
        } => samples
            .iter()
            .map(|s| {
                let actual = if *is_font { s.font_rgb } else { s.fill_rgb };
                actual == *target_rgb
            })
            .collect(),
    }
}

fn bounded_data_rows(ws: &Worksheet, af: &AutoFilterState) -> Option<(u32, u32)> {
    let (d0, raw_d1) = af.data_row_range()?;
    let d1 = if raw_d1 == MAX_ROWS - 1 {
        ws.used_range()
            .map_or_else(|| d0.saturating_sub(1), |(_, (ur1, _))| ur1.min(raw_d1))
    } else {
        raw_d1
    };
    (d1 >= d0).then_some((d0, d1))
}

/// Evaluates an `AutoFilterState` against `ws` and returns the set of hidden row indices.
pub fn compute_filter_hidden_rows_for_state(
    ws: &Worksheet,
    af: &AutoFilterState,
    styles: &StyleTable,
    sst: &SharedStringTable,
    options: &WorkbookOptions,
) -> HashSet<u32> {
    let mut hidden = HashSet::new();
    if af.columns.is_empty() {
        return hidden;
    }
    let Some((d0, d1)) = bounded_data_rows(ws, af) else {
        return hidden;
    };
    let row_count = (d1 - d0 + 1) as usize;
    let mut row_visible = vec![true; row_count];

    let mut sorted_cols: Vec<(u16, &FilterColumnRule)> =
        af.columns.iter().map(|(&c, r)| (c, r)).collect();
    sorted_cols.sort_by_key(|&(c, _)| c);

    for (col_id, rule) in sorted_cols {
        let Some(abs_col) = af.range.0.col.checked_add(col_id) else {
            continue;
        };
        if abs_col > af.range.1.col {
            continue;
        }
        let samples: Vec<CellFilterSample> = (d0..=d1)
            .map(|r| sample_cell_for_filter(ws, r, abs_col, styles, sst, options.date_1904))
            .collect();
        let pass = evaluate_column_samples(&samples, rule, options.date_1904);
        for (i, ok) in pass.into_iter().enumerate() {
            if !ok {
                row_visible[i] = false;
            }
        }
    }

    for (i, vis) in row_visible.into_iter().enumerate() {
        if !vis {
            hidden.insert(d0 + i as u32);
        }
    }
    hidden
}

/// Builds header dropdown metadata (`unique_values`, `date_tree`, `blank_count`, colors, `active_rule`)
/// for column `col_id` of `af`.
pub fn build_column_filter_options(
    wb: &Workbook,
    sheet_idx: usize,
    af: &AutoFilterState,
    col_id: u16,
) -> Result<ColumnFilterOptions, GridError> {
    let col_count = af.col_count();
    if col_id >= col_count {
        return Err(GridError::InvalidAutoFilterColumn(format!(
            "colId {col_id} out of range (columns={col_count})"
        )));
    }
    let ws = wb.sheet_by_index(sheet_idx);
    let abs_col = af.range.0.col + col_id;
    let header_coord = CellCoord {
        row: af.range.0.row,
        col: abs_col,
    };
    let header = ws
        .get_record(header_coord)
        .map(|rec| wb.record_display_and_color_at(ws, header_coord, rec).0)
        .unwrap_or_default();

    let active_rule = af.columns.get(&col_id).cloned();
    let Some((d0, d1)) = bounded_data_rows(ws, af) else {
        return Ok(ColumnFilterOptions {
            col_id,
            abs_col,
            header,
            total_rows: 0,
            blank_count: 0,
            blank_checked: true,
            unique_values: Vec::new(),
            date_tree: Vec::new(),
            fill_colors: Vec::new(),
            font_colors: Vec::new(),
            has_no_fill: false,
            has_auto_font: false,
            active_rule,
        });
    };

    let row_count = (d1 - d0 + 1) as usize;
    let mut other_visible = vec![true; row_count];
    for (&other_col_id, other_rule) in &af.columns {
        if other_col_id == col_id {
            continue;
        }
        let Some(other_abs) = af.range.0.col.checked_add(other_col_id) else {
            continue;
        };
        if other_abs > af.range.1.col {
            continue;
        }
        let other_samples: Vec<CellFilterSample> = (d0..=d1)
            .map(|r| {
                sample_cell_for_filter(
                    ws,
                    r,
                    other_abs,
                    wb.styles(),
                    wb.shared_strings(),
                    wb.date_1904(),
                )
            })
            .collect();
        for (i, ok) in evaluate_column_samples(&other_samples, other_rule, wb.date_1904())
            .into_iter()
            .enumerate()
        {
            if !ok {
                other_visible[i] = false;
            }
        }
    }

    let all_samples: Vec<CellFilterSample> = (d0..=d1)
        .map(|r| {
            sample_cell_for_filter(
                ws,
                r,
                abs_col,
                wb.styles(),
                wb.shared_strings(),
                wb.date_1904(),
            )
        })
        .collect();
    let self_pass = match &active_rule {
        Some(rule) => evaluate_column_samples(&all_samples, rule, wb.date_1904()),
        None => vec![true; row_count],
    };

    let mut total_rows = 0usize;
    let mut blank_count = 0usize;
    let mut blank_checked = active_rule.as_ref().is_none_or(|r| match r {
        FilterColumnRule::Values { include_blank, .. } => *include_blank,
        _ => {
            let blank_sample = CellFilterSample {
                value: CellValue::Empty,
                display: String::new(),
                is_blank: true,
                is_date_fmt: false,
                fill_rgb: None,
                font_rgb: None,
            };
            evaluate_column_samples(&[blank_sample], r, wb.date_1904())[0]
        }
    });

    // Preserve first-seen display casing while deduping case-insensitively
    let mut unique_map: HashMap<String, (String, usize, bool, CellValue, bool)> = HashMap::new();
    let mut fill_colors: Vec<u32> = Vec::new();
    let mut font_colors: Vec<u32> = Vec::new();
    let mut fill_seen: HashSet<u32> = HashSet::new();
    let mut font_seen: HashSet<u32> = HashSet::new();
    let mut has_no_fill = false;
    let mut has_auto_font = false;

    // Year -> Month -> Day -> (count, any_checked)
    type DateTreeMap = BTreeMap<i32, BTreeMap<u32, BTreeMap<u32, (usize, bool)>>>;
    let mut date_map: DateTreeMap = BTreeMap::new();

    for (idx, sample) in all_samples.iter().enumerate() {
        if !other_visible[idx] {
            continue;
        }
        total_rows += 1;
        let row_checked = self_pass[idx];

        match sample.fill_rgb {
            Some(rgb) => {
                if fill_seen.insert(rgb) {
                    fill_colors.push(rgb);
                }
            }
            None => has_no_fill = true,
        }
        match sample.font_rgb {
            Some(rgb) => {
                if font_seen.insert(rgb) {
                    font_colors.push(rgb);
                }
            }
            None => has_auto_font = true,
        }

        if sample.is_blank {
            blank_count += 1;
            if active_rule.is_some() {
                blank_checked = row_checked;
            }
            continue;
        }

        let mut parsed_date_ymd = None;
        if sample.is_date_fmt {
            if let CellValue::Number(n) = sample.value {
                if n.is_finite() && n >= 0.0 {
                    if let Ok((y, m, d)) = serial_to_date(n.floor() as i64, wb.date_1904()) {
                        parsed_date_ymd = Some((y, m, d));
                    }
                }
            }
        }

        let key = sample.display.to_lowercase();
        let entry = unique_map.entry(key).or_insert_with(|| {
            (
                sample.display.clone(),
                0usize,
                false,
                sample.value.clone(),
                parsed_date_ymd.is_some(),
            )
        });
        entry.1 += 1;
        entry.2 |= row_checked;
        entry.4 &= parsed_date_ymd.is_some();

        if let Some((y, m, d)) = parsed_date_ymd {
            let day_entry = date_map
                .entry(y)
                .or_default()
                .entry(m)
                .or_default()
                .entry(d)
                .or_insert((0, false));
            day_entry.0 += 1;
            day_entry.1 |= row_checked;
        }
    }

    let mut unique_items: Vec<(String, usize, bool, CellValue, bool)> =
        unique_map.into_values().collect();
    unique_items.sort_by(|a, b| compare_cell_values(&a.3, &a.0, &b.3, &b.0, false));
    let unique_values = unique_items
        .into_iter()
        .map(
            |(value, count, checked, _, is_date)| ColumnUniqueValueOption {
                value,
                count,
                checked,
                is_date,
            },
        )
        .collect();

    let date_tree = date_map
        .into_iter()
        .map(|(year, months_map)| {
            let mut year_count = 0usize;
            let mut year_checked = false;
            let months = months_map
                .into_iter()
                .map(|(month, days_map)| {
                    let mut month_count = 0usize;
                    let mut month_checked = false;
                    let days = days_map
                        .into_iter()
                        .map(|(day, (cnt, chk))| {
                            month_count += cnt;
                            month_checked |= chk;
                            FilterDateDayOption {
                                day,
                                count: cnt,
                                checked: chk,
                            }
                        })
                        .collect();
                    year_count += month_count;
                    year_checked |= month_checked;
                    let name = MONTH_NAMES
                        .get((month as usize).saturating_sub(1))
                        .copied()
                        .unwrap_or("")
                        .to_string();
                    FilterDateMonthOption {
                        month,
                        name,
                        count: month_count,
                        checked: month_checked,
                        days,
                    }
                })
                .collect();
            FilterDateYearOption {
                year,
                count: year_count,
                checked: year_checked,
                months,
            }
        })
        .collect();

    Ok(ColumnFilterOptions {
        col_id,
        abs_col,
        header,
        total_rows,
        blank_count,
        blank_checked,
        unique_values,
        date_tree,
        fill_colors,
        font_colors,
        has_no_fill,
        has_auto_font,
        active_rule,
    })
}

/// Detects Excel's contiguous non-empty `CurrentRegion` around `seed` within `ws`.
pub fn detect_current_region(ws: &Worksheet, seed: CellCoord) -> Option<(CellCoord, CellCoord)> {
    let mut r0 = seed.row;
    let mut r1 = seed.row;
    let mut c0 = seed.col;
    let mut c1 = seed.col;
    let mut found_any = false;

    let init_r0 = seed.row.saturating_sub(1);
    let init_r1 = (seed.row + 1).min(MAX_ROWS - 1);
    let init_c0 = seed.col.saturating_sub(1);
    let init_c1 = (seed.col + 1).min(MAX_COLS - 1);
    let _ = ws.visit_range_non_empty(init_r0, init_r1, init_c0, init_c1, |coord, _| {
        if !found_any {
            r0 = coord.row;
            r1 = coord.row;
            c0 = coord.col;
            c1 = coord.col;
            found_any = true;
        } else {
            r0 = r0.min(coord.row);
            r1 = r1.max(coord.row);
            c0 = c0.min(coord.col);
            c1 = c1.max(coord.col);
        }
        ControlFlow::<()>::Continue(())
    });

    if !found_any {
        return None;
    }

    loop {
        let mut next_r0 = r0;
        let mut next_r1 = r1;
        let mut next_c0 = c0;
        let mut next_c1 = c1;

        let halo_c0 = c0.saturating_sub(1);
        let halo_c1 = (c1 + 1).min(MAX_COLS - 1);
        if r0 > 0 {
            let _ = ws.visit_range_non_empty(r0 - 1, r0 - 1, halo_c0, halo_c1, |coord, _| {
                next_r0 = next_r0.min(coord.row);
                next_c0 = next_c0.min(coord.col);
                next_c1 = next_c1.max(coord.col);
                ControlFlow::<()>::Continue(())
            });
        }
        if r1 + 1 < MAX_ROWS {
            let _ = ws.visit_range_non_empty(r1 + 1, r1 + 1, halo_c0, halo_c1, |coord, _| {
                next_r1 = next_r1.max(coord.row);
                next_c0 = next_c0.min(coord.col);
                next_c1 = next_c1.max(coord.col);
                ControlFlow::<()>::Continue(())
            });
        }
        if c0 > 0 {
            let _ = ws.visit_range_non_empty(r0, r1, c0 - 1, c0 - 1, |coord, _| {
                next_r0 = next_r0.min(coord.row);
                next_r1 = next_r1.max(coord.row);
                next_c0 = next_c0.min(coord.col);
                ControlFlow::<()>::Continue(())
            });
        }
        if c1 + 1 < MAX_COLS {
            let _ = ws.visit_range_non_empty(r0, r1, c1 + 1, c1 + 1, |coord, _| {
                next_r0 = next_r0.min(coord.row);
                next_r1 = next_r1.max(coord.row);
                next_c1 = next_c1.max(coord.col);
                ControlFlow::<()>::Continue(())
            });
        }

        if (next_r0, next_c0, next_r1, next_c1) == (r0, c0, r1, c1) {
            break;
        }
        r0 = next_r0;
        c0 = next_c0;
        r1 = next_r1;
        c1 = next_c1;
    }

    Some((
        CellCoord { row: r0, col: c0 },
        CellCoord { row: r1, col: c1 },
    ))
}

#[inline]
fn sort_type_rank(val: &CellValue) -> u8 {
    match val {
        CellValue::Number(_) => 0,
        CellValue::Text(_) => 1,
        CellValue::Bool(_) => 2,
        CellValue::Error(_) => 3,
        CellValue::Empty => 4,
    }
}

/// Compares two non-empty `CellValue`s using Excel's collation:
/// `Number < Text < Bool (FALSE < TRUE) < Error` (and `Empty` last).
pub fn compare_cell_values(
    va: &CellValue,
    disp_a: &str,
    vb: &CellValue,
    disp_b: &str,
    case_sensitive: bool,
) -> Ordering {
    let ra = sort_type_rank(va);
    let rb = sort_type_rank(vb);
    if ra != rb {
        return ra.cmp(&rb);
    }
    match (va, vb) {
        (CellValue::Number(na), CellValue::Number(nb)) => na.total_cmp(nb),
        (CellValue::Text(_), CellValue::Text(_)) => {
            if case_sensitive {
                disp_a.cmp(disp_b)
            } else {
                disp_a.to_lowercase().cmp(&disp_b.to_lowercase())
            }
        }
        (CellValue::Bool(ba), CellValue::Bool(bb)) => ba.cmp(bb),
        (CellValue::Error(_), CellValue::Error(_)) | (CellValue::Empty, CellValue::Empty) => {
            Ordering::Equal
        }
        _ => Ordering::Equal,
    }
}

pub struct SortEvalContext<'a> {
    pub styles: &'a StyleTable,
    pub sst: &'a SharedStringTable,
    pub date_1904: bool,
}

/// Compares two cells on `SortKey`, ensuring blanks ALWAYS sort last even when `Descending`.
pub fn compare_sort_samples(
    ws: &Worksheet,
    row_a: u32,
    row_b: u32,
    abs_col: u16,
    key: &SortKey,
    ctx: &SortEvalContext<'_>,
) -> Ordering {
    let sa = sample_cell_for_filter(ws, row_a, abs_col, ctx.styles, ctx.sst, ctx.date_1904);
    let sb = sample_cell_for_filter(ws, row_b, abs_col, ctx.styles, ctx.sst, ctx.date_1904);
    let desc = key.order == SortOrder::Descending;

    match key.sort_on {
        SortOn::CellColor => {
            let ma = sa.fill_rgb == key.target_rgb;
            let mb = sb.fill_rgb == key.target_rgb;
            if ma == mb {
                return Ordering::Equal;
            }
            let ord = if ma {
                Ordering::Less
            } else {
                Ordering::Greater
            };
            if desc {
                ord.reverse()
            } else {
                ord
            }
        }
        SortOn::FontColor => {
            let ma = sa.font_rgb == key.target_rgb;
            let mb = sb.font_rgb == key.target_rgb;
            if ma == mb {
                return Ordering::Equal;
            }
            let ord = if ma {
                Ordering::Less
            } else {
                Ordering::Greater
            };
            if desc {
                ord.reverse()
            } else {
                ord
            }
        }
        SortOn::Values | SortOn::Icon => {
            // Blanks ALWAYS sort last (both Ascending and Descending)
            let blank_a = matches!(sa.value, CellValue::Empty);
            let blank_b = matches!(sb.value, CellValue::Empty);
            match (blank_a, blank_b) {
                (true, true) => return Ordering::Equal,
                (true, false) => return Ordering::Greater,
                (false, true) => return Ordering::Less,
                (false, false) => {}
            }

            if let Some(list) = &key.custom_list {
                let pos_a = list
                    .iter()
                    .position(|item| item.eq_ignore_ascii_case(&sa.display));
                let pos_b = list
                    .iter()
                    .position(|item| item.eq_ignore_ascii_case(&sb.display));
                match (pos_a, pos_b) {
                    (Some(ia), Some(ib)) => {
                        let ord = ia.cmp(&ib);
                        return if desc { ord.reverse() } else { ord };
                    }
                    (Some(_), None) => return Ordering::Less,
                    (None, Some(_)) => return Ordering::Greater,
                    (None, None) => {}
                }
            }

            let ord = compare_cell_values(
                &sa.value,
                &sa.display,
                &sb.value,
                &sb.display,
                key.case_sensitive,
            );
            if desc {
                ord.reverse()
            } else {
                ord
            }
        }
    }
}
