use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use crate::formula::parser::parse_a1_ref;
use crate::ooxml::theme::apply_tint;
use crate::MAX_ROWS;

use super::coord::CellCoord;
use super::filter_sort::AutoFilterState;
use super::GridError;

pub(crate) const DEFAULT_OFFICE_ACCENTS: [u32; 6] = [
    0x4472C4, // accent1: blue
    0xED7D31, // accent2: orange
    0xA5A5A5, // accent3: grey
    0xFFC000, // accent4: gold
    0x5B9BD5, // accent5: sky blue
    0x70AD47, // accent6: green
];

typelib_enum! {
    /// Table column totals calculation matching Excel `XlTotalsCalculation`.
    pub enum TotalsCalculation (default = None) {
        None => ("none", "xlTotalsCalculationNone", 0),
        Sum => ("sum", "xlTotalsCalculationSum", 1),
        Average => ("average", "xlTotalsCalculationAverage", 2),
        Count => ("count", "xlTotalsCalculationCount", 3),
        CountNums => ("count_nums", "xlTotalsCalculationCountNums", 4),
        Min => ("min", "xlTotalsCalculationMin", 5),
        Max => ("max", "xlTotalsCalculationMax", 6),
        StdDev => ("std_dev", "xlTotalsCalculationStdDev", 7),
        Var => ("var", "xlTotalsCalculationVar", 8),
        Custom => ("custom", "xlTotalsCalculationCustom", 9),
    }
}

impl TotalsCalculation {
    /// Returns the `SUBTOTAL(function_num, ...)` code (ignoring hidden rows) for built-in totals.
    pub const fn subtotal_code(self) -> Option<u8> {
        match self {
            Self::Sum => Some(109),
            Self::Average => Some(101),
            Self::Count => Some(103),
            Self::CountNums => Some(102),
            Self::Max => Some(104),
            Self::Min => Some(105),
            Self::StdDev => Some(107),
            Self::Var => Some(110),
            Self::None | Self::Custom => None,
        }
    }

    /// Maps a `SUBTOTAL` function code (`1..=11` or `101..=111`) back to `TotalsCalculation`.
    pub const fn from_subtotal_code(code: i64) -> Option<Self> {
        let base = if code > 100 { code - 100 } else { code };
        match base {
            1 => Some(Self::Average),
            2 => Some(Self::CountNums),
            3 => Some(Self::Count),
            4 => Some(Self::Max),
            5 => Some(Self::Min),
            7 => Some(Self::StdDev),
            9 => Some(Self::Sum),
            10 => Some(Self::Var),
            _ => None,
        }
    }

    /// Returns the OOXML `ST_TotalsRowFunction` attribute string.
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Sum => "sum",
            Self::Average => "average",
            Self::Count => "count",
            Self::CountNums => "countNums",
            Self::Min => "min",
            Self::Max => "max",
            Self::StdDev => "stdDev",
            Self::Var => "var",
            Self::Custom => "custom",
        }
    }

    /// Parses an OOXML `ST_TotalsRowFunction` string.
    pub fn parse_ooxml(s: &str) -> Self {
        Self::parse_flexible(s).unwrap_or(Self::None)
    }

    /// Parses snake_case, OOXML camelCase, TypeLib constant name, or integer string.
    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim();
        if let Some(v) = Self::parse_str(norm) {
            return Ok(v);
        }
        if norm.eq_ignore_ascii_case("countnums") {
            return Ok(Self::CountNums);
        }
        if norm.eq_ignore_ascii_case("stddev") {
            return Ok(Self::StdDev);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(v) = Self::from_typelib_i32(code) {
                return Ok(v);
            }
        }
        Err(GridError::InvalidTotalsCalculation(s.to_string()))
    }
}

/// Column definition inside an `ExcelTable` (`xl/tables/table*.xml` `<tableColumn>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TableColumn {
    pub id: u32,
    pub name: String,
    #[serde(default)]
    pub totals_label: Option<String>,
    #[serde(default)]
    pub totals_calculation: TotalsCalculation,
    #[serde(default)]
    pub totals_formula: Option<String>,
    #[serde(default)]
    pub calculated_column_formula: Option<String>,
}

impl TableColumn {
    pub fn new(id: u32, name: impl Into<String>) -> Self {
        Self {
            id,
            name: name.into(),
            totals_label: None,
            totals_calculation: TotalsCalculation::None,
            totals_formula: None,
            calculated_column_formula: None,
        }
    }
}

/// Resolved palette colors for rendering a built-in Excel table style.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TableStylePalette {
    pub style_name: String,
    pub header_fill: Option<u32>,
    pub header_fg: Option<u32>,
    pub header_bold: bool,
    pub stripe1_fill: Option<u32>,
    pub stripe2_fill: Option<u32>,
    pub stripe1_fg: Option<u32>,
    pub stripe2_fg: Option<u32>,
    pub col_stripe1_fill: Option<u32>,
    pub col_stripe2_fill: Option<u32>,
    pub first_col_bold: bool,
    pub first_col_fill: Option<u32>,
    pub first_col_fg: Option<u32>,
    pub last_col_bold: bool,
    pub last_col_fill: Option<u32>,
    pub last_col_fg: Option<u32>,
    pub totals_fill: Option<u32>,
    pub totals_fg: Option<u32>,
    pub totals_bold: bool,
    pub totals_top_border: Option<u32>,
    pub totals_bottom_double_border: Option<u32>,
    pub border_rgb: Option<u32>,
}

/// Resolved per-cell visual overlay inside an `ExcelTable`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TableCellVisual {
    pub table_name: String,
    pub role: &'static str,
    pub fill_rgb: Option<u32>,
    pub font_color_rgb: Option<u32>,
    pub bold: bool,
    pub border_top_rgb: Option<u32>,
    pub border_bottom_rgb: Option<u32>,
    pub border_bottom_double: bool,
    pub border_rgb: Option<u32>,
}

/// Resolves built-in Excel table style names (`TableStyleLight*`, `TableStyleMedium*`, `TableStyleDark*`)
/// into concrete RGB fills, font colors, and borders.
pub fn resolve_table_style_palette(
    style_name: &str,
    theme_accents: Option<&[u32; 6]>,
) -> TableStylePalette {
    let accents = theme_accents.unwrap_or(&DEFAULT_OFFICE_ACCENTS);
    let trimmed = style_name.trim();
    let lower = trimmed.to_ascii_lowercase();

    if lower.is_empty() || lower == "none" {
        return TableStylePalette {
            style_name: if trimmed.is_empty() {
                "None".to_string()
            } else {
                trimmed.to_string()
            },
            header_fill: None,
            header_fg: None,
            header_bold: true,
            stripe1_fill: None,
            stripe2_fill: None,
            stripe1_fg: None,
            stripe2_fg: None,
            col_stripe1_fill: None,
            col_stripe2_fill: None,
            first_col_bold: true,
            first_col_fill: None,
            first_col_fg: None,
            last_col_bold: true,
            last_col_fill: None,
            last_col_fg: None,
            totals_fill: None,
            totals_fg: None,
            totals_bold: true,
            totals_top_border: None,
            totals_bottom_double_border: None,
            border_rgb: None,
        };
    }

    let slot_color = |slot: usize| -> u32 {
        match slot % 7 {
            0 => 0x262626, // neutral / charcoal
            k => accents[k - 1],
        }
    };

    if let Some(num) = lower
        .strip_prefix("tablestylelight")
        .and_then(|s| s.parse::<usize>().ok())
    {
        let idx = num.saturating_sub(1);
        let base = slot_color(idx);
        let band = if idx >= 14 {
            apply_tint(base, 0.78)
        } else {
            apply_tint(base, 0.85)
        };
        let header_fill = if idx >= 14 {
            Some(base)
        } else if idx >= 7 {
            Some(apply_tint(base, 0.80))
        } else {
            Some(0xFFFFFF)
        };
        let header_fg = if idx >= 14 {
            Some(0xFFFFFF)
        } else {
            Some(0x000000)
        };
        return TableStylePalette {
            style_name: trimmed.to_string(),
            header_fill,
            header_fg,
            header_bold: true,
            stripe1_fill: Some(band),
            stripe2_fill: Some(0xFFFFFF),
            stripe1_fg: None,
            stripe2_fg: None,
            col_stripe1_fill: Some(band),
            col_stripe2_fill: None,
            first_col_bold: true,
            first_col_fill: None,
            first_col_fg: None,
            last_col_bold: true,
            last_col_fill: None,
            last_col_fg: None,
            totals_fill: Some(0xFFFFFF),
            totals_fg: Some(0x000000),
            totals_bold: true,
            totals_top_border: Some(base),
            totals_bottom_double_border: Some(base),
            border_rgb: Some(apply_tint(base, 0.55)),
        };
    }

    if let Some(num) = lower
        .strip_prefix("tablestyledark")
        .and_then(|s| s.parse::<usize>().ok())
    {
        let idx = num.saturating_sub(1);
        let base = if idx == 0 {
            0x000000
        } else {
            accents[(idx - 1) % 6]
        };
        let hdr = if idx >= 7 {
            apply_tint(base, -0.35)
        } else {
            0x1F1F1F
        };
        let s1 = apply_tint(base, 0.45);
        let s2 = apply_tint(base, 0.72);
        return TableStylePalette {
            style_name: trimmed.to_string(),
            header_fill: Some(hdr),
            header_fg: Some(0xFFFFFF),
            header_bold: true,
            stripe1_fill: Some(s1),
            stripe2_fill: Some(s2),
            stripe1_fg: None,
            stripe2_fg: None,
            col_stripe1_fill: Some(s1),
            col_stripe2_fill: None,
            first_col_bold: true,
            first_col_fill: Some(apply_tint(base, 0.25)),
            first_col_fg: Some(0xFFFFFF),
            last_col_bold: true,
            last_col_fill: Some(apply_tint(base, 0.25)),
            last_col_fg: Some(0xFFFFFF),
            totals_fill: Some(hdr),
            totals_fg: Some(0xFFFFFF),
            totals_bold: true,
            totals_top_border: Some(0xFFFFFF),
            totals_bottom_double_border: Some(hdr),
            border_rgb: Some(apply_tint(base, 0.20)),
        };
    }

    // Medium styles (including TableStyleMedium2 default Excel blue)
    let num = lower
        .strip_prefix("tablestylemedium")
        .and_then(|s| s.parse::<usize>().ok())
        .unwrap_or(2);
    let idx = num.saturating_sub(1);
    let base = slot_color(idx);
    let stripe1 = apply_tint(base, 0.80);
    let band_heavy = idx >= 14;
    let header_fill = if idx >= 21 {
        Some(apply_tint(base, 0.65))
    } else {
        Some(base)
    };
    let header_fg = if idx >= 21 {
        Some(0x000000)
    } else {
        Some(0xFFFFFF)
    };
    TableStylePalette {
        style_name: if trimmed.is_empty() {
            "TableStyleMedium2".to_string()
        } else {
            trimmed.to_string()
        },
        header_fill,
        header_fg,
        header_bold: true,
        stripe1_fill: Some(stripe1),
        stripe2_fill: Some(if band_heavy {
            apply_tint(base, 0.90)
        } else {
            0xFFFFFF
        }),
        stripe1_fg: None,
        stripe2_fg: None,
        col_stripe1_fill: Some(stripe1),
        col_stripe2_fill: None,
        first_col_bold: true,
        first_col_fill: if band_heavy { Some(stripe1) } else { None },
        first_col_fg: None,
        last_col_bold: true,
        last_col_fill: if band_heavy { Some(stripe1) } else { None },
        last_col_fg: None,
        totals_fill: Some(0xFFFFFF),
        totals_fg: Some(0x000000),
        totals_bold: true,
        totals_top_border: Some(base),
        totals_bottom_double_border: Some(base),
        border_rgb: Some(apply_tint(base, 0.40)),
    }
}

/// Worksheet Excel Table (`ListObject` / `xl/tables/table*.xml`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ExcelTable {
    pub id: u32,
    pub name: String,
    pub display_name: String,
    pub range: (CellCoord, CellCoord),
    pub header_row_count: u8,
    pub totals_row_count: u8,
    pub show_first_column: bool,
    pub show_last_column: bool,
    pub show_row_stripes: bool,
    pub show_column_stripes: bool,
    pub style_name: String,
    pub columns: Vec<TableColumn>,
    /// Active AutoFilter state attached to this table (`<autoFilter>` inside `table*.xml`).
    #[serde(default)]
    pub auto_filter: Option<AutoFilterState>,
}

impl ExcelTable {
    pub fn header_row(&self) -> Option<u32> {
        (self.header_row_count > 0).then_some(self.range.0.row)
    }

    pub fn totals_row(&self) -> Option<u32> {
        (self.totals_row_count > 0).then_some(self.range.1.row)
    }

    pub fn data_row_range(&self) -> Option<(u32, u32)> {
        let start = self.range.0.row.checked_add(self.header_row_count as u32)?;
        if self.range.1.row < self.totals_row_count as u32 {
            return None;
        }
        let end = self.range.1.row - (self.totals_row_count as u32);
        (start <= end).then_some((start, end))
    }

    pub fn all_bounds(&self) -> (CellCoord, CellCoord) {
        self.range
    }

    pub fn header_bounds(&self) -> Option<(CellCoord, CellCoord)> {
        let hr = self.header_row()?;
        Some((
            CellCoord {
                row: hr,
                col: self.range.0.col,
            },
            CellCoord {
                row: hr,
                col: self.range.1.col,
            },
        ))
    }

    pub fn totals_bounds(&self) -> Option<(CellCoord, CellCoord)> {
        let tr = self.totals_row()?;
        Some((
            CellCoord {
                row: tr,
                col: self.range.0.col,
            },
            CellCoord {
                row: tr,
                col: self.range.1.col,
            },
        ))
    }

    pub fn data_bounds(&self) -> Option<(CellCoord, CellCoord)> {
        let (d0, d1) = self.data_row_range()?;
        Some((
            CellCoord {
                row: d0,
                col: self.range.0.col,
            },
            CellCoord {
                row: d1,
                col: self.range.1.col,
            },
        ))
    }

    pub fn contains_coord(&self, coord: CellCoord) -> bool {
        coord.row >= self.range.0.row
            && coord.row <= self.range.1.row
            && coord.col >= self.range.0.col
            && coord.col <= self.range.1.col
    }

    pub fn column_index(&self, col_name: &str) -> Option<usize> {
        self.columns
            .iter()
            .position(|c| c.name.eq_ignore_ascii_case(col_name))
    }

    /// Computes the default AutoFilter range covering header + data rows (excluding totals row).
    pub fn default_filter_range(&self) -> Option<(CellCoord, CellCoord)> {
        if self.header_row_count == 0 {
            return None;
        }
        let end_row = self
            .range
            .1
            .row
            .saturating_sub(self.totals_row_count as u32);
        Some((
            self.range.0,
            CellCoord {
                row: end_row.max(self.range.0.row),
                col: self.range.1.col,
            },
        ))
    }

    /// Synchronizes `auto_filter.range` with the current header/data bounds when active,
    /// remapping `colId` / `sortCondition` column offsets relative to `old_tl_col` and
    /// pruning any keys falling outside `[0, new_col_count)`.
    pub fn sync_auto_filter_range(&mut self, old_tl_col: u16) {
        if self.header_row_count == 0 {
            self.auto_filter = None;
            return;
        }
        let Some(new_range) = self.default_filter_range() else {
            self.auto_filter = None;
            return;
        };
        let col_delta = old_tl_col as i32 - new_range.0.col as i32;
        if let Some(af) = &mut self.auto_filter {
            af.range = new_range;
            let col_count = af.col_count() as i32;
            af.columns = std::mem::take(&mut af.columns)
                .into_iter()
                .filter_map(|(cid, rule)| {
                    let nc = cid as i32 + col_delta;
                    (0..col_count).contains(&nc).then_some((nc as u16, rule))
                })
                .collect();
            if let Some(ss) = &mut af.sort_state {
                ss.range = new_range;
                ss.keys = std::mem::take(&mut ss.keys)
                    .into_iter()
                    .filter_map(|mut k| {
                        let nc = k.col_offset as i32 + col_delta;
                        if (0..col_count).contains(&nc) {
                            k.col_offset = nc as u16;
                            Some(k)
                        } else {
                            None
                        }
                    })
                    .collect();
                if ss.keys.is_empty() {
                    af.sort_state = None;
                }
            }
        }
    }

    /// Resolves visual formatting attributes for `(row, col)` if within this table's bounds.
    pub fn cell_visual(
        &self,
        row: u32,
        col: u16,
        theme_accents: Option<&[u32; 6]>,
    ) -> Option<TableCellVisual> {
        let coord = CellCoord { row, col };
        if !self.contains_coord(coord) {
            return None;
        }
        let pal = resolve_table_style_palette(&self.style_name, theme_accents);
        if self.header_row() == Some(row) {
            return Some(TableCellVisual {
                table_name: self.name.clone(),
                role: "header",
                fill_rgb: pal.header_fill,
                font_color_rgb: pal.header_fg,
                bold: pal.header_bold,
                border_top_rgb: pal.border_rgb,
                border_bottom_rgb: pal.border_rgb,
                border_bottom_double: false,
                border_rgb: pal.border_rgb,
            });
        }
        if self.totals_row() == Some(row) {
            return Some(TableCellVisual {
                table_name: self.name.clone(),
                role: "totals",
                fill_rgb: pal.totals_fill,
                font_color_rgb: pal.totals_fg,
                bold: pal.totals_bold,
                border_top_rgb: pal.totals_top_border,
                border_bottom_rgb: pal.totals_bottom_double_border,
                border_bottom_double: pal.totals_bottom_double_border.is_some(),
                border_rgb: pal.border_rgb,
            });
        }

        let data_start = self.range.0.row + self.header_row_count as u32;
        let data_row_idx = row.saturating_sub(data_start);
        let col_idx = col.saturating_sub(self.range.0.col);
        let is_first_col = self.show_first_column && col == self.range.0.col;
        let is_last_col = self.show_last_column && col == self.range.1.col;

        let mut fill_rgb = if self.show_row_stripes {
            if data_row_idx.is_multiple_of(2) {
                pal.stripe1_fill
            } else {
                pal.stripe2_fill
            }
        } else {
            None
        };
        if self.show_column_stripes && col_idx.is_multiple_of(2) {
            fill_rgb = pal.col_stripe1_fill.or(fill_rgb);
        }
        let mut font_color_rgb = if self.show_row_stripes {
            if data_row_idx.is_multiple_of(2) {
                pal.stripe1_fg
            } else {
                pal.stripe2_fg
            }
        } else {
            None
        };
        let mut bold = false;
        if is_first_col {
            bold |= pal.first_col_bold;
            if pal.first_col_fill.is_some() {
                fill_rgb = pal.first_col_fill;
            }
            if pal.first_col_fg.is_some() {
                font_color_rgb = pal.first_col_fg;
            }
        }
        if is_last_col {
            bold |= pal.last_col_bold;
            if pal.last_col_fill.is_some() {
                fill_rgb = pal.last_col_fill;
            }
            if pal.last_col_fg.is_some() {
                font_color_rgb = pal.last_col_fg;
            }
        }

        Some(TableCellVisual {
            table_name: self.name.clone(),
            role: "data",
            fill_rgb,
            font_color_rgb,
            bold,
            border_top_rgb: None,
            border_bottom_rgb: None,
            border_bottom_double: false,
            border_rgb: pal.border_rgb,
        })
    }
}

/// Validates an Excel Table name against Excel identifier and reference collision rules.
pub fn validate_table_name(name: &str) -> Result<(), GridError> {
    if name.is_empty() || name.len() > 255 {
        return Err(GridError::InvalidTableName(name.to_string()));
    }
    if name.chars().any(char::is_whitespace) {
        return Err(GridError::InvalidTableName(name.to_string()));
    }
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return Err(GridError::InvalidTableName(name.to_string()));
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return Err(GridError::InvalidTableName(name.to_string()));
    }
    if !chars.all(|ch| ch.is_alphanumeric() || ch == '_' || ch == '.') {
        return Err(GridError::InvalidTableName(name.to_string()));
    }
    if name.eq_ignore_ascii_case("TRUE")
        || name.eq_ignore_ascii_case("FALSE")
        || name.eq_ignore_ascii_case("R")
        || name.eq_ignore_ascii_case("C")
        || parse_a1_ref(name).is_some()
    {
        return Err(GridError::InvalidTableName(name.to_string()));
    }
    Ok(())
}

/// Normalizes raw table header strings: blanks become `Column{idx+1}`, and case-insensitive
/// duplicates receive numeric suffixes (`Col`, `Col2`, `Col3`, ...).
pub fn disambiguate_header_names(raw_headers: &[String]) -> Vec<String> {
    let mut out = Vec::with_capacity(raw_headers.len());
    let mut used: HashSet<String> = HashSet::with_capacity(raw_headers.len());
    for (idx, raw) in raw_headers.iter().enumerate() {
        let trimmed = raw.trim();
        let base = if trimmed.is_empty() {
            format!("Column{}", idx + 1)
        } else {
            trimmed.to_string()
        };
        let mut candidate = base.clone();
        let mut suffix = 2usize;
        while !used.insert(candidate.to_ascii_lowercase()) {
            candidate = format!("{base}{suffix}");
            suffix += 1;
        }
        out.push(candidate);
    }
    out
}

/// Normalizes and validates table bounds, expanding a single-row header table to include
/// one empty data row when `has_headers` is true.
pub(crate) fn normalize_table_creation_bounds(
    start: CellCoord,
    end: CellCoord,
    has_headers: bool,
) -> Result<(CellCoord, CellCoord), GridError> {
    let tl = CellCoord {
        row: start.row.min(end.row),
        col: start.col.min(end.col),
    };
    let mut br = CellCoord {
        row: start.row.max(end.row),
        col: start.col.max(end.col),
    };
    if has_headers && tl.row == br.row {
        if br.row + 1 >= MAX_ROWS {
            return Err(GridError::InvalidTableRange(
                "table with header row requires at least one data row".to_string(),
            ));
        }
        br.row += 1;
    }
    Ok((tl, br))
}
