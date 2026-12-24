use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;

use super::chart::{
    extract_points_from_formula, format_sheet_range_formula, rewrite_sheet_prefix_in_formula,
    ChartDisplayBlanksAs, ChartRowCol, ExtractedPoint,
};
use super::coord::CellCoord;
use super::workbook::Workbook;
use super::GridError;

typelib_enum! {
    /// Sparkline chart kind matching Excel `XlSparkType`.
    pub enum SparklineType (default = Line) {
        Line => ("line", "xlSparkLine", 1),
        Column => ("column", "xlSparkColumn", 2),
        Stacked => ("stacked", "xlSparkColumnStacked100", 3),
    }
}

impl SparklineType {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Line => "line",
            Self::Column => "column",
            Self::Stacked => "stacked",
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
            "line" => Ok(Self::Line),
            "column" | "col" => Ok(Self::Column),
            "stacked" | "winloss" | "win_loss" => Ok(Self::Stacked),
            _ => Err(GridError::InvalidSparkline(format!(
                "unknown sparkline type '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Sparkline vertical axis scaling mode matching Excel `XlSparkScale`.
    pub enum SparklineScale (default = Individual) {
        Group => ("group", "xlSparkScaleGroup", 1),
        Individual => ("individual", "xlSparkScaleSingle", 2),
        Custom => ("custom", "xlSparkScaleCustom", 3),
    }
}

impl SparklineScale {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Group => "group",
            Self::Individual => "individual",
            Self::Custom => "custom",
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
            "group" | "same" => Ok(Self::Group),
            "individual" | "single" | "automatic" | "auto" => Ok(Self::Individual),
            "custom" | "manual" => Ok(Self::Custom),
            _ => Err(GridError::InvalidSparkline(format!(
                "unknown sparkline scale '{s}'"
            ))),
        }
    }
}

/// Series orientation when constructing sparklines from a 2D source range.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum SparklineOrientation {
    Rows,
    Columns,
}

impl SparklineOrientation {
    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "rows" | "row" | "by_rows" => Ok(Self::Rows),
            "cols" | "col" | "columns" | "column" | "by_columns" => Ok(Self::Columns),
            _ => Err(GridError::InvalidSparkline(format!(
                "unknown sparkline orientation '{s}'"
            ))),
        }
    }
}

/// 24-bit `0xRRGGBB` color palette for a sparkline group.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct SparklineColors {
    pub series_rgb: u32,
    pub negative_rgb: u32,
    pub axis_rgb: u32,
    pub markers_rgb: u32,
    pub first_rgb: u32,
    pub last_rgb: u32,
    pub high_rgb: u32,
    pub low_rgb: u32,
}

impl Default for SparklineColors {
    fn default() -> Self {
        Self {
            series_rgb: 0x376092,
            negative_rgb: 0xD00000,
            axis_rgb: 0x000000,
            markers_rgb: 0x376092,
            first_rgb: 0xD00000,
            last_rgb: 0xD00000,
            high_rgb: 0x00B050,
            low_rgb: 0xD00000,
        }
    }
}

/// Single sparkline cell binding (`xm:sqref` target cell + `xm:f` data formula).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SparklineItem {
    pub location: CellCoord,
    pub data_formula: String,
}

/// Complete sparkline group persisted in `<x14:sparklineGroup>`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SparklineGroup {
    pub id: u32,
    pub spark_type: SparklineType,
    pub min_axis_type: SparklineScale,
    pub max_axis_type: SparklineScale,
    pub manual_min: Option<f64>,
    pub manual_max: Option<f64>,
    pub display_blanks_as: ChartDisplayBlanksAs,
    pub line_weight_pt: f64,
    pub date_axis: bool,
    pub date_formula: Option<String>,
    pub right_to_left: bool,
    pub display_x_axis: bool,
    pub display_hidden: bool,
    pub show_markers: bool,
    pub show_high: bool,
    pub show_low: bool,
    pub show_first: bool,
    pub show_last: bool,
    pub show_negative: bool,
    pub colors: SparklineColors,
    pub items: Vec<SparklineItem>,
}

impl SparklineGroup {
    pub fn new(items: Vec<SparklineItem>, spark_type: SparklineType) -> Self {
        Self {
            id: 0,
            spark_type,
            min_axis_type: SparklineScale::Individual,
            max_axis_type: SparklineScale::Individual,
            manual_min: None,
            manual_max: None,
            display_blanks_as: ChartDisplayBlanksAs::Zero,
            line_weight_pt: 0.75,
            date_axis: false,
            date_formula: None,
            right_to_left: false,
            display_x_axis: false,
            display_hidden: false,
            show_markers: false,
            show_high: false,
            show_low: false,
            show_first: false,
            show_last: false,
            show_negative: false,
            colors: SparklineColors::default(),
            items,
        }
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if self.items.is_empty() {
            return Err(GridError::InvalidSparkline(
                "sparkline group must contain at least one item".to_string(),
            ));
        }
        if !self.line_weight_pt.is_finite()
            || self.line_weight_pt <= 0.0
            || self.line_weight_pt > 1584.0
        {
            return Err(GridError::InvalidSparkline(format!(
                "invalid sparkline line weight {}",
                self.line_weight_pt
            )));
        }
        if let Some(v) = self.manual_min {
            if !v.is_finite() {
                return Err(GridError::InvalidSparkline(
                    "manual_min must be finite".to_string(),
                ));
            }
        }
        if let Some(v) = self.manual_max {
            if !v.is_finite() {
                return Err(GridError::InvalidSparkline(
                    "manual_max must be finite".to_string(),
                ));
            }
        }
        for item in &self.items {
            if item.data_formula.trim().is_empty() {
                return Err(GridError::InvalidSparkline(format!(
                    "sparkline item at {} has empty data formula",
                    item.location.to_a1()
                )));
            }
        }
        Ok(())
    }

    /// Bounding `(tl, br)` covering all item locations, if non-empty.
    pub fn location_bounds(&self) -> Option<(CellCoord, CellCoord)> {
        let mut iter = self.items.iter();
        let first = iter.next()?.location;
        let mut min_r = first.row;
        let mut max_r = first.row;
        let mut min_c = first.col;
        let mut max_c = first.col;
        for item in iter {
            min_r = min_r.min(item.location.row);
            max_r = max_r.max(item.location.row);
            min_c = min_c.min(item.location.col);
            max_c = max_c.max(item.location.col);
        }
        CellCoord::new(min_r, min_c)
            .ok()
            .zip(CellCoord::new(max_r, max_c).ok())
    }
}

/// Partial update specification for `UpdateSparklineGroupCommand`.
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct SparklineGroupUpdate {
    pub spark_type: Option<SparklineType>,
    pub min_axis_type: Option<SparklineScale>,
    pub max_axis_type: Option<SparklineScale>,
    pub manual_min: Option<Option<f64>>,
    pub manual_max: Option<Option<f64>>,
    pub display_blanks_as: Option<ChartDisplayBlanksAs>,
    pub line_weight_pt: Option<f64>,
    pub date_axis: Option<bool>,
    pub date_formula: Option<Option<String>>,
    pub right_to_left: Option<bool>,
    pub display_x_axis: Option<bool>,
    pub display_hidden: Option<bool>,
    pub show_markers: Option<bool>,
    pub show_high: Option<bool>,
    pub show_low: Option<bool>,
    pub show_first: Option<bool>,
    pub show_last: Option<bool>,
    pub show_negative: Option<bool>,
    pub colors: Option<SparklineColors>,
    pub items: Option<Vec<SparklineItem>>,
}

impl SparklineGroupUpdate {
    pub fn apply(&self, grp: &mut SparklineGroup) -> Result<(), GridError> {
        let mut candidate = grp.clone();
        if let Some(v) = self.spark_type {
            candidate.spark_type = v;
        }
        if let Some(v) = self.min_axis_type {
            candidate.min_axis_type = v;
        }
        if let Some(v) = self.max_axis_type {
            candidate.max_axis_type = v;
        }
        if let Some(v) = self.manual_min {
            candidate.manual_min = v;
        }
        if let Some(v) = self.manual_max {
            candidate.manual_max = v;
        }
        if let Some(v) = self.display_blanks_as {
            candidate.display_blanks_as = v;
        }
        if let Some(v) = self.line_weight_pt {
            candidate.line_weight_pt = v;
        }
        if let Some(v) = self.date_axis {
            candidate.date_axis = v;
        }
        if let Some(ref v) = self.date_formula {
            candidate.date_formula = v.clone();
        }
        if let Some(v) = self.right_to_left {
            candidate.right_to_left = v;
        }
        if let Some(v) = self.display_x_axis {
            candidate.display_x_axis = v;
        }
        if let Some(v) = self.display_hidden {
            candidate.display_hidden = v;
        }
        if let Some(v) = self.show_markers {
            candidate.show_markers = v;
        }
        if let Some(v) = self.show_high {
            candidate.show_high = v;
        }
        if let Some(v) = self.show_low {
            candidate.show_low = v;
        }
        if let Some(v) = self.show_first {
            candidate.show_first = v;
        }
        if let Some(v) = self.show_last {
            candidate.show_last = v;
        }
        if let Some(v) = self.show_negative {
            candidate.show_negative = v;
        }
        if let Some(v) = self.colors {
            candidate.colors = v;
        }
        if let Some(ref v) = self.items {
            candidate.items = v.clone();
        }
        candidate.validate()?;
        *grp = candidate;
        Ok(())
    }
}

/// Resolved single point inside a sparkline cell visual payload.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SparklinePointVisual {
    pub index: usize,
    pub value: Option<f64>,
    pub date_x: Option<f64>,
    pub is_high: bool,
    pub is_low: bool,
    pub is_first: bool,
    pub is_last: bool,
    pub is_negative: bool,
}

/// Resolved render-ready visual payload for one sparkline cell.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SparklineCellVisual {
    pub group_id: u32,
    pub row: u32,
    pub col: u16,
    pub spark_type: SparklineType,
    pub display_blanks_as: ChartDisplayBlanksAs,
    pub y_min: f64,
    pub y_max: f64,
    pub line_weight_pt: f64,
    pub date_axis: bool,
    pub right_to_left: bool,
    pub display_x_axis: bool,
    pub show_markers: bool,
    pub show_high: bool,
    pub show_low: bool,
    pub show_first: bool,
    pub show_last: bool,
    pub show_negative: bool,
    pub colors: SparklineColors,
    pub points: Vec<SparklinePointVisual>,
}

fn normalize_rect(a: CellCoord, b: CellCoord) -> (CellCoord, CellCoord) {
    let tl = CellCoord {
        row: a.row.min(b.row),
        col: a.col.min(b.col),
    };
    let br = CellCoord {
        row: a.row.max(b.row),
        col: a.col.max(b.col),
    };
    (tl, br)
}

/// Builds `(location, data_formula)` pairs mapping a data range onto a destination range.
pub fn build_sparkline_items(
    data_sheet: &str,
    data_tl: CellCoord,
    data_br: CellCoord,
    loc_tl: CellCoord,
    loc_br: CellCoord,
    orientation: Option<SparklineOrientation>,
) -> Result<Vec<SparklineItem>, GridError> {
    let (d_tl, d_br) = normalize_rect(data_tl, data_br);
    let (l_tl, l_br) = normalize_rect(loc_tl, loc_br);
    let d_rows = d_br.row - d_tl.row + 1;
    let d_cols = d_br.col - d_tl.col + 1;
    let l_rows = l_br.row - l_tl.row + 1;
    let l_cols = l_br.col - l_tl.col + 1;

    if l_rows == 1 && l_cols == 1 {
        return Ok(vec![SparklineItem {
            location: l_tl,
            data_formula: format_sheet_range_formula(data_sheet, d_tl, d_br),
        }]);
    }

    let loc_count = (l_rows as u64) * (l_cols as u64);
    let by_rows = match orientation {
        Some(SparklineOrientation::Rows) => true,
        Some(SparklineOrientation::Columns) => false,
        None => {
            if l_cols == 1 && l_rows == d_rows {
                true
            } else if l_rows == 1 && l_cols == d_cols {
                false
            } else if l_rows as u64 == d_rows as u64 && loc_count == d_rows as u64 {
                true
            } else if l_cols as u64 == d_cols as u64 && loc_count == d_cols as u64 {
                false
            } else {
                return Err(GridError::InvalidSparkline(format!(
                    "sparkline data range ({d_rows}x{d_cols}) does not match location range ({l_rows}x{l_cols})"
                )));
            }
        }
    };

    let expected = if by_rows {
        d_rows as u64
    } else {
        d_cols as u64
    };
    if loc_count != expected {
        return Err(GridError::InvalidSparkline(format!(
            "location cell count ({loc_count}) must match sparkline series count ({expected})"
        )));
    }

    let mut locs = Vec::with_capacity(loc_count as usize);
    for r in l_tl.row..=l_br.row {
        for c in l_tl.col..=l_br.col {
            locs.push(CellCoord::new(r, c)?);
        }
    }

    let mut items = Vec::with_capacity(locs.len());
    for (idx, loc) in locs.into_iter().enumerate() {
        let (s_tl, s_br) = if by_rows {
            let r = d_tl.row + idx as u32;
            (CellCoord::new(r, d_tl.col)?, CellCoord::new(r, d_br.col)?)
        } else {
            let c = d_tl.col + idx as u16;
            (CellCoord::new(d_tl.row, c)?, CellCoord::new(d_br.row, c)?)
        };
        items.push(SparklineItem {
            location: loc,
            data_formula: format_sheet_range_formula(data_sheet, s_tl, s_br),
        });
    }
    Ok(items)
}

/// Evaluates all sparkline groups intersecting viewport `[r0..=r1, c0..=c1]` on `sheet_name`.
pub fn evaluate_sparkline_viewport(
    wb: &Workbook,
    sheet_name: &str,
    r0: u32,
    c0: u16,
    r1: u32,
    c1: u16,
) -> Result<BTreeMap<(u32, u16), SparklineCellVisual>, GridError> {
    let ws = wb.sheet(sheet_name)?;
    let sheet_idx = wb.sheet_index(sheet_name).unwrap_or(0);
    let r_min = r0.min(r1);
    let r_max = r0.max(r1);
    let c_min = c0.min(c1);
    let c_max = c0.max(c1);

    let mut out = BTreeMap::new();
    if ws.sparkline_groups().is_empty() {
        return Ok(out);
    }

    for grp in ws.sparkline_groups() {
        let any_visible = grp.items.iter().any(|it| {
            it.location.row >= r_min
                && it.location.row <= r_max
                && it.location.col >= c_min
                && it.location.col <= c_max
        });
        if !any_visible {
            continue;
        }

        let date_vals: Vec<Option<f64>> = if grp.date_axis {
            match &grp.date_formula {
                Some(df) if !df.trim().is_empty() => extract_points_from_formula(
                    wb,
                    sheet_idx,
                    df,
                    !grp.display_hidden,
                    ChartRowCol::Rows,
                )
                .into_iter()
                .map(|pt| match pt {
                    ExtractedPoint::Number(n, _) if n.is_finite() => Some(n),
                    _ => None,
                })
                .collect(),
                _ => Vec::new(),
            }
        } else {
            Vec::new()
        };

        struct ItemEval {
            location: CellCoord,
            points: Vec<SparklinePointVisual>,
            item_min: Option<f64>,
            item_max: Option<f64>,
            has_empty_zero: bool,
        }

        let mut evaluated_items = Vec::with_capacity(grp.items.len());
        let mut group_min: Option<f64> = None;
        let mut group_max: Option<f64> = None;
        let mut group_has_empty_zero = false;

        for item in &grp.items {
            let raw_pts = extract_points_from_formula(
                wb,
                sheet_idx,
                &item.data_formula,
                !grp.display_hidden,
                ChartRowCol::Rows,
            );
            let mut vals: Vec<Option<f64>> = Vec::with_capacity(raw_pts.len());
            let mut has_empty_zero = false;
            for pt in raw_pts {
                match pt {
                    ExtractedPoint::Number(n, _) if n.is_finite() => vals.push(Some(n)),
                    ExtractedPoint::Empty => {
                        if grp.display_blanks_as == ChartDisplayBlanksAs::Zero {
                            has_empty_zero = true;
                        }
                        vals.push(None);
                    }
                    ExtractedPoint::Text(_)
                    | ExtractedPoint::NonNumeric
                    | ExtractedPoint::Number(_, _) => vals.push(None),
                }
            }

            let mut item_min: Option<f64> = None;
            let mut item_max: Option<f64> = None;
            let mut first_idx: Option<usize> = None;
            let mut last_idx: Option<usize> = None;

            for (idx, val_opt) in vals.iter().enumerate() {
                let effective = match val_opt {
                    Some(v) => Some(*v),
                    None if has_empty_zero => Some(0.0),
                    None => None,
                };
                if val_opt.is_some() {
                    if first_idx.is_none() {
                        first_idx = Some(idx);
                    }
                    last_idx = Some(idx);
                }
                if let Some(v) = effective {
                    item_min = Some(item_min.map_or(v, |m| m.min(v)));
                    item_max = Some(item_max.map_or(v, |m| m.max(v)));
                    group_min = Some(group_min.map_or(v, |m| m.min(v)));
                    group_max = Some(group_max.map_or(v, |m| m.max(v)));
                }
            }
            if has_empty_zero {
                group_has_empty_zero = true;
            }

            // High/Low markers highlight actual numeric extrema.
            let mut num_min: Option<f64> = None;
            let mut num_max: Option<f64> = None;
            for v in vals.iter().flatten() {
                num_min = Some(num_min.map_or(*v, |m| m.min(*v)));
                num_max = Some(num_max.map_or(*v, |m| m.max(*v)));
            }

            let mut pts = Vec::with_capacity(vals.len());
            for (idx, val_opt) in vals.iter().enumerate() {
                let is_high = matches!(
                    (val_opt, num_max),
                    (Some(v), Some(mx)) if (*v - mx).abs() <= 1e-12
                );
                let is_low = matches!(
                    (val_opt, num_min),
                    (Some(v), Some(mn)) if (*v - mn).abs() <= 1e-12
                );
                let is_negative = matches!(val_opt, Some(v) if *v < 0.0);
                pts.push(SparklinePointVisual {
                    index: idx,
                    value: *val_opt,
                    date_x: date_vals.get(idx).copied().flatten(),
                    is_high,
                    is_low,
                    is_first: first_idx == Some(idx),
                    is_last: last_idx == Some(idx),
                    is_negative,
                });
            }

            evaluated_items.push(ItemEval {
                location: item.location,
                points: pts,
                item_min,
                item_max,
                has_empty_zero,
            });
        }

        for ev in evaluated_items {
            if ev.location.row < r_min
                || ev.location.row > r_max
                || ev.location.col < c_min
                || ev.location.col > c_max
            {
                continue;
            }

            let (y_min, y_max) = if grp.spark_type == SparklineType::Stacked {
                (-1.0, 1.0)
            } else {
                let mut auto_min = match grp.min_axis_type {
                    SparklineScale::Group => group_min.unwrap_or(0.0),
                    SparklineScale::Individual | SparklineScale::Custom => {
                        ev.item_min.unwrap_or(0.0)
                    }
                };
                let mut auto_max = match grp.max_axis_type {
                    SparklineScale::Group => group_max.unwrap_or(1.0),
                    SparklineScale::Individual | SparklineScale::Custom => {
                        ev.item_max.unwrap_or(1.0)
                    }
                };
                let z_flag = match grp.min_axis_type {
                    SparklineScale::Group => group_has_empty_zero,
                    _ => ev.has_empty_zero,
                };
                if grp.spark_type == SparklineType::Column || z_flag {
                    if matches!(
                        grp.min_axis_type,
                        SparklineScale::Group | SparklineScale::Individual
                    ) && auto_min > 0.0
                        && grp.spark_type == SparklineType::Column
                    {
                        auto_min = 0.0;
                    }
                    if matches!(
                        grp.max_axis_type,
                        SparklineScale::Group | SparklineScale::Individual
                    ) && auto_max < 0.0
                        && grp.spark_type == SparklineType::Column
                    {
                        auto_max = 0.0;
                    }
                }
                let mut ymin = match grp.min_axis_type {
                    SparklineScale::Custom => grp.manual_min.unwrap_or(auto_min),
                    _ => auto_min,
                };
                let mut ymax = match grp.max_axis_type {
                    SparklineScale::Custom => grp.manual_max.unwrap_or(auto_max),
                    _ => auto_max,
                };
                if (ymax - ymin).abs() <= 1e-12 {
                    let pad = if ymin.abs() > 1.0 {
                        ymin.abs() * 0.1
                    } else {
                        1.0
                    };
                    ymin -= pad;
                    ymax += pad;
                }
                if ymax < ymin {
                    std::mem::swap(&mut ymin, &mut ymax);
                }
                (ymin, ymax)
            };

            out.insert(
                (ev.location.row, ev.location.col),
                SparklineCellVisual {
                    group_id: grp.id,
                    row: ev.location.row,
                    col: ev.location.col,
                    spark_type: grp.spark_type,
                    display_blanks_as: grp.display_blanks_as,
                    y_min,
                    y_max,
                    line_weight_pt: grp.line_weight_pt,
                    date_axis: grp.date_axis,
                    right_to_left: grp.right_to_left,
                    display_x_axis: grp.display_x_axis,
                    show_markers: grp.show_markers,
                    show_high: grp.show_high,
                    show_low: grp.show_low,
                    show_first: grp.show_first,
                    show_last: grp.show_last,
                    show_negative: grp.show_negative,
                    colors: grp.colors,
                    points: ev.points,
                },
            );
        }
    }

    Ok(out)
}

/// Rewrites sheet-qualified formulas inside a `SparklineGroup` when a sheet is renamed.
pub fn rewrite_sparkline_sheet_refs(grp: &mut SparklineGroup, old_sheet: &str, new_sheet: &str) {
    for item in &mut grp.items {
        item.data_formula =
            rewrite_sheet_prefix_in_formula(&item.data_formula, old_sheet, new_sheet);
    }
    if let Some(ref mut df) = grp.date_formula {
        *df = rewrite_sheet_prefix_in_formula(df, old_sheet, new_sheet);
    }
}
