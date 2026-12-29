use std::collections::HashMap;
use std::sync::Arc;

use serde::{Deserialize, Serialize};

use crate::formula::eval::{clipped_area_bounds, eval_expr, EvalContext, EvalValue};
use crate::formula::lexer::{tokenize, TokenKind};
use crate::formula::parser::parse_formula;

use super::cell::CellValue;
use super::coord::CellCoord;
use super::style::validate_rgb;
use super::workbook::Workbook;
use super::GridError;

const DEFAULT_CHART_PALETTE: [u32; 6] = [
    0x4472C4, // Accent 1
    0xED7D31, // Accent 2
    0xA5A5A5, // Accent 3
    0xFFC000, // Accent 4
    0x5B9BD5, // Accent 5
    0x70AD47, // Accent 6
];

typelib_enum! {
    /// Chart subtype matching Excel `XlChartType`.
    pub enum ChartType (default = ColumnClustered) {
        ColumnClustered => ("column_clustered", "xlColumnClustered", 51),
        ColumnStacked => ("column_stacked", "xlColumnStacked", 52),
        ColumnStacked100 => ("column_stacked_100", "xlColumnStacked100", 53),
        Column3D => ("column_3d", "xl3DColumn", -4100),
        Column3DClustered => ("column_3d_clustered", "xl3DColumnClustered", 54),
        Column3DStacked => ("column_3d_stacked", "xl3DColumnStacked", 55),
        Column3DStacked100 => ("column_3d_stacked_100", "xl3DColumnStacked100", 56),
        BarClustered => ("bar_clustered", "xlBarClustered", 57),
        BarStacked => ("bar_stacked", "xlBarStacked", 58),
        BarStacked100 => ("bar_stacked_100", "xlBarStacked100", 59),
        Bar3DClustered => ("bar_3d_clustered", "xl3DBarClustered", 60),
        Bar3DStacked => ("bar_3d_stacked", "xl3DBarStacked", 61),
        Bar3DStacked100 => ("bar_3d_stacked_100", "xl3DBarStacked100", 62),
        Line => ("line", "xlLine", 4),
        LineStacked => ("line_stacked", "xlLineStacked", 63),
        LineStacked100 => ("line_stacked_100", "xlLineStacked100", 64),
        LineMarkers => ("line_markers", "xlLineMarkers", 65),
        LineMarkersStacked => ("line_markers_stacked", "xlLineMarkersStacked", 66),
        LineMarkersStacked100 => ("line_markers_stacked_100", "xlLineMarkersStacked100", 67),
        Line3D => ("line_3d", "xl3DLine", -4101),
        Area => ("area", "xlArea", 1),
        AreaStacked => ("area_stacked", "xlAreaStacked", 76),
        AreaStacked100 => ("area_stacked_100", "xlAreaStacked100", 77),
        Area3D => ("area_3d", "xl3DArea", -4098),
        Pie => ("pie", "xlPie", 5),
        PieExploded => ("pie_exploded", "xlPieExploded", 69),
        Pie3D => ("pie_3d", "xl3DPie", -4102),
        Pie3DExploded => ("pie_3d_exploded", "xl3DPieExploded", 70),
        PieOfPie => ("pie_of_pie", "xlPieOfPie", 68),
        BarOfPie => ("bar_of_pie", "xlBarOfPie", 71),
        Doughnut => ("doughnut", "xlDoughnut", -4120),
        DoughnutExploded => ("doughnut_exploded", "xlDoughnutExploded", 80),
        XYScatter => ("xy_scatter", "xlXYScatter", -4169),
        XYScatterSmooth => ("xy_scatter_smooth", "xlXYScatterSmooth", 72),
        XYScatterSmoothNoMarkers => ("xy_scatter_smooth_no_markers", "xlXYScatterSmoothNoMarkers", 73),
        XYScatterLines => ("xy_scatter_lines", "xlXYScatterLines", 74),
        XYScatterLinesNoMarkers => ("xy_scatter_lines_no_markers", "xlXYScatterLinesNoMarkers", 75),
        Radar => ("radar", "xlRadar", -4151),
        RadarMarkers => ("radar_markers", "xlRadarMarkers", 81),
        RadarFilled => ("radar_filled", "xlRadarFilled", 82),
        Treemap => ("treemap", "xlTreemap", 117),
        Histogram => ("histogram", "xlHistogram", 118),
        Waterfall => ("waterfall", "xlWaterfall", 119),
        Sunburst => ("sunburst", "xlSunburst", 120),
        BoxWhisker => ("box_whisker", "xlBoxwhisker", 121),
        Pareto => ("pareto", "xlPareto", 122),
        Funnel => ("funnel", "xlFunnel", 123),
        Bubble => ("bubble", "xlBubble", 15),
        Bubble3D => ("bubble_3d", "xlBubble3DEffect", 87),
        StockHLC => ("stock_hlc", "xlStockHLC", 88),
        StockOHLC => ("stock_ohlc", "xlStockOHLC", 89),
        Surface => ("surface", "xlSurface", 83),
        SurfaceHeatmap => ("surface_heatmap", "xlSurfaceTopView", 85),
        SurfaceWireframe => ("surface_wireframe", "xlSurfaceWireframe", 84),
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ChartFamily {
    Column,
    Bar,
    Line,
    Area,
    Pie,
    Doughnut,
    Scatter,
    Radar,
    Waterfall,
    Treemap,
    Histogram,
    Sunburst,
    BoxWhisker,
    Pareto,
    Funnel,
    Bubble,
    Stock,
    Surface,
}

impl ChartType {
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
            "column" | "col" => Ok(Self::ColumnClustered),
            "column_stacked100" => Ok(Self::ColumnStacked100),
            "3d_column_stacked" => Ok(Self::Column3DStacked),
            "column_3d_stacked100" | "3d_column_stacked100" => Ok(Self::Column3DStacked100),
            "3d_column" | "3d_column_clustered" => Ok(Self::Column3DClustered),
            "bar" => Ok(Self::BarClustered),
            "bar_stacked100" => Ok(Self::BarStacked100),
            "bar_3d" | "3d_bar" | "3d_bar_clustered" => Ok(Self::Bar3DClustered),
            "bar_3d_stacked100" => Ok(Self::Bar3DStacked100),
            "3d_pie" => Ok(Self::Pie3D),
            "3d_pie_exploded" => Ok(Self::Pie3DExploded),
            "pieofpie" | "pie_of_pie" => Ok(Self::PieOfPie),
            "barofpie" | "bar_of_pie" => Ok(Self::BarOfPie),
            "line_stacked100" => Ok(Self::LineStacked100),
            "line_markers_stacked100" => Ok(Self::LineMarkersStacked100),
            "3d_line" | "line3d" => Ok(Self::Line3D),
            "area_stacked100" => Ok(Self::AreaStacked100),
            "3d_area" | "area3d" => Ok(Self::Area3D),
            "scatter" | "xy" => Ok(Self::XYScatter),
            "scatter_lines" => Ok(Self::XYScatterLines),
            "scatter_lines_no_markers" => Ok(Self::XYScatterLinesNoMarkers),
            "scatter_smooth" => Ok(Self::XYScatterSmooth),
            "scatter_smooth_no_markers" => Ok(Self::XYScatterSmoothNoMarkers),
            "boxwhisker" | "box_and_whisker" | "box_plot" | "boxplot" => Ok(Self::BoxWhisker),
            "regionmap" => Ok(Self::Treemap),
            "bubble3d" | "bubble_3d_effect" => Ok(Self::Bubble3D),
            "stock" | "stockhlc" | "stock_hlc" => Ok(Self::StockHLC),
            "stockohlc" | "stock_ohlc" => Ok(Self::StockOHLC),
            "surface_top_view" | "heatmap" => Ok(Self::SurfaceHeatmap),
            "wireframe" => Ok(Self::SurfaceWireframe),
            _ => Err(GridError::InvalidChart(format!("unknown chart type '{s}'"))),
        }
    }

    pub const fn family(self) -> ChartFamily {
        match self {
            Self::ColumnClustered
            | Self::ColumnStacked
            | Self::ColumnStacked100
            | Self::Column3D
            | Self::Column3DClustered
            | Self::Column3DStacked
            | Self::Column3DStacked100 => ChartFamily::Column,
            Self::BarClustered
            | Self::BarStacked
            | Self::BarStacked100
            | Self::Bar3DClustered
            | Self::Bar3DStacked
            | Self::Bar3DStacked100 => ChartFamily::Bar,
            Self::Line
            | Self::LineStacked
            | Self::LineStacked100
            | Self::LineMarkers
            | Self::LineMarkersStacked
            | Self::LineMarkersStacked100
            | Self::Line3D => ChartFamily::Line,
            Self::Area | Self::AreaStacked | Self::AreaStacked100 | Self::Area3D => {
                ChartFamily::Area
            }
            Self::Pie
            | Self::PieExploded
            | Self::Pie3D
            | Self::Pie3DExploded
            | Self::PieOfPie
            | Self::BarOfPie => ChartFamily::Pie,
            Self::Doughnut | Self::DoughnutExploded => ChartFamily::Doughnut,
            Self::XYScatter
            | Self::XYScatterSmooth
            | Self::XYScatterSmoothNoMarkers
            | Self::XYScatterLines
            | Self::XYScatterLinesNoMarkers => ChartFamily::Scatter,
            Self::Radar | Self::RadarMarkers | Self::RadarFilled => ChartFamily::Radar,
            Self::Waterfall => ChartFamily::Waterfall,
            Self::Treemap => ChartFamily::Treemap,
            Self::Histogram => ChartFamily::Histogram,
            Self::Sunburst => ChartFamily::Sunburst,
            Self::BoxWhisker => ChartFamily::BoxWhisker,
            Self::Pareto => ChartFamily::Pareto,
            Self::Funnel => ChartFamily::Funnel,
            Self::Bubble | Self::Bubble3D => ChartFamily::Bubble,
            Self::StockHLC | Self::StockOHLC => ChartFamily::Stock,
            Self::Surface | Self::SurfaceHeatmap | Self::SurfaceWireframe => ChartFamily::Surface,
        }
    }

    pub const fn is_3d(self) -> bool {
        matches!(
            self,
            Self::Column3D
                | Self::Column3DClustered
                | Self::Column3DStacked
                | Self::Column3DStacked100
                | Self::Bar3DClustered
                | Self::Bar3DStacked
                | Self::Bar3DStacked100
                | Self::Pie3D
                | Self::Pie3DExploded
                | Self::Line3D
                | Self::Area3D
                | Self::Bubble3D
                | Self::Surface
                | Self::SurfaceWireframe
        )
    }

    pub const fn needs_series_axis(self) -> bool {
        self.is_surface() || matches!(self, Self::Line3D | Self::Area3D | Self::Column3D)
    }

    pub const fn is_horizontal_bar(self) -> bool {
        matches!(
            self,
            Self::BarClustered
                | Self::BarStacked
                | Self::BarStacked100
                | Self::Bar3DClustered
                | Self::Bar3DStacked
                | Self::Bar3DStacked100
        )
    }

    pub const fn is_stacked(self) -> bool {
        matches!(
            self,
            Self::ColumnStacked
                | Self::ColumnStacked100
                | Self::Column3DStacked
                | Self::Column3DStacked100
                | Self::BarStacked
                | Self::BarStacked100
                | Self::Bar3DStacked
                | Self::Bar3DStacked100
                | Self::LineStacked
                | Self::LineStacked100
                | Self::LineMarkersStacked
                | Self::LineMarkersStacked100
                | Self::AreaStacked
                | Self::AreaStacked100
        )
    }

    pub const fn is_stacked_100(self) -> bool {
        matches!(
            self,
            Self::ColumnStacked100
                | Self::Column3DStacked100
                | Self::BarStacked100
                | Self::Bar3DStacked100
                | Self::LineStacked100
                | Self::LineMarkersStacked100
                | Self::AreaStacked100
        )
    }

    pub const fn is_pie_or_doughnut(self) -> bool {
        matches!(
            self,
            Self::Pie
                | Self::PieExploded
                | Self::Pie3D
                | Self::Pie3DExploded
                | Self::PieOfPie
                | Self::BarOfPie
                | Self::Doughnut
                | Self::DoughnutExploded
        )
    }

    pub const fn is_exploded_pie(self) -> bool {
        matches!(
            self,
            Self::PieExploded | Self::Pie3DExploded | Self::DoughnutExploded
        )
    }

    pub const fn is_scatter(self) -> bool {
        matches!(self.family(), ChartFamily::Scatter)
    }

    pub const fn is_bubble(self) -> bool {
        matches!(self.family(), ChartFamily::Bubble)
    }

    pub const fn is_xy_numeric(self) -> bool {
        self.is_scatter() || self.is_bubble()
    }

    pub const fn is_stock(self) -> bool {
        matches!(self.family(), ChartFamily::Stock)
    }

    pub const fn is_surface(self) -> bool {
        matches!(self.family(), ChartFamily::Surface)
    }

    pub const fn is_radar(self) -> bool {
        matches!(self.family(), ChartFamily::Radar)
    }

    pub const fn is_waterfall(self) -> bool {
        matches!(self, Self::Waterfall)
    }

    pub const fn is_statistical_or_hierarchy(self) -> bool {
        matches!(
            self,
            Self::Treemap
                | Self::Histogram
                | Self::Waterfall
                | Self::Sunburst
                | Self::BoxWhisker
                | Self::Pareto
                | Self::Funnel
        )
    }

    pub const fn has_markers(self) -> bool {
        matches!(
            self,
            Self::LineMarkers
                | Self::LineMarkersStacked
                | Self::LineMarkersStacked100
                | Self::XYScatter
                | Self::XYScatterSmooth
                | Self::XYScatterLines
                | Self::RadarMarkers
        )
    }

    pub const fn has_axes(self) -> bool {
        !self.is_pie_or_doughnut() && !matches!(self, Self::Treemap | Self::Sunburst)
    }
}

typelib_enum! {
    /// Error bar calculation method matching Excel `XlErrorBarType`.
    pub enum ChartErrorBarType (default = StandardError) {
        Fixed => ("fixed", "xlErrorBarTypeFixedValue", 1),
        Percentage => ("percentage", "xlErrorBarTypePercent", 2),
        StdDev => ("std_dev", "xlErrorBarTypeStDev", -4155),
        StandardError => ("standard_error", "xlErrorBarTypeStError", 4),
    }
}

impl ChartErrorBarType {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Fixed => "fixedVal",
            Self::Percentage => "percentage",
            Self::StdDev => "stdDev",
            Self::StandardError => "stdErr",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "fixedVal" | "fixed" => Self::Fixed,
            "percentage" | "percent" => Self::Percentage,
            "stdDev" => Self::StdDev,
            _ => Self::StandardError,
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
        match trimmed.to_ascii_lowercase().replace('-', "_").as_str() {
            "fixedval" | "fixed_value" => Ok(Self::Fixed),
            "percent" => Ok(Self::Percentage),
            "stdev" | "std_deviation" => Ok(Self::StdDev),
            "stderr" | "se" => Ok(Self::StandardError),
            _ => Err(GridError::InvalidChart(format!(
                "unknown error bar type '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Error bar direction matching Excel `XlErrorBarDirection` / `XlErrorBarInclude`.
    pub enum ChartErrorBarDirection (default = Both) {
        Both => ("both", "xlErrorBarIncludeBoth", 1),
        Plus => ("plus", "xlErrorBarIncludePlusValues", 2),
        Minus => ("minus", "xlErrorBarIncludeMinusValues", 3),
    }
}

impl ChartErrorBarDirection {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Both => "both",
            Self::Plus => "plus",
            Self::Minus => "minus",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "plus" => Self::Plus,
            "minus" => Self::Minus,
            _ => Self::Both,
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
        Err(GridError::InvalidChart(format!(
            "unknown error bar direction '{s}'"
        )))
    }
}

/// Series error bar configuration (`Fixed`, `Percentage`, `StdDev`, `StandardError`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartErrorBars {
    pub error_type: ChartErrorBarType,
    pub direction: ChartErrorBarDirection,
    pub value: f64,
    pub no_end_cap: bool,
}

impl Default for ChartErrorBars {
    fn default() -> Self {
        Self {
            error_type: ChartErrorBarType::StandardError,
            direction: ChartErrorBarDirection::Both,
            value: 1.0,
            no_end_cap: false,
        }
    }
}

impl ChartErrorBars {
    pub fn validate(&self) -> Result<(), GridError> {
        if !self.value.is_finite() || self.value < 0.0 {
            return Err(GridError::InvalidChart(format!(
                "error bar value must be finite and non-negative, got {}",
                self.value
            )));
        }
        Ok(())
    }
}

typelib_enum! {
    /// Series orientation matching Excel `XlRowCol`.
    pub enum ChartRowCol (default = Columns) {
        Rows => ("rows", "xlRows", 1),
        Columns => ("columns", "xlColumns", 2),
    }
}

impl ChartRowCol {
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
            "row" | "r" => Ok(Self::Rows),
            "col" | "column" | "c" => Ok(Self::Columns),
            _ => Err(GridError::InvalidChart(format!(
                "unknown plot orientation '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Legend placement matching Excel `XlLegendPosition`.
    pub enum ChartLegendPos (default = Right) {
        Bottom => ("bottom", "xlLegendPositionBottom", -4107),
        Corner => ("corner", "xlLegendPositionCorner", 2),
        Left => ("left", "xlLegendPositionLeft", -4131),
        Right => ("right", "xlLegendPositionRight", -4152),
        Top => ("top", "xlLegendPositionTop", -4160),
        Custom => ("custom", "xlLegendPositionCustom", -4161),
    }
}

impl ChartLegendPos {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Bottom => "b",
            Self::Corner => "tr",
            Self::Left => "l",
            Self::Right | Self::Custom => "r",
            Self::Top => "t",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "b" => Self::Bottom,
            "tr" => Self::Corner,
            "l" => Self::Left,
            "t" => Self::Top,
            _ => Self::Right,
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
            "b" => Ok(Self::Bottom),
            "tr" => Ok(Self::Corner),
            "l" => Ok(Self::Left),
            "r" => Ok(Self::Right),
            "t" => Ok(Self::Top),
            _ => Err(GridError::InvalidChart(format!(
                "unknown legend position '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Blank cell handling matching Excel `XlDisplayBlanksAs`.
    pub enum ChartDisplayBlanksAs (default = NotPlotted) {
        NotPlotted => ("not_plotted", "xlNotPlotted", 1),
        Zero => ("zero", "xlZero", 2),
        Interpolated => ("interpolated", "xlInterpolated", 3),
    }
}

impl ChartDisplayBlanksAs {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::NotPlotted => "gap",
            Self::Zero => "zero",
            Self::Interpolated => "span",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "zero" => Self::Zero,
            "span" => Self::Interpolated,
            _ => Self::NotPlotted,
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
            "gap" => Ok(Self::NotPlotted),
            "span" => Ok(Self::Interpolated),
            _ => Err(GridError::InvalidChart(format!(
                "unknown display_blanks_as '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Axis category/value/series role matching Excel `XlAxisType`.
    pub enum ChartAxisType (default = Category) {
        Category => ("category", "xlCategory", 1),
        Value => ("value", "xlValue", 2),
        Series => ("series", "xlSeriesAxis", 3),
    }
}

impl ChartAxisType {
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
        Err(GridError::InvalidChart(format!("unknown axis type '{s}'")))
    }
}

typelib_enum! {
    /// Primary or secondary axis group matching Excel `XlAxisGroup`.
    pub enum ChartAxisGroup (default = Primary) {
        Primary => ("primary", "xlPrimary", 1),
        Secondary => ("secondary", "xlSecondary", 2),
    }
}

impl ChartAxisGroup {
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
        Err(GridError::InvalidChart(format!("unknown axis group '{s}'")))
    }
}

typelib_enum! {
    /// Axis tick mark style matching Excel `XlTickMark`.
    pub enum ChartTickMark (default = Outside) {
        None => ("none", "xlTickMarkNone", -4142),
        Inside => ("inside", "xlTickMarkInside", 2),
        Outside => ("outside", "xlTickMarkOutside", 3),
        Cross => ("cross", "xlTickMarkCross", 4),
    }
}

impl ChartTickMark {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Inside => "in",
            Self::Outside => "out",
            Self::Cross => "cross",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "none" => Self::None,
            "in" => Self::Inside,
            "cross" => Self::Cross,
            _ => Self::Outside,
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
            "in" => Ok(Self::Inside),
            "out" => Ok(Self::Outside),
            _ => Err(GridError::InvalidChart(format!("unknown tick mark '{s}'"))),
        }
    }
}

typelib_enum! {
    /// Axis tick label position matching Excel `XlTickLabelPosition`.
    pub enum ChartTickLabelPos (default = NextToAxis) {
        None => ("none", "xlTickLabelPositionNone", -4142),
        Low => ("low", "xlTickLabelPositionLow", -4134),
        High => ("high", "xlTickLabelPositionHigh", -4127),
        NextToAxis => ("next_to_axis", "xlTickLabelPositionNextToAxis", 4),
    }
}

impl ChartTickLabelPos {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::Low => "low",
            Self::High => "high",
            Self::NextToAxis => "nextTo",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "none" => Self::None,
            "low" => Self::Low,
            "high" => Self::High,
            _ => Self::NextToAxis,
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
            "nextto" | "next_to" => Ok(Self::NextToAxis),
            _ => Err(GridError::InvalidChart(format!(
                "unknown tick label position '{s}'"
            ))),
        }
    }
}

typelib_enum! {
    /// Trendline regression algorithm matching Excel `XlTrendlineType`.
    pub enum ChartTrendlineType (default = Linear) {
        Exponential => ("exponential", "xlExponential", 5),
        Linear => ("linear", "xlLinear", -4132),
        Logarithmic => ("logarithmic", "xlLogarithmic", -4133),
        MovingAvg => ("moving_avg", "xlMovingAvg", 6),
        Polynomial => ("polynomial", "xlPolynomial", 3),
        Power => ("power", "xlPower", 4),
    }
}

impl ChartTrendlineType {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Exponential => "exp",
            Self::Linear => "linear",
            Self::Logarithmic => "log",
            Self::MovingAvg => "movingAvg",
            Self::Polynomial => "poly",
            Self::Power => "power",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "exp" => Self::Exponential,
            "log" => Self::Logarithmic,
            "movingAvg" => Self::MovingAvg,
            "poly" => Self::Polynomial,
            "power" => Self::Power,
            _ => Self::Linear,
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
        match trimmed.to_ascii_lowercase().replace('-', "_").as_str() {
            "exp" => Ok(Self::Exponential),
            "log" => Ok(Self::Logarithmic),
            "poly" => Ok(Self::Polynomial),
            "moving_average" | "movingavg" => Ok(Self::MovingAvg),
            _ => Err(GridError::InvalidChart(format!(
                "unknown trendline type '{s}'"
            ))),
        }
    }
}

#[derive(Debug, Clone, PartialEq, Default, Serialize, Deserialize)]
pub struct ChartManualLayout {
    #[serde(default)]
    pub layout_target: Option<String>,
    #[serde(default)]
    pub x_mode: Option<String>,
    #[serde(default)]
    pub y_mode: Option<String>,
    #[serde(default)]
    pub x: Option<f64>,
    #[serde(default)]
    pub y: Option<f64>,
    #[serde(default)]
    pub w: Option<f64>,
    #[serde(default)]
    pub h: Option<f64>,
}

impl ChartManualLayout {
    pub fn is_empty(&self) -> bool {
        self.layout_target.is_none()
            && self.x_mode.is_none()
            && self.y_mode.is_none()
            && self.x.is_none()
            && self.y.is_none()
            && self.w.is_none()
            && self.h.is_none()
    }

    pub fn validate(&self) -> Result<(), GridError> {
        for (name, val) in [("x", self.x), ("y", self.y), ("w", self.w), ("h", self.h)] {
            if let Some(v) = val {
                if !v.is_finite() {
                    return Err(GridError::InvalidChart(format!(
                        "manual layout {name} must be finite"
                    )));
                }
            }
        }
        if let Some(w) = self.w {
            if w < 0.0 {
                return Err(GridError::InvalidChart(
                    "manual layout w must be >= 0".to_string(),
                ));
            }
        }
        if let Some(h) = self.h {
            if h < 0.0 {
                return Err(GridError::InvalidChart(
                    "manual layout h must be >= 0".to_string(),
                ));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct ChartDataLabels {
    pub show_value: bool,
    pub show_category: bool,
    pub show_series_name: bool,
    pub show_percent: bool,
    pub show_legend_key: bool,
    pub position: Option<String>,
    #[serde(default)]
    pub show_leader_lines: bool,
    #[serde(default)]
    pub leader_lines_color_rgb: Option<u32>,
    #[serde(default)]
    pub separator: Option<String>,
    #[serde(default)]
    pub point_labels: Vec<ChartPointDataLabel>,
}

/// Per-point data label override (`<c:dLbl><c:idx val="..."/>...`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize, Default)]
pub struct ChartPointDataLabel {
    pub idx: u32,
    #[serde(default)]
    pub text: Option<String>,
    #[serde(default)]
    pub show_value: Option<bool>,
    #[serde(default)]
    pub show_category: Option<bool>,
    #[serde(default)]
    pub show_series_name: Option<bool>,
    #[serde(default)]
    pub show_percent: Option<bool>,
    #[serde(default)]
    pub show_legend_key: Option<bool>,
    #[serde(default)]
    pub position: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartTrendline {
    pub trend_type: ChartTrendlineType,
    pub order: u8,
    pub period: u32,
    pub name: Option<String>,
    pub forward: f64,
    pub backward: f64,
    pub intercept: Option<f64>,
    pub display_equation: bool,
    pub display_r_squared: bool,
    pub color_rgb: Option<u32>,
    #[serde(default)]
    pub label_num_format: Option<String>,
}

impl Default for ChartTrendline {
    fn default() -> Self {
        Self {
            trend_type: ChartTrendlineType::Linear,
            order: 2,
            period: 2,
            name: None,
            forward: 0.0,
            backward: 0.0,
            intercept: None,
            display_equation: false,
            display_r_squared: false,
            color_rgb: None,
            label_num_format: None,
        }
    }
}

impl ChartTrendline {
    pub fn validate(&self) -> Result<(), GridError> {
        if self.trend_type == ChartTrendlineType::Polynomial && !(2..=6).contains(&self.order) {
            return Err(GridError::InvalidChart(format!(
                "polynomial trendline order must be in 2..=6, got {}",
                self.order
            )));
        }
        if self.trend_type == ChartTrendlineType::MovingAvg && self.period < 2 {
            return Err(GridError::InvalidChart(format!(
                "moving average period must be >= 2, got {}",
                self.period
            )));
        }
        if !self.forward.is_finite() || self.forward < 0.0 {
            return Err(GridError::InvalidChart(
                "trendline forward forecast must be finite and >= 0".to_string(),
            ));
        }
        if !self.backward.is_finite() || self.backward < 0.0 {
            return Err(GridError::InvalidChart(
                "trendline backward forecast must be finite and >= 0".to_string(),
            ));
        }
        if let Some(ic) = self.intercept {
            if !ic.is_finite() {
                return Err(GridError::InvalidChart(
                    "trendline intercept must be finite".to_string(),
                ));
            }
            if self.trend_type == ChartTrendlineType::Exponential && ic <= 0.0 {
                return Err(GridError::InvalidChart(
                    "exponential trendline intercept must be > 0".to_string(),
                ));
            }
        }
        if let Some(rgb) = self.color_rgb {
            validate_rgb(rgb)?;
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartSeries {
    pub name: Option<String>,
    pub name_formula: Option<String>,
    pub categories_formula: Option<String>,
    pub values_formula: String,
    pub bubble_sizes_formula: Option<String>,
    pub chart_type: Option<ChartType>,
    pub axis_group: ChartAxisGroup,
    pub color_rgb: Option<u32>,
    pub marker_style: Option<String>,
    pub marker_size: Option<u8>,
    pub smooth: Option<bool>,
    pub explosion_pct: Option<u32>,
    /// Fill colours of single points (`<c:dPt>`), by point index.
    #[serde(default)]
    pub point_colors: std::collections::BTreeMap<u32, u32>,
    pub waterfall_totals: Vec<usize>,
    pub data_labels: Option<ChartDataLabels>,
    pub error_bars: Option<ChartErrorBars>,
    pub trendlines: Vec<ChartTrendline>,
    pub cached_categories: Vec<String>,
    pub cached_values: Vec<Option<f64>>,
    pub cached_bubble_sizes: Vec<Option<f64>>,
}

impl Default for ChartSeries {
    fn default() -> Self {
        Self {
            name: None,
            name_formula: None,
            categories_formula: None,
            values_formula: String::new(),
            bubble_sizes_formula: None,
            chart_type: None,
            axis_group: ChartAxisGroup::Primary,
            color_rgb: None,
            marker_style: None,
            marker_size: None,
            smooth: None,
            explosion_pct: None,
            point_colors: Default::default(),
            waterfall_totals: Vec::new(),
            data_labels: None,
            error_bars: None,
            trendlines: Vec::new(),
            cached_categories: Vec::new(),
            cached_values: Vec::new(),
            cached_bubble_sizes: Vec::new(),
        }
    }
}

impl ChartSeries {
    pub fn effective_chart_type(&self, parent: ChartType) -> ChartType {
        self.chart_type.unwrap_or(parent)
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if self.values_formula.trim().is_empty() && self.cached_values.is_empty() {
            return Err(GridError::InvalidChart(
                "chart series must specify values_formula or cached_values".to_string(),
            ));
        }
        if let Some(rgb) = self.color_rgb {
            validate_rgb(rgb)?;
        }
        if let Some(ms) = self.marker_size {
            if !(2..=72).contains(&ms) {
                return Err(GridError::InvalidChart(format!(
                    "marker_size must be in 2..=72, got {ms}"
                )));
            }
        }
        for tl in &self.trendlines {
            tl.validate()?;
        }
        if let Some(ref eb) = self.error_bars {
            eb.validate()?;
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartAxisSpec {
    pub axis_type: ChartAxisType,
    pub axis_group: ChartAxisGroup,
    pub title: Option<String>,
    pub visible: bool,
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub major_unit: Option<f64>,
    pub minor_unit: Option<f64>,
    pub major_gridlines: bool,
    pub minor_gridlines: bool,
    pub major_tick_mark: ChartTickMark,
    pub minor_tick_mark: ChartTickMark,
    pub tick_label_pos: ChartTickLabelPos,
    pub num_format: Option<String>,
    pub crosses: Option<String>,
    pub crosses_at: Option<f64>,
    pub log_base: Option<f64>,
    pub reversed: bool,
    #[serde(default)]
    pub display_units: Option<String>,
    #[serde(default)]
    pub custom_display_unit: Option<f64>,
    #[serde(default)]
    pub show_display_units_label: bool,
    #[serde(default)]
    pub tick_label_skip: Option<u32>,
    #[serde(default)]
    pub tick_mark_skip: Option<u32>,
    #[serde(default)]
    pub label_offset_pct: Option<u16>,
    #[serde(default)]
    pub no_multi_level_lbl: Option<bool>,
}

fn default_true() -> bool {
    true
}

pub fn normalize_bar_shape(raw: &str) -> Option<&'static str> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    match trimmed
        .to_ascii_lowercase()
        .replace(['-', ' '], "_")
        .as_str()
    {
        "box" | "xlbox" => Some("box"),
        "cylinder" | "cyl" | "xlcylinder" => Some("cylinder"),
        "cone" | "xlconetopoint" => Some("cone"),
        "conetomax" | "cone_to_max" | "xlconetomax" => Some("coneToMax"),
        "pyramid" | "xlpyramidtopoint" => Some("pyramid"),
        "pyramidtomax" | "pyramid_to_max" | "xlpyramidtomax" => Some("pyramidToMax"),
        _ => None,
    }
}

pub fn normalize_bubble_size_represents(raw: &str) -> Option<&'static str> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    match trimmed
        .to_ascii_lowercase()
        .replace(['-', ' '], "_")
        .as_str()
    {
        "area" | "xlsizeisarea" | "1" => Some("area"),
        "w" | "width" | "xlsizeiswidth" | "2" => Some("w"),
        _ => None,
    }
}

pub fn normalize_display_units(raw: &str) -> Option<&'static str> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    match trimmed
        .to_ascii_lowercase()
        .replace(['-', ' '], "_")
        .as_str()
    {
        "hundreds" | "xlhundreds" | "-2" => Some("hundreds"),
        "thousands" | "xlthousands" | "-3" => Some("thousands"),
        "tenthousands" | "ten_thousands" | "xltenthousands" | "-4" => Some("tenThousands"),
        "hundredthousands" | "hundred_thousands" | "xlhundredthousands" | "-5" => {
            Some("hundredThousands")
        }
        "millions" | "xlmillions" | "-6" => Some("millions"),
        "tenmillions" | "ten_millions" | "xltenmillions" | "-7" => Some("tenMillions"),
        "hundredmillions" | "hundred_millions" | "xlhundredmillions" | "-8" => {
            Some("hundredMillions")
        }
        "billions" | "xlbillions" | "-9" => Some("billions"),
        "trillions" | "xltrillions" | "-10" => Some("trillions"),
        _ => None,
    }
}

impl Default for ChartAxisSpec {
    fn default() -> Self {
        Self {
            axis_type: ChartAxisType::Category,
            axis_group: ChartAxisGroup::Primary,
            title: None,
            visible: true,
            min: None,
            max: None,
            major_unit: None,
            minor_unit: None,
            major_gridlines: false,
            minor_gridlines: false,
            major_tick_mark: ChartTickMark::Outside,
            minor_tick_mark: ChartTickMark::None,
            tick_label_pos: ChartTickLabelPos::NextToAxis,
            num_format: None,
            crosses: None,
            crosses_at: None,
            log_base: None,
            reversed: false,
            display_units: None,
            custom_display_unit: None,
            show_display_units_label: false,
            tick_label_skip: None,
            tick_mark_skip: None,
            label_offset_pct: None,
            no_multi_level_lbl: None,
        }
    }
}

impl ChartAxisSpec {
    pub fn default_value(group: ChartAxisGroup) -> Self {
        Self {
            axis_type: ChartAxisType::Value,
            axis_group: group,
            major_gridlines: group == ChartAxisGroup::Primary,
            crosses: (group == ChartAxisGroup::Secondary).then(|| "max".to_string()),
            ..Self::default()
        }
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if let (Some(mn), Some(mx)) = (self.min, self.max) {
            if !mn.is_finite() || !mx.is_finite() || mn >= mx {
                return Err(GridError::InvalidChart(format!(
                    "axis min ({mn}) must be strictly less than max ({mx})"
                )));
            }
        }
        if let Some(mn) = self.min {
            if !mn.is_finite() {
                return Err(GridError::InvalidChart(
                    "axis min must be finite".to_string(),
                ));
            }
        }
        if let Some(mx) = self.max {
            if !mx.is_finite() {
                return Err(GridError::InvalidChart(
                    "axis max must be finite".to_string(),
                ));
            }
        }
        if let Some(u) = self.major_unit {
            if !u.is_finite() || u <= 0.0 {
                return Err(GridError::InvalidChart(
                    "axis major_unit must be positive and finite".to_string(),
                ));
            }
        }
        if let Some(u) = self.minor_unit {
            if !u.is_finite() || u <= 0.0 {
                return Err(GridError::InvalidChart(
                    "axis minor_unit must be positive and finite".to_string(),
                ));
            }
        }
        if let Some(lb) = self.log_base {
            if !lb.is_finite() || lb <= 1.0 {
                return Err(GridError::InvalidChart(
                    "axis log_base must be > 1.0".to_string(),
                ));
            }
        }
        if let Some(ref du) = self.display_units {
            if !du.trim().is_empty() && normalize_display_units(du).is_none() {
                return Err(GridError::InvalidChart(format!(
                    "unknown axis display_units '{du}'"
                )));
            }
        }
        if let Some(cu) = self.custom_display_unit {
            if !cu.is_finite() || cu <= 0.0 {
                return Err(GridError::InvalidChart(
                    "axis custom_display_unit must be positive and finite".to_string(),
                ));
            }
        }
        if let Some(sk) = self.tick_label_skip {
            if sk == 0 {
                return Err(GridError::InvalidChart(
                    "axis tick_label_skip must be >= 1".to_string(),
                ));
            }
        }
        if let Some(sk) = self.tick_mark_skip {
            if sk == 0 {
                return Err(GridError::InvalidChart(
                    "axis tick_mark_skip must be >= 1".to_string(),
                ));
            }
        }
        if let Some(off) = self.label_offset_pct {
            if off > 1000 {
                return Err(GridError::InvalidChart(format!(
                    "axis label_offset_pct must be <= 1000, got {off}"
                )));
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize, Default)]
pub struct PivotChartSource {
    #[serde(default)]
    pub pivot_table_id: u32,
    #[serde(default)]
    pub pivot_name: String,
    #[serde(default)]
    pub fmt_id: u32,
}

/// XML of a chart of Excel 2016 (waterfall, funnel, treemap...) as it was in the file.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize, Default)]
pub struct ChartExSource {
    pub xml: String,
    pub style: Option<String>,
    pub colors: Option<String>,
}

/// XML of a chart as it was in the file, with the looks [`ChartSpec`] does not know.
#[derive(Debug, Clone, PartialEq)]
pub struct ChartSource {
    pub xml: String,
    pub style: Option<String>,
    pub colors: Option<String>,
    /// The chart as it was read from the XML: what differs from it was edited since.
    pub base: Box<ChartSpec>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartSpec {
    pub id: u32,
    pub sheet: String,
    pub chart_type: ChartType,
    pub title: Option<String>,
    pub title_formula: Option<String>,
    /// No title of its own, but Excel shows the name of a single series as the title.
    #[serde(default)]
    pub auto_title: bool,
    pub show_legend: bool,
    pub legend_pos: ChartLegendPos,
    pub plot_visible_only: bool,
    pub display_blanks_as: ChartDisplayBlanksAs,
    pub row_col: ChartRowCol,
    pub source_range: Option<String>,
    #[serde(default)]
    pub pivot_source: Option<PivotChartSource>,
    pub style_id: Option<u32>,
    pub hole_size_pct: u8,
    pub gap_width_pct: Option<u16>,
    pub overlap_pct: Option<i16>,
    pub vary_colors: Option<bool>,
    #[serde(default)]
    pub of_pie_split_type: Option<String>,
    #[serde(default)]
    pub of_pie_split_pos: Option<f64>,
    #[serde(default)]
    pub of_pie_second_size_pct: Option<u16>,
    #[serde(default)]
    pub of_pie_custom_split_pts: Vec<u32>,
    #[serde(default)]
    pub show_data_table: bool,
    #[serde(default = "default_true")]
    pub data_table_show_keys: bool,
    #[serde(default = "default_true")]
    pub data_table_show_horz_border: bool,
    #[serde(default = "default_true")]
    pub data_table_show_vert_border: bool,
    #[serde(default = "default_true")]
    pub data_table_show_outline: bool,
    #[serde(default)]
    pub drop_lines: bool,
    #[serde(default)]
    pub gap_depth_pct: Option<u16>,
    #[serde(default)]
    pub show_dlbls_over_max: Option<bool>,
    #[serde(default)]
    pub plot_area_layout: Option<ChartManualLayout>,
    #[serde(default)]
    pub legend_layout: Option<ChartManualLayout>,
    #[serde(default)]
    pub bubble_scale_pct: Option<u16>,
    #[serde(default)]
    pub bubble_size_represents: Option<String>,
    #[serde(default)]
    pub show_neg_bubbles: Option<bool>,
    #[serde(default)]
    pub bar_shape: Option<String>,
    #[serde(default)]
    pub up_down_bars: bool,
    #[serde(default)]
    pub up_down_bars_gap_width: Option<u16>,
    #[serde(default)]
    pub up_bars_fill_rgb: Option<u32>,
    #[serde(default)]
    pub down_bars_fill_rgb: Option<u32>,
    pub series: Vec<ChartSeries>,
    pub x_axis: ChartAxisSpec,
    pub y_axis: ChartAxisSpec,
    pub secondary_x_axis: Option<ChartAxisSpec>,
    pub secondary_y_axis: Option<ChartAxisSpec>,
    #[serde(default)]
    pub chartex: Option<ChartExSource>,
    #[serde(skip)]
    pub source: Option<Arc<ChartSource>>,
}

impl ChartSpec {
    pub fn new(sheet: impl Into<String>, chart_type: ChartType) -> Self {
        let x_type = if chart_type.is_scatter() {
            ChartAxisType::Value
        } else {
            ChartAxisType::Category
        };
        let x_axis = ChartAxisSpec {
            axis_type: x_type,
            ..ChartAxisSpec::default()
        };
        Self {
            id: 0,
            sheet: sheet.into(),
            chart_type,
            title: None,
            title_formula: None,
            auto_title: false,
            show_legend: true,
            legend_pos: ChartLegendPos::Right,
            plot_visible_only: true,
            display_blanks_as: ChartDisplayBlanksAs::NotPlotted,
            row_col: ChartRowCol::Columns,
            source_range: None,
            pivot_source: None,
            style_id: None,
            hole_size_pct: 50,
            gap_width_pct: None,
            overlap_pct: None,
            vary_colors: None,
            of_pie_split_type: None,
            of_pie_split_pos: None,
            of_pie_second_size_pct: None,
            of_pie_custom_split_pts: Vec::new(),
            show_data_table: false,
            data_table_show_keys: true,
            data_table_show_horz_border: true,
            data_table_show_vert_border: true,
            data_table_show_outline: true,
            drop_lines: false,
            gap_depth_pct: None,
            show_dlbls_over_max: None,
            plot_area_layout: None,
            legend_layout: None,
            bubble_scale_pct: None,
            bubble_size_represents: None,
            show_neg_bubbles: None,
            bar_shape: None,
            up_down_bars: false,
            up_down_bars_gap_width: None,
            up_bars_fill_rgb: None,
            down_bars_fill_rgb: None,
            series: Vec::new(),
            x_axis,
            y_axis: ChartAxisSpec::default_value(ChartAxisGroup::Primary),
            secondary_x_axis: None,
            secondary_y_axis: None,
            chartex: None,
            source: None,
        }
    }

    pub fn has_secondary_axis(&self) -> bool {
        self.secondary_y_axis.is_some()
            || self.secondary_x_axis.is_some()
            || self
                .series
                .iter()
                .any(|s| s.axis_group == ChartAxisGroup::Secondary)
    }

    pub fn validate(&self) -> Result<(), GridError> {
        if !(10..=90).contains(&self.hole_size_pct) {
            return Err(GridError::InvalidChart(format!(
                "doughnut hole_size_pct must be in 10..=90, got {}",
                self.hole_size_pct
            )));
        }
        if let Some(gw) = self.gap_width_pct {
            if gw > 500 {
                return Err(GridError::InvalidChart(format!(
                    "gap_width_pct must be <= 500, got {gw}"
                )));
            }
        }
        if let Some(ov) = self.overlap_pct {
            if !(-100..=100).contains(&ov) {
                return Err(GridError::InvalidChart(format!(
                    "overlap_pct must be in -100..=100, got {ov}"
                )));
            }
        }
        if let Some(gd) = self.gap_depth_pct {
            if gd > 500 {
                return Err(GridError::InvalidChart(format!(
                    "gap_depth_pct must be <= 500, got {gd}"
                )));
            }
        }
        if let Some(ref pl) = self.plot_area_layout {
            pl.validate()?;
        }
        if let Some(ref ll) = self.legend_layout {
            ll.validate()?;
        }
        if let Some(bs) = self.bubble_scale_pct {
            if bs > 300 {
                return Err(GridError::InvalidChart(format!(
                    "bubble_scale_pct must be <= 300, got {bs}"
                )));
            }
        }
        if let Some(ref sr) = self.bubble_size_represents {
            if !sr.trim().is_empty() && normalize_bubble_size_represents(sr).is_none() {
                return Err(GridError::InvalidChart(format!(
                    "unknown bubble_size_represents '{sr}'"
                )));
            }
        }
        if let Some(ref sh) = self.bar_shape {
            if !sh.trim().is_empty() && normalize_bar_shape(sh).is_none() {
                return Err(GridError::InvalidChart(format!("unknown bar_shape '{sh}'")));
            }
        }
        if let Some(ugw) = self.up_down_bars_gap_width {
            if ugw > 500 {
                return Err(GridError::InvalidChart(format!(
                    "up_down_bars_gap_width must be <= 500, got {ugw}"
                )));
            }
        }
        if let Some(rgb) = self.up_bars_fill_rgb {
            validate_rgb(rgb)?;
        }
        if let Some(rgb) = self.down_bars_fill_rgb {
            validate_rgb(rgb)?;
        }
        self.x_axis.validate()?;
        self.y_axis.validate()?;
        if let Some(ref sx) = self.secondary_x_axis {
            sx.validate()?;
        }
        if let Some(ref sy) = self.secondary_y_axis {
            sy.validate()?;
        }
        for ser in &self.series {
            ser.validate()?;
        }
        Ok(())
    }
}

/// Partial update patch for `UpdateChartCommand`.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ChartUpdate {
    pub chart_type: Option<ChartType>,
    pub title: Option<Option<String>>,
    pub title_formula: Option<Option<String>>,
    pub show_legend: Option<bool>,
    pub legend_pos: Option<ChartLegendPos>,
    pub plot_visible_only: Option<bool>,
    pub display_blanks_as: Option<ChartDisplayBlanksAs>,
    pub row_col: Option<ChartRowCol>,
    pub source_range: Option<Option<String>>,
    pub pivot_source: Option<Option<PivotChartSource>>,
    pub style_id: Option<Option<u32>>,
    pub hole_size_pct: Option<u8>,
    pub gap_width_pct: Option<Option<u16>>,
    pub overlap_pct: Option<Option<i16>>,
    pub vary_colors: Option<Option<bool>>,
    pub show_data_table: Option<bool>,
    pub data_table_show_keys: Option<bool>,
    pub data_table_show_horz_border: Option<bool>,
    pub data_table_show_vert_border: Option<bool>,
    pub data_table_show_outline: Option<bool>,
    pub drop_lines: Option<bool>,
    pub gap_depth_pct: Option<Option<u16>>,
    pub show_dlbls_over_max: Option<Option<bool>>,
    pub plot_area_layout: Option<Option<ChartManualLayout>>,
    pub legend_layout: Option<Option<ChartManualLayout>>,
    pub bubble_scale_pct: Option<Option<u16>>,
    pub bubble_size_represents: Option<Option<String>>,
    pub show_neg_bubbles: Option<Option<bool>>,
    pub bar_shape: Option<Option<String>>,
    pub up_down_bars: Option<bool>,
    pub up_down_bars_gap_width: Option<Option<u16>>,
    pub up_bars_fill_rgb: Option<Option<u32>>,
    pub down_bars_fill_rgb: Option<Option<u32>>,
    pub of_pie_custom_split_pts: Option<Vec<u32>>,
    pub series: Option<Vec<ChartSeries>>,
    pub x_axis: Option<ChartAxisSpec>,
    pub y_axis: Option<ChartAxisSpec>,
    pub secondary_x_axis: Option<Option<ChartAxisSpec>>,
    pub secondary_y_axis: Option<Option<ChartAxisSpec>>,
}

impl ChartUpdate {
    pub fn apply_to(&self, chart: &mut ChartSpec) -> Result<(), GridError> {
        if let Some(ct) = self.chart_type {
            chart.chart_type = ct;
        }
        if let Some(ref t) = self.title {
            chart.title = t.clone();
            chart.auto_title = false;
        }
        if let Some(ref tf) = self.title_formula {
            chart.title_formula = tf.clone();
        }
        if let Some(sl) = self.show_legend {
            chart.show_legend = sl;
        }
        if let Some(lp) = self.legend_pos {
            chart.legend_pos = lp;
        }
        if let Some(pv) = self.plot_visible_only {
            chart.plot_visible_only = pv;
        }
        if let Some(db) = self.display_blanks_as {
            chart.display_blanks_as = db;
        }
        if let Some(rc) = self.row_col {
            chart.row_col = rc;
        }
        if let Some(ref sr) = self.source_range {
            chart.source_range = sr.clone();
        }
        if let Some(ref ps) = self.pivot_source {
            chart.pivot_source = ps.clone();
        }
        if let Some(si) = self.style_id {
            chart.style_id = si;
        }
        if let Some(hs) = self.hole_size_pct {
            chart.hole_size_pct = hs;
        }
        if let Some(gw) = self.gap_width_pct {
            chart.gap_width_pct = gw;
        }
        if let Some(ov) = self.overlap_pct {
            chart.overlap_pct = ov;
        }
        if let Some(vc) = self.vary_colors {
            chart.vary_colors = vc;
        }
        if let Some(v) = self.show_data_table {
            chart.show_data_table = v;
        }
        if let Some(v) = self.data_table_show_keys {
            chart.data_table_show_keys = v;
        }
        if let Some(v) = self.data_table_show_horz_border {
            chart.data_table_show_horz_border = v;
        }
        if let Some(v) = self.data_table_show_vert_border {
            chart.data_table_show_vert_border = v;
        }
        if let Some(v) = self.data_table_show_outline {
            chart.data_table_show_outline = v;
        }
        if let Some(v) = self.drop_lines {
            chart.drop_lines = v;
        }
        if let Some(gd) = self.gap_depth_pct {
            chart.gap_depth_pct = gd;
        }
        if let Some(sd) = self.show_dlbls_over_max {
            chart.show_dlbls_over_max = sd;
        }
        if let Some(ref pl) = self.plot_area_layout {
            chart.plot_area_layout = pl.clone();
        }
        if let Some(ref ll) = self.legend_layout {
            chart.legend_layout = ll.clone();
        }
        if let Some(bs) = self.bubble_scale_pct {
            chart.bubble_scale_pct = bs;
        }
        if let Some(ref bsr) = self.bubble_size_represents {
            chart.bubble_size_represents = bsr.clone();
        }
        if let Some(snb) = self.show_neg_bubbles {
            chart.show_neg_bubbles = snb;
        }
        if let Some(ref sh) = self.bar_shape {
            chart.bar_shape = sh.clone();
        }
        if let Some(ud) = self.up_down_bars {
            chart.up_down_bars = ud;
        }
        if let Some(ugw) = self.up_down_bars_gap_width {
            chart.up_down_bars_gap_width = ugw;
        }
        if let Some(ur) = self.up_bars_fill_rgb {
            chart.up_bars_fill_rgb = ur;
        }
        if let Some(dr) = self.down_bars_fill_rgb {
            chart.down_bars_fill_rgb = dr;
        }
        if let Some(ref pts) = self.of_pie_custom_split_pts {
            chart.of_pie_custom_split_pts = pts.clone();
        }
        if let Some(ref ser) = self.series {
            chart.series = ser.clone();
        }
        if let Some(ref ax) = self.x_axis {
            chart.x_axis = ax.clone();
        }
        if let Some(ref ay) = self.y_axis {
            chart.y_axis = ay.clone();
        }
        if let Some(ref sax) = self.secondary_x_axis {
            chart.secondary_x_axis = sax.clone();
        }
        if let Some(ref say) = self.secondary_y_axis {
            chart.secondary_y_axis = say.clone();
        }
        chart.validate()
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum WaterfallStepKind {
    Total,
    Increase,
    Decrease,
}

impl WaterfallStepKind {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Total => "total",
            Self::Increase => "increase",
            Self::Decrease => "decrease",
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct WaterfallStep {
    pub index: usize,
    pub category: String,
    pub value: f64,
    pub start: f64,
    pub end: f64,
    pub is_total: bool,
    pub kind: WaterfallStepKind,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct HistogramBin {
    pub start: f64,
    pub end: f64,
    pub count: usize,
    pub label: String,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct BoxWhiskerGroup {
    pub label: String,
    pub min: f64,
    pub whisker_low: f64,
    pub q1: f64,
    pub median: f64,
    pub mean: f64,
    pub q3: f64,
    pub whisker_high: f64,
    pub max: f64,
    pub outliers: Vec<f64>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ParetoPoint {
    pub category: String,
    pub value: f64,
    pub cumulative_pct: f64,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartTrendlineSnapshot {
    pub trend_type: ChartTrendlineType,
    pub order: u8,
    pub period: u32,
    pub name: Option<String>,
    pub coefficients: Vec<f64>,
    pub slope: Option<f64>,
    pub intercept: Option<f64>,
    pub r_squared: Option<f64>,
    pub equation: String,
    #[serde(default)]
    pub r_squared_text: String,
    #[serde(default)]
    pub label_text: String,
    pub points: Vec<(f64, f64)>,
    pub color_rgb: Option<u32>,
    pub display_equation: bool,
    pub display_r_squared: bool,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartSeriesSnapshot {
    pub index: usize,
    pub name: String,
    pub chart_type: ChartType,
    pub axis_group: ChartAxisGroup,
    pub color_rgb: u32,
    pub marker_style: Option<String>,
    pub marker_size: Option<u8>,
    pub smooth: bool,
    pub explosion_pct: u32,
    #[serde(default)]
    pub point_colors: std::collections::BTreeMap<u32, u32>,
    pub categories: Vec<String>,
    pub x_values: Vec<Option<f64>>,
    pub values: Vec<Option<f64>>,
    pub pct_values: Vec<Option<f64>>,
    pub bubble_sizes: Vec<Option<f64>>,
    pub error_bars: Option<ChartErrorBars>,
    pub error_deltas: Vec<Option<f64>>,
    #[serde(default)]
    pub error_centers: Vec<Option<f64>>,
    #[serde(default)]
    pub error_minus_ends: Vec<Option<f64>>,
    #[serde(default)]
    pub error_plus_ends: Vec<Option<f64>>,
    pub waterfall_steps: Vec<WaterfallStep>,
    pub histogram_bins: Vec<HistogramBin>,
    pub box_groups: Vec<BoxWhiskerGroup>,
    pub pareto_points: Vec<ParetoPoint>,
    pub trendlines: Vec<ChartTrendlineSnapshot>,
    pub data_labels: Option<ChartDataLabels>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartAxisSnapshot {
    pub spec: ChartAxisSpec,
    pub auto_min: f64,
    pub auto_max: f64,
    #[serde(default)]
    pub auto_major_unit: Option<f64>,
    #[serde(default)]
    pub auto_minor_unit: Option<f64>,
    #[serde(default)]
    pub auto_crosses_at: Option<f64>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ChartSnapshot {
    pub chart_id: u32,
    pub sheet: String,
    pub chart_type: ChartType,
    pub title: Option<String>,
    pub show_legend: bool,
    pub legend_pos: ChartLegendPos,
    pub plot_visible_only: bool,
    pub display_blanks_as: ChartDisplayBlanksAs,
    pub row_col: ChartRowCol,
    pub has_secondary_axis: bool,
    pub hole_size_pct: u8,
    pub gap_width_pct: Option<u16>,
    pub overlap_pct: Option<i16>,
    pub vary_colors: bool,
    #[serde(default)]
    pub show_data_table: bool,
    #[serde(default = "default_true")]
    pub data_table_show_keys: bool,
    #[serde(default = "default_true")]
    pub data_table_show_horz_border: bool,
    #[serde(default = "default_true")]
    pub data_table_show_vert_border: bool,
    #[serde(default = "default_true")]
    pub data_table_show_outline: bool,
    #[serde(default)]
    pub drop_lines: bool,
    #[serde(default)]
    pub gap_depth_pct: Option<u16>,
    #[serde(default)]
    pub show_dlbls_over_max: Option<bool>,
    #[serde(default)]
    pub plot_area_layout: Option<ChartManualLayout>,
    #[serde(default)]
    pub legend_layout: Option<ChartManualLayout>,
    #[serde(default)]
    pub of_pie_secondary_indices: Vec<usize>,
    #[serde(default)]
    pub of_pie_second_size_pct: Option<u16>,
    #[serde(default)]
    pub of_pie_default_layout: Option<super::office_chart_engine::OfPieLayoutResult>,
    pub x_axis: ChartAxisSnapshot,
    pub y_axis: ChartAxisSnapshot,
    pub secondary_x_axis: Option<ChartAxisSnapshot>,
    pub secondary_y_axis: Option<ChartAxisSnapshot>,
    pub series: Vec<ChartSeriesSnapshot>,
}

fn sheet_prefix_needs_quotes(name: &str) -> bool {
    if name.is_empty() {
        return true;
    }
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return true;
    };
    if !(first.is_alphabetic() || first == '_') {
        return true;
    }
    if name
        .chars()
        .any(|ch| !(ch.is_alphanumeric() || ch == '_' || ch == '.'))
    {
        return true;
    }
    if name.eq_ignore_ascii_case("TRUE") || name.eq_ignore_ascii_case("FALSE") {
        return true;
    }
    crate::formula::parser::parse_a1_ref(name).is_some()
}

pub(crate) fn format_sheet_prefix(sheet: &str) -> String {
    if sheet_prefix_needs_quotes(sheet) {
        format!("'{}'", sheet.replace('\'', "''"))
    } else {
        sheet.to_string()
    }
}

/// Formats an absolute sheet-qualified A1 cell or range formula (without leading `=`),
/// e.g. `Sheet1!$A$2:$A$5` or `'Sales Data'!$B$1`.
pub fn format_sheet_range_formula(sheet: &str, tl: CellCoord, br: CellCoord) -> String {
    let prefix = format_sheet_prefix(sheet);
    let a1_tl = format!("${}${}", super::coord::col_to_letters(tl.col), tl.row + 1);
    if tl == br {
        format!("{prefix}!{a1_tl}")
    } else {
        let a1_br = format!("${}${}", super::coord::col_to_letters(br.col), br.row + 1);
        format!("{prefix}!{a1_tl}:{a1_br}")
    }
}

/// Replaces the sheet name in every reference to `old_sheet`, 3-D ranges (`Jan:Mar!A1`) included.
/// References into other workbooks and text in quotes stay as they are.
pub(crate) fn rewrite_sheet_prefix_in_formula(
    formula: &str,
    old_sheet: &str,
    new_sheet: &str,
) -> String {
    if !formula.contains('!') {
        return formula.to_string();
    }
    let has_eq = formula.starts_with('=');
    let body = if has_eq { &formula[1..] } else { formula };
    let Ok(tokens) = tokenize(body) else {
        return formula.to_string();
    };
    let old_low = old_sheet.to_lowercase();
    let is_old = |s: &str| s.to_lowercase() == old_low;
    let range_prefix = |first: &str, last: &str| {
        let pick = |s: &str| {
            if is_old(s) {
                new_sheet.to_string()
            } else {
                s.to_string()
            }
        };
        let (first, last) = (pick(first), pick(last));
        if sheet_prefix_needs_quotes(&first) || sheet_prefix_needs_quotes(&last) {
            format!(
                "'{}:{}'",
                first.replace('\'', "''"),
                last.replace('\'', "''")
            )
        } else {
            format!("{first}:{last}")
        }
    };
    let name_of = |idx: usize| match &tokens.get(idx)?.kind {
        TokenKind::Ident(s) | TokenKind::QuotedIdent(s) => Some(s.as_str()),
        _ => None,
    };
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    for idx in 0..tokens.len() {
        if !matches!(tokens.get(idx + 1).map(|t| &t.kind), Some(TokenKind::Bang)) {
            continue;
        }
        let Some(name) = name_of(idx) else {
            continue;
        };
        if idx > 0 && matches!(tokens[idx - 1].kind, TokenKind::BracketGroup(_)) {
            continue; // [Book.xlsx]Sheet1!
        }
        let end = tokens[idx].span.end;
        if matches!(tokens[idx].kind, TokenKind::QuotedIdent(_)) && !name.starts_with('[') {
            if let Some((first, last)) = name.split_once(':') {
                if is_old(first) || is_old(last) {
                    edits.push((tokens[idx].span.start, end, range_prefix(first, last)));
                }
                continue;
            }
        }
        // `Jan:Mar!A1`, but not `Jan!A1:Jan!B2`
        if idx >= 2 && matches!(tokens[idx - 1].kind, TokenKind::Colon) {
            let after_bang = idx >= 3 && matches!(tokens[idx - 3].kind, TokenKind::Bang);
            let first = name_of(idx - 2)
                .filter(|s| !after_bang && crate::formula::parser::parse_a1_ref(s).is_none());
            if let Some(first) = first {
                if matches!(tokens[idx].kind, TokenKind::QuotedIdent(_)) {
                    continue; // `Jan:'Mar 2'!A1` is not a reference for Excel either
                }
                if is_old(first) || is_old(name) {
                    edits.push((tokens[idx - 2].span.start, end, range_prefix(first, name)));
                }
                continue;
            }
        }
        if is_old(name) {
            edits.push((tokens[idx].span.start, end, format_sheet_prefix(new_sheet)));
        }
    }
    if edits.is_empty() {
        return formula.to_string();
    }
    let mut out = String::with_capacity(formula.len() + 16);
    if has_eq {
        out.push('=');
    }
    let mut cursor = 0usize;
    for (s, e, rep) in edits {
        if s >= cursor && e <= body.len() {
            out.push_str(&body[cursor..s]);
            out.push_str(&rep);
            cursor = e;
        }
    }
    out.push_str(&body[cursor..]);
    out
}

pub(crate) fn rewrite_chart_sheet_refs(chart: &mut ChartSpec, old_sheet: &str, new_sheet: &str) {
    if chart.sheet.eq_ignore_ascii_case(old_sheet) {
        chart.sheet = new_sheet.to_string();
    }
    if let Some(ref mut tf) = chart.title_formula {
        *tf = rewrite_sheet_prefix_in_formula(tf, old_sheet, new_sheet);
    }
    if let Some(ref mut sr) = chart.source_range {
        *sr = rewrite_sheet_prefix_in_formula(sr, old_sheet, new_sheet);
    }
    for ser in &mut chart.series {
        if let Some(ref mut nf) = ser.name_formula {
            *nf = rewrite_sheet_prefix_in_formula(nf, old_sheet, new_sheet);
        }
        if let Some(ref mut cf) = ser.categories_formula {
            *cf = rewrite_sheet_prefix_in_formula(cf, old_sheet, new_sheet);
        }
        if let Some(ref mut bf) = ser.bubble_sizes_formula {
            *bf = rewrite_sheet_prefix_in_formula(bf, old_sheet, new_sheet);
        }
        ser.values_formula =
            rewrite_sheet_prefix_in_formula(&ser.values_formula, old_sheet, new_sheet);
    }
}

fn cell_is_text_label(wb: &Workbook, sheet: &str, row: u32, col: u16) -> bool {
    match wb.get_cell_value(sheet, row, col) {
        Ok(CellValue::Text(s)) => !s.trim().is_empty(),
        _ => false,
    }
}

fn cell_is_numeric(wb: &Workbook, sheet: &str, row: u32, col: u16) -> bool {
    matches!(
        wb.get_cell_value(sheet, row, col),
        Ok(CellValue::Number(n)) if n.is_finite()
    )
}

/// Auto-detects headers, category columns/rows, and `ChartRowCol` orientation from a worksheet selection.
#[allow(clippy::too_many_arguments)]
pub fn create_chart_from_selection(
    wb: &Workbook,
    sheet: &str,
    tl: CellCoord,
    br: CellCoord,
    chart_type: ChartType,
    row_col_override: Option<ChartRowCol>,
    title: Option<String>,
    has_headers_override: Option<bool>,
) -> Result<ChartSpec, GridError> {
    let ws = wb.sheet(sheet)?;
    let canonical = ws.name().to_string();
    let r0 = tl.row.min(br.row);
    let r1 = tl.row.max(br.row);
    let c0 = tl.col.min(br.col);
    let c1 = tl.col.max(br.col);
    let num_rows = (r1 - r0 + 1) as usize;
    let num_cols = (c1 - c0 + 1) as usize;

    let has_top_row_headers = if num_rows < 2 {
        false
    } else if let Some(h) = has_headers_override {
        h
    } else {
        let mut any_text = false;
        let mut any_num_header = false;
        let start_c = if num_cols >= 2 { c0 + 1 } else { c0 };
        for c in start_c..=c1 {
            if cell_is_text_label(wb, &canonical, r0, c) {
                any_text = true;
            } else if cell_is_numeric(wb, &canonical, r0, c) {
                any_num_header = true;
            }
        }
        any_text && !any_num_header
    };

    let has_first_col_labels = if num_cols < 2 {
        false
    } else if chart_type.is_xy_numeric() {
        true
    } else {
        let start_r = if has_top_row_headers { r0 + 1 } else { r0 };
        let mut text_in_c0 = false;
        let mut num_in_c0 = false;
        for r in start_r..=r1 {
            if cell_is_text_label(wb, &canonical, r, c0) {
                text_in_c0 = true;
            } else if cell_is_numeric(wb, &canonical, r, c0) {
                num_in_c0 = true;
            }
        }
        let top_left_empty = matches!(wb.get_cell_value(&canonical, r0, c0), Ok(CellValue::Empty));
        (text_in_c0 && !num_in_c0) || (has_top_row_headers && top_left_empty)
    };

    let data_start_r = if has_top_row_headers { r0 + 1 } else { r0 };
    let data_start_c = if has_first_col_labels { c0 + 1 } else { c0 };
    let data_rows = (r1 - data_start_r + 1) as usize;
    let data_cols = (c1 - data_start_c + 1) as usize;

    let row_col = match row_col_override {
        Some(rc) => rc,
        None => {
            if num_cols == 1 {
                ChartRowCol::Columns
            } else if num_rows == 1 {
                ChartRowCol::Rows
            } else if (chart_type.is_stock() && num_rows >= 2 && (3..=4).contains(&data_cols))
                || data_rows >= data_cols
            {
                ChartRowCol::Columns
            } else {
                ChartRowCol::Rows
            }
        }
    };

    let mut chart = ChartSpec::new(&canonical, chart_type);
    chart.row_col = row_col;
    chart.title = title;
    chart.source_range = Some(format_sheet_range_formula(
        &canonical,
        CellCoord { row: r0, col: c0 },
        CellCoord { row: r1, col: c1 },
    ));

    match row_col {
        ChartRowCol::Columns => {
            let cat_formula = has_first_col_labels.then(|| {
                format_sheet_range_formula(
                    &canonical,
                    CellCoord {
                        row: data_start_r,
                        col: c0,
                    },
                    CellCoord { row: r1, col: c0 },
                )
            });
            let mut c = data_start_c;
            while c <= c1 {
                let name_formula = has_top_row_headers.then(|| {
                    format_sheet_range_formula(
                        &canonical,
                        CellCoord { row: r0, col: c },
                        CellCoord { row: r0, col: c },
                    )
                });
                let values_formula = format_sheet_range_formula(
                    &canonical,
                    CellCoord {
                        row: data_start_r,
                        col: c,
                    },
                    CellCoord { row: r1, col: c },
                );
                let bubble_sizes_formula = if chart_type.is_bubble() && c < c1 {
                    Some(format_sheet_range_formula(
                        &canonical,
                        CellCoord {
                            row: data_start_r,
                            col: c + 1,
                        },
                        CellCoord {
                            row: r1,
                            col: c + 1,
                        },
                    ))
                } else {
                    None
                };
                let step = if bubble_sizes_formula.is_some() { 2 } else { 1 };
                let idx = chart.series.len();
                chart.series.push(ChartSeries {
                    name: (!has_top_row_headers).then(|| format!("Series {}", idx + 1)),
                    name_formula,
                    categories_formula: cat_formula.clone(),
                    values_formula,
                    bubble_sizes_formula,
                    ..Default::default()
                });
                c += step;
            }
        }
        ChartRowCol::Rows => {
            let cat_formula = has_top_row_headers.then(|| {
                format_sheet_range_formula(
                    &canonical,
                    CellCoord {
                        row: r0,
                        col: data_start_c,
                    },
                    CellCoord { row: r0, col: c1 },
                )
            });
            let mut r = data_start_r;
            while r <= r1 {
                let name_formula = has_first_col_labels.then(|| {
                    format_sheet_range_formula(
                        &canonical,
                        CellCoord { row: r, col: c0 },
                        CellCoord { row: r, col: c0 },
                    )
                });
                let values_formula = format_sheet_range_formula(
                    &canonical,
                    CellCoord {
                        row: r,
                        col: data_start_c,
                    },
                    CellCoord { row: r, col: c1 },
                );
                let bubble_sizes_formula = if chart_type.is_bubble() && r < r1 {
                    Some(format_sheet_range_formula(
                        &canonical,
                        CellCoord {
                            row: r + 1,
                            col: data_start_c,
                        },
                        CellCoord {
                            row: r + 1,
                            col: c1,
                        },
                    ))
                } else {
                    None
                };
                let step = if bubble_sizes_formula.is_some() { 2 } else { 1 };
                let idx = chart.series.len();
                chart.series.push(ChartSeries {
                    name: (!has_first_col_labels).then(|| format!("Series {}", idx + 1)),
                    name_formula,
                    categories_formula: cat_formula.clone(),
                    values_formula,
                    bubble_sizes_formula,
                    ..Default::default()
                });
                r += step;
            }
        }
    }

    if chart.series.len() <= 1 && chart.title.is_none() && chart_type.is_pie_or_doughnut() {
        chart.show_legend = true;
    }

    chart.validate()?;
    Ok(chart)
}

fn eval_formula_string(wb: &Workbook, sheet_idx: usize, formula: &str) -> Option<EvalValue> {
    let trimmed = formula.trim();
    if trimmed.is_empty() {
        return None;
    }
    let expr = parse_formula(trimmed).ok()?;
    let ctx = EvalContext::new(wb, sheet_idx, CellCoord { row: 0, col: 0 });
    Some(eval_expr(&expr, &ctx))
}

#[derive(Debug, Clone)]
pub(crate) enum ExtractedPoint {
    Empty,
    Number(f64, String),
    Text(String),
    NonNumeric,
}

fn cell_value_to_extracted(val: &CellValue, display_override: Option<String>) -> ExtractedPoint {
    match val {
        CellValue::Empty => ExtractedPoint::Empty,
        CellValue::Number(n) if n.is_finite() => {
            let disp = display_override.unwrap_or_else(|| {
                let norm = if *n == 0.0 { 0.0 } else { *n };
                norm.to_string()
            });
            ExtractedPoint::Number(*n, disp)
        }
        CellValue::Text(s) => ExtractedPoint::Text(display_override.unwrap_or_else(|| s.clone())),
        CellValue::Bool(b) => ExtractedPoint::Text(
            display_override.unwrap_or_else(|| if *b { "TRUE" } else { "FALSE" }.to_string()),
        ),
        CellValue::Number(_) | CellValue::Error(_) => ExtractedPoint::NonNumeric,
    }
}

pub(crate) fn extract_points_from_formula(
    wb: &Workbook,
    sheet_idx: usize,
    formula: &str,
    plot_visible_only: bool,
    row_col: ChartRowCol,
) -> Vec<ExtractedPoint> {
    let Some(val) = eval_formula_string(wb, sheet_idx, formula) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    match val {
        EvalValue::Missing => out.push(cell_value_to_extracted(&CellValue::Empty, None)),
        EvalValue::Scalar(v) => out.push(cell_value_to_extracted(&v, None)),
        EvalValue::Array(rows) => {
            if row_col == ChartRowCol::Columns && rows.len() > 1 && rows[0].len() > 1 {
                for c in 0..rows[0].len() {
                    for row in &rows {
                        out.push(cell_value_to_extracted(&row[c], None));
                    }
                }
            } else {
                for row in rows {
                    for cell in row {
                        out.push(cell_value_to_extracted(&cell, None));
                    }
                }
            }
        }
        EvalValue::Ref(ref_val) => {
            for area in &ref_val.areas {
                if area.sheet_indices.len() != 1 {
                    continue;
                }
                let s_idx = area.sheet_indices[0];
                let ws = wb.sheet_by_index(s_idx);
                let (r0, r1, c0, c1) = clipped_area_bounds(area, wb);
                let mut push_cell = |r: u32, c: u16| {
                    if plot_visible_only
                        && (ws.is_row_hidden(r).unwrap_or(false)
                            || ws.is_col_hidden(c).unwrap_or(false))
                    {
                        return;
                    }
                    let coord = CellCoord { row: r, col: c };
                    match ws.get_record(coord) {
                        Some(rec) => {
                            let val = wb.resolve_value(&rec.value);
                            let disp = wb.record_display_and_color_at(ws, coord, rec).0;
                            out.push(cell_value_to_extracted(&val, Some(disp)));
                        }
                        None => out.push(ExtractedPoint::Empty),
                    }
                };
                if row_col == ChartRowCol::Columns && r1 > r0 && c1 > c0 {
                    for c in c0..=c1 {
                        for r in r0..=r1 {
                            push_cell(r, c);
                        }
                    }
                } else {
                    for r in r0..=r1 {
                        for c in c0..=c1 {
                            push_cell(r, c);
                        }
                    }
                }
            }
        }
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {}
    }
    out
}

fn eval_scalar_text_formula(wb: &Workbook, sheet_idx: usize, formula: &str) -> Option<String> {
    let val = eval_formula_string(wb, sheet_idx, formula)?;
    match val {
        EvalValue::Missing => Some(String::new()),
        EvalValue::Scalar(v) => Some(v.display_string()),
        EvalValue::Ref(r) => {
            let area = r.areas.first()?;
            let s_idx = *area.sheet_indices.first()?;
            let ws = wb.sheet_by_index(s_idx);
            let coord = CellCoord {
                row: area.min_row,
                col: area.min_col,
            };
            Some(
                ws.get_record(coord)
                    .map(|rec| wb.record_display_and_color_at(ws, coord, rec).0)
                    .unwrap_or_default(),
            )
        }
        EvalValue::Array(rows) => rows
            .first()
            .and_then(|r| r.first())
            .map(CellValue::display_string),
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => None,
    }
}

fn is_auto_waterfall_total_label(label: &str) -> bool {
    let low = label.trim().to_ascii_lowercase();
    low == "total"
        || low == "subtotal"
        || low == "grand total"
        || low.starts_with("total ")
        || low.ends_with(" total")
        || low.starts_with("subtotal ")
        || low.ends_with(" subtotal")
}

fn eval_horner_poly(coeffs: &[f64], x: f64) -> f64 {
    let mut acc = 0.0f64;
    for &c in coeffs.iter().rev() {
        acc = acc * x + c;
    }
    acc
}

/// Computes fitted regression coefficients, $R^2$, equation string, and curve points for `trend`
/// using the exact Microsoft Office 16 `CHART.DLL` algorithms (`0x10425c10`, `0x104253f9`,
/// `0x104281dc`, `0x104277d2`, `0x10428985`).
pub fn compute_trendline(
    trend: &ChartTrendline,
    points: &[(f64, f64)],
) -> Option<ChartTrendlineSnapshot> {
    use super::office_chart_engine::{compute_trendline_office16, TrendlineKind, TrendlineRequest};

    let valid: Vec<(f64, f64)> = points
        .iter()
        .copied()
        .filter(|(x, y)| x.is_finite() && y.is_finite())
        .collect();
    if valid.is_empty() {
        return None;
    }

    let kind = match trend.trend_type {
        ChartTrendlineType::Linear => TrendlineKind::Linear,
        ChartTrendlineType::Polynomial => TrendlineKind::Polynomial(trend.order.clamp(2, 6)),
        ChartTrendlineType::Exponential => TrendlineKind::Exponential,
        ChartTrendlineType::Logarithmic => TrendlineKind::Logarithmic,
        ChartTrendlineType::Power => TrendlineKind::Power,
        ChartTrendlineType::MovingAvg => TrendlineKind::MovingAvg((trend.period as usize).max(2)),
    };

    // Filter domain per Excel 16 rules (Exp: y > 0, Log: x > 0, Power: x > 0 && y > 0)
    let domain_pts: Vec<(f64, f64)> = match trend.trend_type {
        ChartTrendlineType::Exponential => valid.into_iter().filter(|(_, y)| *y > 0.0).collect(),
        ChartTrendlineType::Logarithmic => valid.into_iter().filter(|(x, _)| *x > 0.0).collect(),
        ChartTrendlineType::Power => valid
            .into_iter()
            .filter(|(x, y)| *x > 0.0 && *y > 0.0)
            .collect(),
        _ => valid,
    };
    if domain_pts.is_empty() {
        return None;
    }

    let req = TrendlineRequest {
        kind,
        x_values: domain_pts.iter().map(|p| p.0).collect(),
        y_values: domain_pts.iter().map(|p| p.1).collect(),
        forced_intercept: trend.intercept,
        display_equation: trend.display_equation,
        display_r_squared: trend.display_r_squared,
    };

    let res = compute_trendline_office16(&req).ok()?;

    if trend.trend_type == ChartTrendlineType::MovingAvg {
        return Some(ChartTrendlineSnapshot {
            trend_type: trend.trend_type,
            order: trend.order,
            period: trend.period,
            name: trend.name.clone(),
            coefficients: Vec::new(),
            slope: None,
            intercept: None,
            r_squared: None,
            equation: String::new(),
            r_squared_text: String::new(),
            label_text: String::new(),
            points: res.moving_avg_points,
            color_rgb: trend.color_rgb,
            display_equation: trend.display_equation,
            display_r_squared: trend.display_r_squared,
        });
    }

    let x_min_data = domain_pts.iter().map(|p| p.0).fold(f64::INFINITY, f64::min);
    let x_max_data = domain_pts
        .iter()
        .map(|p| p.0)
        .fold(f64::NEG_INFINITY, f64::max);
    let x_start = x_min_data - trend.backward;
    let x_end = x_max_data + trend.forward;

    let coeffs = res.coefficients;
    let (slope, intercept, curve_pts) = match trend.trend_type {
        ChartTrendlineType::Linear if coeffs.len() >= 2 => {
            let a = coeffs[0];
            let b = coeffs[1];
            let pts = if (x_end - x_start).abs() < 1e-15 {
                vec![(x_start, b * x_start + a)]
            } else {
                vec![(x_start, b * x_start + a), (x_end, b * x_end + a)]
            };
            (Some(b), Some(a), pts)
        }
        ChartTrendlineType::Polynomial => {
            let pts = sample_curve(x_start, x_end, 65, |x| eval_horner_poly(&coeffs, x));
            (None, coeffs.first().copied(), pts)
        }
        ChartTrendlineType::Exponential if coeffs.len() >= 2 => {
            let a = coeffs[0];
            let b = coeffs[1];
            let pts = sample_curve(x_start, x_end, 65, |x| a * (b * x).exp());
            (Some(b), Some(a), pts)
        }
        ChartTrendlineType::Logarithmic if coeffs.len() >= 2 => {
            let b = coeffs[0];
            let a = coeffs[1];
            let s_start = x_start.max((x_min_data * 0.05).max(1e-9));
            let s_end = x_end.max(s_start);
            let pts = sample_curve(s_start, s_end, 65, |x| a * x.ln() + b);
            (Some(a), Some(b), pts)
        }
        ChartTrendlineType::Power if coeffs.len() >= 2 => {
            let a = coeffs[0];
            let b = coeffs[1];
            let s_start = x_start.max((x_min_data * 0.05).max(1e-9));
            let s_end = x_end.max(s_start);
            let pts = sample_curve(s_start, s_end, 65, |x| a * x.powf(b));
            (Some(b), Some(a), pts)
        }
        _ => return None,
    };

    Some(ChartTrendlineSnapshot {
        trend_type: trend.trend_type,
        order: trend.order,
        period: trend.period,
        name: trend.name.clone(),
        coefficients: coeffs,
        slope,
        intercept,
        r_squared: res.r_squared,
        equation: res.equation_text,
        r_squared_text: res.r_squared_text,
        label_text: res.label_text,
        points: curve_pts,
        color_rgb: trend.color_rgb,
        display_equation: trend.display_equation,
        display_r_squared: trend.display_r_squared,
    })
}

fn sample_curve<F: Fn(f64) -> f64>(start: f64, end: f64, count: usize, f: F) -> Vec<(f64, f64)> {
    if count <= 1 || (end - start).abs() < 1e-15 {
        let y = f(start);
        return if y.is_finite() {
            vec![(start, y)]
        } else {
            Vec::new()
        };
    }
    let mut pts = Vec::with_capacity(count);
    for i in 0..count {
        let t = (i as f64) / ((count - 1) as f64);
        let x = start + (end - start) * t;
        let y = f(x);
        if x.is_finite() && y.is_finite() {
            pts.push((x, y));
        }
    }
    pts
}

fn interpolate_blanks(values: &mut [Option<f64>], x_vals: &[Option<f64>]) {
    let n = values.len();
    let mut i = 0usize;
    while i < n {
        if values[i].is_some() {
            i += 1;
            continue;
        }
        let start = i;
        while i < n && values[i].is_none() {
            i += 1;
        }
        let end = i;
        if start > 0 && end < n {
            if let (Some(ya), Some(yb)) = (values[start - 1], values[end]) {
                let xa = x_vals[start - 1].unwrap_or((start - 1) as f64);
                let xb = x_vals[end].unwrap_or(end as f64);
                let span = xb - xa;
                for k in start..end {
                    let xk = x_vals[k].unwrap_or(k as f64);
                    let t = if span.abs() > 1e-15 {
                        (xk - xa) / span
                    } else {
                        ((k - (start - 1)) as f64) / ((end - (start - 1)) as f64)
                    };
                    values[k] = Some(ya + (yb - ya) * t);
                }
            }
        }
    }
}

fn resolve_axis_bounds(
    data_min: f64,
    data_max: f64,
    is_scatter: bool,
    is_stacked_100: bool,
    raw_values: &[f64],
    explicit: &ChartAxisSpec,
) -> (f64, f64, Option<f64>, Option<f64>, Option<f64>) {
    use super::office_chart_engine::{compute_axis_scale, AxisScaleRequest, AxisScaleType};

    let (base_min, base_max) = if !data_min.is_finite() || !data_max.is_finite() {
        (0.0, 1.0)
    } else {
        (data_min, data_max)
    };
    let scale_type = match explicit.log_base.filter(|b| b.is_finite() && *b > 1.0) {
        Some(base) => AxisScaleType::Logarithmic { base },
        None => AxisScaleType::Linear,
    };
    let req = AxisScaleRequest {
        raw_min: base_min,
        raw_max: base_max,
        is_scatter,
        is_stacked_100,
        scale_type,
        manual_min: explicit.min.filter(|v| v.is_finite()),
        manual_max: explicit.max.filter(|v| v.is_finite()),
        manual_major: explicit.major_unit.filter(|v| v.is_finite() && *v > 0.0),
        manual_minor: explicit.minor_unit.filter(|v| v.is_finite() && *v > 0.0),
        avail_ticks: None,
    };
    if let Ok(res) = compute_axis_scale(raw_values, &req) {
        return (
            res.min,
            res.max,
            Some(res.major_unit),
            Some(res.minor_unit),
            Some(res.crosses_at),
        );
    }
    (
        base_min,
        if base_max > base_min {
            base_max
        } else {
            base_min + 1.0
        },
        None,
        None,
        None,
    )
}

fn compute_x_axis_bounds(
    series: &[ChartSeriesSnapshot],
    axis_group: Option<ChartAxisGroup>,
    chart_is_scatter: bool,
    explicit: &ChartAxisSpec,
) -> (f64, f64, Option<f64>, Option<f64>, Option<f64>) {
    let has_group_series = axis_group.is_none_or(|grp| series.iter().any(|s| s.axis_group == grp));
    let filter_group = |s: &&ChartSeriesSnapshot| -> bool {
        match axis_group {
            Some(grp) if has_group_series => s.axis_group == grp,
            _ => true,
        }
    };
    let has_scatter = chart_is_scatter
        || series
            .iter()
            .filter(filter_group)
            .any(|s| s.chart_type.is_scatter());
    if has_scatter {
        let any_scatter_ser = series
            .iter()
            .filter(filter_group)
            .any(|s| s.chart_type.is_scatter());
        let mut mn = f64::INFINITY;
        let mut mx = f64::NEG_INFINITY;
        let mut x_vals = Vec::new();
        for s in series
            .iter()
            .filter(filter_group)
            .filter(|s| !any_scatter_ser || s.chart_type.is_scatter())
        {
            for xv in s
                .x_values
                .iter()
                .flatten()
                .copied()
                .filter(|v| v.is_finite())
            {
                mn = mn.min(xv);
                mx = mx.max(xv);
                x_vals.push(xv);
            }
        }
        resolve_axis_bounds(mn, mx, true, false, &x_vals, explicit)
    } else {
        let max_len = series
            .iter()
            .filter(filter_group)
            .map(|s| {
                if s.chart_type == ChartType::Histogram && !s.histogram_bins.is_empty() {
                    s.histogram_bins.len()
                } else if s.chart_type == ChartType::BoxWhisker && !s.box_groups.is_empty() {
                    s.box_groups.len()
                } else {
                    s.values.len()
                }
            })
            .max()
            .unwrap_or(0) as f64;
        let mn = explicit.min.filter(|v| v.is_finite()).unwrap_or(0.0);
        let mx = explicit
            .max
            .filter(|v| v.is_finite())
            .unwrap_or(max_len.max(1.0));
        let mx = if mx >= mn { mx } else { mn + 1.0 };
        (
            mn,
            mx,
            explicit.major_unit,
            explicit.minor_unit,
            explicit.crosses_at,
        )
    }
}

fn compute_histogram_bins(values: &[Option<f64>]) -> Vec<HistogramBin> {
    let nums: Vec<f64> = values
        .iter()
        .flatten()
        .copied()
        .filter(|v| v.is_finite())
        .collect();
    if nums.is_empty() {
        return Vec::new();
    }
    let min_v = nums.iter().copied().fold(f64::INFINITY, f64::min);
    let max_v = nums.iter().copied().fold(f64::NEG_INFINITY, f64::max);
    if (max_v - min_v).abs() <= 1e-12 {
        let lo = min_v - 0.5;
        let hi = max_v + 0.5;
        return vec![HistogramBin {
            start: lo,
            end: hi,
            count: nums.len(),
            label: format!("[{lo:.2}, {hi:.2}]"),
        }];
    }
    let k = (1.0 + (nums.len() as f64).log2()).ceil().clamp(1.0, 20.0) as usize;
    let width = (max_v - min_v) / (k as f64);
    let mut counts = vec![0usize; k];
    for n in nums {
        let mut bi = ((n - min_v) / width).floor() as usize;
        if bi >= k {
            bi = k - 1;
        }
        counts[bi] += 1;
    }
    (0..k)
        .map(|i| {
            let start = min_v + (i as f64) * width;
            let end = if i + 1 == k {
                max_v
            } else {
                min_v + ((i + 1) as f64) * width
            };
            let open_ch = if i == 0 { "[" } else { "(" };
            HistogramBin {
                start,
                end,
                count: counts[i],
                label: format!("{open_ch}{start:.1}, {end:.1}]"),
            }
        })
        .collect()
}

fn quantile_inclusive(sorted: &[f64], p: f64) -> f64 {
    if sorted.is_empty() {
        return 0.0;
    }
    if sorted.len() == 1 {
        return sorted[0];
    }
    let idx = p * ((sorted.len() - 1) as f64);
    let lo = idx.floor() as usize;
    let hi = idx.ceil() as usize;
    let frac = idx - (lo as f64);
    sorted[lo] + (sorted[hi] - sorted[lo]) * frac
}

fn compute_box_whisker_groups(
    series_name: &str,
    categories: &[String],
    values: &[Option<f64>],
) -> Vec<BoxWhiskerGroup> {
    let mut order: Vec<String> = Vec::new();
    let mut grouped: HashMap<String, Vec<f64>> = HashMap::new();
    for (idx, val_opt) in values.iter().enumerate() {
        let Some(v) = val_opt.filter(|x| x.is_finite()) else {
            continue;
        };
        let label = categories
            .get(idx)
            .map(|s| s.trim())
            .filter(|s| !s.is_empty())
            .unwrap_or(series_name)
            .to_string();
        if !grouped.contains_key(&label) {
            order.push(label.clone());
        }
        grouped.entry(label).or_default().push(v);
    }

    let mut out = Vec::with_capacity(order.len());
    for label in order {
        let Some(mut vals) = grouped.remove(&label) else {
            continue;
        };
        if vals.is_empty() {
            continue;
        }
        vals.sort_by(f64::total_cmp);
        let mn = vals[0];
        let mx = vals[vals.len() - 1];
        let q1 = quantile_inclusive(&vals, 0.25);
        let median = quantile_inclusive(&vals, 0.50);
        let q3 = quantile_inclusive(&vals, 0.75);
        let mean = vals.iter().sum::<f64>() / (vals.len() as f64);
        let iqr = q3 - q1;
        let fence_lo = q1 - 1.5 * iqr;
        let fence_hi = q3 + 1.5 * iqr;

        let mut outliers = Vec::new();
        let mut inside = Vec::new();
        for v in vals {
            if v < fence_lo || v > fence_hi {
                outliers.push(v);
            } else {
                inside.push(v);
            }
        }
        let whisker_low = inside.first().copied().unwrap_or(q1);
        let whisker_high = inside.last().copied().unwrap_or(q3);

        out.push(BoxWhiskerGroup {
            label,
            min: mn,
            whisker_low,
            q1,
            median,
            mean,
            q3,
            whisker_high,
            max: mx,
            outliers,
        });
    }
    out
}

fn compute_pareto_points(categories: &[String], values: &[Option<f64>]) -> Vec<ParetoPoint> {
    let mut items: Vec<(usize, String, f64)> = values
        .iter()
        .enumerate()
        .filter_map(|(idx, v_opt)| {
            let v = (*v_opt)?.max(0.0);
            if !v.is_finite() {
                return None;
            }
            let cat = categories
                .get(idx)
                .filter(|s| !s.is_empty())
                .cloned()
                .unwrap_or_else(|| (idx + 1).to_string());
            Some((idx, cat, v))
        })
        .collect();
    items.sort_by(|a, b| b.2.total_cmp(&a.2).then_with(|| a.0.cmp(&b.0)));
    let total: f64 = items.iter().map(|x| x.2).sum();
    let mut running = 0.0f64;
    items
        .into_iter()
        .map(|(_, cat, v)| {
            running += v;
            let cum_pct = if total > 0.0 {
                (running / total) * 100.0
            } else {
                0.0
            };
            ParetoPoint {
                category: cat,
                value: v,
                cumulative_pct: cum_pct.min(100.0),
            }
        })
        .collect()
}

type ErrorBarEvalTuple = (
    Vec<Option<f64>>,
    Vec<Option<f64>>,
    Vec<Option<f64>>,
    Vec<Option<f64>>,
);

fn compute_error_deltas_and_centers(
    eb: &ChartErrorBars,
    values: &[Option<f64>],
) -> ErrorBarEvalTuple {
    use super::office_chart_engine::{
        compute_error_bars_office16, ErrorBarInclude, ErrorBarRequest, ErrorBarType,
    };

    let mut finite_indices = Vec::new();
    let mut finite_vals = Vec::new();
    for (idx, opt) in values.iter().enumerate() {
        if let Some(v) = opt.filter(|x| x.is_finite()) {
            finite_indices.push(idx);
            finite_vals.push(v);
        }
    }
    let mut deltas = vec![None; values.len()];
    let mut centers = vec![None; values.len()];
    let mut minus_ends = vec![None; values.len()];
    let mut plus_ends = vec![None; values.len()];
    if finite_vals.is_empty() {
        return (deltas, centers, minus_ends, plus_ends);
    }

    let mult = if eb.value > 0.0 { eb.value } else { 1.0 };
    let error_type = match eb.error_type {
        ChartErrorBarType::Fixed => ErrorBarType::Fixed(eb.value.abs()),
        ChartErrorBarType::Percentage => ErrorBarType::Percentage(eb.value.abs()),
        ChartErrorBarType::StdDev => ErrorBarType::StdDev(mult),
        ChartErrorBarType::StandardError => ErrorBarType::StandardError,
    };
    let include = match eb.direction {
        ChartErrorBarDirection::Both => ErrorBarInclude::Both,
        ChartErrorBarDirection::Plus => ErrorBarInclude::Plus,
        ChartErrorBarDirection::Minus => ErrorBarInclude::Minus,
    };

    if let Ok(res) = compute_error_bars_office16(&ErrorBarRequest {
        values: finite_vals,
        error_type,
        include,
        category_totals_100: None,
    }) {
        for (span, &orig_idx) in res.spans.iter().zip(finite_indices.iter()) {
            let half =
                ((span.plus_end - span.center).abs()).max((span.center - span.minus_end).abs());
            deltas[orig_idx] = Some(half);
            centers[orig_idx] = Some(span.center);
            minus_ends[orig_idx] = Some(span.minus_end);
            plus_ends[orig_idx] = Some(span.plus_end);
        }
    }
    (deltas, centers, minus_ends, plus_ends)
}

fn compute_axis_domain(
    chart_series: &[ChartSeriesSnapshot],
    axis_group: ChartAxisGroup,
    explicit: &ChartAxisSpec,
) -> (f64, f64, Option<f64>, Option<f64>, Option<f64>) {
    let group_series: Vec<&ChartSeriesSnapshot> = chart_series
        .iter()
        .filter(|s| s.axis_group == axis_group)
        .collect();
    let mut min_v = f64::INFINITY;
    let mut max_v = f64::NEG_INFINITY;
    let mut raw_values: Vec<f64> = Vec::new();
    let mut is_scatter_group = false;
    let mut is_stacked_100_group = false;
    let mut force_zero_waterfall_hist = false;

    let mut stack_totals: HashMap<(usize, ChartFamily), (f64, f64)> = HashMap::new();
    for s in &group_series {
        if s.chart_type.is_scatter() {
            is_scatter_group = true;
        }
        if s.chart_type.is_waterfall() {
            force_zero_waterfall_hist = true;
            for step in &s.waterfall_steps {
                min_v = min_v.min(step.start).min(step.end);
                max_v = max_v.max(step.start).max(step.end);
                raw_values.push(step.start);
                raw_values.push(step.end);
            }
            continue;
        }
        if s.chart_type == ChartType::Histogram && !s.histogram_bins.is_empty() {
            force_zero_waterfall_hist = true;
            for bin in &s.histogram_bins {
                let c = bin.count as f64;
                min_v = min_v.min(c);
                max_v = max_v.max(c);
                raw_values.push(c);
            }
            continue;
        }
        if s.chart_type == ChartType::BoxWhisker && !s.box_groups.is_empty() {
            for grp in &s.box_groups {
                min_v = min_v.min(grp.min);
                max_v = max_v.max(grp.max);
                raw_values.push(grp.min);
                raw_values.push(grp.max);
            }
            continue;
        }
        if s.chart_type.is_stacked_100() {
            is_stacked_100_group = true;
            min_v = min_v.min(0.0);
            max_v = max_v.max(1.0);
            continue;
        }
        if s.chart_type.is_stacked() {
            for (idx, val_opt) in s.values.iter().enumerate() {
                if let Some(v) = val_opt.filter(|v| v.is_finite()) {
                    let entry = stack_totals
                        .entry((idx, s.chart_type.family()))
                        .or_insert((0.0, 0.0));
                    if v >= 0.0 {
                        entry.1 += v;
                        min_v = min_v.min(entry.1);
                        max_v = max_v.max(entry.1);
                        raw_values.push(entry.1);
                    } else {
                        entry.0 += v;
                        min_v = min_v.min(entry.0);
                        max_v = max_v.max(entry.0);
                        raw_values.push(entry.0);
                    }
                }
            }
        } else {
            for (i, v_opt) in s.values.iter().enumerate() {
                if let Some(v) = v_opt.filter(|v| v.is_finite()) {
                    min_v = min_v.min(v);
                    max_v = max_v.max(v);
                    raw_values.push(v);
                    if let Some(eb) = s.error_bars.as_ref() {
                        let explicit_minus = s
                            .error_minus_ends
                            .get(i)
                            .copied()
                            .flatten()
                            .filter(|x| x.is_finite());
                        let explicit_plus = s
                            .error_plus_ends
                            .get(i)
                            .copied()
                            .flatten()
                            .filter(|x| x.is_finite());
                        if let (Some(lo_end), Some(hi_end)) = (explicit_minus, explicit_plus) {
                            // `CHART.DLL:0x104a3835`: preserve exact signed `(minus_end, plus_end)`
                            min_v = min_v.min(lo_end).min(hi_end);
                            max_v = max_v.max(lo_end).max(hi_end);
                            raw_values.push(lo_end);
                            raw_values.push(hi_end);
                        } else if let Some(Some(delta)) = s.error_deltas.get(i) {
                            if delta.is_finite() {
                                let center = s
                                    .error_centers
                                    .get(i)
                                    .copied()
                                    .flatten()
                                    .filter(|c| c.is_finite())
                                    .unwrap_or(v);
                                if !matches!(eb.direction, ChartErrorBarDirection::Minus) {
                                    let hi = center + delta;
                                    max_v = max_v.max(hi);
                                    raw_values.push(hi);
                                }
                                if !matches!(eb.direction, ChartErrorBarDirection::Plus) {
                                    let lo = center - delta;
                                    min_v = min_v.min(lo);
                                    raw_values.push(lo);
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    if !min_v.is_finite() || !max_v.is_finite() {
        min_v = 0.0;
        max_v = 1.0;
    } else if force_zero_waterfall_hist {
        min_v = min_v.min(0.0);
        max_v = max_v.max(0.0);
    }
    resolve_axis_bounds(
        min_v,
        max_v,
        is_scatter_group,
        is_stacked_100_group,
        &raw_values,
        explicit,
    )
}

/// Evaluates live formula series, visible-only filtering, Waterfall steps, Stacked100 percentages,
/// secondary-axis domains, and trendlines for `chart_id`.
pub fn evaluate_chart_snapshot(wb: &Workbook, chart_id: u32) -> Result<ChartSnapshot, GridError> {
    let chart = wb
        .get_chart(chart_id)
        .ok_or(GridError::ChartNotFound(chart_id))?;
    evaluate_chart_spec(wb, chart)
}

/// Evaluates live formula series, visible-only filtering, Waterfall steps, Stacked100 percentages,
/// secondary-axis domains, and trendlines for an explicit `ChartSpec`.
pub fn evaluate_chart_spec(wb: &Workbook, chart: &ChartSpec) -> Result<ChartSnapshot, GridError> {
    let sheet_idx = wb.sheet_index(&chart.sheet).unwrap_or(0);
    let title = match &chart.title_formula {
        Some(tf) if !tf.trim().is_empty() => {
            eval_scalar_text_formula(wb, sheet_idx, tf).or_else(|| chart.title.clone())
        }
        _ => chart.title.clone(),
    };
    let auto_title = chart.auto_title && title.is_none();

    let effective_series_cow: Vec<ChartSeries>;
    let active_series: &[ChartSeries] = if let Some(ref ps) = chart.pivot_source {
        effective_series_cow = super::pivot::build_pivot_chart_series(wb, ps, &chart.series);
        &effective_series_cow
    } else {
        &chart.series
    };

    let mut evaluated_series: Vec<ChartSeriesSnapshot> = Vec::with_capacity(active_series.len());

    for (idx, ser) in active_series.iter().enumerate() {
        let eff_type = ser.effective_chart_type(chart.chart_type);
        let name = match &ser.name_formula {
            Some(nf) if !nf.trim().is_empty() => eval_scalar_text_formula(wb, sheet_idx, nf)
                .filter(|s| !s.is_empty())
                .or_else(|| ser.name.clone())
                .unwrap_or_else(|| format!("Series {}", idx + 1)),
            _ => ser
                .name
                .clone()
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| format!("Series {}", idx + 1)),
        };

        let val_pts = if ser.values_formula.trim().is_empty() {
            ser.cached_values
                .iter()
                .map(|opt| match opt {
                    Some(v) => ExtractedPoint::Number(*v, v.to_string()),
                    None => ExtractedPoint::Empty,
                })
                .collect()
        } else {
            extract_points_from_formula(
                wb,
                sheet_idx,
                &ser.values_formula,
                chart.plot_visible_only,
                chart.row_col,
            )
        };

        let cat_pts = match &ser.categories_formula {
            Some(cf) if !cf.trim().is_empty() => extract_points_from_formula(
                wb,
                sheet_idx,
                cf,
                chart.plot_visible_only,
                chart.row_col,
            ),
            _ => ser
                .cached_categories
                .iter()
                .map(|c| {
                    if c.is_empty() {
                        ExtractedPoint::Empty
                    } else if eff_type.is_xy_numeric() {
                        let trimmed = c.trim();
                        if trimmed.is_empty() {
                            ExtractedPoint::Empty
                        } else if let Some(n) =
                            trimmed.parse::<f64>().ok().filter(|v| v.is_finite())
                        {
                            ExtractedPoint::Number(n, c.clone())
                        } else {
                            ExtractedPoint::Text(c.clone())
                        }
                    } else {
                        ExtractedPoint::Text(c.clone())
                    }
                })
                .collect(),
        };

        let n_vals = val_pts.len();
        let mut categories = Vec::with_capacity(n_vals);
        let mut x_values = Vec::with_capacity(n_vals);
        // One word among the X values, and Excel counts 1, 2, 3 for all of them.
        let x_by_count = eff_type.is_xy_numeric()
            && cat_pts
                .iter()
                .any(|p| matches!(p, ExtractedPoint::Text(t) if !t.is_empty()));
        for i in 0..n_vals {
            let cat_str = match cat_pts.get(i) {
                Some(ExtractedPoint::Number(_, disp)) => disp.clone(),
                Some(ExtractedPoint::Text(s)) => s.clone(),
                Some(ExtractedPoint::Empty) => String::new(),
                Some(ExtractedPoint::NonNumeric) | None => (i + 1).to_string(),
            };
            categories.push(cat_str);

            let x_val = if eff_type.is_xy_numeric() && !x_by_count {
                match cat_pts.get(i) {
                    Some(ExtractedPoint::Number(n, _)) if n.is_finite() => Some(*n),
                    Some(ExtractedPoint::Empty) => None,
                    None if ser.categories_formula.is_none() => Some((i + 1) as f64),
                    _ => None,
                }
            } else {
                Some((i + 1) as f64)
            };
            x_values.push(x_val);
        }

        // Convert Empty cells according to display_blanks_as
        let mut values: Vec<Option<f64>> = Vec::with_capacity(n_vals);
        let mut empty_flags: Vec<bool> = Vec::with_capacity(n_vals);
        for pt in &val_pts {
            match pt {
                ExtractedPoint::Number(n, _) if n.is_finite() => {
                    values.push(Some(*n));
                    empty_flags.push(false);
                }
                ExtractedPoint::Empty => {
                    empty_flags.push(true);
                    match chart.display_blanks_as {
                        ChartDisplayBlanksAs::Zero => values.push(Some(0.0)),
                        ChartDisplayBlanksAs::NotPlotted | ChartDisplayBlanksAs::Interpolated => {
                            values.push(None)
                        }
                    }
                }
                ExtractedPoint::Text(_)
                | ExtractedPoint::NonNumeric
                | ExtractedPoint::Number(_, _) => {
                    empty_flags.push(false);
                    values.push(None);
                }
            }
        }
        if chart.display_blanks_as == ChartDisplayBlanksAs::Interpolated {
            let mut interp_only: Vec<Option<f64>> = values
                .iter()
                .zip(empty_flags.iter())
                .map(|(&v, &is_empty)| if is_empty { None } else { v })
                .collect();
            interpolate_blanks(&mut interp_only, &x_values);
            for (i, is_empty) in empty_flags.iter().enumerate() {
                if *is_empty {
                    values[i] = interp_only[i];
                }
            }
        }

        // Waterfall cumulative steps
        let mut waterfall_steps = Vec::new();
        if eff_type.is_waterfall() {
            let mut running = 0.0f64;
            for i in 0..n_vals {
                let explicit_total = ser.waterfall_totals.contains(&i);
                let auto_total = is_auto_waterfall_total_label(&categories[i]);
                let is_total = explicit_total || auto_total;
                if is_total {
                    if i == 0 && running == 0.0 {
                        if let Some(v) = values[i] {
                            running = v;
                        }
                    }
                    waterfall_steps.push(WaterfallStep {
                        index: i,
                        category: categories[i].clone(),
                        value: running,
                        start: 0.0,
                        end: running,
                        is_total: true,
                        kind: WaterfallStepKind::Total,
                    });
                } else {
                    let delta = values[i].unwrap_or(0.0);
                    let start = running;
                    let end = running + delta;
                    running = end;
                    waterfall_steps.push(WaterfallStep {
                        index: i,
                        category: categories[i].clone(),
                        value: delta,
                        start,
                        end,
                        is_total: false,
                        kind: if delta >= 0.0 {
                            WaterfallStepKind::Increase
                        } else {
                            WaterfallStepKind::Decrease
                        },
                    });
                }
            }
        }

        let histogram_bins = if eff_type == ChartType::Histogram {
            compute_histogram_bins(&values)
        } else {
            Vec::new()
        };
        let box_groups = if eff_type == ChartType::BoxWhisker {
            compute_box_whisker_groups(&name, &categories, &values)
        } else {
            Vec::new()
        };
        let pareto_points = if eff_type == ChartType::Pareto {
            compute_pareto_points(&categories, &values)
        } else {
            Vec::new()
        };

        // Trendlines
        let tl_points: Vec<(f64, f64)> = x_values
            .iter()
            .zip(values.iter())
            .filter_map(|(&xo, &yo)| Some((xo?, yo?)))
            .collect();
        let trendlines: Vec<ChartTrendlineSnapshot> = ser
            .trendlines
            .iter()
            .filter_map(|tl| compute_trendline(tl, &tl_points))
            .collect();

        let color_rgb = ser
            .color_rgb
            .unwrap_or(DEFAULT_CHART_PALETTE[idx % DEFAULT_CHART_PALETTE.len()]);
        let explosion_pct =
            ser.explosion_pct
                .unwrap_or(if eff_type.is_exploded_pie() { 25 } else { 0 });

        let raw_bubble_pts = match &ser.bubble_sizes_formula {
            Some(bf) if !bf.trim().is_empty() => extract_points_from_formula(
                wb,
                sheet_idx,
                bf,
                chart.plot_visible_only,
                chart.row_col,
            )
            .into_iter()
            .map(|pt| match pt {
                ExtractedPoint::Number(n, _) if n.is_finite() => Some(n.abs()),
                _ => None,
            })
            .collect(),
            _ => ser.cached_bubble_sizes.clone(),
        };
        let mut bubble_sizes: Vec<Option<f64>> = Vec::with_capacity(n_vals);
        for i in 0..n_vals {
            bubble_sizes.push(
                raw_bubble_pts
                    .get(i)
                    .copied()
                    .flatten()
                    .filter(|v| v.is_finite()),
            );
        }

        let (error_deltas, error_centers, error_minus_ends, error_plus_ends) = match &ser.error_bars
        {
            Some(eb) => compute_error_deltas_and_centers(eb, &values),
            None => (Vec::new(), Vec::new(), Vec::new(), Vec::new()),
        };

        evaluated_series.push(ChartSeriesSnapshot {
            index: idx,
            name,
            chart_type: eff_type,
            axis_group: ser.axis_group,
            color_rgb,
            marker_style: ser.marker_style.clone(),
            marker_size: ser.marker_size,
            smooth: ser.smooth.unwrap_or(matches!(
                eff_type,
                ChartType::XYScatterSmooth | ChartType::XYScatterSmoothNoMarkers
            )),
            explosion_pct,
            point_colors: ser.point_colors.clone(),
            categories,
            x_values,
            values: values.clone(),
            pct_values: vec![None; n_vals],
            bubble_sizes,
            error_bars: ser.error_bars.clone(),
            error_deltas,
            error_centers,
            error_minus_ends,
            error_plus_ends,
            waterfall_steps,
            histogram_bins,
            box_groups,
            pareto_points,
            trendlines,
            data_labels: ser.data_labels.clone(),
        });
    }

    // Compute percentage shares for Pie/Doughnut/Hierarchy/Funnel & Stacked100 series
    let mut stack100_totals: HashMap<(ChartAxisGroup, ChartFamily, usize), f64> = HashMap::new();
    for s in &evaluated_series {
        if s.chart_type.is_stacked_100() {
            for (i, val_opt) in s.values.iter().enumerate() {
                if let Some(v) = val_opt.filter(|v| v.is_finite()) {
                    *stack100_totals
                        .entry((s.axis_group, s.chart_type.family(), i))
                        .or_insert(0.0) += v.abs();
                }
            }
        }
    }
    for s in &mut evaluated_series {
        if s.chart_type.is_pie_or_doughnut()
            || matches!(
                s.chart_type,
                ChartType::Treemap | ChartType::Sunburst | ChartType::Funnel
            )
        {
            let sum: f64 = s
                .values
                .iter()
                .flatten()
                .copied()
                .filter(|v| v.is_finite() && *v > 0.0)
                .sum();
            for (i, val_opt) in s.values.iter().enumerate() {
                s.pct_values[i] = val_opt.map(|v| {
                    if sum > 0.0 {
                        (v.max(0.0) / sum) * 100.0
                    } else {
                        0.0
                    }
                });
            }
        } else if s.chart_type.is_stacked_100() {
            let fam = s.chart_type.family();
            for (i, val_opt) in s.values.iter().enumerate() {
                let total = stack100_totals
                    .get(&(s.axis_group, fam, i))
                    .copied()
                    .unwrap_or(0.0);
                s.pct_values[i] = val_opt.map(|v| {
                    if total > 0.0 {
                        (v / total) * 100.0
                    } else {
                        0.0
                    }
                });
            }
        }
    }

    let has_secondary = chart.has_secondary_axis();
    let x_group_filter = chart
        .secondary_x_axis
        .as_ref()
        .map(|_| ChartAxisGroup::Primary);
    let (x_min, x_max, x_major, x_minor, x_cross) = compute_x_axis_bounds(
        &evaluated_series,
        x_group_filter,
        chart.chart_type.is_xy_numeric(),
        &chart.x_axis,
    );

    let (y_min, y_max, y_major, y_minor, y_cross) =
        compute_axis_domain(&evaluated_series, ChartAxisGroup::Primary, &chart.y_axis);
    let secondary_y_axis = if has_secondary {
        let sec_spec = chart
            .secondary_y_axis
            .clone()
            .unwrap_or_else(|| ChartAxisSpec::default_value(ChartAxisGroup::Secondary));
        let (smin, smax, smaj, sminu, scross) =
            compute_axis_domain(&evaluated_series, ChartAxisGroup::Secondary, &sec_spec);
        Some(ChartAxisSnapshot {
            spec: sec_spec,
            auto_min: smin,
            auto_max: smax,
            auto_major_unit: smaj,
            auto_minor_unit: sminu,
            auto_crosses_at: scross,
        })
    } else {
        None
    };

    let secondary_x_axis = chart.secondary_x_axis.as_ref().map(|sx| {
        let (sx_min, sx_max, sx_maj, sx_minu, sx_cross) = compute_x_axis_bounds(
            &evaluated_series,
            Some(ChartAxisGroup::Secondary),
            chart.chart_type.is_xy_numeric(),
            sx,
        );
        ChartAxisSnapshot {
            spec: sx.clone(),
            auto_min: sx_min,
            auto_max: sx_max,
            auto_major_unit: sx_maj,
            auto_minor_unit: sx_minu,
            auto_crosses_at: sx_cross,
        }
    });

    let (of_pie_secondary_indices, of_pie_default_layout) =
        if matches!(chart.chart_type, ChartType::PieOfPie | ChartType::BarOfPie) {
            use super::office_chart_engine::{
                ofpie_layout_two_plots, ofpie_should_move_to_secondary, OfPieLayoutInput,
                OfPieSplitMode,
            };
            let mut sec_indices = Vec::new();
            if let Some(first_ser) = evaluated_series.first() {
                let mut finite_idx = Vec::new();
                let mut finite_vals = Vec::new();
                for (i, opt) in first_ser.values.iter().enumerate() {
                    if let Some(v) = opt.filter(|x| x.is_finite()) {
                        finite_idx.push(i);
                        finite_vals.push(v.abs());
                    }
                }
                let split_kind = chart
                    .of_pie_split_type
                    .as_deref()
                    .unwrap_or("auto")
                    .to_ascii_lowercase();
                let mode = match split_kind.as_str() {
                    "pos" | "position" => {
                        let k = chart
                            .of_pie_split_pos
                            .filter(|v| v.is_finite() && *v >= 0.0)
                            .map(|v| v.round() as usize)
                            .unwrap_or_else(|| {
                                super::office_chart_engine::ofpie_auto_split_count(
                                    finite_vals.len(),
                                )
                            });
                        OfPieSplitMode::Position(k)
                    }
                    "val" | "value" => OfPieSplitMode::Value(chart.of_pie_split_pos.unwrap_or(0.0)),
                    "percent" | "pct" => {
                        OfPieSplitMode::Percent(chart.of_pie_split_pos.unwrap_or(10.0))
                    }
                    "cust" | "custom" => {
                        let mut mask = vec![b'1'; finite_vals.len()];
                        for &pt_idx in &chart.of_pie_custom_split_pts {
                            if let Some(pos) =
                                finite_idx.iter().position(|&orig| orig == pt_idx as usize)
                            {
                                mask[pos] = b'2';
                            }
                        }
                        OfPieSplitMode::Custom(Some(mask))
                    }
                    _ => OfPieSplitMode::Auto,
                };
                for (pos, &orig_idx) in finite_idx.iter().enumerate() {
                    if ofpie_should_move_to_secondary(&finite_vals, pos, &mode) == Ok(true) {
                        sec_indices.push(orig_idx);
                    }
                }
            }
            let layout = ofpie_layout_two_plots(&OfPieLayoutInput {
                width: 480.0,
                height: 300.0,
                gap_width_pct: f64::from(chart.gap_width_pct.unwrap_or(150)),
                second_plot_size_pct: f64::from(chart.of_pie_second_size_pct.unwrap_or(75)),
                is_bar_of_pie: chart.chart_type == ChartType::BarOfPie,
                first_slice_angle: 0.0,
            })
            .ok();
            (sec_indices, layout)
        } else {
            (Vec::new(), None)
        };

    // Excel titles a chart of one series with the name of that series.
    let title = match (auto_title, evaluated_series.as_slice()) {
        (true, [only]) if !only.name.trim().is_empty() => Some(only.name.clone()),
        _ => title,
    };
    Ok(ChartSnapshot {
        chart_id: chart.id,
        sheet: chart.sheet.clone(),
        chart_type: chart.chart_type,
        title,
        show_legend: chart.show_legend,
        legend_pos: chart.legend_pos,
        plot_visible_only: chart.plot_visible_only,
        display_blanks_as: chart.display_blanks_as,
        row_col: chart.row_col,
        has_secondary_axis: has_secondary,
        hole_size_pct: chart.hole_size_pct,
        gap_width_pct: chart.gap_width_pct,
        overlap_pct: chart.overlap_pct,
        vary_colors: chart
            .vary_colors
            .unwrap_or(chart.chart_type.is_pie_or_doughnut() || chart.chart_type.is_waterfall()),
        show_data_table: chart.show_data_table,
        data_table_show_keys: chart.data_table_show_keys,
        data_table_show_horz_border: chart.data_table_show_horz_border,
        data_table_show_vert_border: chart.data_table_show_vert_border,
        data_table_show_outline: chart.data_table_show_outline,
        drop_lines: chart.drop_lines,
        gap_depth_pct: chart.gap_depth_pct,
        show_dlbls_over_max: chart.show_dlbls_over_max,
        plot_area_layout: chart.plot_area_layout.clone(),
        legend_layout: chart.legend_layout.clone(),
        of_pie_secondary_indices,
        of_pie_second_size_pct: chart.of_pie_second_size_pct,
        of_pie_default_layout,
        x_axis: ChartAxisSnapshot {
            spec: chart.x_axis.clone(),
            auto_min: x_min,
            auto_max: x_max,
            auto_major_unit: x_major,
            auto_minor_unit: x_minor,
            auto_crosses_at: x_cross,
        },
        y_axis: ChartAxisSnapshot {
            spec: chart.y_axis.clone(),
            auto_min: y_min,
            auto_max: y_max,
            auto_major_unit: y_major,
            auto_minor_unit: y_minor,
            auto_crosses_at: y_cross,
        },
        secondary_x_axis,
        secondary_y_axis,
        series: evaluated_series,
    })
}
