use std::collections::{HashMap, HashSet};
use std::io::Write;

use quick_xml::events::{BytesDecl, BytesStart, BytesText, Event};
use quick_xml::Writer;

use crate::grid::chart::{
    normalize_bar_shape, normalize_bubble_size_represents, normalize_display_units,
};
use crate::grid::{
    build_pivot_chart_series, evaluate_chart_snapshot, ChartAxisGroup, ChartAxisSpec,
    ChartAxisType, ChartDataLabels, ChartDisplayBlanksAs, ChartErrorBarDirection,
    ChartErrorBarType, ChartErrorBars, ChartLegendPos, ChartManualLayout, ChartRowCol, ChartSeries,
    ChartSnapshot, ChartSpec, ChartTickLabelPos, ChartTickMark, ChartTrendline, ChartTrendlineType,
    ChartType, GridError, PivotChartSource, Workbook,
};

use super::drawings_xml::{NS_A, NS_C, NS_REL};
use super::theme::{parse_argb_hex, ThemePalette};
use super::{
    escape_ooxml_text, for_each_xml_event, get_attr, get_attr_bool, get_attr_f64, get_attr_u32,
    needs_xml_space_preserve, push_xml_text_or_ref, unescape_ooxml_text,
};

const HMS_CHART_EXT_URI: &str = "{784B6E1C-5E48-4C3B-9C4D-1A2B3C4D5E6F}";
const NS_HMS_CHART: &str = "urn:hms-ecell:chart";

const AX_ID_PRI_X: u32 = 100_000_001;
const AX_ID_PRI_Y: u32 = 100_000_002;
const AX_ID_SEC_X: u32 = 100_000_003;
const AX_ID_SEC_Y: u32 = 100_000_004;
const AX_ID_PRI_SER: u32 = 100_000_005;

#[derive(Debug, Default)]
struct ParsedSeries {
    idx: u32,
    order: u32,
    name: Option<String>,
    name_formula: Option<String>,
    categories_formula: Option<String>,
    values_formula: String,
    bubble_sizes_formula: Option<String>,
    color_rgb: Option<u32>,
    no_line: bool,
    marker_style: Option<String>,
    marker_size: Option<u8>,
    smooth: Option<bool>,
    explosion_pct: Option<u32>,
    point_colors: std::collections::BTreeMap<u32, u32>,
    data_labels: Option<ChartDataLabels>,
    error_bars: Option<ChartErrorBars>,
    trendlines: Vec<ChartTrendline>,
    cached_categories: Vec<String>,
    cached_values: Vec<Option<f64>>,
    cached_bubble_sizes: Vec<Option<f64>>,
}

#[derive(Debug, Default)]
struct ParsedPlot {
    tag: String,
    bar_dir: Option<String>,
    grouping: Option<String>,
    scatter_style: Option<String>,
    radar_style: Option<String>,
    vary_colors: Option<bool>,
    plot_marker: Option<bool>,
    plot_smooth: Option<bool>,
    bubble_3d: Option<bool>,
    has_up_down_bars: bool,
    up_down_bars_gap_width: Option<u16>,
    up_bars_fill_rgb: Option<u32>,
    down_bars_fill_rgb: Option<u32>,
    bubble_scale_pct: Option<u16>,
    bubble_size_represents: Option<String>,
    show_neg_bubbles: Option<bool>,
    bar_shape: Option<String>,
    has_drop_lines: bool,
    wireframe: Option<bool>,
    gap_width_pct: Option<u16>,
    gap_depth_pct: Option<u16>,
    overlap_pct: Option<i16>,
    hole_size_pct: Option<u8>,
    of_pie_type: Option<String>,
    split_type: Option<String>,
    split_pos: Option<f64>,
    second_pie_size: Option<u16>,
    custom_split_pts: Vec<u32>,
    ax_ids: Vec<u32>,
    series: Vec<ParsedSeries>,
}

#[derive(Debug, Default)]
struct ParsedAxis {
    id: u32,
    axis_type: ChartAxisType,
    ax_pos: Option<String>,
    title: Option<String>,
    visible: bool,
    min: Option<f64>,
    max: Option<f64>,
    major_unit: Option<f64>,
    minor_unit: Option<f64>,
    major_gridlines: bool,
    minor_gridlines: bool,
    major_tick_mark: ChartTickMark,
    minor_tick_mark: ChartTickMark,
    tick_label_pos: ChartTickLabelPos,
    num_format: Option<String>,
    cross_ax: Option<u32>,
    crosses: Option<String>,
    crosses_at: Option<f64>,
    log_base: Option<f64>,
    reversed: bool,
    display_units: Option<String>,
    custom_display_unit: Option<f64>,
    show_display_units_label: bool,
    tick_label_skip: Option<u32>,
    tick_mark_skip: Option<u32>,
    label_offset_pct: Option<u16>,
    no_multi_level_lbl: Option<bool>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum SeriesSlot {
    None,
    Tx,
    Cat,
    Val,
    BubbleSize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum TextTarget {
    None,
    ChartTitleRich,
    ChartTitleVal,
    ChartTitleFormula,
    AxisTitleRich,
    SeriesTxFormula,
    SeriesTxVal,
    SeriesCatFormula,
    SeriesValFormula,
    SeriesBubbleFormula,
    CachePtVal(SeriesSlot),
    TrendlineName,
    PivotSourceName,
    DataLabelSeparator,
    PointDataLabelRich,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ColorOwner {
    PointFill,
    None,
    SeriesFill,
    SeriesLine,
    TrendlineLine,
    LeaderLines,
    UpBarsFill,
    DownBarsFill,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum LayoutOwner {
    None,
    PlotArea,
    Legend,
}

fn apply_hms_chart_meta_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    hms_chart_type: &mut Option<ChartType>,
    hms_row_col: &mut Option<ChartRowCol>,
    hms_source_range: &mut Option<String>,
    parsed_pivot_source: &mut Option<PivotChartSource>,
    hms_waterfall_indices: &mut HashSet<usize>,
) {
    if let Some(ct) = get_attr(e, "chartType") {
        *hms_chart_type = ChartType::parse_flexible(&ct).ok();
    }
    if let Some(rc) = get_attr(e, "rowCol") {
        *hms_row_col = ChartRowCol::parse_flexible(&rc).ok();
    }
    if let Some(sr) = get_attr(e, "sourceRange") {
        *hms_source_range = Some(unescape_ooxml_text(&sr));
    }
    let ps_name = get_attr(e, "pivotSourceName").map(|s| unescape_ooxml_text(&s));
    let ps_id = get_attr_u32(e, "pivotTableId");
    if ps_name.is_some() || ps_id.is_some() {
        *parsed_pivot_source = Some(PivotChartSource {
            pivot_table_id: ps_id.unwrap_or(0),
            pivot_name: ps_name.unwrap_or_default(),
            fmt_id: get_attr_u32(e, "pivotFmtId").unwrap_or(0),
        });
    }
    if let Some(wfs) = get_attr(e, "waterfallSeriesIndices") {
        for p in wfs.split(',') {
            if let Ok(idx) = p.trim().parse::<usize>() {
                hms_waterfall_indices.insert(idx);
            }
        }
    }
}

fn is_plot_tag(tag: &str) -> bool {
    matches!(
        tag,
        "barChart"
            | "bar3DChart"
            | "lineChart"
            | "line3DChart"
            | "areaChart"
            | "area3DChart"
            | "pieChart"
            | "pie3DChart"
            | "ofPieChart"
            | "doughnutChart"
            | "scatterChart"
            | "bubbleChart"
            | "stockChart"
            | "surfaceChart"
            | "surface3DChart"
            | "radarChart"
    )
}

fn resolve_parsed_chart_type(plot: &ParsedPlot) -> ChartType {
    match plot.tag.as_str() {
        "barChart" => {
            let is_bar = plot.bar_dir.as_deref() == Some("bar");
            match (is_bar, plot.grouping.as_deref()) {
                (true, Some("stacked")) => ChartType::BarStacked,
                (true, Some("percentStacked")) => ChartType::BarStacked100,
                (true, _) => ChartType::BarClustered,
                (false, Some("stacked")) => ChartType::ColumnStacked,
                (false, Some("percentStacked")) => ChartType::ColumnStacked100,
                (false, _) => ChartType::ColumnClustered,
            }
        }
        "bar3DChart" => {
            let is_bar = plot.bar_dir.as_deref() == Some("bar");
            match (is_bar, plot.grouping.as_deref()) {
                (true, Some("stacked")) => ChartType::Bar3DStacked,
                (true, Some("percentStacked")) => ChartType::Bar3DStacked100,
                (true, _) => ChartType::Bar3DClustered,
                (false, Some("stacked")) => ChartType::Column3DStacked,
                (false, Some("percentStacked")) => ChartType::Column3DStacked100,
                (false, Some("standard")) => ChartType::Column3D,
                (false, _) => ChartType::Column3DClustered,
            }
        }
        "line3DChart" => ChartType::Line3D,
        "lineChart" => {
            let any_markers = plot.plot_marker.unwrap_or(false)
                || plot.series.iter().any(|s| {
                    s.marker_style
                        .as_deref()
                        .is_some_and(|m| !m.eq_ignore_ascii_case("none"))
                });
            match (any_markers, plot.grouping.as_deref()) {
                (true, Some("stacked")) => ChartType::LineMarkersStacked,
                (true, Some("percentStacked")) => ChartType::LineMarkersStacked100,
                (true, _) => ChartType::LineMarkers,
                (false, Some("stacked")) => ChartType::LineStacked,
                (false, Some("percentStacked")) => ChartType::LineStacked100,
                (false, _) => ChartType::Line,
            }
        }
        "area3DChart" => ChartType::Area3D,
        "areaChart" => match plot.grouping.as_deref() {
            Some("stacked") => ChartType::AreaStacked,
            Some("percentStacked") => ChartType::AreaStacked100,
            _ => ChartType::Area,
        },
        "pieChart" => {
            if plot.series.iter().any(|s| s.explosion_pct.unwrap_or(0) > 0) {
                ChartType::PieExploded
            } else {
                ChartType::Pie
            }
        }
        "pie3DChart" => {
            if plot.series.iter().any(|s| s.explosion_pct.unwrap_or(0) > 0) {
                ChartType::Pie3DExploded
            } else {
                ChartType::Pie3D
            }
        }
        "ofPieChart" => {
            if plot
                .of_pie_type
                .as_deref()
                .is_some_and(|s| s.eq_ignore_ascii_case("bar"))
            {
                ChartType::BarOfPie
            } else {
                ChartType::PieOfPie
            }
        }
        "doughnutChart" => {
            if plot.series.iter().any(|s| s.explosion_pct.unwrap_or(0) > 0) {
                ChartType::DoughnutExploded
            } else {
                ChartType::Doughnut
            }
        }
        "scatterChart" => {
            let any_no_line = !plot.series.is_empty() && plot.series.iter().all(|s| s.no_line);
            let any_no_markers = !plot.series.is_empty()
                && plot.series.iter().all(|s| {
                    s.marker_style
                        .as_deref()
                        .is_some_and(|m| m.eq_ignore_ascii_case("none"))
                });
            let any_smooth = plot.plot_smooth.unwrap_or(false)
                || plot.series.iter().any(|s| s.smooth == Some(true));
            match plot.scatter_style.as_deref() {
                Some("marker") => ChartType::XYScatter,
                Some("line") => ChartType::XYScatterLinesNoMarkers,
                Some("smooth") => ChartType::XYScatterSmoothNoMarkers,
                Some("smoothMarker") => {
                    if any_no_markers {
                        ChartType::XYScatterSmoothNoMarkers
                    } else {
                        ChartType::XYScatterSmooth
                    }
                }
                Some("lineMarker") => {
                    if any_no_line {
                        ChartType::XYScatter
                    } else if any_no_markers {
                        ChartType::XYScatterLinesNoMarkers
                    } else if any_smooth {
                        ChartType::XYScatterSmooth
                    } else {
                        ChartType::XYScatterLines
                    }
                }
                _ => {
                    if any_smooth {
                        if any_no_markers {
                            ChartType::XYScatterSmoothNoMarkers
                        } else {
                            ChartType::XYScatterSmooth
                        }
                    } else if any_no_line {
                        ChartType::XYScatter
                    } else if any_no_markers {
                        ChartType::XYScatterLinesNoMarkers
                    } else {
                        ChartType::XYScatter
                    }
                }
            }
        }
        "radarChart" => match plot.radar_style.as_deref() {
            Some("filled") => ChartType::RadarFilled,
            Some("marker") => ChartType::RadarMarkers,
            _ => ChartType::Radar,
        },
        "bubbleChart" => {
            if plot.bubble_3d == Some(true) {
                ChartType::Bubble3D
            } else {
                ChartType::Bubble
            }
        }
        "stockChart" => {
            if plot.has_up_down_bars || plot.series.len() >= 4 {
                ChartType::StockOHLC
            } else {
                ChartType::StockHLC
            }
        }
        "surfaceChart" => {
            if plot.wireframe == Some(true) {
                ChartType::SurfaceWireframe
            } else {
                ChartType::SurfaceHeatmap
            }
        }
        "surface3DChart" => {
            if plot.wireframe == Some(true) {
                ChartType::SurfaceWireframe
            } else {
                ChartType::Surface
            }
        }
        _ => ChartType::ColumnClustered,
    }
}

fn parsed_axis_to_spec(ax: &ParsedAxis, group: ChartAxisGroup) -> ChartAxisSpec {
    ChartAxisSpec {
        axis_type: ax.axis_type,
        axis_group: group,
        title: ax.title.clone(),
        visible: ax.visible,
        min: ax.min,
        max: ax.max,
        major_unit: ax.major_unit,
        minor_unit: ax.minor_unit,
        major_gridlines: ax.major_gridlines,
        minor_gridlines: ax.minor_gridlines,
        major_tick_mark: ax.major_tick_mark,
        minor_tick_mark: ax.minor_tick_mark,
        tick_label_pos: ax.tick_label_pos,
        num_format: ax.num_format.clone(),
        crosses: ax.crosses.clone(),
        crosses_at: ax.crosses_at,
        log_base: ax.log_base,
        reversed: ax.reversed,
        display_units: ax.display_units.clone(),
        custom_display_unit: ax.custom_display_unit,
        show_display_units_label: ax.show_display_units_label,
        tick_label_skip: ax.tick_label_skip,
        tick_mark_skip: ax.tick_mark_skip,
        label_offset_pct: ax.label_offset_pct,
        no_multi_level_lbl: ax.no_multi_level_lbl,
    }
}

fn parse_color_from_attrs(e: &BytesStart<'_>, tag: &str, theme: &ThemePalette) -> Option<u32> {
    match tag {
        "srgbClr" => get_attr(e, "val").and_then(|v| parse_argb_hex(&v)),
        "schemeClr" => get_attr(e, "val").and_then(|v| theme.resolve_drawingml_scheme(&v)),
        _ => None,
    }
}

/// Parses an OOXML `xl/charts/chart*.xml` payload into `Some(ChartSpec)` or returns `Ok(None)`
/// if the chart part is an empty/unsupported stub so passthrough preservation can keep it intact.
fn apply_errbar_tag(eb: &mut ChartErrorBars, tag: &str, e: &quick_xml::events::BytesStart<'_>) {
    match tag {
        "errBarType" => {
            if let Some(v) = get_attr(e, "val") {
                eb.direction = ChartErrorBarDirection::from_ooxml(&v);
            }
        }
        "errValType" => {
            if let Some(v) = get_attr(e, "val") {
                eb.error_type = ChartErrorBarType::from_ooxml(&v);
            }
        }
        "val" => {
            if let Some(v) = get_attr_f64(e, "val") {
                eb.value = v.max(0.0);
            }
        }
        "noEndCap" => {
            eb.no_end_cap = get_attr_bool(e, "val").unwrap_or(true);
        }
        _ => {}
    }
}

pub(crate) fn parse_chart_xml(
    bytes: &[u8],
    part_path: &str,
    theme: &ThemePalette,
    sheet_name: &str,
    chart_id: u32,
) -> Result<Option<ChartSpec>, GridError> {
    if std::str::from_utf8(bytes)
        .is_ok_and(|s| s.contains("2014/chartex") || s.contains("<cx:chartSpace"))
    {
        if let Some(spec) = parse_chartex_xml(bytes, part_path, sheet_name, chart_id)? {
            return Ok(Some(spec));
        }
    }
    let mut style_id: Option<u32> = None;
    let mut chart_title: Option<String> = None;
    let mut chart_title_formula: Option<String> = None;
    let mut auto_title_deleted = false;
    let mut show_legend = false;
    let mut legend_pos = ChartLegendPos::Right;
    let mut plot_visible_only = true;
    let mut display_blanks_as = ChartDisplayBlanksAs::NotPlotted;
    let mut show_dlbls_over_max: Option<bool> = None;
    let mut plot_area_layout: Option<ChartManualLayout> = None;
    let mut legend_layout: Option<ChartManualLayout> = None;
    let mut show_data_table = false;
    let mut data_table_show_keys = false;
    let mut data_table_show_horz_border = false;
    let mut data_table_show_vert_border = false;
    let mut data_table_show_outline = false;

    let mut hms_chart_type: Option<ChartType> = None;
    let mut hms_row_col: Option<ChartRowCol> = None;
    let mut hms_source_range: Option<String> = None;
    let mut parsed_pivot_source: Option<PivotChartSource> = None;
    let mut in_pivot_source = false;
    let mut ps_name_buf = String::new();
    let mut ps_fmt_id = 0u32;
    let mut hms_waterfall_indices: HashSet<usize> = HashSet::new();
    let mut hms_waterfall_totals: HashMap<usize, Vec<usize>> = HashMap::new();

    let mut plots: Vec<ParsedPlot> = Vec::new();
    let mut axes: Vec<ParsedAxis> = Vec::new();

    let mut in_chart = false;
    let mut in_plot_area = false;
    let mut in_legend = false;
    let mut in_chart_title = false;
    let mut cur_plot: Option<ParsedPlot> = None;
    let mut cur_ser: Option<ParsedSeries> = None;
    let mut cur_axis: Option<ParsedAxis> = None;
    let mut cur_tl: Option<ChartTrendline> = None;
    let mut cur_dlbls: Option<ChartDataLabels> = None;
    let mut cur_errbars: Option<ChartErrorBars> = None;

    let mut in_axis_title = false;
    let mut in_tx = false;
    let mut in_rich = false;
    let mut in_sp_pr = false;
    let mut in_ln = false;
    let mut in_marker = false;
    let mut in_dpt = false;
    let mut cur_dpt: Option<u32> = None;
    let mut in_scaling = false;
    let mut in_disp_units = false;
    let mut in_dtable = false;
    let mut in_leader_lines = false;
    let mut in_trendline_lbl = false;
    let mut in_up_down_bars = false;
    let mut in_up_bars = false;
    let mut in_down_bars = false;
    let mut in_cust_split = false;
    let mut cur_point_dlbl: Option<crate::grid::chart::ChartPointDataLabel> = None;
    let mut in_dlbl_tx = false;
    let mut layout_owner = LayoutOwner::None;
    let mut cur_manual_layout: Option<ChartManualLayout> = None;
    let mut in_ext = false;
    let mut in_hms_ext = false;

    let mut series_slot = SeriesSlot::None;
    let mut text_target = TextTarget::None;
    let mut text_buf = String::new();
    let mut rich_buf = String::new();
    let mut rich_paras = 0usize;
    let mut cache_pt_idx: Option<usize> = None;
    let mut color_owner = ColorOwner::None;
    let mut in_solid_fill = false;

    for_each_xml_event(bytes, part_path, |ev| {
        match ev {
            Event::Start(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                match tag {
                    "style" if !in_chart => {
                        style_id = get_attr_u32(&e, "val");
                    }
                    "pivotSource" => {
                        in_pivot_source = true;
                        ps_name_buf.clear();
                        ps_fmt_id = 0;
                    }
                    "name" if in_pivot_source => {
                        text_buf.clear();
                        text_target = TextTarget::PivotSourceName;
                    }
                    "fmtId" if in_pivot_source => {
                        ps_fmt_id = get_attr_u32(&e, "val").unwrap_or(0);
                    }
                    "chart" => in_chart = true,
                    "ext" => {
                        if get_attr(&e, "uri").as_deref() == Some(HMS_CHART_EXT_URI) {
                            in_ext = true;
                            in_hms_ext = true;
                        }
                    }
                    "chartMeta" if in_hms_ext => {
                        apply_hms_chart_meta_attrs(
                            &e,
                            &mut hms_chart_type,
                            &mut hms_row_col,
                            &mut hms_source_range,
                            &mut parsed_pivot_source,
                            &mut hms_waterfall_indices,
                        );
                    }
                    "waterfallSeries" if in_hms_ext => {
                        if let Some(sidx) = get_attr_u32(&e, "idx") {
                            let totals: Vec<usize> = get_attr(&e, "totals")
                                .unwrap_or_default()
                                .split(',')
                                .filter_map(|p| p.trim().parse::<usize>().ok())
                                .collect();
                            hms_waterfall_indices.insert(sidx as usize);
                            hms_waterfall_totals.insert(sidx as usize, totals);
                        }
                    }
                    "title" if in_chart && !in_plot_area && cur_axis.is_none() => {
                        in_chart_title = true;
                    }
                    "title" if cur_axis.is_some() => {
                        in_axis_title = true;
                    }
                    "plotArea" if in_chart => {
                        in_plot_area = true;
                    }
                    "dTable" if in_plot_area && cur_plot.is_none() && cur_axis.is_none() => {
                        in_dtable = true;
                        show_data_table = true;
                    }
                    "showKeys" if in_dtable => {
                        data_table_show_keys = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showHorzBorder" if in_dtable => {
                        data_table_show_horz_border = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showVertBorder" if in_dtable => {
                        data_table_show_vert_border = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showOutline" if in_dtable => {
                        data_table_show_outline = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "legend" if in_chart => {
                        in_legend = true;
                        show_legend = true;
                    }
                    "legendPos" if in_legend => {
                        if let Some(v) = get_attr(&e, "val") {
                            legend_pos = ChartLegendPos::from_ooxml(&v);
                        }
                    }
                    "autoTitleDeleted" if in_chart && !in_plot_area => {
                        auto_title_deleted = get_attr_bool(&e, "val").unwrap_or(false);
                    }
                    "plotVisOnly" if in_chart => {
                        plot_visible_only = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "dispBlanksAs" if in_chart => {
                        if let Some(v) = get_attr(&e, "val") {
                            display_blanks_as = ChartDisplayBlanksAs::from_ooxml(&v);
                        }
                    }
                    "showDLblsOverMax" if in_chart => {
                        show_dlbls_over_max = Some(get_attr_bool(&e, "val").unwrap_or(false));
                    }
                    "layout"
                        if (in_plot_area
                            && cur_plot.is_none()
                            && cur_axis.is_none()
                            && !in_dtable)
                            || in_legend =>
                    {
                        layout_owner = if in_legend {
                            LayoutOwner::Legend
                        } else {
                            LayoutOwner::PlotArea
                        };
                    }
                    "manualLayout" if layout_owner != LayoutOwner::None => {
                        cur_manual_layout = Some(ChartManualLayout::default());
                    }
                    "layoutTarget" | "xMode" | "yMode" | "x" | "y" | "w" | "h"
                        if cur_manual_layout.is_some() =>
                    {
                        if let Some(ref mut ml) = cur_manual_layout {
                            apply_manual_layout_tag(ml, tag, &e);
                        }
                    }
                    _ if in_plot_area
                        && cur_plot.is_none()
                        && cur_axis.is_none()
                        && is_plot_tag(tag) =>
                    {
                        cur_plot = Some(ParsedPlot {
                            tag: tag.to_string(),
                            ..Default::default()
                        });
                    }
                    "catAx" | "valAx" | "dateAx" | "serAx"
                        if in_plot_area && cur_plot.is_none() =>
                    {
                        let axis_type = if tag == "valAx" {
                            ChartAxisType::Value
                        } else if tag == "serAx" {
                            ChartAxisType::Series
                        } else {
                            ChartAxisType::Category
                        };
                        cur_axis = Some(ParsedAxis {
                            axis_type,
                            visible: true,
                            major_tick_mark: ChartTickMark::Outside,
                            minor_tick_mark: ChartTickMark::None,
                            tick_label_pos: ChartTickLabelPos::NextToAxis,
                            ..Default::default()
                        });
                    }
                    "br" if in_rich => {
                        rich_buf.push('\n');
                    }
                    "dTable" if in_plot_area && cur_plot.is_none() && cur_axis.is_none() => {
                        show_data_table = true;
                    }
                    "showKeys" if in_dtable => {
                        data_table_show_keys = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showHorzBorder" if in_dtable => {
                        data_table_show_horz_border = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showVertBorder" if in_dtable => {
                        data_table_show_vert_border = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showOutline" if in_dtable => {
                        data_table_show_outline = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    _ if cur_plot.is_some() && cur_ser.is_none() => {
                        let plot = cur_plot.as_mut().expect("checked");
                        match tag {
                            "barDir" => plot.bar_dir = get_attr(&e, "val"),
                            "grouping" => plot.grouping = get_attr(&e, "val"),
                            "scatterStyle" => plot.scatter_style = get_attr(&e, "val"),
                            "radarStyle" => plot.radar_style = get_attr(&e, "val"),
                            "varyColors" => plot.vary_colors = get_attr_bool(&e, "val"),
                            "marker" => {
                                plot.plot_marker = Some(get_attr_bool(&e, "val").unwrap_or(true))
                            }
                            "smooth" => plot.plot_smooth = get_attr_bool(&e, "val"),
                            "gapWidth" => {
                                if in_up_down_bars {
                                    plot.up_down_bars_gap_width =
                                        get_attr_u32(&e, "val").map(|v| v.min(500) as u16);
                                } else {
                                    plot.gap_width_pct =
                                        get_attr_u32(&e, "val").map(|v| v.min(500) as u16);
                                }
                            }
                            "gapDepth" => {
                                plot.gap_depth_pct =
                                    get_attr_u32(&e, "val").map(|v| v.min(500) as u16);
                            }
                            "shape" => {
                                plot.bar_shape = get_attr(&e, "val")
                                    .and_then(|s| normalize_bar_shape(&s).map(str::to_string));
                            }
                            "bubbleScale" => {
                                plot.bubble_scale_pct =
                                    get_attr_u32(&e, "val").map(|v| v.min(300) as u16);
                            }
                            "sizeRepresents" => {
                                plot.bubble_size_represents = get_attr(&e, "val").and_then(|s| {
                                    normalize_bubble_size_represents(&s).map(str::to_string)
                                });
                            }
                            "showNegBubbles" => {
                                plot.show_neg_bubbles =
                                    Some(get_attr_bool(&e, "val").unwrap_or(true));
                            }
                            "overlap" => {
                                plot.overlap_pct =
                                    get_attr(&e, "val").and_then(|s| s.trim().parse::<i16>().ok());
                            }
                            "holeSize" => {
                                plot.hole_size_pct =
                                    get_attr_u32(&e, "val").map(|v| v.clamp(10, 90) as u8);
                            }
                            "ofPieType" => plot.of_pie_type = get_attr(&e, "val"),
                            "splitType" => plot.split_type = get_attr(&e, "val"),
                            "splitPos" => {
                                plot.split_pos =
                                    get_attr(&e, "val").and_then(|s| s.trim().parse::<f64>().ok());
                            }
                            "secondPieSize" => {
                                plot.second_pie_size =
                                    get_attr_u32(&e, "val").map(|v| v.clamp(5, 200) as u16);
                            }
                            "custSplit" => {
                                in_cust_split = true;
                            }
                            "secondPiePt" if in_cust_split => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    plot.custom_split_pts.push(v);
                                }
                            }
                            "bubble3D" => {
                                plot.bubble_3d = Some(get_attr_bool(&e, "val").unwrap_or(true))
                            }
                            "upDownBars" => {
                                plot.has_up_down_bars = true;
                                in_up_down_bars = true;
                            }
                            "upBars" if in_up_down_bars => {
                                in_up_bars = true;
                            }
                            "downBars" if in_up_down_bars => {
                                in_down_bars = true;
                            }
                            "spPr" if in_up_bars || in_down_bars => {
                                in_sp_pr = true;
                            }
                            "solidFill" if in_sp_pr && (in_up_bars || in_down_bars) => {
                                in_solid_fill = true;
                                color_owner = if in_up_bars {
                                    ColorOwner::UpBarsFill
                                } else {
                                    ColorOwner::DownBarsFill
                                };
                            }
                            "srgbClr" | "schemeClr"
                                if in_solid_fill && (in_up_bars || in_down_bars) =>
                            {
                                if let Some(rgb) = parse_color_from_attrs(&e, tag, theme) {
                                    match color_owner {
                                        ColorOwner::UpBarsFill => plot.up_bars_fill_rgb = Some(rgb),
                                        ColorOwner::DownBarsFill => {
                                            plot.down_bars_fill_rgb = Some(rgb)
                                        }
                                        _ => {}
                                    }
                                }
                            }
                            "dropLines" => plot.has_drop_lines = true,
                            "wireframe" => {
                                plot.wireframe = Some(get_attr_bool(&e, "val").unwrap_or(true))
                            }
                            "axId" => {
                                if let Some(id) = get_attr_u32(&e, "val") {
                                    plot.ax_ids.push(id);
                                }
                            }
                            "ser" => {
                                cur_ser = Some(ParsedSeries::default());
                            }
                            _ => {}
                        }
                    }
                    _ if cur_ser.is_some() => {
                        let ser = cur_ser.as_mut().expect("checked");
                        match tag {
                            "dPt" => {
                                in_dpt = true;
                                cur_dpt = None;
                            }
                            "idx" if in_dpt => cur_dpt = get_attr_u32(&e, "val"),
                            "idx" if cur_tl.is_none() && cur_dlbls.is_none() && !in_dpt => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    ser.idx = v;
                                }
                            }
                            "order" if cur_tl.is_none() && cur_dlbls.is_none() && !in_dpt => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    ser.order = v;
                                }
                            }
                            "tx" => {
                                if cur_point_dlbl.is_some() {
                                    in_dlbl_tx = true;
                                } else {
                                    in_tx = true;
                                    series_slot = SeriesSlot::Tx;
                                }
                            }
                            "cat" | "xVal" => {
                                series_slot = SeriesSlot::Cat;
                            }
                            "val" | "yVal" if cur_errbars.is_none() => {
                                series_slot = SeriesSlot::Val;
                            }
                            "bubbleSize" if cur_errbars.is_none() => {
                                series_slot = SeriesSlot::BubbleSize;
                            }
                            "bubble3D" => {
                                let flag = get_attr_bool(&e, "val").unwrap_or(true);
                                if let Some(ref mut plot) = cur_plot {
                                    if flag {
                                        plot.bubble_3d = Some(true);
                                    } else {
                                        plot.bubble_3d.get_or_insert(false);
                                    }
                                }
                            }
                            "errBars" => {
                                cur_errbars = Some(ChartErrorBars::default());
                            }
                            "errBarType" | "errValType" | "noEndCap" | "val"
                                if cur_errbars.is_some() =>
                            {
                                if let Some(ref mut eb) = cur_errbars {
                                    apply_errbar_tag(eb, tag, &e);
                                }
                            }
                            "f" => {
                                text_buf.clear();
                                text_target = match series_slot {
                                    SeriesSlot::Tx => TextTarget::SeriesTxFormula,
                                    SeriesSlot::Cat => TextTarget::SeriesCatFormula,
                                    SeriesSlot::Val => TextTarget::SeriesValFormula,
                                    SeriesSlot::BubbleSize => TextTarget::SeriesBubbleFormula,
                                    SeriesSlot::None => TextTarget::None,
                                };
                            }
                            "ptCount"
                                if matches!(
                                    series_slot,
                                    SeriesSlot::Cat | SeriesSlot::Val | SeriesSlot::BubbleSize
                                ) =>
                            {
                                if let Some(cnt) = get_attr_u32(&e, "val") {
                                    let n = (cnt as usize).min(100_000);
                                    if series_slot == SeriesSlot::Cat
                                        && ser.cached_categories.len() < n
                                    {
                                        ser.cached_categories.resize(n, String::new());
                                    } else if series_slot == SeriesSlot::Val
                                        && ser.cached_values.len() < n
                                    {
                                        ser.cached_values.resize(n, None);
                                    } else if series_slot == SeriesSlot::BubbleSize
                                        && ser.cached_bubble_sizes.len() < n
                                    {
                                        ser.cached_bubble_sizes.resize(n, None);
                                    }
                                }
                            }
                            "pt" if matches!(
                                series_slot,
                                SeriesSlot::Cat | SeriesSlot::Val | SeriesSlot::BubbleSize
                            ) =>
                            {
                                cache_pt_idx = get_attr_u32(&e, "idx").map(|v| v as usize);
                            }
                            "v" => {
                                text_buf.clear();
                                match series_slot {
                                    SeriesSlot::Tx => text_target = TextTarget::SeriesTxVal,
                                    SeriesSlot::Cat | SeriesSlot::Val | SeriesSlot::BubbleSize => {
                                        text_target = TextTarget::CachePtVal(series_slot);
                                    }
                                    SeriesSlot::None => {}
                                }
                            }
                            "trendline" => {
                                cur_tl = Some(ChartTrendline::default());
                            }
                            "name" if cur_tl.is_some() => {
                                text_buf.clear();
                                text_target = TextTarget::TrendlineName;
                            }
                            "trendlineType" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr(&e, "val"))
                                {
                                    tl.trend_type = ChartTrendlineType::from_ooxml(&v);
                                }
                            }
                            "order" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_u32(&e, "val"))
                                {
                                    tl.order = v.clamp(2, 6) as u8;
                                }
                            }
                            "period" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_u32(&e, "val"))
                                {
                                    tl.period = v.max(2);
                                }
                            }
                            "forward" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_f64(&e, "val"))
                                {
                                    tl.forward = v.max(0.0);
                                }
                            }
                            "backward" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_f64(&e, "val"))
                                {
                                    tl.backward = v.max(0.0);
                                }
                            }
                            "intercept" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_f64(&e, "val"))
                                {
                                    tl.intercept = Some(v);
                                }
                            }
                            "dispRSqr" if cur_tl.is_some() => {
                                if let Some(ref mut tl) = cur_tl {
                                    tl.display_r_squared = get_attr_bool(&e, "val").unwrap_or(true);
                                }
                            }
                            "dispEq" if cur_tl.is_some() => {
                                if let Some(ref mut tl) = cur_tl {
                                    tl.display_equation = get_attr_bool(&e, "val").unwrap_or(true);
                                }
                            }
                            "trendlineLbl" if cur_tl.is_some() => {
                                in_trendline_lbl = true;
                            }
                            "numFmt" if in_trendline_lbl && cur_tl.is_some() => {
                                if let Some(ref mut tl) = cur_tl {
                                    tl.label_num_format = get_attr(&e, "formatCode");
                                }
                            }
                            "dLbls" => {
                                cur_dlbls = Some(ChartDataLabels::default());
                            }
                            "dLbl" if cur_dlbls.is_some() => {
                                cur_point_dlbl =
                                    Some(crate::grid::chart::ChartPointDataLabel::default());
                            }
                            "idx" if cur_point_dlbl.is_some() => {
                                if let (Some(ref mut pdl), Some(v)) =
                                    (&mut cur_point_dlbl, get_attr_u32(&e, "val"))
                                {
                                    pdl.idx = v;
                                }
                            }
                            "rich" if in_dlbl_tx && cur_point_dlbl.is_some() => {
                                in_rich = true;
                                rich_buf.clear();
                                rich_paras = 0;
                            }
                            "p" if in_rich && in_dlbl_tx => {
                                if rich_paras > 0 {
                                    rich_buf.push('\n');
                                }
                                rich_paras += 1;
                            }
                            "t" if in_rich && in_dlbl_tx => {
                                text_buf.clear();
                                text_target = TextTarget::PointDataLabelRich;
                            }
                            "showVal" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_value =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showCatName" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_category =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showSerName" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_series_name =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showPercent" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_percent =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showLegendKey" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_legend_key =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "dLblPos" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.position = get_attr(&e, "val");
                                }
                            }
                            "showVal" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_value = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showCatName" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_category = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showSerName" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_series_name = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showPercent" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_percent = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showLegendKey" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_legend_key = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "dLblPos" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.position = get_attr(&e, "val");
                                }
                            }
                            "separator" if cur_dlbls.is_some() => {
                                text_buf.clear();
                                text_target = TextTarget::DataLabelSeparator;
                            }
                            "showLeaderLines" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_leader_lines = get_attr_bool(&e, "val").unwrap_or(true);
                                }
                            }
                            "leaderLines" if cur_dlbls.is_some() => {
                                in_leader_lines = true;
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_leader_lines = true;
                                }
                            }
                            "marker" if cur_tl.is_none() && !in_dpt => {
                                in_marker = true;
                            }
                            "symbol" if in_marker && !in_dpt => {
                                ser.marker_style = get_attr(&e, "val");
                            }
                            "size" if in_marker && !in_dpt => {
                                ser.marker_size =
                                    get_attr_u32(&e, "val").map(|v| v.clamp(2, 72) as u8);
                            }
                            "smooth" if cur_tl.is_none() && !in_dpt => {
                                ser.smooth = Some(get_attr_bool(&e, "val").unwrap_or(true));
                            }
                            "explosion" if !in_dpt => {
                                ser.explosion_pct = get_attr_u32(&e, "val");
                            }
                            "spPr" if cur_dlbls.is_none() || in_leader_lines => {
                                in_sp_pr = true;
                            }
                            "ln" if in_sp_pr => {
                                in_ln = true;
                            }
                            "noFill" if in_ln && cur_tl.is_none() && !in_dpt => {
                                ser.no_line = true;
                            }
                            "solidFill" if in_sp_pr => {
                                in_solid_fill = true;
                                color_owner = if in_leader_lines {
                                    ColorOwner::LeaderLines
                                } else if cur_tl.is_some() {
                                    ColorOwner::TrendlineLine
                                } else if in_dpt && in_ln {
                                    ColorOwner::None
                                } else if in_dpt {
                                    ColorOwner::PointFill
                                } else if in_ln {
                                    ColorOwner::SeriesLine
                                } else {
                                    ColorOwner::SeriesFill
                                };
                            }
                            "srgbClr" | "schemeClr" if in_solid_fill => {
                                if let Some(rgb) = parse_color_from_attrs(&e, tag, theme) {
                                    match color_owner {
                                        ColorOwner::SeriesFill | ColorOwner::SeriesLine => {
                                            if ser.color_rgb.is_none() {
                                                ser.color_rgb = Some(rgb);
                                            }
                                        }
                                        ColorOwner::PointFill => {
                                            if let Some(idx) = cur_dpt {
                                                ser.point_colors.insert(idx, rgb);
                                            }
                                        }
                                        ColorOwner::TrendlineLine => {
                                            if let Some(ref mut tl) = cur_tl {
                                                tl.color_rgb = Some(rgb);
                                            }
                                        }
                                        ColorOwner::LeaderLines => {
                                            if let Some(ref mut dl) = cur_dlbls {
                                                dl.leader_lines_color_rgb = Some(rgb);
                                            }
                                        }
                                        ColorOwner::UpBarsFill
                                        | ColorOwner::DownBarsFill
                                        | ColorOwner::None => {}
                                    }
                                }
                            }
                            _ => {}
                        }
                    }
                    _ if cur_axis.is_some() => {
                        let ax = cur_axis.as_mut().expect("checked");
                        match tag {
                            "axId" => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    ax.id = v;
                                }
                            }
                            "scaling" => in_scaling = true,
                            "orientation" if in_scaling => {
                                ax.reversed = get_attr(&e, "val").as_deref() == Some("maxMin");
                            }
                            "min" if in_scaling => ax.min = get_attr_f64(&e, "val"),
                            "max" if in_scaling => ax.max = get_attr_f64(&e, "val"),
                            "logBase" if in_scaling => ax.log_base = get_attr_f64(&e, "val"),
                            "delete" => {
                                ax.visible = !get_attr_bool(&e, "val").unwrap_or(false);
                            }
                            "axPos" => ax.ax_pos = get_attr(&e, "val"),
                            "majorGridlines" => ax.major_gridlines = true,
                            "minorGridlines" => ax.minor_gridlines = true,
                            "numFmt" => ax.num_format = get_attr(&e, "formatCode"),
                            "majorTickMark" => {
                                if let Some(v) = get_attr(&e, "val") {
                                    ax.major_tick_mark = ChartTickMark::from_ooxml(&v);
                                }
                            }
                            "minorTickMark" => {
                                if let Some(v) = get_attr(&e, "val") {
                                    ax.minor_tick_mark = ChartTickMark::from_ooxml(&v);
                                }
                            }
                            "tickLblPos" => {
                                if let Some(v) = get_attr(&e, "val") {
                                    ax.tick_label_pos = ChartTickLabelPos::from_ooxml(&v);
                                }
                            }
                            "crossAx" => ax.cross_ax = get_attr_u32(&e, "val"),
                            "crosses" => ax.crosses = get_attr(&e, "val"),
                            "crossesAt" => ax.crosses_at = get_attr_f64(&e, "val"),
                            "majorUnit" => ax.major_unit = get_attr_f64(&e, "val"),
                            "minorUnit" => ax.minor_unit = get_attr_f64(&e, "val"),
                            "dispUnits" => in_disp_units = true,
                            "builtInUnit" if in_disp_units => {
                                ax.display_units = get_attr(&e, "val").and_then(|s| {
                                    normalize_display_units(&s).map(str::to_string).or(Some(s))
                                });
                            }
                            "custUnit" if in_disp_units => {
                                ax.custom_display_unit =
                                    get_attr_f64(&e, "val").filter(|v| *v > 0.0);
                            }
                            "dispUnitsLbl" if in_disp_units => {
                                ax.show_display_units_label = true;
                            }
                            "tickLblSkip" => {
                                ax.tick_label_skip = get_attr_u32(&e, "val").filter(|v| *v >= 1);
                            }
                            "tickMarkSkip" => {
                                ax.tick_mark_skip = get_attr_u32(&e, "val").filter(|v| *v >= 1);
                            }
                            "lblOffset" => {
                                ax.label_offset_pct =
                                    get_attr_u32(&e, "val").map(|v| v.min(1000) as u16);
                            }
                            "noMultiLvlLbl" => {
                                ax.no_multi_level_lbl =
                                    Some(get_attr_bool(&e, "val").unwrap_or(true));
                            }
                            "tx" if in_axis_title => in_tx = true,
                            "rich" if in_axis_title && in_tx => {
                                in_rich = true;
                                rich_buf.clear();
                                rich_paras = 0;
                            }
                            "p" if in_rich => {
                                if rich_paras > 0 {
                                    rich_buf.push('\n');
                                }
                                rich_paras += 1;
                            }
                            "t" if in_rich => {
                                text_buf.clear();
                                text_target = TextTarget::AxisTitleRich;
                            }
                            _ => {}
                        }
                    }
                    _ if in_chart_title => match tag {
                        "tx" => in_tx = true,
                        "rich" if in_tx => {
                            in_rich = true;
                            rich_buf.clear();
                            rich_paras = 0;
                        }
                        "p" if in_rich => {
                            if rich_paras > 0 {
                                rich_buf.push('\n');
                            }
                            rich_paras += 1;
                        }
                        "t" if in_rich => {
                            text_buf.clear();
                            text_target = TextTarget::ChartTitleRich;
                        }
                        "f" if in_tx => {
                            text_buf.clear();
                            text_target = TextTarget::ChartTitleFormula;
                        }
                        "v" if in_tx && !in_rich => {
                            text_buf.clear();
                            text_target = TextTarget::ChartTitleVal;
                        }
                        _ => {}
                    },
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                match tag {
                    "style" if !in_chart => {
                        style_id = get_attr_u32(&e, "val");
                    }
                    "chartMeta" if in_hms_ext => {
                        apply_hms_chart_meta_attrs(
                            &e,
                            &mut hms_chart_type,
                            &mut hms_row_col,
                            &mut hms_source_range,
                            &mut parsed_pivot_source,
                            &mut hms_waterfall_indices,
                        );
                    }
                    "waterfallSeries" if in_hms_ext => {
                        if let Some(sidx) = get_attr_u32(&e, "idx") {
                            let totals: Vec<usize> = get_attr(&e, "totals")
                                .unwrap_or_default()
                                .split(',')
                                .filter_map(|p| p.trim().parse::<usize>().ok())
                                .collect();
                            hms_waterfall_indices.insert(sidx as usize);
                            hms_waterfall_totals.insert(sidx as usize, totals);
                        }
                    }
                    "legendPos" if in_legend => {
                        if let Some(v) = get_attr(&e, "val") {
                            legend_pos = ChartLegendPos::from_ooxml(&v);
                        }
                    }
                    "autoTitleDeleted" if in_chart && !in_plot_area => {
                        auto_title_deleted = get_attr_bool(&e, "val").unwrap_or(false);
                    }
                    "plotVisOnly" if in_chart => {
                        plot_visible_only = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "dispBlanksAs" if in_chart => {
                        if let Some(v) = get_attr(&e, "val") {
                            display_blanks_as = ChartDisplayBlanksAs::from_ooxml(&v);
                        }
                    }
                    "showDLblsOverMax" if in_chart => {
                        show_dlbls_over_max = Some(get_attr_bool(&e, "val").unwrap_or(false));
                    }
                    "layoutTarget" | "xMode" | "yMode" | "x" | "y" | "w" | "h"
                        if cur_manual_layout.is_some() =>
                    {
                        if let Some(ref mut ml) = cur_manual_layout {
                            apply_manual_layout_tag(ml, tag, &e);
                        }
                    }
                    "br" if in_rich => {
                        rich_buf.push('\n');
                    }
                    "dTable" if in_plot_area && cur_plot.is_none() && cur_axis.is_none() => {
                        show_data_table = true;
                    }
                    "showKeys" if in_dtable => {
                        data_table_show_keys = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showHorzBorder" if in_dtable => {
                        data_table_show_horz_border = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showVertBorder" if in_dtable => {
                        data_table_show_vert_border = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    "showOutline" if in_dtable => {
                        data_table_show_outline = get_attr_bool(&e, "val").unwrap_or(true);
                    }
                    _ if cur_plot.is_some() && cur_ser.is_none() => {
                        let plot = cur_plot.as_mut().expect("checked");
                        match tag {
                            "barDir" => plot.bar_dir = get_attr(&e, "val"),
                            "grouping" => plot.grouping = get_attr(&e, "val"),
                            "scatterStyle" => plot.scatter_style = get_attr(&e, "val"),
                            "radarStyle" => plot.radar_style = get_attr(&e, "val"),
                            "varyColors" => plot.vary_colors = get_attr_bool(&e, "val"),
                            "marker" => {
                                plot.plot_marker = Some(get_attr_bool(&e, "val").unwrap_or(true))
                            }
                            "smooth" => plot.plot_smooth = get_attr_bool(&e, "val"),
                            "gapWidth" => {
                                if in_up_down_bars {
                                    plot.up_down_bars_gap_width =
                                        get_attr_u32(&e, "val").map(|v| v.min(500) as u16);
                                } else {
                                    plot.gap_width_pct =
                                        get_attr_u32(&e, "val").map(|v| v.min(500) as u16);
                                }
                            }
                            "gapDepth" => {
                                plot.gap_depth_pct =
                                    get_attr_u32(&e, "val").map(|v| v.min(500) as u16);
                            }
                            "shape" => {
                                plot.bar_shape = get_attr(&e, "val")
                                    .and_then(|s| normalize_bar_shape(&s).map(str::to_string));
                            }
                            "bubbleScale" => {
                                plot.bubble_scale_pct =
                                    get_attr_u32(&e, "val").map(|v| v.min(300) as u16);
                            }
                            "sizeRepresents" => {
                                plot.bubble_size_represents = get_attr(&e, "val").and_then(|s| {
                                    normalize_bubble_size_represents(&s).map(str::to_string)
                                });
                            }
                            "showNegBubbles" => {
                                plot.show_neg_bubbles =
                                    Some(get_attr_bool(&e, "val").unwrap_or(true));
                            }
                            "overlap" => {
                                plot.overlap_pct =
                                    get_attr(&e, "val").and_then(|s| s.trim().parse::<i16>().ok());
                            }
                            "holeSize" => {
                                plot.hole_size_pct =
                                    get_attr_u32(&e, "val").map(|v| v.clamp(10, 90) as u8);
                            }
                            "ofPieType" => plot.of_pie_type = get_attr(&e, "val"),
                            "splitType" => plot.split_type = get_attr(&e, "val"),
                            "splitPos" => {
                                plot.split_pos =
                                    get_attr(&e, "val").and_then(|s| s.trim().parse::<f64>().ok());
                            }
                            "secondPieSize" => {
                                plot.second_pie_size =
                                    get_attr_u32(&e, "val").map(|v| v.clamp(5, 200) as u16);
                            }
                            "secondPiePt" if in_cust_split => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    plot.custom_split_pts.push(v);
                                }
                            }
                            "bubble3D" => {
                                plot.bubble_3d = Some(get_attr_bool(&e, "val").unwrap_or(true))
                            }
                            "upDownBars" => plot.has_up_down_bars = true,
                            "srgbClr" | "schemeClr"
                                if in_solid_fill && (in_up_bars || in_down_bars) =>
                            {
                                if let Some(rgb) = parse_color_from_attrs(&e, tag, theme) {
                                    match color_owner {
                                        ColorOwner::UpBarsFill => plot.up_bars_fill_rgb = Some(rgb),
                                        ColorOwner::DownBarsFill => {
                                            plot.down_bars_fill_rgb = Some(rgb)
                                        }
                                        _ => {}
                                    }
                                }
                            }
                            "dropLines" => plot.has_drop_lines = true,
                            "wireframe" => {
                                plot.wireframe = Some(get_attr_bool(&e, "val").unwrap_or(true))
                            }
                            "axId" => {
                                if let Some(id) = get_attr_u32(&e, "val") {
                                    plot.ax_ids.push(id);
                                }
                            }
                            _ => {}
                        }
                    }
                    _ if cur_ser.is_some() => {
                        let ser = cur_ser.as_mut().expect("checked");
                        match tag {
                            "idx" if in_dpt => cur_dpt = get_attr_u32(&e, "val"),
                            "bubble3D" => {
                                let flag = get_attr_bool(&e, "val").unwrap_or(true);
                                if let Some(ref mut plot) = cur_plot {
                                    if flag {
                                        plot.bubble_3d = Some(true);
                                    } else {
                                        plot.bubble_3d.get_or_insert(false);
                                    }
                                }
                            }
                            "errBarType" | "errValType" | "noEndCap" | "val"
                                if cur_errbars.is_some() =>
                            {
                                if let Some(ref mut eb) = cur_errbars {
                                    apply_errbar_tag(eb, tag, &e);
                                }
                            }
                            "idx" if cur_tl.is_none() && cur_dlbls.is_none() && !in_dpt => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    ser.idx = v;
                                }
                            }
                            "order" if cur_tl.is_none() && cur_dlbls.is_none() && !in_dpt => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    ser.order = v;
                                }
                            }
                            "ptCount"
                                if matches!(
                                    series_slot,
                                    SeriesSlot::Cat | SeriesSlot::Val | SeriesSlot::BubbleSize
                                ) =>
                            {
                                if let Some(cnt) = get_attr_u32(&e, "val") {
                                    let n = (cnt as usize).min(100_000);
                                    if series_slot == SeriesSlot::Cat
                                        && ser.cached_categories.len() < n
                                    {
                                        ser.cached_categories.resize(n, String::new());
                                    } else if series_slot == SeriesSlot::Val
                                        && ser.cached_values.len() < n
                                    {
                                        ser.cached_values.resize(n, None);
                                    } else if series_slot == SeriesSlot::BubbleSize
                                        && ser.cached_bubble_sizes.len() < n
                                    {
                                        ser.cached_bubble_sizes.resize(n, None);
                                    }
                                }
                            }
                            "trendlineType" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr(&e, "val"))
                                {
                                    tl.trend_type = ChartTrendlineType::from_ooxml(&v);
                                }
                            }
                            "order" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_u32(&e, "val"))
                                {
                                    tl.order = v.clamp(2, 6) as u8;
                                }
                            }
                            "period" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_u32(&e, "val"))
                                {
                                    tl.period = v.max(2);
                                }
                            }
                            "forward" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_f64(&e, "val"))
                                {
                                    tl.forward = v.max(0.0);
                                }
                            }
                            "backward" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_f64(&e, "val"))
                                {
                                    tl.backward = v.max(0.0);
                                }
                            }
                            "intercept" if cur_tl.is_some() => {
                                if let (Some(ref mut tl), Some(v)) =
                                    (&mut cur_tl, get_attr_f64(&e, "val"))
                                {
                                    tl.intercept = Some(v);
                                }
                            }
                            "dispRSqr" if cur_tl.is_some() => {
                                if let Some(ref mut tl) = cur_tl {
                                    tl.display_r_squared = get_attr_bool(&e, "val").unwrap_or(true);
                                }
                            }
                            "dispEq" if cur_tl.is_some() => {
                                if let Some(ref mut tl) = cur_tl {
                                    tl.display_equation = get_attr_bool(&e, "val").unwrap_or(true);
                                }
                            }
                            "numFmt" if in_trendline_lbl && cur_tl.is_some() => {
                                if let Some(ref mut tl) = cur_tl {
                                    tl.label_num_format = get_attr(&e, "formatCode");
                                }
                            }
                            "idx" if cur_point_dlbl.is_some() => {
                                if let (Some(ref mut pdl), Some(v)) =
                                    (&mut cur_point_dlbl, get_attr_u32(&e, "val"))
                                {
                                    pdl.idx = v;
                                }
                            }
                            "showVal" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_value =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showCatName" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_category =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showSerName" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_series_name =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showPercent" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_percent =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "showLegendKey" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.show_legend_key =
                                        Some(get_attr_bool(&e, "val").unwrap_or(false));
                                }
                            }
                            "dLblPos" if cur_point_dlbl.is_some() => {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.position = get_attr(&e, "val");
                                }
                            }
                            "showVal" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_value = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showCatName" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_category = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showSerName" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_series_name = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showPercent" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_percent = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "showLegendKey" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_legend_key = get_attr_bool(&e, "val").unwrap_or(false);
                                }
                            }
                            "dLblPos" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.position = get_attr(&e, "val");
                                }
                            }
                            "showLeaderLines" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_leader_lines = get_attr_bool(&e, "val").unwrap_or(true);
                                }
                            }
                            "leaderLines" if cur_dlbls.is_some() => {
                                if let Some(ref mut dl) = cur_dlbls {
                                    dl.show_leader_lines = true;
                                }
                            }
                            "symbol" if in_marker && !in_dpt => {
                                ser.marker_style = get_attr(&e, "val");
                            }
                            "size" if in_marker && !in_dpt => {
                                ser.marker_size =
                                    get_attr_u32(&e, "val").map(|v| v.clamp(2, 72) as u8);
                            }
                            "smooth" if cur_tl.is_none() && !in_dpt => {
                                ser.smooth = Some(get_attr_bool(&e, "val").unwrap_or(true));
                            }
                            "explosion" if !in_dpt => {
                                ser.explosion_pct = get_attr_u32(&e, "val");
                            }
                            "noFill" if in_ln && cur_tl.is_none() && !in_dpt => {
                                ser.no_line = true;
                            }
                            "srgbClr" | "schemeClr" if in_solid_fill => {
                                if let Some(rgb) = parse_color_from_attrs(&e, tag, theme) {
                                    match color_owner {
                                        ColorOwner::SeriesFill | ColorOwner::SeriesLine => {
                                            if ser.color_rgb.is_none() {
                                                ser.color_rgb = Some(rgb);
                                            }
                                        }
                                        ColorOwner::PointFill => {
                                            if let Some(idx) = cur_dpt {
                                                ser.point_colors.insert(idx, rgb);
                                            }
                                        }
                                        ColorOwner::TrendlineLine => {
                                            if let Some(ref mut tl) = cur_tl {
                                                tl.color_rgb = Some(rgb);
                                            }
                                        }
                                        ColorOwner::LeaderLines => {
                                            if let Some(ref mut dl) = cur_dlbls {
                                                dl.leader_lines_color_rgb = Some(rgb);
                                            }
                                        }
                                        ColorOwner::UpBarsFill
                                        | ColorOwner::DownBarsFill
                                        | ColorOwner::None => {}
                                    }
                                }
                            }
                            _ => {}
                        }
                    }
                    _ if cur_axis.is_some() => {
                        let ax = cur_axis.as_mut().expect("checked");
                        match tag {
                            "axId" => {
                                if let Some(v) = get_attr_u32(&e, "val") {
                                    ax.id = v;
                                }
                            }
                            "orientation" if in_scaling => {
                                ax.reversed = get_attr(&e, "val").as_deref() == Some("maxMin");
                            }
                            "min" if in_scaling => ax.min = get_attr_f64(&e, "val"),
                            "max" if in_scaling => ax.max = get_attr_f64(&e, "val"),
                            "logBase" if in_scaling => ax.log_base = get_attr_f64(&e, "val"),
                            "delete" => {
                                ax.visible = !get_attr_bool(&e, "val").unwrap_or(false);
                            }
                            "axPos" => ax.ax_pos = get_attr(&e, "val"),
                            "majorGridlines" => ax.major_gridlines = true,
                            "minorGridlines" => ax.minor_gridlines = true,
                            "numFmt" => ax.num_format = get_attr(&e, "formatCode"),
                            "majorTickMark" => {
                                if let Some(v) = get_attr(&e, "val") {
                                    ax.major_tick_mark = ChartTickMark::from_ooxml(&v);
                                }
                            }
                            "minorTickMark" => {
                                if let Some(v) = get_attr(&e, "val") {
                                    ax.minor_tick_mark = ChartTickMark::from_ooxml(&v);
                                }
                            }
                            "tickLblPos" => {
                                if let Some(v) = get_attr(&e, "val") {
                                    ax.tick_label_pos = ChartTickLabelPos::from_ooxml(&v);
                                }
                            }
                            "crossAx" => ax.cross_ax = get_attr_u32(&e, "val"),
                            "crosses" => ax.crosses = get_attr(&e, "val"),
                            "crossesAt" => ax.crosses_at = get_attr_f64(&e, "val"),
                            "majorUnit" => ax.major_unit = get_attr_f64(&e, "val"),
                            "minorUnit" => ax.minor_unit = get_attr_f64(&e, "val"),
                            "builtInUnit" if in_disp_units => {
                                ax.display_units = get_attr(&e, "val").and_then(|s| {
                                    normalize_display_units(&s).map(str::to_string).or(Some(s))
                                });
                            }
                            "custUnit" if in_disp_units => {
                                ax.custom_display_unit =
                                    get_attr_f64(&e, "val").filter(|v| *v > 0.0);
                            }
                            "dispUnitsLbl" if in_disp_units => {
                                ax.show_display_units_label = true;
                            }
                            "tickLblSkip" => {
                                ax.tick_label_skip = get_attr_u32(&e, "val").filter(|v| *v >= 1);
                            }
                            "tickMarkSkip" => {
                                ax.tick_mark_skip = get_attr_u32(&e, "val").filter(|v| *v >= 1);
                            }
                            "lblOffset" => {
                                ax.label_offset_pct =
                                    get_attr_u32(&e, "val").map(|v| v.min(1000) as u16);
                            }
                            "noMultiLvlLbl" => {
                                ax.no_multi_level_lbl =
                                    Some(get_attr_bool(&e, "val").unwrap_or(true));
                            }
                            _ => {}
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                match tag {
                    "ext" if in_ext => {
                        in_ext = false;
                        in_hms_ext = false;
                    }
                    "chart" => in_chart = false,
                    "plotArea" => in_plot_area = false,
                    "legend" => in_legend = false,
                    "title" if in_axis_title => in_axis_title = false,
                    "title" if in_chart_title => in_chart_title = false,
                    "tx" => {
                        in_tx = false;
                        in_dlbl_tx = false;
                        if series_slot == SeriesSlot::Tx {
                            series_slot = SeriesSlot::None;
                        }
                    }
                    "rich" => {
                        if in_rich {
                            in_rich = false;
                            if in_dlbl_tx {
                                if let Some(ref mut pdl) = cur_point_dlbl {
                                    pdl.text = Some(rich_buf.clone());
                                }
                            } else if in_axis_title {
                                if let Some(ref mut ax) = cur_axis {
                                    ax.title = Some(rich_buf.clone());
                                }
                            } else if in_chart_title {
                                chart_title = Some(rich_buf.clone());
                            }
                            rich_buf.clear();
                        }
                    }
                    "t" if text_target == TextTarget::PointDataLabelRich => {
                        rich_buf.push_str(&unescape_ooxml_text(&text_buf));
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "t" if text_target == TextTarget::ChartTitleRich => {
                        rich_buf.push_str(&unescape_ooxml_text(&text_buf));
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "t" if text_target == TextTarget::AxisTitleRich => {
                        rich_buf.push_str(&unescape_ooxml_text(&text_buf));
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "f" => {
                        let decoded = unescape_ooxml_text(text_buf.trim());
                        match text_target {
                            TextTarget::ChartTitleFormula => chart_title_formula = Some(decoded),
                            TextTarget::SeriesTxFormula => {
                                if let Some(ref mut ser) = cur_ser {
                                    ser.name_formula = Some(decoded);
                                }
                            }
                            TextTarget::SeriesCatFormula => {
                                if let Some(ref mut ser) = cur_ser {
                                    ser.categories_formula = Some(decoded);
                                }
                            }
                            TextTarget::SeriesValFormula => {
                                if let Some(ref mut ser) = cur_ser {
                                    ser.values_formula = decoded;
                                }
                            }
                            TextTarget::SeriesBubbleFormula => {
                                if let Some(ref mut ser) = cur_ser {
                                    ser.bubble_sizes_formula = Some(decoded);
                                }
                            }
                            _ => {}
                        }
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "name" if text_target == TextTarget::TrendlineName => {
                        let decoded = unescape_ooxml_text(text_buf.trim());
                        if let Some(ref mut tl) = cur_tl {
                            if !decoded.is_empty() {
                                tl.name = Some(decoded);
                            }
                        }
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "separator" if text_target == TextTarget::DataLabelSeparator => {
                        let decoded = unescape_ooxml_text(&text_buf);
                        if let Some(ref mut dl) = cur_dlbls {
                            dl.separator = Some(decoded);
                        }
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "name" if in_pivot_source && text_target == TextTarget::PivotSourceName => {
                        ps_name_buf = unescape_ooxml_text(text_buf.trim());
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "pivotSource" if in_pivot_source => {
                        in_pivot_source = false;
                        if !ps_name_buf.is_empty() && parsed_pivot_source.is_none() {
                            let bare = ps_name_buf
                                .trim()
                                .rsplit('!')
                                .next()
                                .unwrap_or(ps_name_buf.trim())
                                .trim()
                                .to_string();
                            parsed_pivot_source = Some(PivotChartSource {
                                pivot_table_id: 0,
                                pivot_name: bare,
                                fmt_id: ps_fmt_id,
                            });
                        }
                    }
                    "v" => {
                        let decoded = unescape_ooxml_text(&text_buf);
                        match text_target {
                            TextTarget::ChartTitleVal => {
                                if chart_title.is_none() {
                                    chart_title = Some(decoded);
                                }
                            }
                            TextTarget::SeriesTxVal => {
                                if let Some(ref mut ser) = cur_ser {
                                    if ser.name.is_none() {
                                        ser.name = Some(decoded);
                                    }
                                }
                            }
                            TextTarget::CachePtVal(slot) => {
                                if let Some(ref mut ser) = cur_ser {
                                    let idx = cache_pt_idx.unwrap_or(match slot {
                                        SeriesSlot::Cat => ser.cached_categories.len(),
                                        SeriesSlot::Val => ser.cached_values.len(),
                                        SeriesSlot::BubbleSize => ser.cached_bubble_sizes.len(),
                                        _ => 0,
                                    });
                                    if slot == SeriesSlot::Cat {
                                        if idx >= ser.cached_categories.len() {
                                            ser.cached_categories.resize(idx + 1, String::new());
                                        }
                                        ser.cached_categories[idx] = decoded;
                                    } else if slot == SeriesSlot::Val {
                                        if idx >= ser.cached_values.len() {
                                            ser.cached_values.resize(idx + 1, None);
                                        }
                                        ser.cached_values[idx] = decoded
                                            .trim()
                                            .parse::<f64>()
                                            .ok()
                                            .filter(|v| v.is_finite());
                                    } else if slot == SeriesSlot::BubbleSize {
                                        if idx >= ser.cached_bubble_sizes.len() {
                                            ser.cached_bubble_sizes.resize(idx + 1, None);
                                        }
                                        ser.cached_bubble_sizes[idx] = decoded
                                            .trim()
                                            .parse::<f64>()
                                            .ok()
                                            .filter(|v| v.is_finite());
                                    }
                                }
                            }
                            _ => {}
                        }
                        text_buf.clear();
                        text_target = TextTarget::None;
                    }
                    "pt" => cache_pt_idx = None,
                    "cat" | "xVal" | "val" | "yVal" | "bubbleSize" if cur_errbars.is_none() => {
                        series_slot = SeriesSlot::None
                    }
                    "errBars" => {
                        if let (Some(ref mut ser), Some(eb)) = (&mut cur_ser, cur_errbars.take()) {
                            ser.error_bars = Some(eb);
                        }
                    }
                    "solidFill" => {
                        in_solid_fill = false;
                        color_owner = ColorOwner::None;
                    }
                    "ln" => in_ln = false,
                    "spPr" => in_sp_pr = false,
                    "marker" => in_marker = false,
                    "dPt" => in_dpt = false,
                    "scaling" => in_scaling = false,
                    "dispUnits" => in_disp_units = false,
                    "dTable" => in_dtable = false,
                    "leaderLines" => in_leader_lines = false,
                    "trendlineLbl" => in_trendline_lbl = false,
                    "upBars" => in_up_bars = false,
                    "downBars" => in_down_bars = false,
                    "upDownBars" => {
                        in_up_bars = false;
                        in_down_bars = false;
                        in_up_down_bars = false;
                    }
                    "custSplit" => {
                        in_cust_split = false;
                    }
                    "dLbl" => {
                        in_dlbl_tx = false;
                        if let (Some(ref mut dl), Some(pdl)) =
                            (&mut cur_dlbls, cur_point_dlbl.take())
                        {
                            dl.point_labels.push(pdl);
                        }
                    }
                    "manualLayout" => {
                        if let Some(ml) = cur_manual_layout.take() {
                            if !ml.is_empty() {
                                match layout_owner {
                                    LayoutOwner::PlotArea => plot_area_layout = Some(ml),
                                    LayoutOwner::Legend => legend_layout = Some(ml),
                                    LayoutOwner::None => {}
                                }
                            }
                        }
                    }
                    "layout" if layout_owner != LayoutOwner::None => {
                        layout_owner = LayoutOwner::None;
                    }
                    "trendline" => {
                        in_trendline_lbl = false;
                        if let (Some(ref mut ser), Some(tl)) = (&mut cur_ser, cur_tl.take()) {
                            ser.trendlines.push(tl);
                        }
                    }
                    "dLbls" => {
                        in_leader_lines = false;
                        if let (Some(ref mut ser), Some(dl)) = (&mut cur_ser, cur_dlbls.take()) {
                            ser.data_labels = Some(dl);
                        }
                    }
                    "ser" => {
                        in_dpt = false;
                        if let (Some(ref mut plot), Some(ser)) = (&mut cur_plot, cur_ser.take()) {
                            plot.series.push(ser);
                        }
                    }
                    _ if cur_plot.as_ref().is_some_and(|p| p.tag == tag) && cur_ser.is_none() => {
                        if let Some(plot) = cur_plot.take() {
                            plots.push(plot);
                        }
                    }
                    "catAx" | "valAx" | "dateAx" | "serAx" if cur_axis.is_some() => {
                        if let Some(ax) = cur_axis.take() {
                            axes.push(ax);
                        }
                    }
                    _ => {}
                }
            }
            ref other => {
                if text_target != TextTarget::None {
                    push_xml_text_or_ref(&mut text_buf, other)?;
                }
            }
        }
        Ok(())
    })?;

    if plots.is_empty() {
        return Ok(None);
    }

    // Identify primary vs secondary axis IDs
    let mut axis_by_id: HashMap<u32, &ParsedAxis> = HashMap::new();
    for ax in &axes {
        axis_by_id.insert(ax.id, ax);
    }

    let first_plot_ax: HashSet<u32> = plots[0].ax_ids.iter().copied().collect();
    let mut plot_types: Vec<(ChartType, ChartAxisGroup)> = Vec::with_capacity(plots.len());
    for (p_idx, plot) in plots.iter().enumerate() {
        let mut p_type = resolve_parsed_chart_type(plot);
        if plot.tag == "barChart" {
            let all_wf = !plot.series.is_empty()
                && plot
                    .series
                    .iter()
                    .all(|s| hms_waterfall_indices.contains(&(s.idx as usize)));
            let legacy_wf = hms_waterfall_indices.is_empty()
                && p_idx == 0
                && hms_chart_type == Some(ChartType::Waterfall);
            let empty_wf = plot.series.is_empty()
                && p_idx == 0
                && hms_chart_type == Some(ChartType::Waterfall);
            if all_wf || legacy_wf || empty_wf {
                p_type = ChartType::Waterfall;
            }
        }
        if p_idx == 0 {
            if let Some(ht) = hms_chart_type {
                if ht != ChartType::Waterfall
                    && (ht.is_statistical_or_hierarchy()
                        || ht.is_surface()
                        || ht.is_stock()
                        || ht.is_bubble())
                {
                    p_type = ht;
                }
            }
        }
        let is_sec = if p_idx == 0 {
            false
        } else if !plot.ax_ids.is_empty() && !first_plot_ax.is_empty() {
            plot.ax_ids.iter().any(|id| !first_plot_ax.contains(id))
        } else {
            !plot.ax_ids.is_empty()
                && plot.ax_ids.iter().any(|id| {
                    axis_by_id
                        .get(id)
                        .and_then(|a| a.ax_pos.as_deref())
                        .is_some_and(|pos| pos == "r" || pos == "t")
                })
        };
        let group = if is_sec {
            ChartAxisGroup::Secondary
        } else {
            ChartAxisGroup::Primary
        };
        plot_types.push((p_type, group));
    }

    let primary_type = plot_types[0].0;
    let has_mixed_series_wf = !hms_waterfall_indices.is_empty()
        && plots.iter().any(|pl| {
            pl.series.iter().any(|s| {
                let is_wf = hms_waterfall_indices.contains(&(s.idx as usize));
                (is_wf && primary_type != ChartType::Waterfall)
                    || (!is_wf && primary_type == ChartType::Waterfall)
            })
        });
    let is_combo = plot_types.len() > 1
        || plot_types
            .iter()
            .any(|&(t, g)| t != primary_type || g == ChartAxisGroup::Secondary)
        || has_mixed_series_wf;

    let mut chart = ChartSpec::new(sheet_name, primary_type);
    chart.id = chart_id;
    chart.style_id = style_id;
    chart.title = if auto_title_deleted && chart_title.as_deref().is_none_or(str::is_empty) {
        None
    } else {
        chart_title
    };
    chart.title_formula = chart_title_formula;
    chart.show_legend = show_legend;
    chart.legend_pos = legend_pos;
    chart.plot_visible_only = plot_visible_only;
    chart.display_blanks_as = display_blanks_as;
    chart.show_dlbls_over_max = show_dlbls_over_max;
    chart.plot_area_layout = plot_area_layout;
    chart.legend_layout = legend_layout;
    if let Some(rc) = hms_row_col {
        chart.row_col = rc;
    }
    chart.source_range = hms_source_range;
    chart.pivot_source = parsed_pivot_source;
    chart.vary_colors = plots[0].vary_colors;
    chart.gap_width_pct = plots[0].gap_width_pct;
    chart.gap_depth_pct = plots[0].gap_depth_pct;
    chart.overlap_pct = plots[0].overlap_pct;
    if let Some(hs) = plots[0].hole_size_pct {
        chart.hole_size_pct = hs;
    }
    chart.of_pie_split_type = plots[0].split_type.clone();
    chart.of_pie_split_pos = plots[0].split_pos;
    chart.of_pie_second_size_pct = plots[0].second_pie_size;
    chart.of_pie_custom_split_pts = plots[0].custom_split_pts.clone();
    chart.drop_lines = plots.iter().any(|p| p.has_drop_lines);
    chart.bubble_scale_pct = plots[0].bubble_scale_pct;
    chart.bubble_size_represents = plots[0].bubble_size_represents.clone();
    chart.show_neg_bubbles = plots[0].show_neg_bubbles;
    chart.bar_shape = plots[0].bar_shape.clone();
    chart.up_down_bars = plots.iter().any(|p| p.has_up_down_bars);
    chart.up_down_bars_gap_width = plots.iter().find_map(|p| p.up_down_bars_gap_width);
    chart.up_bars_fill_rgb = plots.iter().find_map(|p| p.up_bars_fill_rgb);
    chart.down_bars_fill_rgb = plots.iter().find_map(|p| p.down_bars_fill_rgb);
    chart.show_data_table = show_data_table;
    if show_data_table {
        chart.data_table_show_keys = data_table_show_keys;
        chart.data_table_show_horz_border = data_table_show_horz_border;
        chart.data_table_show_vert_border = data_table_show_vert_border;
        chart.data_table_show_outline = data_table_show_outline;
    }

    // Build axis role/group map from referencing plot groups (ax_ids order & axPos orientation)
    #[derive(Clone, Copy)]
    struct AxisRefInfo {
        group: ChartAxisGroup,
        slot: usize,
        is_horiz: bool,
        is_scatter: bool,
        plot_has_non_val: bool,
    }
    let mut ax_refs: HashMap<u32, AxisRefInfo> = HashMap::new();
    for (plot, &(p_type, grp)) in plots.iter().zip(plot_types.iter()) {
        let is_horiz = p_type.is_horizontal_bar();
        let is_scatter = p_type.is_xy_numeric();
        let plot_has_non_val = plot.ax_ids.iter().any(|id| {
            axis_by_id
                .get(id)
                .is_some_and(|a| a.axis_type != ChartAxisType::Value)
        });
        for (slot, &ax_id) in plot.ax_ids.iter().enumerate() {
            let info = AxisRefInfo {
                group: grp,
                slot,
                is_horiz,
                is_scatter,
                plot_has_non_val,
            };
            match ax_refs.get(&ax_id) {
                Some(prev) if prev.group == ChartAxisGroup::Primary => {}
                _ => {
                    ax_refs.insert(ax_id, info);
                }
            }
        }
    }

    // Populate primary & secondary axes
    let single_plot_only = plots.len() == 1 && axes.len() <= 2;
    let mut primary_x_set = false;
    let mut primary_y_set = false;
    for ax in &axes {
        if ax.axis_type == ChartAxisType::Series {
            continue;
        }
        let ref_info = ax_refs.get(&ax.id).copied();
        let is_horiz = ref_info.map_or_else(|| primary_type.is_horizontal_bar(), |r| r.is_horiz);
        let is_y = if ax.axis_type != ChartAxisType::Value {
            false
        } else if let Some(info) = ref_info {
            if info.plot_has_non_val && !info.is_scatter {
                true
            } else {
                match ax.ax_pos.as_deref() {
                    Some("b" | "t") => is_horiz,
                    Some("l" | "r") => !is_horiz,
                    _ => info.slot == 1,
                }
            }
        } else {
            match ax.ax_pos.as_deref() {
                Some("b" | "t") => is_horiz,
                Some("l" | "r") => !is_horiz,
                _ => {
                    if primary_type.is_xy_numeric() {
                        primary_x_set
                    } else {
                        true
                    }
                }
            }
        };

        let group = if let Some(info) = ref_info {
            info.group
        } else if single_plot_only {
            ChartAxisGroup::Primary
        } else if matches!(ax.ax_pos.as_deref(), Some("r" | "t"))
            || (is_y && primary_y_set)
            || (!is_y && primary_x_set)
        {
            ChartAxisGroup::Secondary
        } else {
            ChartAxisGroup::Primary
        };

        match (group, is_y) {
            (ChartAxisGroup::Primary, false) => {
                if !primary_x_set {
                    chart.x_axis = parsed_axis_to_spec(ax, ChartAxisGroup::Primary);
                    primary_x_set = true;
                }
            }
            (ChartAxisGroup::Primary, true) => {
                if !primary_y_set {
                    chart.y_axis = parsed_axis_to_spec(ax, ChartAxisGroup::Primary);
                    primary_y_set = true;
                }
            }
            (ChartAxisGroup::Secondary, false) => {
                if chart.secondary_x_axis.is_none() {
                    chart.secondary_x_axis =
                        Some(parsed_axis_to_spec(ax, ChartAxisGroup::Secondary));
                }
            }
            (ChartAxisGroup::Secondary, true) => {
                if chart.secondary_y_axis.is_none() {
                    chart.secondary_y_axis =
                        Some(parsed_axis_to_spec(ax, ChartAxisGroup::Secondary));
                }
            }
        }
    }

    let mut ordered_series: Vec<(u32, u32, ChartSeries)> = Vec::new();
    for (plot_idx, plot) in plots.into_iter().enumerate() {
        let (p_type, p_group) = plot_types[plot_idx];
        for ser in plot.series {
            let eff_ser_type = if hms_waterfall_indices.contains(&(ser.idx as usize))
                && p_type != ChartType::Waterfall
            {
                ChartType::Waterfall
            } else {
                p_type
            };
            let wf_totals = hms_waterfall_totals
                .remove(&(ser.idx as usize))
                .unwrap_or_default();
            let cs = ChartSeries {
                name: ser.name,
                name_formula: ser.name_formula,
                categories_formula: ser.categories_formula,
                values_formula: ser.values_formula,
                bubble_sizes_formula: ser.bubble_sizes_formula,
                chart_type: is_combo.then_some(eff_ser_type),
                axis_group: p_group,
                color_rgb: ser.color_rgb,
                marker_style: ser.marker_style,
                marker_size: ser.marker_size,
                smooth: ser.smooth,
                explosion_pct: ser.explosion_pct,
                point_colors: ser.point_colors,
                waterfall_totals: wf_totals,
                data_labels: ser.data_labels,
                error_bars: ser.error_bars,
                trendlines: ser.trendlines,
                cached_categories: ser.cached_categories,
                cached_values: ser.cached_values,
                cached_bubble_sizes: ser.cached_bubble_sizes,
            };
            ordered_series.push((ser.order, ser.idx, cs));
        }
    }
    ordered_series.sort_by_key(|(ord, idx, _)| (*ord, *idx));
    chart.series = ordered_series.into_iter().map(|(_, _, s)| s).collect();

    Ok(Some(chart))
}

fn parse_chartex_layout_id(layout_id: &str) -> ChartType {
    match layout_id.trim().to_ascii_lowercase().as_str() {
        "treemap" | "regionmap" => ChartType::Treemap,
        "sunburst" => ChartType::Sunburst,
        "histogram" => ChartType::Histogram,
        "boxwhisker" => ChartType::BoxWhisker,
        "pareto" => ChartType::Pareto,
        "funnel" => ChartType::Funnel,
        "waterfall" => ChartType::Waterfall,
        _ => ChartType::ColumnClustered,
    }
}

fn parse_chartex_xml(
    bytes: &[u8],
    part_path: &str,
    sheet_name: &str,
    chart_id: u32,
) -> Result<Option<ChartSpec>, GridError> {
    let mut chart_type: Option<ChartType> = None;
    let mut title: Option<String> = None;
    let mut show_legend = false;
    let mut legend_pos = ChartLegendPos::Right;

    #[derive(Default)]
    struct ExSer {
        ct: Option<ChartType>,
        name: Option<String>,
        cat_formula: Option<String>,
        val_formula: String,
        cats: Vec<String>,
        vals: Vec<Option<f64>>,
    }

    let mut data_cats: HashMap<u32, Vec<String>> = HashMap::new();
    let mut data_vals: HashMap<u32, Vec<Option<f64>>> = HashMap::new();
    let mut data_cat_f: HashMap<u32, String> = HashMap::new();
    let mut data_val_f: HashMap<u32, String> = HashMap::new();
    let mut cur_data_id: Option<u32> = None;
    let mut in_num_dim = false;
    let mut in_str_dim = false;
    let mut cur_ser: Option<(Option<u32>, ExSer)> = None;
    let mut in_title = false;
    let mut in_tx = false;
    let mut capture_text = false;
    let mut text_kind = "";
    let mut text_buf = String::new();
    let mut ser_list: Vec<(Option<u32>, ExSer)> = Vec::new();

    for_each_xml_event(bytes, part_path, |ev| {
        match ev {
            Event::Start(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                match tag {
                    "title" if cur_ser.is_none() => in_title = true,
                    "tx" => in_tx = true,
                    "legend" => {
                        show_legend = true;
                        if let Some(p) = get_attr(&e, "pos") {
                            legend_pos = ChartLegendPos::from_ooxml(&p);
                        }
                    }
                    "data" => cur_data_id = get_attr_u32(&e, "id"),
                    "numDim" => in_num_dim = true,
                    "strDim" => in_str_dim = true,
                    "series" => {
                        let ct = get_attr(&e, "layoutId").map(|id| parse_chartex_layout_id(&id));
                        if chart_type.is_none() {
                            chart_type = ct;
                        }
                        let data_ref = get_attr_u32(&e, "dataId");
                        cur_ser = Some((
                            data_ref,
                            ExSer {
                                ct,
                                ..Default::default()
                            },
                        ));
                    }
                    "dataId" if cur_ser.is_some() => {
                        if let (Some((ref mut dref, _)), Some(id)) =
                            (&mut cur_ser, get_attr_u32(&e, "val"))
                        {
                            *dref = Some(id);
                        }
                    }
                    "f" if cur_data_id.is_some() => {
                        text_buf.clear();
                        capture_text = true;
                        text_kind = if in_num_dim { "val_f" } else { "cat_f" };
                    }
                    "pt" | "lvl" if cur_data_id.is_some() => {
                        if tag == "pt" {
                            text_buf.clear();
                            capture_text = true;
                            text_kind = if in_num_dim { "num_pt" } else { "str_pt" };
                        }
                    }
                    "t" | "v" if in_title => {
                        text_buf.clear();
                        capture_text = true;
                        text_kind = "title";
                    }
                    "v" if cur_ser.is_some() && in_tx && !in_title => {
                        text_buf.clear();
                        capture_text = true;
                        text_kind = "ser_name";
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                match tag {
                    "series" => {
                        let ct = get_attr(&e, "layoutId").map(|id| parse_chartex_layout_id(&id));
                        if chart_type.is_none() {
                            chart_type = ct;
                        }
                        let data_ref = get_attr_u32(&e, "dataId");
                        ser_list.push((
                            data_ref,
                            ExSer {
                                ct,
                                ..Default::default()
                            },
                        ));
                    }
                    "legend" => {
                        show_legend = true;
                        if let Some(p) = get_attr(&e, "pos") {
                            legend_pos = ChartLegendPos::from_ooxml(&p);
                        }
                    }
                    "dataId" if cur_ser.is_some() => {
                        if let (Some((ref mut dref, _)), Some(id)) =
                            (&mut cur_ser, get_attr_u32(&e, "val"))
                        {
                            *dref = Some(id);
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                match tag {
                    "title" => in_title = false,
                    "tx" => in_tx = false,
                    "numDim" => in_num_dim = false,
                    "strDim" => in_str_dim = false,
                    "data" => cur_data_id = None,
                    "series" => {
                        if let Some(item) = cur_ser.take() {
                            ser_list.push(item);
                        }
                    }
                    "pt" | "f" | "t" | "v" if capture_text => {
                        let dec = unescape_ooxml_text(text_buf.trim());
                        match text_kind {
                            "title" if !dec.is_empty() => title = Some(dec),
                            "ser_name" if !dec.is_empty() => {
                                if let Some((_, ref mut s)) = cur_ser {
                                    s.name = Some(dec);
                                }
                            }
                            "cat_f" if cur_data_id.is_some() && !dec.is_empty() => {
                                let id = cur_data_id.expect("checked");
                                data_cat_f.insert(id, dec);
                            }
                            "val_f" if cur_data_id.is_some() && !dec.is_empty() => {
                                let id = cur_data_id.expect("checked");
                                data_val_f.insert(id, dec);
                            }
                            "str_pt" if cur_data_id.is_some() && in_str_dim => {
                                let id = cur_data_id.expect("checked");
                                data_cats.entry(id).or_default().push(dec);
                            }
                            "num_pt" if cur_data_id.is_some() && in_num_dim => {
                                let id = cur_data_id.expect("checked");
                                data_vals
                                    .entry(id)
                                    .or_default()
                                    .push(dec.parse::<f64>().ok().filter(|v| v.is_finite()));
                            }
                            _ => {}
                        }
                        text_buf.clear();
                        capture_text = false;
                        text_kind = "";
                    }
                    _ => {}
                }
            }
            ref other => {
                if capture_text {
                    push_xml_text_or_ref(&mut text_buf, other)?;
                }
            }
        }
        Ok(())
    })?;

    if ser_list.is_empty() {
        return Ok(None);
    }
    let main_ct = chart_type.unwrap_or(ChartType::ColumnClustered);
    let mut spec = ChartSpec::new(sheet_name, main_ct);
    spec.id = chart_id;
    spec.title = title;
    spec.show_legend = show_legend;
    spec.legend_pos = legend_pos;

    for (idx, (dref_opt, s)) in ser_list.into_iter().enumerate() {
        let did = dref_opt.unwrap_or(idx as u32);
        spec.series.push(ChartSeries {
            name: s.name,
            categories_formula: s.cat_formula.or_else(|| data_cat_f.get(&did).cloned()),
            values_formula: if !s.val_formula.is_empty() {
                s.val_formula
            } else {
                data_val_f.get(&did).cloned().unwrap_or_default()
            },
            chart_type: s.ct.filter(|&c| c != main_ct),
            cached_categories: if !s.cats.is_empty() {
                s.cats
            } else {
                data_cats.get(&did).cloned().unwrap_or_default()
            },
            cached_values: if !s.vals.is_empty() {
                s.vals
            } else {
                data_vals.get(&did).cloned().unwrap_or_default()
            },
            ..Default::default()
        });
    }
    Ok(Some(spec))
}

/// Writes an OOXML `xl/charts/chart*.xml` part with live evaluated `<c:strCache>` / `<c:numCache>`.
pub(crate) fn write_chart_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    chart: &ChartSpec,
) -> Result<(), GridError> {
    let snapshot: Option<ChartSnapshot> = evaluate_chart_snapshot(wb, chart.id).ok();

    let mut w = Writer::new(dest);
    w.write_event(Event::Decl(BytesDecl::new(
        "1.0",
        Some("UTF-8"),
        Some("yes"),
    )))
    .map_err(xml_err)?;

    let date1904_val = if wb.date_1904() { "1" } else { "0" };

    w.create_element("c:chartSpace")
        .with_attribute(("xmlns:c", NS_C))
        .with_attribute(("xmlns:a", NS_A))
        .with_attribute(("xmlns:r", NS_REL))
        .write_inner_content(|w| {
            w.create_element("c:date1904")
                .with_attribute(("val", date1904_val))
                .write_empty()?;
            w.create_element("c:lang")
                .with_attribute(("val", "en-US"))
                .write_empty()?;
            w.create_element("c:roundedCorners")
                .with_attribute(("val", "0"))
                .write_empty()?;
            if let Some(sid) = chart.style_id {
                let s = sid.to_string();
                w.create_element("c:style")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(ref ps) = chart.pivot_source {
                let pt_sheet = wb
                    .get_pivot_table(ps.pivot_table_id)
                    .map(|p| p.sheet.as_str())
                    .unwrap_or(chart.sheet.as_str());
                let pt_name = wb
                    .get_pivot_table(ps.pivot_table_id)
                    .map(|p| p.name.as_str())
                    .unwrap_or(ps.pivot_name.as_str());
                let formatted_sheet = crate::grid::chart::format_sheet_prefix(pt_sheet);
                let ps_full = if pt_name.contains('[') {
                    pt_name.to_string()
                } else if pt_name.contains('!') {
                    format!("[Book1.xlsx]{pt_name}")
                } else {
                    format!("[Book1.xlsx]{formatted_sheet}!{pt_name}")
                };
                let fid_s = ps.fmt_id.to_string();
                w.create_element("c:pivotSource").write_inner_content(|w| {
                    w.create_element("c:name")
                        .write_text_content(BytesText::new(&ps_full))?;
                    w.create_element("c:fmtId")
                        .with_attribute(("val", fid_s.as_str()))
                        .write_empty()?;
                    Ok(())
                })?;
            }

            w.create_element("c:chart").write_inner_content(|w| {
                let eff_title = snapshot
                    .as_ref()
                    .and_then(|s| s.title.as_deref())
                    .or(chart.title.as_deref());
                if eff_title.is_some() || chart.title_formula.is_some() {
                    write_chart_title(w, eff_title, chart.title_formula.as_deref())?;
                    w.create_element("c:autoTitleDeleted")
                        .with_attribute(("val", "0"))
                        .write_empty()?;
                } else {
                    w.create_element("c:autoTitleDeleted")
                        .with_attribute(("val", "1"))
                        .write_empty()?;
                }

                if (chart.chart_type.is_3d() && !chart.chart_type.is_bubble())
                    || chart.chart_type.is_surface()
                {
                    let (rot_x, rot_y, r_ang_ax, perspective) =
                        if chart.chart_type == ChartType::SurfaceHeatmap {
                            ("90", "0", "0", Some("0"))
                        } else if chart.chart_type.needs_series_axis() {
                            ("15", "20", "0", None)
                        } else {
                            ("15", "20", "1", None)
                        };
                    w.create_element("c:view3D").write_inner_content(|w| {
                        w.create_element("c:rotX")
                            .with_attribute(("val", rot_x))
                            .write_empty()?;
                        w.create_element("c:rotY")
                            .with_attribute(("val", rot_y))
                            .write_empty()?;
                        w.create_element("c:rAngAx")
                            .with_attribute(("val", r_ang_ax))
                            .write_empty()?;
                        if let Some(pv) = perspective {
                            w.create_element("c:perspective")
                                .with_attribute(("val", pv))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
                    if chart.chart_type.needs_series_axis() {
                        for wall in ["c:floor", "c:sideWall", "c:backWall"] {
                            w.create_element(wall).write_inner_content(|w| {
                                w.create_element("c:thickness")
                                    .with_attribute(("val", "0"))
                                    .write_empty()?;
                                Ok(())
                            })?;
                        }
                    }
                }

                w.create_element("c:plotArea").write_inner_content(|w| {
                    if let Some(ml) = chart.plot_area_layout.as_ref().filter(|l| !l.is_empty()) {
                        write_manual_layout_elem(w, ml, true)?;
                    } else {
                        w.create_element("c:layout").write_empty()?;
                    }

                    let eff_series_cow: Vec<ChartSeries>;
                    let active_series: &[ChartSeries] = if let Some(ref ps) = chart.pivot_source {
                        eff_series_cow = build_pivot_chart_series(wb, ps, &chart.series);
                        &eff_series_cow
                    } else {
                        &chart.series
                    };

                    // Group series into plot sections by (plot_tag_key, axis_group)
                    let mut group_order: Vec<(ChartType, ChartAxisGroup)> = Vec::new();
                    let mut grouped: HashMap<
                        (ChartType, ChartAxisGroup),
                        Vec<(usize, &ChartSeries)>,
                    > = HashMap::new();
                    for (idx, ser) in active_series.iter().enumerate() {
                        let eff_t = ser.effective_chart_type(chart.chart_type);
                        let key = (eff_t, ser.axis_group);
                        if let Some(vec) = grouped.get_mut(&key) {
                            vec.push((idx, ser));
                        } else {
                            group_order.push(key);
                            grouped.insert(key, vec![(idx, ser)]);
                        }
                    }

                    if group_order.is_empty() {
                        group_order.push((chart.chart_type, ChartAxisGroup::Primary));
                        grouped.insert((chart.chart_type, ChartAxisGroup::Primary), Vec::new());
                    }

                    let mut need_pri_axes = false;
                    let mut need_sec_axes = false;
                    let mut pri_is_scatter = false;
                    let mut sec_is_scatter = false;

                    for (g_type, g_axis) in &group_order {
                        if g_type.has_axes() {
                            if *g_axis == ChartAxisGroup::Secondary {
                                need_sec_axes = true;
                                if g_type.is_xy_numeric() {
                                    sec_is_scatter = true;
                                }
                            } else {
                                need_pri_axes = true;
                                if g_type.is_xy_numeric() {
                                    pri_is_scatter = true;
                                }
                            }
                        }
                        let list = &grouped[&(*g_type, *g_axis)];
                        write_plot_group(w, chart, *g_type, *g_axis, list, snapshot.as_ref())?;
                    }

                    if chart.has_secondary_axis() && !need_sec_axes && chart.chart_type.has_axes() {
                        need_sec_axes = true;
                    }

                    let has_pri_plot = group_order
                        .iter()
                        .any(|(t, g)| t.has_axes() && *g == ChartAxisGroup::Primary);
                    let has_sec_plot = group_order
                        .iter()
                        .any(|(t, g)| t.has_axes() && *g == ChartAxisGroup::Secondary);
                    let pri_horiz = group_order
                        .iter()
                        .find(|(t, g)| t.has_axes() && *g == ChartAxisGroup::Primary)
                        .map(|(t, _)| t.is_horizontal_bar() || *t == ChartType::Funnel)
                        .unwrap_or_else(|| {
                            chart.chart_type.is_horizontal_bar()
                                || chart.chart_type == ChartType::Funnel
                        });
                    let sec_horiz = group_order
                        .iter()
                        .find(|(t, g)| t.has_axes() && *g == ChartAxisGroup::Secondary)
                        .map(|(t, _)| t.is_horizontal_bar() || *t == ChartType::Funnel)
                        .unwrap_or_else(|| {
                            chart.chart_type.is_horizontal_bar()
                                || chart.chart_type == ChartType::Funnel
                        });
                    let pri_is_scatter = pri_is_scatter
                        || (need_pri_axes && !has_pri_plot && chart.chart_type.is_xy_numeric());
                    let sec_is_scatter = sec_is_scatter
                        || (need_sec_axes && !has_sec_plot && chart.chart_type.is_xy_numeric());

                    let pri_needs_ser_ax = chart.chart_type.needs_series_axis()
                        || group_order
                            .iter()
                            .any(|(t, g)| *g == ChartAxisGroup::Primary && t.needs_series_axis());
                    if need_pri_axes {
                        let mut x_spec = chart.x_axis.clone();
                        if pri_is_scatter {
                            x_spec.axis_type = ChartAxisType::Value;
                        }
                        let x_pos = if pri_horiz { "l" } else { "b" };
                        let y_pos = if pri_horiz { "b" } else { "l" };
                        write_axis_elem(w, AX_ID_PRI_X, AX_ID_PRI_Y, x_pos, &x_spec)?;
                        write_axis_elem(w, AX_ID_PRI_Y, AX_ID_PRI_X, y_pos, &chart.y_axis)?;
                        if pri_needs_ser_ax {
                            let ser_spec = ChartAxisSpec {
                                axis_type: ChartAxisType::Series,
                                visible: true,
                                major_tick_mark: ChartTickMark::Outside,
                                minor_tick_mark: ChartTickMark::None,
                                tick_label_pos: ChartTickLabelPos::NextToAxis,
                                ..ChartAxisSpec::default()
                            };
                            write_axis_elem(w, AX_ID_PRI_SER, AX_ID_PRI_Y, "b", &ser_spec)?;
                        }
                    }

                    if need_sec_axes {
                        let mut sx_spec =
                            chart
                                .secondary_x_axis
                                .clone()
                                .unwrap_or_else(|| ChartAxisSpec {
                                    visible: false,
                                    axis_group: ChartAxisGroup::Secondary,
                                    ..ChartAxisSpec::default()
                                });
                        if sec_is_scatter {
                            sx_spec.axis_type = ChartAxisType::Value;
                        }
                        let sy_spec = chart.secondary_y_axis.clone().unwrap_or_else(|| {
                            ChartAxisSpec::default_value(ChartAxisGroup::Secondary)
                        });
                        let sx_pos = if sec_horiz {
                            "r"
                        } else if !sx_spec.visible && !sec_is_scatter {
                            "b"
                        } else {
                            "t"
                        };
                        let sy_pos = if sec_horiz { "t" } else { "r" };
                        write_axis_elem(w, AX_ID_SEC_X, AX_ID_SEC_Y, sx_pos, &sx_spec)?;
                        write_axis_elem(w, AX_ID_SEC_Y, AX_ID_SEC_X, sy_pos, &sy_spec)?;
                    }

                    if chart.show_data_table
                        && chart.chart_type.has_axes()
                        && !chart.chart_type.is_xy_numeric()
                        && !chart.chart_type.is_radar()
                        && !chart.chart_type.is_surface()
                    {
                        w.create_element("c:dTable").write_inner_content(|w| {
                            w.create_element("c:showHorzBorder")
                                .with_attribute((
                                    "val",
                                    if chart.data_table_show_horz_border {
                                        "1"
                                    } else {
                                        "0"
                                    },
                                ))
                                .write_empty()?;
                            w.create_element("c:showVertBorder")
                                .with_attribute((
                                    "val",
                                    if chart.data_table_show_vert_border {
                                        "1"
                                    } else {
                                        "0"
                                    },
                                ))
                                .write_empty()?;
                            w.create_element("c:showOutline")
                                .with_attribute((
                                    "val",
                                    if chart.data_table_show_outline {
                                        "1"
                                    } else {
                                        "0"
                                    },
                                ))
                                .write_empty()?;
                            w.create_element("c:showKeys")
                                .with_attribute((
                                    "val",
                                    if chart.data_table_show_keys { "1" } else { "0" },
                                ))
                                .write_empty()?;
                            Ok(())
                        })?;
                    }

                    Ok(())
                })?;

                if chart.show_legend {
                    w.create_element("c:legend").write_inner_content(|w| {
                        w.create_element("c:legendPos")
                            .with_attribute(("val", chart.legend_pos.as_ooxml_str()))
                            .write_empty()?;
                        if let Some(ml) = chart.legend_layout.as_ref().filter(|l| !l.is_empty()) {
                            write_manual_layout_elem(w, ml, false)?;
                        }
                        w.create_element("c:overlay")
                            .with_attribute(("val", "0"))
                            .write_empty()?;
                        Ok(())
                    })?;
                }

                w.create_element("c:plotVisOnly")
                    .with_attribute(("val", if chart.plot_visible_only { "1" } else { "0" }))
                    .write_empty()?;
                w.create_element("c:dispBlanksAs")
                    .with_attribute(("val", chart.display_blanks_as.as_ooxml_str()))
                    .write_empty()?;
                if let Some(over_max) = chart.show_dlbls_over_max {
                    w.create_element("c:showDLblsOverMax")
                        .with_attribute(("val", if over_max { "1" } else { "0" }))
                        .write_empty()?;
                }
                Ok(())
            })?;

            // Persist HMS-ECELL chart metadata (Waterfall type/totals, rowCol, sourceRange) in ECMA-376 extLst
            let wf_indices: Vec<String> = chart
                .series
                .iter()
                .enumerate()
                .filter(|(_, s)| s.effective_chart_type(chart.chart_type) == ChartType::Waterfall)
                .map(|(i, _)| i.to_string())
                .collect();
            let has_wf_totals = chart.series.iter().any(|s| !s.waterfall_totals.is_empty());
            let need_ext = chart.chart_type.is_statistical_or_hierarchy()
                || chart.chart_type.is_3d()
                || chart.chart_type.is_bubble()
                || chart.chart_type.is_stock()
                || chart.chart_type.is_surface()
                || !wf_indices.is_empty()
                || has_wf_totals
                || chart.row_col != ChartRowCol::Columns
                || chart.source_range.is_some()
                || chart.pivot_source.is_some();
            if need_ext {
                w.create_element("c:extLst").write_inner_content(|w| {
                    w.create_element("c:ext")
                        .with_attribute(("uri", HMS_CHART_EXT_URI))
                        .with_attribute(("xmlns:hms", NS_HMS_CHART))
                        .write_inner_content(|w| {
                            let mut meta = w
                                .create_element("hms:chartMeta")
                                .with_attribute(("chartType", chart.chart_type.as_str()))
                                .with_attribute(("rowCol", chart.row_col.as_str()));
                            let wf_indices_str = wf_indices.join(",");
                            if !wf_indices_str.is_empty() {
                                meta = meta.with_attribute((
                                    "waterfallSeriesIndices",
                                    wf_indices_str.as_str(),
                                ));
                            }
                            let sr_esc;
                            if let Some(ref sr) = chart.source_range {
                                sr_esc = escape_ooxml_text(sr);
                                meta = meta.with_attribute(("sourceRange", sr_esc.as_str()));
                            }
                            let ps_name_esc;
                            let ps_id_s;
                            let ps_fid_s;
                            if let Some(ref ps) = chart.pivot_source {
                                ps_name_esc = escape_ooxml_text(&ps.pivot_name);
                                ps_id_s = ps.pivot_table_id.to_string();
                                ps_fid_s = ps.fmt_id.to_string();
                                meta = meta
                                    .with_attribute(("pivotSourceName", ps_name_esc.as_str()))
                                    .with_attribute(("pivotTableId", ps_id_s.as_str()))
                                    .with_attribute(("pivotFmtId", ps_fid_s.as_str()));
                            }
                            if has_wf_totals {
                                meta.write_inner_content(|w| {
                                    for (sidx, ser) in chart.series.iter().enumerate() {
                                        if !ser.waterfall_totals.is_empty() {
                                            let idx_s = sidx.to_string();
                                            let tot_s: Vec<String> = ser
                                                .waterfall_totals
                                                .iter()
                                                .map(ToString::to_string)
                                                .collect();
                                            w.create_element("hms:waterfallSeries")
                                                .with_attribute(("idx", idx_s.as_str()))
                                                .with_attribute((
                                                    "totals",
                                                    tot_s.join(",").as_str(),
                                                ))
                                                .write_empty()?;
                                        }
                                    }
                                    Ok(())
                                })?;
                            } else {
                                meta.write_empty()?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
            }

            Ok(())
        })
        .map_err(xml_err)?;

    Ok(())
}

fn write_chart_title<W: Write>(
    w: &mut Writer<W>,
    title: Option<&str>,
    title_formula: Option<&str>,
) -> std::io::Result<()> {
    w.create_element("c:title").write_inner_content(|w| {
        w.create_element("c:tx").write_inner_content(|w| {
            if let Some(tf) = title_formula.filter(|s| !s.trim().is_empty()) {
                let f_body = escape_ooxml_text(tf.strip_prefix('=').unwrap_or(tf));
                w.create_element("c:strRef").write_inner_content(|w| {
                    w.create_element("c:f")
                        .write_text_content(BytesText::new(&f_body))?;
                    if let Some(t) = title {
                        let esc = escape_ooxml_text(t);
                        w.create_element("c:strCache").write_inner_content(|w| {
                            w.create_element("c:ptCount")
                                .with_attribute(("val", "1"))
                                .write_empty()?;
                            w.create_element("c:pt")
                                .with_attribute(("idx", "0"))
                                .write_inner_content(|w| {
                                    w.create_element("c:v")
                                        .write_text_content(BytesText::new(&esc))?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                    }
                    Ok(())
                })?;
            } else {
                write_rich_text(w, title.unwrap_or_default())?;
            }
            Ok(())
        })?;
        w.create_element("c:overlay")
            .with_attribute(("val", "0"))
            .write_empty()?;
        Ok(())
    })?;
    Ok(())
}

fn write_rich_text<W: Write>(w: &mut Writer<W>, text: &str) -> std::io::Result<()> {
    w.create_element("c:rich").write_inner_content(|w| {
        w.create_element("a:bodyPr").write_empty()?;
        w.create_element("a:lstStyle").write_empty()?;
        for line in text.split('\n') {
            w.create_element("a:p").write_inner_content(|w| {
                w.create_element("a:r").write_inner_content(|w| {
                    w.create_element("a:rPr")
                        .with_attribute(("lang", "en-US"))
                        .write_empty()?;
                    let esc = escape_ooxml_text(line);
                    let mut t_el = w.create_element("a:t");
                    if needs_xml_space_preserve(&esc) || needs_xml_space_preserve(line) {
                        t_el = t_el.with_attribute(("xml:space", "preserve"));
                    }
                    t_el.write_text_content(BytesText::new(&esc))?;
                    Ok(())
                })?;
                Ok(())
            })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn write_plot_group<W: Write>(
    w: &mut Writer<W>,
    chart: &ChartSpec,
    g_type: ChartType,
    g_axis: ChartAxisGroup,
    series_list: &[(usize, &ChartSeries)],
    snapshot: Option<&ChartSnapshot>,
) -> std::io::Result<()> {
    let vary_val = if chart
        .vary_colors
        .unwrap_or(g_type.is_pie_or_doughnut() || g_type.is_waterfall())
    {
        "1"
    } else {
        "0"
    };
    let (ax_x, ax_y) = if g_axis == ChartAxisGroup::Secondary {
        (AX_ID_SEC_X.to_string(), AX_ID_SEC_Y.to_string())
    } else {
        (AX_ID_PRI_X.to_string(), AX_ID_PRI_Y.to_string())
    };

    let write_series_list = |w: &mut Writer<W>, is_scatter: bool| -> std::io::Result<()> {
        for &(orig_idx, ser) in series_list {
            let ser_snap = snapshot.and_then(|sn| sn.series.get(orig_idx));
            write_series_elem(w, orig_idx, ser, g_type, is_scatter, ser_snap)?;
        }
        Ok(())
    };

    match g_type {
        ChartType::ColumnClustered
        | ChartType::ColumnStacked
        | ChartType::ColumnStacked100
        | ChartType::BarClustered
        | ChartType::BarStacked
        | ChartType::BarStacked100
        | ChartType::Waterfall
        | ChartType::Histogram
        | ChartType::Pareto
        | ChartType::BoxWhisker
        | ChartType::Funnel => {
            let bar_dir = if g_type.is_horizontal_bar() || g_type == ChartType::Funnel {
                "bar"
            } else {
                "col"
            };
            let grouping = if g_type.is_stacked_100() {
                "percentStacked"
            } else if g_type.is_stacked() {
                "stacked"
            } else {
                "clustered"
            };
            w.create_element("c:barChart").write_inner_content(|w| {
                w.create_element("c:barDir")
                    .with_attribute(("val", bar_dir))
                    .write_empty()?;
                w.create_element("c:grouping")
                    .with_attribute(("val", grouping))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                let gw = chart.gap_width_pct.unwrap_or(150).to_string();
                w.create_element("c:gapWidth")
                    .with_attribute(("val", gw.as_str()))
                    .write_empty()?;
                let ov = chart
                    .overlap_pct
                    .unwrap_or(if g_type.is_stacked() { 100 } else { 0 })
                    .to_string();
                if g_type.is_stacked() || chart.overlap_pct.is_some() {
                    w.create_element("c:overlap")
                        .with_attribute(("val", ov.as_str()))
                        .write_empty()?;
                }
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Column3D
        | ChartType::Column3DClustered
        | ChartType::Column3DStacked
        | ChartType::Column3DStacked100
        | ChartType::Bar3DClustered
        | ChartType::Bar3DStacked
        | ChartType::Bar3DStacked100 => {
            let bar_dir = if g_type.is_horizontal_bar() {
                "bar"
            } else {
                "col"
            };
            let grouping = if g_type.is_stacked_100() {
                "percentStacked"
            } else if g_type.is_stacked() {
                "stacked"
            } else if g_type == ChartType::Column3D {
                "standard"
            } else {
                "clustered"
            };
            w.create_element("c:bar3DChart").write_inner_content(|w| {
                w.create_element("c:barDir")
                    .with_attribute(("val", bar_dir))
                    .write_empty()?;
                w.create_element("c:grouping")
                    .with_attribute(("val", grouping))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                let gw = chart.gap_width_pct.unwrap_or(150).to_string();
                w.create_element("c:gapWidth")
                    .with_attribute(("val", gw.as_str()))
                    .write_empty()?;
                if let Some(gd) = chart.gap_depth_pct {
                    let gd_s = gd.min(500).to_string();
                    w.create_element("c:gapDepth")
                        .with_attribute(("val", gd_s.as_str()))
                        .write_empty()?;
                }
                let shape_val = chart
                    .bar_shape
                    .as_deref()
                    .and_then(normalize_bar_shape)
                    .unwrap_or("box");
                w.create_element("c:shape")
                    .with_attribute(("val", shape_val))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                if g_type == ChartType::Column3D {
                    let ax_s = AX_ID_PRI_SER.to_string();
                    w.create_element("c:axId")
                        .with_attribute(("val", ax_s.as_str()))
                        .write_empty()?;
                }
                Ok(())
            })?;
        }
        ChartType::Line
        | ChartType::LineStacked
        | ChartType::LineStacked100
        | ChartType::LineMarkers
        | ChartType::LineMarkersStacked
        | ChartType::LineMarkersStacked100 => {
            let grouping = if g_type.is_stacked_100() {
                "percentStacked"
            } else if g_type.is_stacked() {
                "stacked"
            } else {
                "standard"
            };
            let marker_val = if g_type.has_markers() { "1" } else { "0" };
            w.create_element("c:lineChart").write_inner_content(|w| {
                w.create_element("c:grouping")
                    .with_attribute(("val", grouping))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                if chart.drop_lines {
                    w.create_element("c:dropLines").write_empty()?;
                }
                if chart.up_down_bars
                    || chart.up_bars_fill_rgb.is_some()
                    || chart.down_bars_fill_rgb.is_some()
                {
                    write_up_down_bars_elem(w, chart)?;
                }
                w.create_element("c:marker")
                    .with_attribute(("val", marker_val))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Line3D => {
            w.create_element("c:line3DChart").write_inner_content(|w| {
                w.create_element("c:grouping")
                    .with_attribute(("val", "standard"))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                if chart.drop_lines {
                    w.create_element("c:dropLines").write_empty()?;
                }
                if let Some(gd) = chart.gap_depth_pct {
                    let gd_s = gd.min(500).to_string();
                    w.create_element("c:gapDepth")
                        .with_attribute(("val", gd_s.as_str()))
                        .write_empty()?;
                }
                let ax_s = AX_ID_PRI_SER.to_string();
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_s.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Area | ChartType::AreaStacked | ChartType::AreaStacked100 => {
            let grouping = if g_type.is_stacked_100() {
                "percentStacked"
            } else if g_type.is_stacked() {
                "stacked"
            } else {
                "standard"
            };
            w.create_element("c:areaChart").write_inner_content(|w| {
                w.create_element("c:grouping")
                    .with_attribute(("val", grouping))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                if chart.drop_lines {
                    w.create_element("c:dropLines").write_empty()?;
                }
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Area3D => {
            w.create_element("c:area3DChart").write_inner_content(|w| {
                w.create_element("c:grouping")
                    .with_attribute(("val", "standard"))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                if chart.drop_lines {
                    w.create_element("c:dropLines").write_empty()?;
                }
                if let Some(gd) = chart.gap_depth_pct {
                    let gd_s = gd.min(500).to_string();
                    w.create_element("c:gapDepth")
                        .with_attribute(("val", gd_s.as_str()))
                        .write_empty()?;
                }
                let ax_s = AX_ID_PRI_SER.to_string();
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_s.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Pie | ChartType::PieExploded | ChartType::Treemap | ChartType::Sunburst => {
            w.create_element("c:pieChart").write_inner_content(|w| {
                w.create_element("c:varyColors")
                    .with_attribute(("val", "1"))
                    .write_empty()?;
                write_series_list(w, false)?;
                w.create_element("c:firstSliceAng")
                    .with_attribute(("val", "0"))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Pie3D | ChartType::Pie3DExploded => {
            w.create_element("c:pie3DChart").write_inner_content(|w| {
                w.create_element("c:varyColors")
                    .with_attribute(("val", "1"))
                    .write_empty()?;
                write_series_list(w, false)?;
                Ok(())
            })?;
        }
        ChartType::PieOfPie | ChartType::BarOfPie => {
            let opt = if g_type == ChartType::BarOfPie {
                "bar"
            } else {
                "pie"
            };
            let gw = chart.gap_width_pct.unwrap_or(150).min(500).to_string();
            let st = chart.of_pie_split_type.as_deref().unwrap_or("pos");
            let sp = chart.of_pie_split_pos.unwrap_or(2.0);
            let sp_s = if sp.fract().abs() < 1e-9 {
                format!("{}", sp as i64)
            } else {
                format!("{sp}")
            };
            let sz = chart
                .of_pie_second_size_pct
                .unwrap_or(75)
                .clamp(5, 200)
                .to_string();
            w.create_element("c:ofPieChart").write_inner_content(|w| {
                w.create_element("c:ofPieType")
                    .with_attribute(("val", opt))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", "1"))
                    .write_empty()?;
                write_series_list(w, false)?;
                w.create_element("c:gapWidth")
                    .with_attribute(("val", gw.as_str()))
                    .write_empty()?;
                let eff_st = if !chart.of_pie_custom_split_pts.is_empty() {
                    "cust"
                } else {
                    st
                };
                w.create_element("c:splitType")
                    .with_attribute(("val", eff_st))
                    .write_empty()?;
                if eff_st == "cust" && !chart.of_pie_custom_split_pts.is_empty() {
                    w.create_element("c:custSplit").write_inner_content(|w| {
                        for &pt_idx in &chart.of_pie_custom_split_pts {
                            let s = pt_idx.to_string();
                            w.create_element("c:secondPiePt")
                                .with_attribute(("val", s.as_str()))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
                } else {
                    w.create_element("c:splitPos")
                        .with_attribute(("val", sp_s.as_str()))
                        .write_empty()?;
                }
                w.create_element("c:secondPieSize")
                    .with_attribute(("val", sz.as_str()))
                    .write_empty()?;
                w.create_element("c:serLines").write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Doughnut | ChartType::DoughnutExploded => {
            let hs = chart.hole_size_pct.clamp(10, 90).to_string();
            w.create_element("c:doughnutChart")
                .write_inner_content(|w| {
                    w.create_element("c:varyColors")
                        .with_attribute(("val", "1"))
                        .write_empty()?;
                    write_series_list(w, false)?;
                    w.create_element("c:firstSliceAng")
                        .with_attribute(("val", "0"))
                        .write_empty()?;
                    w.create_element("c:holeSize")
                        .with_attribute(("val", hs.as_str()))
                        .write_empty()?;
                    Ok(())
                })?;
        }
        ChartType::XYScatter
        | ChartType::XYScatterLines
        | ChartType::XYScatterLinesNoMarkers
        | ChartType::XYScatterSmooth
        | ChartType::XYScatterSmoothNoMarkers => {
            let style = match g_type {
                ChartType::XYScatter => "marker",
                ChartType::XYScatterLinesNoMarkers => "line",
                ChartType::XYScatterLines => "lineMarker",
                ChartType::XYScatterSmoothNoMarkers => "smooth",
                ChartType::XYScatterSmooth => "smoothMarker",
                _ => "lineMarker",
            };
            w.create_element("c:scatterChart")
                .write_inner_content(|w| {
                    w.create_element("c:scatterStyle")
                        .with_attribute(("val", style))
                        .write_empty()?;
                    w.create_element("c:varyColors")
                        .with_attribute(("val", vary_val))
                        .write_empty()?;
                    write_series_list(w, true)?;
                    w.create_element("c:axId")
                        .with_attribute(("val", ax_x.as_str()))
                        .write_empty()?;
                    w.create_element("c:axId")
                        .with_attribute(("val", ax_y.as_str()))
                        .write_empty()?;
                    Ok(())
                })?;
        }
        ChartType::Radar | ChartType::RadarMarkers | ChartType::RadarFilled => {
            let rstyle = match g_type {
                ChartType::RadarFilled => "filled",
                ChartType::RadarMarkers => "marker",
                _ => "standard",
            };
            w.create_element("c:radarChart").write_inner_content(|w| {
                w.create_element("c:radarStyle")
                    .with_attribute(("val", rstyle))
                    .write_empty()?;
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, false)?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Bubble | ChartType::Bubble3D => {
            w.create_element("c:bubbleChart").write_inner_content(|w| {
                w.create_element("c:varyColors")
                    .with_attribute(("val", vary_val))
                    .write_empty()?;
                write_series_list(w, true)?;
                if let Some(bs) = chart.bubble_scale_pct {
                    let bs_s = bs.min(300).to_string();
                    w.create_element("c:bubbleScale")
                        .with_attribute(("val", bs_s.as_str()))
                        .write_empty()?;
                }
                if let Some(snb) = chart.show_neg_bubbles {
                    w.create_element("c:showNegBubbles")
                        .with_attribute(("val", if snb { "1" } else { "0" }))
                        .write_empty()?;
                }
                if let Some(sr) = chart
                    .bubble_size_represents
                    .as_deref()
                    .and_then(normalize_bubble_size_represents)
                {
                    w.create_element("c:sizeRepresents")
                        .with_attribute(("val", sr))
                        .write_empty()?;
                }
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::StockHLC | ChartType::StockOHLC => {
            w.create_element("c:stockChart").write_inner_content(|w| {
                write_series_list(w, false)?;
                w.create_element("c:hiLowLines").write_empty()?;
                if g_type == ChartType::StockOHLC
                    || chart.up_down_bars
                    || chart.up_bars_fill_rgb.is_some()
                    || chart.down_bars_fill_rgb.is_some()
                {
                    write_up_down_bars_elem(w, chart)?;
                }
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
        ChartType::Surface | ChartType::SurfaceHeatmap | ChartType::SurfaceWireframe => {
            let tag = if g_type == ChartType::SurfaceHeatmap {
                "c:surfaceChart"
            } else {
                "c:surface3DChart"
            };
            w.create_element(tag).write_inner_content(|w| {
                w.create_element("c:wireframe")
                    .with_attribute((
                        "val",
                        if g_type == ChartType::SurfaceWireframe {
                            "1"
                        } else {
                            "0"
                        },
                    ))
                    .write_empty()?;
                write_series_list(w, false)?;
                w.create_element("c:bandFmts").write_empty()?;
                let ax_s = AX_ID_PRI_SER.to_string();
                w.create_element("c:axId")
                    .with_attribute(("val", ax_x.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_y.as_str()))
                    .write_empty()?;
                w.create_element("c:axId")
                    .with_attribute(("val", ax_s.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        }
    }
    Ok(())
}

fn write_up_down_bars_elem<W: Write>(w: &mut Writer<W>, chart: &ChartSpec) -> std::io::Result<()> {
    let gw = chart
        .up_down_bars_gap_width
        .unwrap_or(150)
        .min(500)
        .to_string();
    w.create_element("c:upDownBars").write_inner_content(|w| {
        w.create_element("c:gapWidth")
            .with_attribute(("val", gw.as_str()))
            .write_empty()?;
        if let Some(rgb) = chart.up_bars_fill_rgb {
            let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
            w.create_element("c:upBars").write_inner_content(|w| {
                w.create_element("c:spPr").write_inner_content(|w| {
                    w.create_element("a:solidFill").write_inner_content(|w| {
                        w.create_element("a:srgbClr")
                            .with_attribute(("val", hex.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
                Ok(())
            })?;
        }
        if let Some(rgb) = chart.down_bars_fill_rgb {
            let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
            w.create_element("c:downBars").write_inner_content(|w| {
                w.create_element("c:spPr").write_inner_content(|w| {
                    w.create_element("a:solidFill").write_inner_content(|w| {
                        w.create_element("a:srgbClr")
                            .with_attribute(("val", hex.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
                Ok(())
            })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn write_series_elem<W: Write>(
    w: &mut Writer<W>,
    idx: usize,
    ser: &ChartSeries,
    eff_type: ChartType,
    is_scatter: bool,
    snap: Option<&crate::grid::ChartSeriesSnapshot>,
) -> std::io::Result<()> {
    let idx_s = idx.to_string();
    w.create_element("c:ser").write_inner_content(|w| {
        w.create_element("c:idx")
            .with_attribute(("val", idx_s.as_str()))
            .write_empty()?;
        w.create_element("c:order")
            .with_attribute(("val", idx_s.as_str()))
            .write_empty()?;

        let resolved_name = snap.map(|s| s.name.as_str()).or(ser.name.as_deref());
        if let Some(ref nf) = ser.name_formula {
            let f_body = escape_ooxml_text(nf.strip_prefix('=').unwrap_or(nf));
            w.create_element("c:tx").write_inner_content(|w| {
                w.create_element("c:strRef").write_inner_content(|w| {
                    w.create_element("c:f")
                        .write_text_content(BytesText::new(&f_body))?;
                    if let Some(n) = resolved_name {
                        w.create_element("c:strCache").write_inner_content(|w| {
                            w.create_element("c:ptCount")
                                .with_attribute(("val", "1"))
                                .write_empty()?;
                            w.create_element("c:pt")
                                .with_attribute(("idx", "0"))
                                .write_inner_content(|w| {
                                    w.create_element("c:v").write_text_content(BytesText::new(
                                        &escape_ooxml_text(n),
                                    ))?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                    }
                    Ok(())
                })?;
                Ok(())
            })?;
        } else if let Some(ref n) = ser.name {
            w.create_element("c:tx").write_inner_content(|w| {
                w.create_element("c:v")
                    .write_text_content(BytesText::new(&escape_ooxml_text(n)))?;
                Ok(())
            })?;
        }

        let no_line = eff_type == ChartType::XYScatter;
        if ser.color_rgb.is_some() || no_line {
            w.create_element("c:spPr").write_inner_content(|w| {
                let is_line_like = matches!(
                    eff_type.family(),
                    crate::grid::ChartFamily::Line
                        | crate::grid::ChartFamily::Scatter
                        | crate::grid::ChartFamily::Radar
                ) && eff_type != ChartType::RadarFilled;
                if is_line_like {
                    if no_line {
                        w.create_element("a:ln").write_inner_content(|w| {
                            w.create_element("a:noFill").write_empty()?;
                            Ok(())
                        })?;
                    } else if let Some(rgb) = ser.color_rgb {
                        let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
                        w.create_element("a:ln").write_inner_content(|w| {
                            w.create_element("a:solidFill").write_inner_content(|w| {
                                w.create_element("a:srgbClr")
                                    .with_attribute(("val", hex.as_str()))
                                    .write_empty()?;
                                Ok(())
                            })?;
                            Ok(())
                        })?;
                    }
                } else if let Some(rgb) = ser.color_rgb {
                    let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
                    w.create_element("a:solidFill").write_inner_content(|w| {
                        w.create_element("a:srgbClr")
                            .with_attribute(("val", hex.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                }
                Ok(())
            })?;
        }

        // Marker for Line (2D) / Scatter / Radar
        let needs_marker = matches!(
            eff_type.family(),
            crate::grid::ChartFamily::Line
                | crate::grid::ChartFamily::Scatter
                | crate::grid::ChartFamily::Radar
        ) && eff_type != ChartType::Line3D;
        if needs_marker {
            let m_sym = ser.marker_style.as_deref().unwrap_or_else(|| {
                if eff_type.has_markers() {
                    "circle"
                } else {
                    "none"
                }
            });
            w.create_element("c:marker").write_inner_content(|w| {
                w.create_element("c:symbol")
                    .with_attribute(("val", m_sym))
                    .write_empty()?;
                if let Some(ms) = ser.marker_size {
                    let ms_s = ms.to_string();
                    w.create_element("c:size")
                        .with_attribute(("val", ms_s.as_str()))
                        .write_empty()?;
                }
                if !m_sym.eq_ignore_ascii_case("none") || no_line {
                    if let Some(rgb) = ser.color_rgb {
                        let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
                        w.create_element("c:spPr").write_inner_content(|w| {
                            w.create_element("a:solidFill").write_inner_content(|w| {
                                w.create_element("a:srgbClr")
                                    .with_attribute(("val", hex.as_str()))
                                    .write_empty()?;
                                Ok(())
                            })?;
                            Ok(())
                        })?;
                    }
                }
                Ok(())
            })?;
        }

        if eff_type.is_pie_or_doughnut() {
            let exp = ser
                .explosion_pct
                .unwrap_or(if eff_type.is_exploded_pie() { 25 } else { 0 });
            if exp > 0 {
                let exp_s = exp.to_string();
                w.create_element("c:explosion")
                    .with_attribute(("val", exp_s.as_str()))
                    .write_empty()?;
            }
        }

        if matches!(
            eff_type.family(),
            crate::grid::ChartFamily::Column | crate::grid::ChartFamily::Bar
        ) {
            w.create_element("c:invertIfNegative")
                .with_attribute(("val", "0"))
                .write_empty()?;
        }

        for (idx, rgb) in &ser.point_colors {
            let idx_s = idx.to_string();
            let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
            w.create_element("c:dPt").write_inner_content(|w| {
                w.create_element("c:idx")
                    .with_attribute(("val", idx_s.as_str()))
                    .write_empty()?;
                w.create_element("c:spPr").write_inner_content(|w| {
                    w.create_element("a:solidFill").write_inner_content(|w| {
                        w.create_element("a:srgbClr")
                            .with_attribute(("val", hex.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
                Ok(())
            })?;
        }

        if let Some(ref dl) = ser.data_labels {
            w.create_element("c:dLbls").write_inner_content(|w| {
                for pdl in &dl.point_labels {
                    let idx_s = pdl.idx.to_string();
                    w.create_element("c:dLbl").write_inner_content(|w| {
                        w.create_element("c:idx")
                            .with_attribute(("val", idx_s.as_str()))
                            .write_empty()?;
                        if let Some(ref txt) = pdl.text {
                            let esc = escape_ooxml_text(txt);
                            w.create_element("c:tx").write_inner_content(|w| {
                                w.create_element("c:rich").write_inner_content(|w| {
                                    w.create_element("a:bodyPr").write_empty()?;
                                    w.create_element("a:lstStyle").write_empty()?;
                                    w.create_element("a:p").write_inner_content(|w| {
                                        w.create_element("a:r").write_inner_content(|w| {
                                            w.create_element("a:rPr")
                                                .with_attribute(("lang", "en-US"))
                                                .write_empty()?;
                                            w.create_element("a:t")
                                                .write_text_content(BytesText::new(&esc))?;
                                            Ok(())
                                        })?;
                                        Ok(())
                                    })?;
                                    Ok(())
                                })?;
                                Ok(())
                            })?;
                        }
                        if let Some(ref pos) = pdl.position {
                            let norm_p = match pos.trim().to_ascii_lowercase().as_str() {
                                "outend" | "outside_end" | "outsideend" => Some("outEnd"),
                                "inend" | "inside_end" | "insideend" => Some("inEnd"),
                                "inbase" | "inside_base" | "insidebase" => Some("inBase"),
                                "ctr" | "center" => Some("ctr"),
                                "bestfit" | "best_fit" => Some("bestFit"),
                                "t" | "top" => Some("t"),
                                "b" | "bottom" => Some("b"),
                                "l" | "left" => Some("l"),
                                "r" | "right" => Some("r"),
                                _ => None,
                            };
                            if let Some(pv) = norm_p {
                                w.create_element("c:dLblPos")
                                    .with_attribute(("val", pv))
                                    .write_empty()?;
                            }
                        }
                        for (tag, flag) in [
                            (
                                "c:showLegendKey",
                                pdl.show_legend_key.unwrap_or(dl.show_legend_key),
                            ),
                            ("c:showVal", pdl.show_value.unwrap_or(dl.show_value)),
                            (
                                "c:showCatName",
                                pdl.show_category.unwrap_or(dl.show_category),
                            ),
                            (
                                "c:showSerName",
                                pdl.show_series_name.unwrap_or(dl.show_series_name),
                            ),
                            ("c:showPercent", pdl.show_percent.unwrap_or(dl.show_percent)),
                        ] {
                            w.create_element(tag)
                                .with_attribute(("val", if flag { "1" } else { "0" }))
                                .write_empty()?;
                        }
                        w.create_element("c:showBubbleSize")
                            .with_attribute(("val", "0"))
                            .write_empty()?;
                        Ok(())
                    })?;
                }
                if let Some(ref pos) = dl.position {
                    let norm_pos = match pos.trim().to_ascii_lowercase().as_str() {
                        "outend" | "outside_end" | "outsideend" => Some("outEnd"),
                        "inend" | "inside_end" | "insideend" => Some("inEnd"),
                        "inbase" | "inside_base" | "insidebase" => Some("inBase"),
                        "ctr" | "center" => Some("ctr"),
                        "bestfit" | "best_fit" => Some("bestFit"),
                        "t" | "top" => Some("t"),
                        "b" | "bottom" => Some("b"),
                        "l" | "left" => Some("l"),
                        "r" | "right" => Some("r"),
                        _ => None,
                    };
                    if let Some(p_val) = norm_pos {
                        w.create_element("c:dLblPos")
                            .with_attribute(("val", p_val))
                            .write_empty()?;
                    }
                }
                for (tag, flag) in [
                    ("c:showLegendKey", dl.show_legend_key),
                    ("c:showVal", dl.show_value),
                    ("c:showCatName", dl.show_category),
                    ("c:showSerName", dl.show_series_name),
                    ("c:showPercent", dl.show_percent),
                ] {
                    w.create_element(tag)
                        .with_attribute(("val", if flag { "1" } else { "0" }))
                        .write_empty()?;
                }
                w.create_element("c:showBubbleSize")
                    .with_attribute(("val", "0"))
                    .write_empty()?;
                if let Some(ref sep) = dl.separator {
                    let esc = escape_ooxml_text(sep);
                    w.create_element("c:separator")
                        .write_text_content(BytesText::new(&esc))?;
                }
                if dl.show_leader_lines || dl.leader_lines_color_rgb.is_some() {
                    w.create_element("c:showLeaderLines")
                        .with_attribute(("val", "1"))
                        .write_empty()?;
                    if let Some(rgb) = dl.leader_lines_color_rgb {
                        let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
                        w.create_element("c:leaderLines").write_inner_content(|w| {
                            w.create_element("c:spPr").write_inner_content(|w| {
                                w.create_element("a:ln")
                                    .with_attribute(("w", "9525"))
                                    .write_inner_content(|w| {
                                        w.create_element("a:solidFill").write_inner_content(
                                            |w| {
                                                w.create_element("a:srgbClr")
                                                    .with_attribute(("val", hex.as_str()))
                                                    .write_empty()?;
                                                Ok(())
                                            },
                                        )?;
                                        Ok(())
                                    })?;
                                Ok(())
                            })?;
                            Ok(())
                        })?;
                    }
                }
                Ok(())
            })?;
        }

        if !matches!(
            eff_type,
            ChartType::Column3D | ChartType::Line3D | ChartType::Area3D
        ) {
            for tl in &ser.trendlines {
                write_trendline_elem(w, tl)?;
            }
        }

        if let Some(ref eb) = ser.error_bars {
            let dir = if eff_type.is_horizontal_bar() {
                "x"
            } else {
                "y"
            };
            w.create_element("c:errBars").write_inner_content(|w| {
                w.create_element("c:errDir")
                    .with_attribute(("val", dir))
                    .write_empty()?;
                w.create_element("c:errBarType")
                    .with_attribute(("val", eb.direction.as_ooxml_str()))
                    .write_empty()?;
                w.create_element("c:errValType")
                    .with_attribute(("val", eb.error_type.as_ooxml_str()))
                    .write_empty()?;
                w.create_element("c:noEndCap")
                    .with_attribute(("val", if eb.no_end_cap { "1" } else { "0" }))
                    .write_empty()?;
                if eb.error_type != ChartErrorBarType::StandardError {
                    let vs = eb.value.to_string();
                    w.create_element("c:val")
                        .with_attribute(("val", vs.as_str()))
                        .write_empty()?;
                }
                Ok(())
            })?;
        }

        // Categories / X values
        let cat_tag = if is_scatter { "c:xVal" } else { "c:cat" };
        let cats: Vec<String> = snap
            .map(|s| s.categories.clone())
            .unwrap_or_else(|| ser.cached_categories.clone());
        if let Some(ref cf) = ser.categories_formula {
            let f_body = escape_ooxml_text(cf.strip_prefix('=').unwrap_or(cf));
            w.create_element(cat_tag).write_inner_content(|w| {
                if is_scatter {
                    let x_nums: Vec<Option<f64>> =
                        snap.map(|s| s.x_values.clone()).unwrap_or_else(|| {
                            ser.cached_categories
                                .iter()
                                .map(|c| c.trim().parse::<f64>().ok().filter(|v| v.is_finite()))
                                .collect()
                        });
                    w.create_element("c:numRef").write_inner_content(|w| {
                        w.create_element("c:f")
                            .write_text_content(BytesText::new(&f_body))?;
                        write_num_cache(w, "c:numCache", &x_nums)?;
                        Ok(())
                    })?;
                } else {
                    w.create_element("c:strRef").write_inner_content(|w| {
                        w.create_element("c:f")
                            .write_text_content(BytesText::new(&f_body))?;
                        write_str_cache(w, "c:strCache", &cats)?;
                        Ok(())
                    })?;
                }
                Ok(())
            })?;
        } else if !cats.is_empty() {
            w.create_element(cat_tag).write_inner_content(|w| {
                if is_scatter {
                    let mut has_non_numeric_text = false;
                    let mut any_num = false;
                    let mut x_nums = Vec::with_capacity(cats.len());
                    for c in &cats {
                        let trimmed = c.trim();
                        if trimmed.is_empty() {
                            x_nums.push(None);
                        } else if let Some(n) =
                            trimmed.parse::<f64>().ok().filter(|v| v.is_finite())
                        {
                            any_num = true;
                            x_nums.push(Some(n));
                        } else {
                            has_non_numeric_text = true;
                            break;
                        }
                    }
                    if !has_non_numeric_text && any_num {
                        write_num_cache(w, "c:numLit", &x_nums)?;
                    } else {
                        write_str_cache(w, "c:strLit", &cats)?;
                    }
                } else {
                    write_str_cache(w, "c:strLit", &cats)?;
                }
                Ok(())
            })?;
        }

        // Values / Y values
        let val_tag = if is_scatter { "c:yVal" } else { "c:val" };
        let vals: Vec<Option<f64>> = snap
            .map(|s| s.values.clone())
            .unwrap_or_else(|| ser.cached_values.clone());
        w.create_element(val_tag).write_inner_content(|w| {
            if !ser.values_formula.trim().is_empty() {
                let f_body = escape_ooxml_text(
                    ser.values_formula
                        .strip_prefix('=')
                        .unwrap_or(&ser.values_formula),
                );
                w.create_element("c:numRef").write_inner_content(|w| {
                    w.create_element("c:f")
                        .write_text_content(BytesText::new(&f_body))?;
                    write_num_cache(w, "c:numCache", &vals)?;
                    Ok(())
                })?;
            } else {
                write_num_cache(w, "c:numLit", &vals)?;
            }
            Ok(())
        })?;

        if eff_type.is_bubble() {
            let bsizes: Vec<Option<f64>> = snap
                .map(|s| s.bubble_sizes.clone())
                .unwrap_or_else(|| ser.cached_bubble_sizes.clone());
            w.create_element("c:bubbleSize").write_inner_content(|w| {
                if let Some(ref bf) = ser.bubble_sizes_formula {
                    if !bf.trim().is_empty() {
                        let f_body = escape_ooxml_text(bf.strip_prefix('=').unwrap_or(bf));
                        w.create_element("c:numRef").write_inner_content(|w| {
                            w.create_element("c:f")
                                .write_text_content(BytesText::new(&f_body))?;
                            write_num_cache(w, "c:numCache", &bsizes)?;
                            Ok(())
                        })?;
                    } else {
                        write_num_cache(w, "c:numLit", &bsizes)?;
                    }
                } else {
                    write_num_cache(w, "c:numLit", &bsizes)?;
                }
                Ok(())
            })?;
            w.create_element("c:bubble3D")
                .with_attribute((
                    "val",
                    if eff_type == ChartType::Bubble3D {
                        "1"
                    } else {
                        "0"
                    },
                ))
                .write_empty()?;
        }

        if is_scatter && !eff_type.is_bubble() {
            let sm = ser.smooth.unwrap_or(matches!(
                eff_type,
                ChartType::XYScatterSmooth | ChartType::XYScatterSmoothNoMarkers
            ));
            w.create_element("c:smooth")
                .with_attribute(("val", if sm { "1" } else { "0" }))
                .write_empty()?;
        }

        Ok(())
    })?;
    Ok(())
}

fn write_str_cache<W: Write>(
    w: &mut Writer<W>,
    container: &str,
    items: &[String],
) -> std::io::Result<()> {
    let cnt = items.len().to_string();
    w.create_element(container).write_inner_content(|w| {
        w.create_element("c:ptCount")
            .with_attribute(("val", cnt.as_str()))
            .write_empty()?;
        for (i, item) in items.iter().enumerate() {
            let idx_s = i.to_string();
            w.create_element("c:pt")
                .with_attribute(("idx", idx_s.as_str()))
                .write_inner_content(|w| {
                    w.create_element("c:v")
                        .write_text_content(BytesText::new(&escape_ooxml_text(item)))?;
                    Ok(())
                })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn write_num_cache<W: Write>(
    w: &mut Writer<W>,
    container: &str,
    items: &[Option<f64>],
) -> std::io::Result<()> {
    let cnt = items.len().to_string();
    w.create_element(container).write_inner_content(|w| {
        w.create_element("c:formatCode")
            .write_text_content(BytesText::new("General"))?;
        w.create_element("c:ptCount")
            .with_attribute(("val", cnt.as_str()))
            .write_empty()?;
        for (i, opt) in items.iter().enumerate() {
            if let Some(v) = opt.filter(|v| v.is_finite()) {
                let idx_s = i.to_string();
                let val_s = if v == 0.0 { 0.0 } else { v }.to_string();
                w.create_element("c:pt")
                    .with_attribute(("idx", idx_s.as_str()))
                    .write_inner_content(|w| {
                        w.create_element("c:v")
                            .write_text_content(BytesText::new(&val_s))?;
                        Ok(())
                    })?;
            }
        }
        Ok(())
    })?;
    Ok(())
}

fn write_trendline_elem<W: Write>(w: &mut Writer<W>, tl: &ChartTrendline) -> std::io::Result<()> {
    w.create_element("c:trendline").write_inner_content(|w| {
        if let Some(ref name) = tl.name {
            w.create_element("c:name")
                .write_text_content(BytesText::new(&escape_ooxml_text(name)))?;
        }
        if let Some(rgb) = tl.color_rgb {
            let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
            w.create_element("c:spPr").write_inner_content(|w| {
                w.create_element("a:ln").write_inner_content(|w| {
                    w.create_element("a:solidFill").write_inner_content(|w| {
                        w.create_element("a:srgbClr")
                            .with_attribute(("val", hex.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
                Ok(())
            })?;
        }
        w.create_element("c:trendlineType")
            .with_attribute(("val", tl.trend_type.as_ooxml_str()))
            .write_empty()?;
        if tl.trend_type == ChartTrendlineType::Polynomial {
            let ord_s = tl.order.clamp(2, 6).to_string();
            w.create_element("c:order")
                .with_attribute(("val", ord_s.as_str()))
                .write_empty()?;
        }
        if tl.trend_type == ChartTrendlineType::MovingAvg {
            let per_s = tl.period.max(2).to_string();
            w.create_element("c:period")
                .with_attribute(("val", per_s.as_str()))
                .write_empty()?;
        }
        if tl.forward > 0.0 {
            let fwd_s = tl.forward.to_string();
            w.create_element("c:forward")
                .with_attribute(("val", fwd_s.as_str()))
                .write_empty()?;
        }
        if tl.backward > 0.0 {
            let bwd_s = tl.backward.to_string();
            w.create_element("c:backward")
                .with_attribute(("val", bwd_s.as_str()))
                .write_empty()?;
        }
        if let Some(ic) = tl.intercept {
            let ic_s = ic.to_string();
            w.create_element("c:intercept")
                .with_attribute(("val", ic_s.as_str()))
                .write_empty()?;
        }
        w.create_element("c:dispRSqr")
            .with_attribute(("val", if tl.display_r_squared { "1" } else { "0" }))
            .write_empty()?;
        w.create_element("c:dispEq")
            .with_attribute(("val", if tl.display_equation { "1" } else { "0" }))
            .write_empty()?;
        if let Some(nf) = tl
            .label_num_format
            .as_deref()
            .filter(|s| !s.trim().is_empty())
        {
            let esc = escape_ooxml_text(nf);
            w.create_element("c:trendlineLbl")
                .write_inner_content(|w| {
                    w.create_element("c:numFmt")
                        .with_attribute(("formatCode", esc.as_str()))
                        .with_attribute(("sourceLinked", "0"))
                        .write_empty()?;
                    Ok(())
                })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn write_axis_elem<W: Write>(
    w: &mut Writer<W>,
    ax_id: u32,
    cross_ax_id: u32,
    ax_pos: &str,
    spec: &ChartAxisSpec,
) -> std::io::Result<()> {
    let tag = match spec.axis_type {
        ChartAxisType::Value => "c:valAx",
        ChartAxisType::Series => "c:serAx",
        ChartAxisType::Category => "c:catAx",
    };
    let id_s = ax_id.to_string();
    let cross_s = cross_ax_id.to_string();

    w.create_element(tag).write_inner_content(|w| {
        w.create_element("c:axId")
            .with_attribute(("val", id_s.as_str()))
            .write_empty()?;
        w.create_element("c:scaling").write_inner_content(|w| {
            w.create_element("c:orientation")
                .with_attribute(("val", if spec.reversed { "maxMin" } else { "minMax" }))
                .write_empty()?;
            if let Some(lb) = spec.log_base {
                let s = lb.to_string();
                w.create_element("c:logBase")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(mx) = spec.max {
                let s = mx.to_string();
                w.create_element("c:max")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(mn) = spec.min {
                let s = mn.to_string();
                w.create_element("c:min")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            Ok(())
        })?;
        w.create_element("c:delete")
            .with_attribute(("val", if spec.visible { "0" } else { "1" }))
            .write_empty()?;
        w.create_element("c:axPos")
            .with_attribute(("val", ax_pos))
            .write_empty()?;
        if spec.major_gridlines {
            w.create_element("c:majorGridlines").write_empty()?;
        }
        if spec.minor_gridlines {
            w.create_element("c:minorGridlines").write_empty()?;
        }
        if let Some(ref title) = spec.title {
            write_chart_title(w, Some(title), None)?;
        }
        if let Some(ref nf) = spec.num_format {
            w.create_element("c:numFmt")
                .with_attribute(("formatCode", escape_ooxml_text(nf).as_str()))
                .with_attribute(("sourceLinked", "0"))
                .write_empty()?;
        }
        w.create_element("c:majorTickMark")
            .with_attribute(("val", spec.major_tick_mark.as_ooxml_str()))
            .write_empty()?;
        w.create_element("c:minorTickMark")
            .with_attribute(("val", spec.minor_tick_mark.as_ooxml_str()))
            .write_empty()?;
        w.create_element("c:tickLblPos")
            .with_attribute(("val", spec.tick_label_pos.as_ooxml_str()))
            .write_empty()?;
        w.create_element("c:crossAx")
            .with_attribute(("val", cross_s.as_str()))
            .write_empty()?;
        if spec.axis_type != ChartAxisType::Series {
            if let Some(cat) = spec.crosses_at {
                let s = cat.to_string();
                w.create_element("c:crossesAt")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            } else {
                let crosses = spec.crosses.as_deref().unwrap_or("autoZero");
                w.create_element("c:crosses")
                    .with_attribute(("val", crosses))
                    .write_empty()?;
            }
        }
        if spec.axis_type == ChartAxisType::Category {
            w.create_element("c:auto")
                .with_attribute(("val", "1"))
                .write_empty()?;
            w.create_element("c:lblAlgn")
                .with_attribute(("val", "ctr"))
                .write_empty()?;
            if let Some(off) = spec.label_offset_pct {
                let s = off.min(1000).to_string();
                w.create_element("c:lblOffset")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(sk) = spec.tick_label_skip {
                let s = sk.max(1).to_string();
                w.create_element("c:tickLblSkip")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(sk) = spec.tick_mark_skip {
                let s = sk.max(1).to_string();
                w.create_element("c:tickMarkSkip")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(nml) = spec.no_multi_level_lbl {
                w.create_element("c:noMultiLvlLbl")
                    .with_attribute(("val", if nml { "1" } else { "0" }))
                    .write_empty()?;
            }
        } else if spec.axis_type == ChartAxisType::Value {
            w.create_element("c:crossBetween")
                .with_attribute(("val", "between"))
                .write_empty()?;
            if let Some(mu) = spec.major_unit {
                let s = mu.to_string();
                w.create_element("c:majorUnit")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(mnu) = spec.minor_unit {
                let s = mnu.to_string();
                w.create_element("c:minorUnit")
                    .with_attribute(("val", s.as_str()))
                    .write_empty()?;
            }
            if let Some(cu) = spec
                .custom_display_unit
                .filter(|v| v.is_finite() && *v > 0.0)
            {
                let s = cu.to_string();
                w.create_element("c:dispUnits").write_inner_content(|w| {
                    w.create_element("c:custUnit")
                        .with_attribute(("val", s.as_str()))
                        .write_empty()?;
                    if spec.show_display_units_label {
                        w.create_element("c:dispUnitsLbl").write_empty()?;
                    }
                    Ok(())
                })?;
            } else if let Some(ref du) = spec.display_units {
                if let Some(norm) = normalize_display_units(du) {
                    w.create_element("c:dispUnits").write_inner_content(|w| {
                        w.create_element("c:builtInUnit")
                            .with_attribute(("val", norm))
                            .write_empty()?;
                        if spec.show_display_units_label {
                            w.create_element("c:dispUnitsLbl").write_empty()?;
                        }
                        Ok(())
                    })?;
                }
            }
        }
        Ok(())
    })?;
    Ok(())
}

fn apply_manual_layout_tag(
    ml: &mut ChartManualLayout,
    tag: &str,
    e: &quick_xml::events::BytesStart<'_>,
) {
    match tag {
        "layoutTarget" => ml.layout_target = get_attr(e, "val"),
        "xMode" => ml.x_mode = get_attr(e, "val"),
        "yMode" => ml.y_mode = get_attr(e, "val"),
        "x" => ml.x = get_attr_f64(e, "val"),
        "y" => ml.y = get_attr_f64(e, "val"),
        "w" => ml.w = get_attr_f64(e, "val"),
        "h" => ml.h = get_attr_f64(e, "val"),
        _ => {}
    }
}

fn write_manual_layout_elem<W: Write>(
    w: &mut Writer<W>,
    ml: &ChartManualLayout,
    allow_target: bool,
) -> std::io::Result<()> {
    w.create_element("c:layout").write_inner_content(|w| {
        w.create_element("c:manualLayout")
            .write_inner_content(|w| {
                if allow_target {
                    if let Some(lt) = ml.layout_target.as_deref().filter(|s| !s.trim().is_empty()) {
                        w.create_element("c:layoutTarget")
                            .with_attribute(("val", lt))
                            .write_empty()?;
                    }
                }
                let xm = ml
                    .x_mode
                    .as_deref()
                    .filter(|s| !s.trim().is_empty())
                    .or(if ml.x.is_some() { Some("edge") } else { None });
                if let Some(xm) = xm {
                    w.create_element("c:xMode")
                        .with_attribute(("val", xm))
                        .write_empty()?;
                }
                let ym = ml
                    .y_mode
                    .as_deref()
                    .filter(|s| !s.trim().is_empty())
                    .or(if ml.y.is_some() { Some("edge") } else { None });
                if let Some(ym) = ym {
                    w.create_element("c:yMode")
                        .with_attribute(("val", ym))
                        .write_empty()?;
                }
                for (tag, val) in [("c:x", ml.x), ("c:y", ml.y), ("c:w", ml.w), ("c:h", ml.h)] {
                    if let Some(v) = val.filter(|n| n.is_finite()) {
                        let s = v.to_string();
                        w.create_element(tag)
                            .with_attribute(("val", s.as_str()))
                            .write_empty()?;
                    }
                }
                Ok(())
            })?;
        Ok(())
    })?;
    Ok(())
}

fn xml_err(err: std::io::Error) -> GridError {
    GridError::Ooxml(format!("XML write error: {err}"))
}
