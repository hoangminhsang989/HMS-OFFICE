//! The chart kinds of Excel 2016 (`xl/charts/chartEx*.xml`): waterfall, funnel, treemap,
//! sunburst, histogram, Pareto and box-and-whisker.
//!
//! A chart that came from Excel keeps its own XML, so everything HMS-ECELL cannot show is still
//! there after saving. Only an edit that cannot be put into that XML makes the part new.

use std::borrow::Cow;
use std::collections::HashMap;

use quick_xml::events::{BytesText, Event};
use quick_xml::{Reader, Writer};

use crate::grid::{
    evaluate_chart_spec, ChartDataLabels, ChartLegendPos, ChartSeries, ChartSpec, ChartType,
    GridError, Workbook,
};

use super::theme::parse_argb_hex;
use super::{
    escape_ooxml_text, for_each_xml_event, get_attr, get_attr_bool, get_attr_u32,
    push_xml_text_or_ref, unescape_ooxml_text,
};

pub(crate) const REL_CHARTEX: &str =
    "http://schemas.microsoft.com/office/2014/relationships/chartEx";
pub(crate) const REL_CHART_STYLE: &str =
    "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
pub(crate) const REL_CHART_COLORS: &str =
    "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
pub(crate) const CT_CHARTEX: &str = "application/vnd.ms-office.chartex+xml";
pub(crate) const CT_CHART_STYLE: &str = "application/vnd.ms-office.chartstyle+xml";
pub(crate) const CT_CHART_COLORS: &str = "application/vnd.ms-office.chartcolorstyle+xml";
pub(crate) const NS_CX: &str = "http://schemas.microsoft.com/office/drawing/2014/chartex";

fn is_chartex_type(ct: ChartType) -> bool {
    matches!(
        ct,
        ChartType::Treemap
            | ChartType::Sunburst
            | ChartType::Histogram
            | ChartType::Pareto
            | ChartType::BoxWhisker
            | ChartType::Funnel
            | ChartType::Waterfall
    )
}

/// `true` when the chart is saved as `chartEx*.xml` rather than `chart*.xml`.
pub(crate) fn is_saved_as_chartex(chart: &ChartSpec) -> bool {
    chart.chartex.is_some() && is_chartex_type(chart.chart_type)
}

/// Prefix and namespace a program must know to draw the chart (`mc:Choice Requires`).
pub(crate) fn required_namespace(chart: &ChartSpec) -> (&'static str, &'static str) {
    let is_map = chart
        .chartex
        .as_ref()
        .is_some_and(|c| c.xml.contains("layoutId=\"regionMap\""));
    if is_map {
        (
            "cx4",
            "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
        )
    } else if chart.chart_type == ChartType::Funnel {
        (
            "cx2",
            "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
        )
    } else {
        (
            "cx1",
            "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
        )
    }
}

fn parse_layout_id(layout_id: &str) -> ChartType {
    match layout_id.trim().to_ascii_lowercase().as_str() {
        "treemap" | "regionmap" => ChartType::Treemap,
        "sunburst" => ChartType::Sunburst,
        // Excel draws both kinds with columns; `paretoLine` tells them apart.
        "histogram" | "clusteredcolumn" => ChartType::Histogram,
        "boxwhisker" => ChartType::BoxWhisker,
        "pareto" | "paretoline" => ChartType::Pareto,
        "funnel" => ChartType::Funnel,
        "waterfall" => ChartType::Waterfall,
        _ => ChartType::ColumnClustered,
    }
}

#[derive(Default)]
struct ExData {
    cat_formula: Option<String>,
    val_formula: Option<String>,
    cats: Vec<String>,
    vals: Vec<Option<f64>>,
}

struct ExSeries {
    chart_type: Option<ChartType>,
    is_pareto_line: bool,
    data_id: Option<u32>,
    series: ChartSeries,
}

fn put_at<T: Clone + Default>(list: &mut Vec<T>, idx: usize, value: T) {
    if idx < crate::MAX_ROWS as usize {
        if list.len() <= idx {
            list.resize(idx + 1, T::default());
        }
        list[idx] = value;
    }
}

pub(crate) fn parse_chartex_xml(
    bytes: &[u8],
    part_path: &str,
    sheet_name: &str,
    chart_id: u32,
) -> Result<Option<ChartSpec>, GridError> {
    let mut spec = ChartSpec::new(sheet_name, ChartType::ColumnClustered);
    spec.id = chart_id;
    spec.show_legend = false;

    let mut data: HashMap<u32, ExData> = HashMap::new();
    let mut list: Vec<ExSeries> = Vec::new();
    let mut path: Vec<String> = Vec::new();
    let mut data_id = 0u32;
    let mut level = 0usize;
    let mut point = 0usize;
    let mut color_point: Option<u32> = None;
    let mut axis_is_value = false;
    let mut title_runs: Vec<String> = Vec::new();
    let mut text = String::new();

    for_each_xml_event(bytes, part_path, |ev| {
        let (e, is_empty) = match ev {
            Event::Start(e) => (e, false),
            Event::Empty(e) => (e, true),
            Event::End(_) => {
                let tag = path.pop().unwrap_or_default();
                let inside = |name: &str| path.iter().any(|p| p == name);
                let raw = if tag == "t" {
                    text.as_str()
                } else {
                    text.trim()
                };
                let value = unescape_ooxml_text(raw);
                text.clear();
                match tag.as_str() {
                    "f" if inside("data") => {
                        let slot = data.entry(data_id).or_default();
                        if inside("numDim") {
                            slot.val_formula = Some(value);
                        } else {
                            slot.cat_formula = Some(value);
                        }
                    }
                    "pt" if inside("data") => {
                        let slot = data.entry(data_id).or_default();
                        if inside("numDim") {
                            let num = value.parse::<f64>().ok().filter(|v| v.is_finite());
                            put_at(&mut slot.vals, point, num);
                        } else if level == 1 {
                            put_at(&mut slot.cats, point, value);
                        }
                    }
                    "t" | "v" if inside("title") && !inside("series") && !value.is_empty() => {
                        if tag == "t" {
                            title_runs.push(value);
                        } else {
                            title_runs = vec![value];
                        }
                    }
                    "f" if inside("title") && !inside("axis") && !value.is_empty() => {
                        spec.title_formula = Some(value);
                    }
                    "title" if !title_runs.is_empty() => {
                        let title = Some(std::mem::take(&mut title_runs).concat());
                        if !inside("axis") {
                            spec.title = title;
                        } else if axis_is_value {
                            spec.y_axis.title = title;
                        } else {
                            spec.x_axis.title = title;
                        }
                    }
                    "f" | "v" if inside("series") && inside("tx") && !value.is_empty() => {
                        if let Some(cur) = list.last_mut() {
                            if tag == "f" {
                                cur.series.name_formula = Some(value);
                            } else {
                                cur.series.name = Some(value);
                            }
                        }
                    }
                    _ => {}
                }
                return Ok(());
            }
            other => {
                if matches!(
                    path.last().map(String::as_str),
                    Some("f" | "v" | "t" | "pt")
                ) {
                    push_xml_text_or_ref(&mut text, &other)?;
                }
                return Ok(());
            }
        };
        let local = e.name().local_name();
        let tag = local.as_ref();
        let inside = |name: &str| path.iter().any(|p| p == name);
        match tag {
            "f" | "v" | "t" | "pt" => {
                text.clear();
                if tag == "pt" {
                    point = get_attr_u32(&e, "idx").unwrap_or(0) as usize;
                }
            }
            "data" => data_id = get_attr_u32(&e, "id").unwrap_or(0),
            "strDim" | "numDim" => level = 0,
            "lvl" => level += 1,
            "legend" => {
                spec.show_legend = true;
                if let Some(p) = get_attr(&e, "pos") {
                    spec.legend_pos = ChartLegendPos::from_ooxml(&p);
                }
            }
            "axis" => axis_is_value = false,
            "valScaling" => axis_is_value = true,
            "series" => {
                let layout = get_attr(&e, "layoutId").unwrap_or_default();
                list.push(ExSeries {
                    chart_type: Some(parse_layout_id(&layout)),
                    is_pareto_line: layout.eq_ignore_ascii_case("paretoLine"),
                    data_id: get_attr_u32(&e, "dataId"),
                    series: ChartSeries::default(),
                });
                color_point = None;
            }
            _ if inside("series") => {
                if let Some(cur) = list.last_mut() {
                    match tag {
                        "dataId" => cur.data_id = get_attr_u32(&e, "val"),
                        "dataPt" => color_point = get_attr_u32(&e, "idx"),
                        "idx" if inside("subtotals") => {
                            if let Some(v) = get_attr_u32(&e, "val") {
                                cur.series.waterfall_totals.push(v as usize);
                            }
                        }
                        "dataLabels" => {
                            cur.series.data_labels = Some(ChartDataLabels {
                                show_value: true,
                                position: get_attr(&e, "pos"),
                                ..Default::default()
                            });
                        }
                        "visibility" if inside("dataLabels") && !inside("dataLabel") => {
                            if let Some(lbl) = cur.series.data_labels.as_mut() {
                                let on = |name| get_attr_bool(&e, name).unwrap_or(false);
                                lbl.show_value = on("value");
                                lbl.show_category = on("categoryName");
                                lbl.show_series_name = on("seriesName");
                            }
                        }
                        "srgbClr"
                            if path.last().is_some_and(|p| p == "solidFill")
                                && path.iter().rev().nth(1).is_some_and(|p| p == "spPr") =>
                        {
                            let rgb = get_attr(&e, "val").and_then(|v| parse_argb_hex(&v));
                            if let Some(rgb) = rgb.map(|c| c & 0x00FF_FFFF) {
                                if !inside("dataPt") {
                                    cur.series.color_rgb = Some(rgb);
                                } else if let Some(idx) = color_point {
                                    cur.series.point_colors.insert(idx, rgb);
                                }
                            }
                        }
                        _ => {}
                    }
                }
            }
            _ => {}
        }
        if !is_empty {
            path.push(tag.to_string());
        }
        Ok(())
    })?;

    if list.is_empty() {
        return Ok(None);
    }
    let is_pareto = list.iter().any(|s| s.is_pareto_line);
    spec.chart_type = if is_pareto {
        ChartType::Pareto
    } else {
        list[0].chart_type.unwrap_or(ChartType::ColumnClustered)
    };
    for (idx, item) in list.into_iter().enumerate() {
        if item.is_pareto_line {
            continue; // HMS-ECELL draws the line of a Pareto chart by itself
        }
        let mut ser = item.series;
        if let Some(d) = data.get(&item.data_id.unwrap_or(idx as u32)) {
            ser.categories_formula = d.cat_formula.clone();
            ser.values_formula = d.val_formula.clone().unwrap_or_default();
            ser.cached_categories = d.cats.clone();
            ser.cached_values = d.vals.clone();
        }
        ser.chart_type = item
            .chart_type
            .filter(|&ct| !is_pareto && ct != spec.chart_type);
        spec.series.push(ser);
    }
    Ok(Some(spec))
}

/// The chart without what changes by itself: ids, the sheet it lies on and values once read.
fn comparable(chart: &ChartSpec) -> ChartSpec {
    let mut c = chart.clone();
    c.id = 0;
    c.sheet.clear();
    c.chartex = None;
    c.source = None;
    if c.title_formula.is_some() {
        c.title = None;
    }
    for s in &mut c.series {
        s.cached_categories.clear();
        s.cached_values.clear();
        s.cached_bubble_sizes.clear();
        if s.name_formula.is_some() {
            s.name = None;
        }
    }
    c
}

/// XML of the part: the original one, with the edits put into it where that is possible.
pub(crate) fn chartex_xml_for_save(wb: &Workbook, chart: &ChartSpec) -> String {
    if let Some(src) = &chart.chartex {
        let wanted = comparable(chart);
        let parse = |xml: &str| {
            parse_chartex_xml(xml.as_bytes(), "chartEx", &chart.sheet, chart.id)
                .ok()
                .flatten()
        };
        if let Some(base) = parse(&src.xml) {
            if comparable(&base) == wanted {
                return src.xml.clone();
            }
            if let Some(patched) = patch_original(&src.xml, &base, chart) {
                if parse(&patched).is_some_and(|p| comparable(&p) == wanted) {
                    return patched;
                }
            }
        }
        if src.xml.contains("layoutId=\"regionMap\"") {
            return src.xml.clone(); // a map cannot be made anew
        }
    }
    new_chartex_xml(wb, chart)
}

/// Puts another title and other cell references into the original XML.
fn patch_original(xml: &str, base: &ChartSpec, chart: &ChartSpec) -> Option<String> {
    if base.series.len() != chart.series.len() {
        return None;
    }
    let mut formulas: HashMap<&str, &str> = HashMap::new();
    for (old, new) in base.series.iter().zip(&chart.series) {
        formulas.insert(&old.values_formula, &new.values_formula);
        for (a, b) in [
            (&old.categories_formula, &new.categories_formula),
            (&old.name_formula, &new.name_formula),
        ] {
            if let (Some(a), Some(b)) = (a, b) {
                formulas.insert(a, b);
            }
        }
    }
    if let (Some(a), Some(b)) = (&base.title_formula, &chart.title_formula) {
        formulas.insert(a, b);
    }
    let mut new_title = (base.title != chart.title)
        .then_some(chart.title.as_deref())
        .flatten();
    let retitle = new_title.is_some();

    let mut reader = Reader::from_str(xml);
    let mut writer = Writer::new(Vec::with_capacity(xml.len() + 256));
    let mut path: Vec<String> = Vec::new();
    let mut held: Option<String> = None; // text of the element being replaced
    loop {
        let ev = reader.read_event().ok()?;
        match &ev {
            Event::Eof => break,
            Event::Start(e) => {
                let tag = e.name().local_name().as_ref().to_string();
                let in_title = path.iter().any(|p| p == "title")
                    && !path.iter().any(|p| p == "axis" || p == "series");
                if tag == "f" || (retitle && in_title && (tag == "t" || tag == "v")) {
                    held = Some(String::new());
                }
                path.push(tag);
            }
            Event::End(_) => {
                let tag = path.pop()?;
                if let Some(old) = held.take() {
                    let old = unescape_ooxml_text(old.trim());
                    let new = if tag == "f" {
                        formulas.get(old.as_str()).copied().unwrap_or(&old)
                    } else if tag == "t" {
                        new_title.take().unwrap_or("") // the first run gets it all
                    } else {
                        chart.title.as_deref().unwrap_or("")
                    };
                    writer
                        .write_event(Event::Text(BytesText::new(&escape_ooxml_text(new))))
                        .ok()?;
                }
            }
            Event::Empty(_) => {}
            other => {
                if let Some(buf) = held.as_mut() {
                    push_xml_text_or_ref(buf, other).ok()?;
                    continue;
                }
            }
        }
        writer.write_event(ev).ok()?;
    }
    String::from_utf8(writer.into_inner()).ok()
}

fn esc(text: &str) -> String {
    let safe = escape_ooxml_text(text);
    let out: Cow<'_, str> = quick_xml::escape::escape(safe.as_ref() as &str);
    out.into_owned()
}

fn fill(rgb: u32) -> String {
    format!(
        "<cx:spPr><a:solidFill><a:srgbClr val=\"{:06X}\"/></a:solidFill></cx:spPr>",
        rgb & 0x00FF_FFFF
    )
}

fn title_xml(title: &str, formula: Option<&str>, place: &str) -> String {
    let link = formula
        .map(|f| format!("<cx:f>{}</cx:f>", esc(f.trim_start_matches('='))))
        .unwrap_or_default();
    format!(
        "<cx:title{place}><cx:tx><cx:txData>{link}<cx:v>{}</cx:v></cx:txData></cx:tx></cx:title>",
        esc(title)
    )
}

fn new_chartex_xml(wb: &Workbook, chart: &ChartSpec) -> String {
    let ct = chart.chart_type;
    let snap = evaluate_chart_spec(wb, chart).ok();
    let is_area = matches!(ct, ChartType::Treemap | ChartType::Sunburst);
    let mut data = String::new();
    let mut series = String::new();
    for (i, ser) in chart.series.iter().enumerate() {
        let shown = snap.as_ref().and_then(|s| s.series.get(i));
        data.push_str(&format!("<cx:data id=\"{i}\">"));
        if let Some(f) = ser.categories_formula.as_deref().filter(|f| !f.is_empty()) {
            data.push_str(&format!(
                "<cx:strDim type=\"cat\"><cx:f>{}</cx:f></cx:strDim>",
                esc(f.trim_start_matches('='))
            ));
        }
        data.push_str(&format!(
            "<cx:numDim type=\"{}\"><cx:f>{}</cx:f></cx:numDim></cx:data>",
            if is_area { "size" } else { "val" },
            esc(ser.values_formula.trim_start_matches('='))
        ));

        let (layout, layout_pr) = match ct {
            ChartType::Treemap => (
                "treemap",
                "<cx:parentLabelLayout val=\"overlapping\"/>".to_string(),
            ),
            ChartType::Sunburst => ("sunburst", String::new()),
            ChartType::Funnel => ("funnel", String::new()),
            ChartType::BoxWhisker => (
                "boxWhisker",
                "<cx:visibility meanLine=\"0\" meanMarker=\"1\" nonoutliers=\"0\" \
                 outliers=\"1\"/><cx:statistics quartileMethod=\"exclusive\"/>"
                    .to_string(),
            ),
            ChartType::Waterfall => {
                let totals: String = ser
                    .waterfall_totals
                    .iter()
                    .map(|t| format!("<cx:idx val=\"{t}\"/>"))
                    .collect();
                (
                    "waterfall",
                    format!("<cx:subtotals>{totals}</cx:subtotals>"),
                )
            }
            ChartType::Pareto => ("clusteredColumn", "<cx:aggregation/>".to_string()),
            _ => (
                "clusteredColumn",
                "<cx:binning intervalClosed=\"r\"/>".to_string(),
            ),
        };
        series.push_str(&format!("<cx:series layoutId=\"{layout}\">"));
        let name = shown
            .map(|s| s.name.clone())
            .or_else(|| ser.name.clone())
            .unwrap_or_default();
        if !name.is_empty() || ser.name_formula.is_some() {
            let link = ser
                .name_formula
                .as_deref()
                .map(|f| format!("<cx:f>{}</cx:f>", esc(f.trim_start_matches('='))))
                .unwrap_or_default();
            series.push_str(&format!(
                "<cx:tx><cx:txData>{link}<cx:v>{}</cx:v></cx:txData></cx:tx>",
                esc(&name)
            ));
        }
        if let Some(rgb) = ser.color_rgb {
            series.push_str(&fill(rgb));
        }
        for (idx, rgb) in &ser.point_colors {
            series.push_str(&format!(
                "<cx:dataPt idx=\"{idx}\">{}</cx:dataPt>",
                fill(*rgb)
            ));
        }
        if let Some(lbl) = &ser.data_labels {
            let bit = |on: bool| if on { "1" } else { "0" };
            series.push_str(&format!(
                "<cx:dataLabels><cx:visibility seriesName=\"{}\" categoryName=\"{}\" \
                 value=\"{}\"/></cx:dataLabels>",
                bit(lbl.show_series_name),
                bit(lbl.show_category),
                bit(lbl.show_value)
            ));
        }
        series.push_str(&format!("<cx:dataId val=\"{i}\"/>"));
        if !layout_pr.is_empty() {
            series.push_str(&format!("<cx:layoutPr>{layout_pr}</cx:layoutPr>"));
        }
        series.push_str("</cx:series>");
        if ct == ChartType::Pareto {
            series.push_str(&format!(
                "<cx:series layoutId=\"paretoLine\" ownerIdx=\"{}\"><cx:axisId val=\"2\"/>\
                 </cx:series>",
                2 * i
            ));
        }
    }

    let axis_title = |t: &Option<String>| {
        t.as_deref()
            .filter(|t| !t.is_empty())
            .map(|t| title_xml(t, None, ""))
            .unwrap_or_default()
    };
    let gap = match ct {
        ChartType::Histogram | ChartType::Pareto => "0",
        ChartType::Funnel => "0.06",
        ChartType::BoxWhisker => "1",
        _ => "0.5",
    };
    let mut axes = String::new();
    if !is_area {
        axes.push_str(&format!(
            "<cx:axis id=\"{}\"><cx:catScaling gapWidth=\"{gap}\"/>{}<cx:tickLabels/></cx:axis>",
            if ct == ChartType::Funnel { 1 } else { 0 },
            axis_title(&chart.x_axis.title)
        ));
        if ct != ChartType::Funnel {
            let mut scale = String::new();
            for (name, v) in [("max", chart.y_axis.max), ("min", chart.y_axis.min)] {
                if let Some(v) = v {
                    scale.push_str(&format!(" {name}=\"{v}\""));
                }
            }
            axes.push_str(&format!(
                "<cx:axis id=\"1\"><cx:valScaling{scale}/>{}<cx:majorGridlines/>\
                 <cx:tickLabels/></cx:axis>",
                axis_title(&chart.y_axis.title)
            ));
        }
        if ct == ChartType::Pareto {
            axes.push_str(
                "<cx:axis id=\"2\"><cx:valScaling max=\"1\" min=\"0\"/>\
                 <cx:units unit=\"percentage\"/><cx:tickLabels/></cx:axis>",
            );
        }
    }

    let place = " pos=\"t\" align=\"ctr\" overlay=\"0\"";
    let title = chart
        .title
        .as_deref()
        .map(|t| title_xml(t, chart.title_formula.as_deref(), place))
        .unwrap_or_default();
    let legend = if chart.show_legend {
        let pos = match chart.legend_pos {
            ChartLegendPos::Bottom => "b",
            ChartLegendPos::Left => "l",
            ChartLegendPos::Top => "t",
            _ => "r",
        };
        format!("<cx:legend pos=\"{pos}\" align=\"ctr\" overlay=\"0\"/>")
    } else {
        String::new()
    };
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <cx:chartSpace xmlns:a=\"{}\" xmlns:r=\"{}\" xmlns:cx=\"{NS_CX}\">\
         <cx:chartData>{data}</cx:chartData><cx:chart>{title}<cx:plotArea>\
         <cx:plotAreaRegion>{series}</cx:plotAreaRegion>{axes}</cx:plotArea>{legend}\
         </cx:chart></cx:chartSpace>",
        super::drawings_xml::NS_A,
        super::drawings_xml::NS_REL,
    )
}
