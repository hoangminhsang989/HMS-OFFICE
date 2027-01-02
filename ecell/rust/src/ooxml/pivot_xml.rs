use std::collections::{HashMap, HashSet};
use std::io::Write;

use quick_xml::events::{BytesDecl, Event};
use quick_xml::Writer;
use serde::{Deserialize, Serialize};

use crate::format::{date_to_serial, serial_to_date};
use crate::formula::parser::parse_a1_ref;
use crate::grid::cell::format_number;
use crate::grid::pivot::{compute_date_group_items, compute_numeric_group_items, pivot_item_order};
use crate::grid::{
    col_to_letters, AnchorKind, CellCoord, ConsolidationFunction, ExcelError, PivotCache,
    PivotCacheField, PivotCacheValue, PivotCalculatedField, PivotCalculatedItem, PivotDataField,
    PivotDateGroupingKind, PivotFieldCalculation, PivotFieldFilter, PivotFieldOrientation,
    PivotFieldSpec, PivotFilterType, PivotGroupingSpec, PivotLine, PivotReportLayout, PivotSlicer,
    PivotTable, PivotTableSourceType, PivotTableStyleInfo, SlicerCrossFilterType, SlicerSort,
    SortOrder, Workbook,
};

use super::{
    builtin_num_fmt, escape_ooxml_text, for_each_xml_event, get_attr, get_attr_bool, get_attr_f64,
    get_attr_u32, needs_xml_space_preserve, reverse_builtin_num_fmt, unescape_ooxml_text,
};

pub(crate) const NS_MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
pub(crate) const NS_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const NS_MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
pub(crate) const NS_X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
pub(crate) const NS_X15: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

pub(crate) const X14_DATAFIELD_EXT_URI: &str = "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}";
pub(crate) const X14_PIVOT_CACHE_EXT_URI: &str = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";
pub(crate) const X14_SLICER_LIST_EXT_URI: &str = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}";
pub(crate) const X14_SLICER_CACHES_EXT_URI: &str = "{BBE1A952-AA13-448e-AADC-164F8A28A991}";
pub(crate) const X15_SLICER_HIDE_NO_DATA_EXT_URI: &str = "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}";

const HMS_PIVOT_EXT_URI: &str = "{9A7D6C5B-4E3F-4A2B-8C1D-0F1E2D3C4B5A}";
const HMS_CACHE_EXT_URI: &str = "{3C4D5E6F-7A8B-4C9D-8E0F-1A2B3C4D5E60}";
const HMS_SLICER_EXT_URI: &str = "{8B6C5D4E-3F2A-4109-9B8C-7D6E5F4A3B2C}";
pub(crate) const X15_TIMELINE_REFS_EXT_URI: &str = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}";
pub(crate) const X15_TIMELINE_CACHE_REFS_EXT_URI: &str = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}";
const HMS_TIMELINE_CACHE_EXT_URI: &str = "{5E6F7081-9BAC-4D1E-AF20-3B4C5D6E7F80}";
const HMS_TIMELINE_EXT_URI: &str = "{4D5E6F70-8A9B-4C0D-9E1F-2A3B4C5D6E7F}";
const NS_HMS: &str = "urn:hms-ecell:pivot";

#[derive(Debug, Clone, Serialize, Deserialize)]
struct PivotCacheExtMeta {
    source_type: PivotTableSourceType,
    source_sheet: String,
    source_range: Option<(CellCoord, CellCoord)>,
    source_table: Option<String>,
    #[serde(default)]
    source_model_table: Option<String>,
    fields_meta: Vec<PivotCacheFieldExtMeta>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct PivotCacheFieldExtMeta {
    name: String,
    num_format: Option<String>,
    grouping: Option<PivotGroupingSpec>,
    formula: Option<String>,
    database_field: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct PivotTableExtMeta {
    name: String,
    top_left: CellCoord,
    fields: Vec<PivotFieldSpec>,
    data_fields: Vec<PivotDataField>,
    calculated_fields: Vec<PivotCalculatedField>,
    #[serde(default)]
    calculated_items: Vec<PivotCalculatedItem>,
    row_grand_totals: bool,
    col_grand_totals: bool,
    style: PivotTableStyleInfo,
    compact_layout: bool,
    #[serde(default)]
    report_layout: PivotReportLayout,
    #[serde(default)]
    repeat_all_labels: bool,
    #[serde(default)]
    insert_blank_rows: bool,
    values_in_rows: bool,
    location_bounds: Option<(CellCoord, CellCoord)>,
    occupied_bounds: Option<(CellCoord, CellCoord)>,
    first_header_row: u32,
    first_data_row: u32,
    first_data_col: u16,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct SlicerCacheExtMeta {
    cache_name: String,
    field_name: String,
    pivot_cache_id: u32,
    selected_items: Option<Vec<String>>,
    cross_filter: SlicerCrossFilterType,
    sort_order: SlicerSort,
    target_pivot_names: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct SlicerExtMeta {
    name: String,
    caption: String,
    cache_name: String,
    anchor: AnchorKind,
    style_name: Option<String>,
    column_count: u32,
    row_height_emu: u32,
    target_pivot_names: Vec<String>,
}

#[derive(Debug, Clone)]
pub(crate) struct ParsedSlicerCache {
    pub(crate) cache_name: String,
    pub(crate) field_name: String,
    pub(crate) ooxml_pivot_cache_id: Option<u32>,
    pub(crate) selected_items: Option<HashSet<String>>,
    pub(crate) cross_filter: SlicerCrossFilterType,
    pub(crate) sort_order: SlicerSort,
    pub(crate) target_pivot_names: Vec<String>,
}

fn write_xml_decl<W: Write>(w: &mut Writer<W>) -> Result<(), crate::grid::GridError> {
    w.write_event(Event::Decl(BytesDecl::new(
        "1.0",
        Some("UTF-8"),
        Some("yes"),
    )))
    .map_err(xml_io_err)
}

fn xml_io_err(err: std::io::Error) -> crate::grid::GridError {
    crate::grid::GridError::Ooxml(format!("XML write error: {err}"))
}

fn format_a1_coord(c: CellCoord) -> String {
    format!("{}{}", col_to_letters(c.col), c.row + 1)
}

fn format_a1_range(tl: CellCoord, br: CellCoord) -> String {
    format!("{}:{}", format_a1_coord(tl), format_a1_coord(br))
}

fn parse_a1_range_ref(ref_str: &str) -> Option<(CellCoord, CellCoord)> {
    let clean = ref_str.trim().replace('$', "");
    if let Some((a, b)) = clean.split_once(':') {
        let c1 = parse_a1_ref(a.trim())?;
        let c2 = parse_a1_ref(b.trim())?;
        Some((
            CellCoord {
                row: c1.row.min(c2.row),
                col: c1.col.min(c2.col),
            },
            CellCoord {
                row: c1.row.max(c2.row),
                col: c1.col.max(c2.col),
            },
        ))
    } else {
        let c = parse_a1_ref(clean.trim())?;
        let coord = CellCoord {
            row: c.row,
            col: c.col,
        };
        Some((coord, coord))
    }
}

fn format_iso_date_serial(serial: f64, date_1904: bool) -> String {
    let whole = serial.floor() as i64;
    let frac = (serial - whole as f64).max(0.0);
    let secs_total = (frac * 86_400.0).round() as u32;
    let hh = (secs_total / 3600).min(23);
    let mm = (secs_total % 3600) / 60;
    let ss = secs_total % 60;
    if let Ok((y, m, d)) = serial_to_date(whole, date_1904) {
        format!("{y:04}-{m:02}-{d:02}T{hh:02}:{mm:02}:{ss:02}")
    } else {
        "1900-01-01T00:00:00".to_string()
    }
}

fn parse_iso_date_to_serial(s: &str, date_1904: bool) -> Option<f64> {
    let trimmed = s.trim();
    let date_part = trimmed.split('T').next().unwrap_or(trimmed);
    let mut parts = date_part.split('-');
    let y: i64 = parts.next()?.parse().ok()?;
    let m: i64 = parts.next()?.parse().ok()?;
    let d: i64 = parts.next()?.parse().ok()?;
    let base = date_to_serial(y, m, d, date_1904).ok()? as f64;
    if let Some((_, time_part)) = trimmed.split_once('T') {
        let clean_time = time_part.trim_end_matches('Z');
        let mut tparts = clean_time.split(':');
        let hh: f64 = tparts.next().and_then(|x| x.parse().ok()).unwrap_or(0.0);
        let mm: f64 = tparts.next().and_then(|x| x.parse().ok()).unwrap_or(0.0);
        let ss: f64 = tparts.next().and_then(|x| x.parse().ok()).unwrap_or(0.0);
        return Some(base + (hh * 3600.0 + mm * 60.0 + ss) / 86_400.0);
    }
    Some(base)
}

fn values_match(a: &PivotCacheValue, b: &PivotCacheValue) -> bool {
    match (a, b) {
        (PivotCacheValue::Missing, PivotCacheValue::Missing) => true,
        (PivotCacheValue::String(x), PivotCacheValue::String(y)) => x == y,
        (PivotCacheValue::Number(x), PivotCacheValue::Number(y)) => {
            (x == y) || (x.is_nan() && y.is_nan())
        }
        (PivotCacheValue::DateTime(x), PivotCacheValue::DateTime(y)) => x == y,
        (PivotCacheValue::Boolean(x), PivotCacheValue::Boolean(y)) => x == y,
        (PivotCacheValue::Error(x), PivotCacheValue::Error(y)) => x == y,
        _ => false,
    }
}

fn find_shared_item_idx(items: &[PivotCacheValue], val: &PivotCacheValue) -> Option<usize> {
    items.iter().position(|it| values_match(it, val))
}

fn write_cache_value_elem<W: Write>(
    w: &mut Writer<W>,
    val: &PivotCacheValue,
    date_1904: bool,
) -> std::io::Result<()> {
    match val {
        PivotCacheValue::Missing => {
            w.create_element("m").write_empty()?;
        }
        PivotCacheValue::String(s) => {
            let esc = escape_ooxml_text(s);
            let mut el = w.create_element("s").with_attribute(("v", esc.as_str()));
            if needs_xml_space_preserve(s) {
                el = el.with_attribute(("xml:space", "preserve"));
            }
            el.write_empty()?;
        }
        PivotCacheValue::Number(n) => {
            let s = format_number(if *n == 0.0 { 0.0 } else { *n });
            w.create_element("n")
                .with_attribute(("v", s.as_str()))
                .write_empty()?;
        }
        PivotCacheValue::Boolean(b) => {
            w.create_element("b")
                .with_attribute(("v", if *b { "1" } else { "0" }))
                .write_empty()?;
        }
        PivotCacheValue::Error(e) => {
            w.create_element("e")
                .with_attribute(("v", super::writer::file_error_text(*e)))
                .write_empty()?;
        }
        PivotCacheValue::DateTime(serial) => {
            let s = format_iso_date_serial(*serial, date_1904);
            w.create_element("d")
                .with_attribute(("v", s.as_str()))
                .write_empty()?;
        }
    }
    Ok(())
}

// ============================================================================
// Shared PivotCache / PivotTable Grouped OOXML Schema Layout
// ============================================================================

#[derive(Debug, Clone)]
struct NumGroupSchema {
    raw_start: Option<f64>,
    raw_end: Option<f64>,
    eff_start: f64,
    eff_end: f64,
    by: f64,
    group_items: Vec<String>,
}

#[derive(Debug, Clone)]
enum SchemaFieldKind {
    Base {
        base_idx: usize,
        date_par_xml_idx: Option<usize>,
        num_group: Option<NumGroupSchema>,
    },
    CalcField {
        formula: String,
    },
    DateLevel {
        base_idx: usize,
        kind: PivotDateGroupingKind,
        raw_start: Option<f64>,
        raw_end: Option<f64>,
        eff_start: f64,
        eff_end: f64,
        group_items: Vec<String>,
    },
}

#[derive(Debug, Clone)]
struct SchemaField {
    name: String,
    kind: SchemaFieldKind,
}

struct CacheXmlSchema {
    fields: Vec<SchemaField>,
    effective_groupings: HashMap<usize, PivotGroupingSpec>,
    date_level_idx: HashMap<(usize, PivotDateGroupingKind), usize>,
}

fn resolve_cache_effective_grouping(
    wb: &Workbook,
    cache: &PivotCache,
    base_idx: usize,
) -> Option<PivotGroupingSpec> {
    if let Some(ref g) = cache.fields[base_idx].grouping {
        return Some(g.clone());
    }
    let fname = &cache.fields[base_idx].name;
    for pt in wb.pivot_tables() {
        if pt.cache_id != cache.id {
            continue;
        }
        if let Some(fs) = pt
            .fields
            .iter()
            .find(|f| f.name.eq_ignore_ascii_case(fname) && f.grouping.is_some())
        {
            return fs.grouping.clone();
        }
    }
    None
}

fn build_cache_xml_schema(wb: &Workbook, cache: &PivotCache) -> CacheXmlSchema {
    let date_1904 = wb.date_1904();
    let mut fields: Vec<SchemaField> = Vec::with_capacity(cache.fields.len() + 8);
    let mut used_names: HashSet<String> = HashSet::new();
    let mut effective_groupings: HashMap<usize, PivotGroupingSpec> = HashMap::new();
    let mut date_level_idx: HashMap<(usize, PivotDateGroupingKind), usize> = HashMap::new();

    for (i, f) in cache.fields.iter().enumerate() {
        used_names.insert(f.name.to_ascii_lowercase());
        fields.push(SchemaField {
            name: f.name.clone(),
            kind: SchemaFieldKind::Base {
                base_idx: i,
                date_par_xml_idx: None,
                num_group: None,
            },
        });
    }

    for pt in wb.pivot_tables() {
        if pt.cache_id != cache.id {
            continue;
        }
        for cf in &pt.calculated_fields {
            if used_names.insert(cf.name.to_ascii_lowercase()) {
                fields.push(SchemaField {
                    name: cf.name.clone(),
                    kind: SchemaFieldKind::CalcField {
                        formula: cf.formula.clone(),
                    },
                });
            }
        }
    }

    for base_idx in 0..cache.fields.len() {
        let Some(grp) = resolve_cache_effective_grouping(wb, cache, base_idx) else {
            continue;
        };
        effective_groupings.insert(base_idx, grp.clone());
        match grp {
            PivotGroupingSpec::Numeric { start, end, by } => {
                let (eff_s, eff_e, items) =
                    compute_numeric_group_items(cache, base_idx, start, end, by);
                if let SchemaFieldKind::Base { num_group, .. } = &mut fields[base_idx].kind {
                    *num_group = Some(NumGroupSchema {
                        raw_start: start,
                        raw_end: end,
                        eff_start: eff_s,
                        eff_end: eff_e,
                        by,
                        group_items: items,
                    });
                }
            }
            PivotGroupingSpec::Date {
                levels,
                start_serial,
                end_serial,
            } => {
                let base_name = cache.fields[base_idx].name.clone();
                let mut dedup_levels = Vec::with_capacity(levels.len());
                for &dk in &levels {
                    if !dedup_levels.contains(&dk) {
                        dedup_levels.push(dk);
                    }
                }
                let mut last_syn_idx: Option<usize> = None;
                for &dk in dedup_levels.iter().rev() {
                    let (eff_s, eff_e, items) = compute_date_group_items(
                        cache,
                        base_idx,
                        dk,
                        start_serial,
                        end_serial,
                        date_1904,
                    );
                    let base_syn_name = format!("{} ({base_name})", dk.level_plural_alias());
                    let mut cand = base_syn_name.clone();
                    let mut suffix = 2usize;
                    while !used_names.insert(cand.to_ascii_lowercase()) {
                        cand = format!("{base_syn_name} {suffix}");
                        suffix += 1;
                    }
                    let syn_idx = fields.len();
                    date_level_idx.insert((base_idx, dk), syn_idx);
                    fields.push(SchemaField {
                        name: cand,
                        kind: SchemaFieldKind::DateLevel {
                            base_idx,
                            kind: dk,
                            raw_start: start_serial,
                            raw_end: end_serial,
                            eff_start: eff_s,
                            eff_end: eff_e,
                            group_items: items,
                        },
                    });
                    last_syn_idx = Some(syn_idx);
                }
                if let SchemaFieldKind::Base {
                    date_par_xml_idx, ..
                } = &mut fields[base_idx].kind
                {
                    *date_par_xml_idx = last_syn_idx;
                }
            }
        }
    }

    CacheXmlSchema {
        fields,
        effective_groupings,
        date_level_idx,
    }
}

fn collect_cache_calc_items_for_field(
    wb: &Workbook,
    cache_id: u32,
    field_name: &str,
    existing_labels: &[String],
) -> Vec<(String, String)> {
    let mut out: Vec<(String, String)> = Vec::new();
    for pt in wb.pivot_tables() {
        if pt.cache_id != cache_id {
            continue;
        }
        for ci in &pt.calculated_items {
            if !ci.field_name.eq_ignore_ascii_case(field_name) {
                continue;
            }
            if existing_labels
                .iter()
                .any(|l| l.eq_ignore_ascii_case(&ci.name))
                || out.iter().any(|(n, _)| n.eq_ignore_ascii_case(&ci.name))
            {
                continue;
            }
            out.push((ci.name.clone(), ci.formula.clone()));
        }
    }
    out
}

fn format_excel_calc_item_formula(
    field_name: &str,
    raw_formula: &str,
    labels: &[String],
) -> String {
    let stripped = raw_formula
        .trim()
        .strip_prefix('=')
        .unwrap_or(raw_formula.trim());
    if stripped.contains('[') {
        return stripped.to_string();
    }
    let mut sorted_labels: Vec<&str> = labels.iter().map(|s| s.as_str()).collect();
    sorted_labels.sort_by_key(|b| std::cmp::Reverse(b.len()));
    let mut out = String::with_capacity(stripped.len() + 16);
    let mut i = 0usize;
    while i < stripped.len() {
        let rem = &stripped[i..];
        let mut matched: Option<(usize, &str)> = None;
        for &lbl in &sorted_labels {
            if lbl.is_empty() {
                continue;
            }
            if rem.len() >= lbl.len() && rem.is_char_boundary(lbl.len()) {
                let cand = &rem[..lbl.len()];
                let matches_lbl = if cand.is_ascii() && lbl.is_ascii() {
                    cand.eq_ignore_ascii_case(lbl)
                } else {
                    cand == lbl || cand.to_lowercase() == lbl.to_lowercase()
                };
                if matches_lbl {
                    let prev_ok = stripped[..i]
                        .chars()
                        .next_back()
                        .is_none_or(|c| !(c.is_alphanumeric() || c == '_'));
                    let end = i + lbl.len();
                    let next_ok = stripped[end..]
                        .chars()
                        .next()
                        .is_none_or(|c| !(c.is_alphanumeric() || c == '_'));
                    if prev_ok && next_ok {
                        matched = Some((lbl.len(), lbl));
                        break;
                    }
                }
            }
        }
        if let Some((mlen, lbl)) = matched {
            out.push_str(field_name);
            out.push('[');
            out.push_str(lbl);
            out.push(']');
            i += mlen;
        } else {
            let ch = rem.chars().next().expect("non-empty");
            out.push(ch);
            i += ch.len_utf8();
        }
    }
    out
}

pub(crate) fn write_pivot_cache_def_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    cache: &PivotCache,
    records_rel_id: &str,
    ooxml_cache_id: u32,
) -> Result<(), crate::grid::GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let date_1904 = wb.date_1904();
    let rec_count = cache.records.len().to_string();
    let refreshed_by = escape_ooxml_text(&cache.refreshed_by);
    let schema = build_cache_xml_schema(wb, cache);

    let mut root = w
        .create_element("pivotCacheDefinition")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("xmlns:r", NS_REL))
        .with_attribute(("r:id", records_rel_id))
        .with_attribute(("refreshedBy", refreshed_by.as_str()))
        .with_attribute(("createdVersion", "8"))
        .with_attribute(("refreshedVersion", "8"))
        .with_attribute(("minRefreshableVersion", "3"))
        .with_attribute(("recordCount", rec_count.as_str()));
    let refreshed_date_str;
    if let Some(d) = cache.refreshed_date_serial {
        refreshed_date_str = format_number(d);
        root = root.with_attribute(("refreshedDate", refreshed_date_str.as_str()));
    }

    root.write_inner_content(|w| {
        let model_fallback = if cache.source_model_table.is_some() {
            let tbl_ref = cache
                .source_model_table
                .as_deref()
                .and_then(|name| wb.data_model().table(name));
            let valid_sheet_ref = tbl_ref.and_then(|t| {
                let s = t.source_sheet.as_deref()?;
                let r = t.source_ref.as_deref()?;
                let idx = wb.sheet_index(s)?;
                Some((wb.sheet_by_index(idx).name().to_string(), r.to_string()))
            });
            valid_sheet_ref.or_else(|| {
                wb.sheet_names()
                    .first()
                    .map(|first| ((*first).to_string(), "A1:A1".to_string()))
            })
        } else {
            None
        };
        let src_type = if model_fallback.is_some() {
            "worksheet"
        } else {
            cache.source_type.as_ooxml_str()
        };
        w.create_element("cacheSource")
            .with_attribute(("type", src_type))
            .write_inner_content(|w| {
                if let Some((ref sh, ref rf)) = model_fallback {
                    let esc_rf = escape_ooxml_text(rf);
                    let esc_sh = escape_ooxml_text(sh);
                    w.create_element("worksheetSource")
                        .with_attribute(("ref", esc_rf.as_str()))
                        .with_attribute(("sheet", esc_sh.as_str()))
                        .write_empty()?;
                } else if src_type == "worksheet" {
                    let mut ws_el = w.create_element("worksheetSource");
                    let esc_table;
                    let esc_sheet;
                    let ref_str;
                    if let Some(tbl) = cache.source_table.as_deref() {
                        esc_table = escape_ooxml_text(tbl);
                        ws_el = ws_el.with_attribute(("name", esc_table.as_str()));
                    } else if let Some((tl, br)) = cache.source_range {
                        ref_str = format_a1_range(tl, br);
                        esc_sheet = escape_ooxml_text(&cache.source_sheet);
                        ws_el = ws_el
                            .with_attribute(("ref", ref_str.as_str()))
                            .with_attribute(("sheet", esc_sheet.as_str()));
                    }
                    ws_el.write_empty()?;
                }
                Ok(())
            })?;

        struct EmittedCalcItem {
            fld_idx: usize,
            item_idx: usize,
            field_name: String,
            formula: String,
            labels: Vec<String>,
        }
        let mut emitted_calc_items: Vec<EmittedCalcItem> = Vec::new();
        let fcount = schema.fields.len().to_string();
        w.create_element("cacheFields")
            .with_attribute(("count", fcount.as_str()))
            .write_inner_content(|w| {
                for (schema_fld_idx, sf) in schema.fields.iter().enumerate() {
                    let esc_name = escape_ooxml_text(&sf.name);
                    match &sf.kind {
                        SchemaFieldKind::CalcField { formula } => {
                            let clean_f = formula.strip_prefix('=').unwrap_or(formula);
                            let esc_formula = escape_ooxml_text(clean_f);
                            w.create_element("cacheField")
                                .with_attribute(("name", esc_name.as_str()))
                                .with_attribute(("numFmtId", "0"))
                                .with_attribute(("formula", esc_formula.as_str()))
                                .with_attribute(("databaseField", "0"))
                                .write_empty()?;
                        }
                        SchemaFieldKind::DateLevel {
                            base_idx,
                            kind,
                            raw_start,
                            raw_end,
                            eff_start,
                            eff_end,
                            group_items,
                        } => {
                            w.create_element("cacheField")
                                .with_attribute(("name", esc_name.as_str()))
                                .with_attribute(("numFmtId", "0"))
                                .with_attribute(("databaseField", "0"))
                                .write_inner_content(|w| {
                                    let base_s = base_idx.to_string();
                                    w.create_element("fieldGroup")
                                        .with_attribute(("base", base_s.as_str()))
                                        .write_inner_content(|w| {
                                            let start_s =
                                                format_iso_date_serial(*eff_start, date_1904);
                                            let end_s = format_iso_date_serial(*eff_end, date_1904);
                                            let mut rp = w.create_element("rangePr");
                                            if raw_start.is_some() {
                                                rp = rp.with_attribute(("autoStart", "0"));
                                            }
                                            if raw_end.is_some() {
                                                rp = rp.with_attribute(("autoEnd", "0"));
                                            }
                                            rp = rp
                                                .with_attribute(("groupBy", kind.as_ooxml_str()))
                                                .with_attribute(("startDate", start_s.as_str()))
                                                .with_attribute(("endDate", end_s.as_str()));
                                            rp.write_empty()?;
                                            let gcnt = group_items.len().to_string();
                                            w.create_element("groupItems")
                                                .with_attribute(("count", gcnt.as_str()))
                                                .write_inner_content(|w| {
                                                    for item in group_items {
                                                        let esc_v = escape_ooxml_text(item);
                                                        w.create_element("s")
                                                            .with_attribute(("v", esc_v.as_str()))
                                                            .write_empty()?;
                                                    }
                                                    Ok(())
                                                })?;
                                            Ok(())
                                        })?;
                                    Ok(())
                                })?;
                        }
                        SchemaFieldKind::Base {
                            base_idx,
                            date_par_xml_idx,
                            num_group,
                        } => {
                            let field = &cache.fields[*base_idx];
                            let existing_labels: Vec<String> = field
                                .shared_items
                                .iter()
                                .map(|v| v.display_string(date_1904))
                                .collect();
                            let field_calc_items = collect_cache_calc_items_for_field(
                                wb,
                                cache.id,
                                &field.name,
                                &existing_labels,
                            );
                            for (off, (_cname, cformula)) in field_calc_items.iter().enumerate() {
                                emitted_calc_items.push(EmittedCalcItem {
                                    fld_idx: schema_fld_idx,
                                    item_idx: field.shared_items.len() + off,
                                    field_name: field.name.clone(),
                                    formula: cformula.clone(),
                                    labels: existing_labels.clone(),
                                });
                            }
                            let nf_str = field.num_fmt_id.to_string();
                            let mut cf_el = w
                                .create_element("cacheField")
                                .with_attribute(("name", esc_name.as_str()))
                                .with_attribute(("numFmtId", nf_str.as_str()));
                            let esc_formula;
                            if let Some(ref f) = field.formula {
                                let clean_f = f.strip_prefix('=').unwrap_or(f);
                                esc_formula = escape_ooxml_text(clean_f);
                                cf_el = cf_el.with_attribute(("formula", esc_formula.as_str()));
                            }
                            if !field.database_field {
                                cf_el = cf_el.with_attribute(("databaseField", "0"));
                            }
                            if !field.database_field
                                && field.shared_items.is_empty()
                                && field_calc_items.is_empty()
                                && date_par_xml_idx.is_none()
                                && num_group.is_none()
                            {
                                cf_el.write_empty()?;
                                continue;
                            }
                            cf_el.write_inner_content(|w| {
                                let mut si_el = w.create_element("sharedItems");
                                let total_si = field.shared_items.len() + field_calc_items.len();
                                let si_count = total_si.to_string();
                                let min_s;
                                let max_s;
                                if total_si > 0 {
                                    let has_num = field.contains_number;
                                    let has_date = field.contains_date;
                                    let has_str =
                                        field.contains_string || !field_calc_items.is_empty();
                                    let has_blank = field.contains_blank;
                                    let has_bool_or_err = field.shared_items.iter().any(|it| {
                                        matches!(
                                            it,
                                            PivotCacheValue::Boolean(_) | PivotCacheValue::Error(_)
                                        )
                                    });
                                    if !has_str && !has_blank && !has_bool_or_err {
                                        si_el =
                                            si_el.with_attribute(("containsSemiMixedTypes", "0"));
                                    }
                                    if has_date
                                        && !has_num
                                        && !has_str
                                        && !has_blank
                                        && !has_bool_or_err
                                    {
                                        si_el = si_el.with_attribute(("containsNonDate", "0"));
                                    }
                                    if has_date {
                                        si_el = si_el.with_attribute(("containsDate", "1"));
                                    }
                                    if !has_str {
                                        si_el = si_el.with_attribute(("containsString", "0"));
                                    } else {
                                        si_el = si_el.with_attribute(("containsString", "1"));
                                    }
                                    if has_blank {
                                        si_el = si_el.with_attribute(("containsBlank", "1"));
                                    }
                                    if (has_str && (has_num || has_date)) || (has_num && has_date) {
                                        si_el = si_el.with_attribute(("containsMixedTypes", "1"));
                                    }
                                    if has_num {
                                        si_el = si_el.with_attribute(("containsNumber", "1"));
                                        let mut saw_num = false;
                                        let mut all_ints = true;
                                        for item in &field.shared_items {
                                            if let PivotCacheValue::Number(v) = item {
                                                saw_num = true;
                                                if !(v.is_finite()
                                                    && v.fract() == 0.0
                                                    && *v >= i32::MIN as f64
                                                    && *v <= i32::MAX as f64)
                                                {
                                                    all_ints = false;
                                                    break;
                                                }
                                            }
                                        }
                                        if saw_num && all_ints {
                                            si_el = si_el.with_attribute(("containsInteger", "1"));
                                        }
                                    }
                                    if has_date && !has_num {
                                        if let Some(mn) = field.min_value {
                                            if mn.is_finite() {
                                                min_s = format_iso_date_serial(mn, date_1904);
                                                si_el = si_el
                                                    .with_attribute(("minDate", min_s.as_str()));
                                            }
                                        }
                                        if let Some(mx) = field.max_value {
                                            if mx.is_finite() {
                                                max_s = format_iso_date_serial(mx, date_1904);
                                                si_el = si_el
                                                    .with_attribute(("maxDate", max_s.as_str()));
                                            }
                                        }
                                    } else if has_num {
                                        if let Some(mn) = field.min_value {
                                            if mn.is_finite() {
                                                min_s = format_number(mn);
                                                si_el = si_el
                                                    .with_attribute(("minValue", min_s.as_str()));
                                            }
                                        }
                                        if let Some(mx) = field.max_value {
                                            if mx.is_finite() {
                                                max_s = format_number(mx);
                                                si_el = si_el
                                                    .with_attribute(("maxValue", max_s.as_str()));
                                            }
                                        }
                                    }
                                    si_el = si_el.with_attribute(("count", si_count.as_str()));
                                    si_el.write_inner_content(|w| {
                                        for item in &field.shared_items {
                                            write_cache_value_elem(w, item, date_1904)?;
                                        }
                                        for (ci_name, _) in &field_calc_items {
                                            let esc_ci = escape_ooxml_text(ci_name);
                                            w.create_element("s")
                                                .with_attribute(("v", esc_ci.as_str()))
                                                .with_attribute(("f", "1"))
                                                .write_empty()?;
                                        }
                                        Ok(())
                                    })?;
                                } else {
                                    si_el.write_empty()?;
                                }

                                if let Some(par_idx) = date_par_xml_idx {
                                    let par_s = par_idx.to_string();
                                    w.create_element("fieldGroup")
                                        .with_attribute(("par", par_s.as_str()))
                                        .write_empty()?;
                                } else if let Some(ng) = num_group {
                                    let base_s = base_idx.to_string();
                                    w.create_element("fieldGroup")
                                        .with_attribute(("base", base_s.as_str()))
                                        .write_inner_content(|w| {
                                            let start_s = format_number(ng.eff_start);
                                            let end_s = format_number(ng.eff_end);
                                            let int_s = format_number(ng.by);
                                            let mut rp = w.create_element("rangePr");
                                            if ng.raw_start.is_some() {
                                                rp = rp.with_attribute(("autoStart", "0"));
                                            }
                                            if ng.raw_end.is_some() {
                                                rp = rp.with_attribute(("autoEnd", "0"));
                                            }
                                            rp = rp
                                                .with_attribute(("groupBy", "range"))
                                                .with_attribute(("startNum", start_s.as_str()))
                                                .with_attribute(("endNum", end_s.as_str()))
                                                .with_attribute(("groupInterval", int_s.as_str()));
                                            rp.write_empty()?;
                                            let gcnt = ng.group_items.len().to_string();
                                            w.create_element("groupItems")
                                                .with_attribute(("count", gcnt.as_str()))
                                                .write_inner_content(|w| {
                                                    for item in &ng.group_items {
                                                        let esc_v = escape_ooxml_text(item);
                                                        w.create_element("s")
                                                            .with_attribute(("v", esc_v.as_str()))
                                                            .write_empty()?;
                                                    }
                                                    Ok(())
                                                })?;
                                            Ok(())
                                        })?;
                                }
                                Ok(())
                            })?;
                        }
                    }
                }
                Ok(())
            })?;

        if !emitted_calc_items.is_empty() {
            let ci_cnt = emitted_calc_items.len().to_string();
            w.create_element("calculatedItems")
                .with_attribute(("count", ci_cnt.as_str()))
                .write_inner_content(|w| {
                    for ci in &emitted_calc_items {
                        let xl_f =
                            format_excel_calc_item_formula(&ci.field_name, &ci.formula, &ci.labels);
                        let esc_f = escape_ooxml_text(&xl_f);
                        let fld_s = ci.fld_idx.to_string();
                        let item_s = ci.item_idx.to_string();
                        w.create_element("calculatedItem")
                            .with_attribute(("formula", esc_f.as_str()))
                            .write_inner_content(|w| {
                                w.create_element("pivotArea")
                                    .with_attribute(("cacheIndex", "1"))
                                    .with_attribute(("outline", "0"))
                                    .with_attribute(("fieldPosition", "0"))
                                    .write_inner_content(|w| {
                                        w.create_element("references")
                                            .with_attribute(("count", "1"))
                                            .write_inner_content(|w| {
                                                w.create_element("reference")
                                                    .with_attribute(("field", fld_s.as_str()))
                                                    .with_attribute(("count", "1"))
                                                    .write_inner_content(|w| {
                                                        w.create_element("x")
                                                            .with_attribute(("v", item_s.as_str()))
                                                            .write_empty()?;
                                                        Ok(())
                                                    })?;
                                                Ok(())
                                            })?;
                                        Ok(())
                                    })?;
                                Ok(())
                            })?;
                    }
                    Ok(())
                })?;
        }

        let meta = PivotCacheExtMeta {
            source_type: cache.source_type,
            source_sheet: cache.source_sheet.clone(),
            source_range: cache.source_range,
            source_table: cache.source_table.clone(),
            source_model_table: cache.source_model_table.clone(),
            fields_meta: cache
                .fields
                .iter()
                .map(|f| PivotCacheFieldExtMeta {
                    name: f.name.clone(),
                    num_format: f.num_format.clone(),
                    grouping: f.grouping.clone(),
                    formula: f.formula.clone(),
                    database_field: f.database_field,
                })
                .collect(),
        };
        let x14_cid_s = ooxml_cache_id.to_string();
        let meta_json = serde_json::to_string(&meta).ok();
        w.create_element("extLst").write_inner_content(|w| {
            w.create_element("ext")
                .with_attribute(("uri", X14_PIVOT_CACHE_EXT_URI))
                .with_attribute(("xmlns:x14", NS_X14))
                .write_inner_content(|w| {
                    w.create_element("x14:pivotCacheDefinition")
                        .with_attribute(("pivotCacheId", x14_cid_s.as_str()))
                        .write_empty()?;
                    Ok(())
                })?;
            if let Some(ref json) = meta_json {
                w.create_element("ext")
                    .with_attribute(("uri", HMS_CACHE_EXT_URI))
                    .with_attribute(("xmlns:hms", NS_HMS))
                    .write_inner_content(|w| {
                        w.create_element("hms:cacheMeta")
                            .with_attribute(("json", json.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
            }
            Ok(())
        })?;
        Ok(())
    })
    .map_err(xml_io_err)?;
    Ok(())
}

pub(crate) fn write_pivot_cache_records_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    cache: &PivotCache,
) -> Result<(), crate::grid::GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    let date_1904 = wb.date_1904();
    let db_cols: Vec<usize> = cache
        .fields
        .iter()
        .enumerate()
        .filter(|(_, f)| f.database_field)
        .map(|(i, _)| i)
        .collect();
    let count_s = cache.records.len().to_string();

    w.create_element("pivotCacheRecords")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("xmlns:r", NS_REL))
        .with_attribute(("count", count_s.as_str()))
        .write_inner_content(|w| {
            for rec in &cache.records {
                w.create_element("r").write_inner_content(|w| {
                    for &col_idx in &db_cols {
                        let val = rec.get(col_idx).unwrap_or(&PivotCacheValue::Missing);
                        if let Some(shared_idx) =
                            find_shared_item_idx(&cache.fields[col_idx].shared_items, val)
                        {
                            let idx_s = shared_idx.to_string();
                            w.create_element("x")
                                .with_attribute(("v", idx_s.as_str()))
                                .write_empty()?;
                        } else {
                            write_cache_value_elem(w, val, date_1904)?;
                        }
                    }
                    Ok(())
                })?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

#[derive(Debug, Clone)]
pub(crate) struct ParsedSyntheticDateField {
    pub(crate) base_raw_idx: usize,
    pub(crate) kind: PivotDateGroupingKind,
    pub(crate) start_serial: Option<f64>,
    pub(crate) end_serial: Option<f64>,
    pub(crate) group_items: Vec<String>,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct ParsedPivotCacheMeta {
    pub(crate) raw_to_kept_idx: HashMap<usize, usize>,
    pub(crate) synthetic_date_fields: HashMap<usize, ParsedSyntheticDateField>,
    pub(crate) group_items_by_kept_idx: HashMap<usize, Vec<String>>,
    pub(crate) all_shared_items_by_kept_idx: HashMap<usize, Vec<String>>,
    pub(crate) calc_items: Vec<PivotCalculatedItem>,
}

#[derive(Debug, Clone)]
pub(crate) struct ParsedPivotCacheDef {
    pub(crate) cache: PivotCache,
    pub(crate) x14_pivot_cache_id: Option<u32>,
    pub(crate) meta: ParsedPivotCacheMeta,
}

pub(crate) fn parse_pivot_cache_def_xml(
    bytes: &[u8],
    cache_id: u32,
    records_bytes: Option<&[u8]>,
    date_1904: bool,
) -> Result<ParsedPivotCacheDef, crate::grid::GridError> {
    let mut cache = PivotCache {
        id: cache_id,
        source_type: PivotTableSourceType::Database,
        source_sheet: String::new(),
        source_range: None,
        source_table: None,
        source_model_table: None,
        fields: Vec::new(),
        records: Vec::new(),
        refreshed_by: "HMS-ECELL".to_string(),
        refreshed_date_serial: None,
    };

    struct RawParsedCacheField {
        field: PivotCacheField,
        group_base_raw_idx: Option<usize>,
        group_date: Option<(PivotDateGroupingKind, Option<f64>, Option<f64>)>,
        group_items: Vec<String>,
        all_shared_item_labels: Vec<String>,
    }

    let mut raw_fields: Vec<RawParsedCacheField> = Vec::new();
    let mut cur_field: Option<RawParsedCacheField> = None;
    let mut in_shared_items = false;
    let mut in_field_group = false;
    let mut in_group_items = false;
    let mut in_calc_items = false;
    let mut in_calc_item = false;
    let mut cur_ci_formula: Option<String> = None;
    let mut cur_ci_field: Option<usize> = None;
    let mut cur_ci_item: Option<usize> = None;
    let mut raw_calc_items: Vec<(usize, usize, String)> = Vec::new();
    let mut ext_meta: Option<PivotCacheExtMeta> = None;
    let mut x14_pivot_cache_id: Option<u32> = None;

    for_each_xml_event(bytes, "pivotCacheDefinition.xml", |ev| {
        let (is_empty, e) = match ev {
            Event::Start(e) => (false, e),
            Event::Empty(e) => (true, e),
            Event::End(e) => {
                match e.name().local_name().as_ref() {
                    "sharedItems" => in_shared_items = false,
                    "groupItems" => in_group_items = false,
                    "fieldGroup" => in_field_group = false,
                    "calculatedItem" => {
                        if let (Some(fidx), Some(iidx), Some(formula)) = (
                            cur_ci_field.take(),
                            cur_ci_item.take(),
                            cur_ci_formula.take(),
                        ) {
                            raw_calc_items.push((fidx, iidx, formula));
                        }
                        in_calc_item = false;
                    }
                    "calculatedItems" => in_calc_items = false,
                    "cacheField" => {
                        if let Some(f) = cur_field.take() {
                            raw_fields.push(f);
                        }
                    }
                    _ => {}
                }
                return Ok(());
            }
            _ => return Ok(()),
        };
        match e.name().local_name().as_ref() {
            "pivotCacheDefinition" => {
                if let Some(x14_cid) = get_attr_u32(&e, "pivotCacheId") {
                    x14_pivot_cache_id = Some(x14_cid);
                }
                if let Some(rb) = get_attr(&e, "refreshedBy") {
                    cache.refreshed_by = unescape_ooxml_text(&rb);
                }
                if let Some(rd) = get_attr_f64(&e, "refreshedDate") {
                    cache.refreshed_date_serial = Some(rd);
                }
            }
            "cacheSource" => {
                if let Some(t) = get_attr(&e, "type") {
                    if let Ok(st) = PivotTableSourceType::parse_flexible(&t) {
                        cache.source_type = st;
                    }
                }
            }
            "worksheetSource" => {
                if let Some(name) = get_attr(&e, "name") {
                    cache.source_table = Some(unescape_ooxml_text(&name));
                }
                if let Some(sheet) = get_attr(&e, "sheet") {
                    cache.source_sheet = unescape_ooxml_text(&sheet);
                }
                if let Some(ref_s) = get_attr(&e, "ref") {
                    cache.source_range = parse_a1_range_ref(&ref_s);
                }
            }
            "cacheField" => {
                let name = get_attr(&e, "name")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                let mut f = PivotCacheField::new(name);
                f.num_fmt_id = get_attr_u32(&e, "numFmtId").unwrap_or(0);
                f.formula = get_attr(&e, "formula").map(|s| unescape_ooxml_text(&s));
                f.database_field = get_attr_bool(&e, "databaseField").unwrap_or(true);
                let rf = RawParsedCacheField {
                    field: f,
                    group_base_raw_idx: None,
                    group_date: None,
                    group_items: Vec::new(),
                    all_shared_item_labels: Vec::new(),
                };
                if is_empty {
                    raw_fields.push(rf);
                } else {
                    cur_field = Some(rf);
                }
            }
            "sharedItems" if cur_field.is_some() => {
                if let Some(ref mut rf) = cur_field {
                    let f = &mut rf.field;
                    f.contains_date = get_attr_bool(&e, "containsDate").unwrap_or(false);
                    f.contains_number = get_attr_bool(&e, "containsNumber").unwrap_or(false);
                    f.contains_string = get_attr_bool(&e, "containsString").unwrap_or(true);
                    f.contains_blank = get_attr_bool(&e, "containsBlank").unwrap_or(false);
                    f.min_value = get_attr_f64(&e, "minValue").or_else(|| {
                        get_attr(&e, "minDate")
                            .and_then(|s| parse_iso_date_to_serial(&s, date_1904))
                    });
                    f.max_value = get_attr_f64(&e, "maxValue").or_else(|| {
                        get_attr(&e, "maxDate")
                            .and_then(|s| parse_iso_date_to_serial(&s, date_1904))
                    });
                }
                if !is_empty {
                    in_shared_items = true;
                }
            }
            "fieldGroup" if cur_field.is_some() => {
                if let Some(ref mut rf) = cur_field {
                    rf.group_base_raw_idx = get_attr_u32(&e, "base").map(|v| v as usize);
                }
                if !is_empty {
                    in_field_group = true;
                }
            }
            "groupItems" if cur_field.is_some() && in_field_group && !is_empty => {
                in_group_items = true;
            }
            "rangePr" if cur_field.is_some() && in_field_group => {
                if let Some(ref mut rf) = cur_field {
                    let gb = get_attr(&e, "groupBy").unwrap_or_default();
                    let start_num = get_attr_f64(&e, "startNum");
                    let end_num = get_attr_f64(&e, "endNum");
                    let interval = get_attr_f64(&e, "groupInterval");
                    if gb.eq_ignore_ascii_case("range")
                        || (gb.is_empty()
                            && (start_num.is_some() || end_num.is_some() || interval.is_some()))
                    {
                        let auto_start = get_attr_bool(&e, "autoStart").unwrap_or(true);
                        let auto_end = get_attr_bool(&e, "autoEnd").unwrap_or(true);
                        let start = (!auto_start).then_some(start_num).flatten();
                        let end = (!auto_end).then_some(end_num).flatten();
                        let by = interval.unwrap_or(1.0);
                        rf.field.grouping = Some(PivotGroupingSpec::Numeric { start, end, by });
                    } else if let Ok(dk) = PivotDateGroupingKind::parse_flexible(&gb) {
                        let auto_start = get_attr_bool(&e, "autoStart").unwrap_or(true);
                        let auto_end = get_attr_bool(&e, "autoEnd").unwrap_or(true);
                        let start_serial = (!auto_start)
                            .then(|| {
                                get_attr(&e, "startDate")
                                    .and_then(|s| parse_iso_date_to_serial(&s, date_1904))
                            })
                            .flatten();
                        let end_serial = (!auto_end)
                            .then(|| {
                                get_attr(&e, "endDate")
                                    .and_then(|s| parse_iso_date_to_serial(&s, date_1904))
                            })
                            .flatten();
                        rf.group_date = Some((dk, start_serial, end_serial));
                        rf.field.grouping = Some(PivotGroupingSpec::Date {
                            levels: vec![dk],
                            start_serial,
                            end_serial,
                        });
                    }
                }
            }
            tag @ ("m" | "s" | "n" | "b" | "e" | "d") if in_shared_items => {
                if let Some(ref mut rf) = cur_field {
                    let is_calc_member = get_attr_bool(&e, "f").unwrap_or(false);
                    if let Some(val) = parse_cache_value_tag(tag, &e, date_1904) {
                        rf.all_shared_item_labels
                            .push(val.display_string(date_1904));
                        if !is_calc_member {
                            rf.field.shared_items.push(val);
                        }
                    } else {
                        let raw_s = get_attr(&e, "v")
                            .map(|s| unescape_ooxml_text(&s))
                            .unwrap_or_default();
                        rf.all_shared_item_labels.push(raw_s);
                    }
                }
            }
            "s" if in_group_items => {
                if let Some(ref mut rf) = cur_field {
                    let val = get_attr(&e, "v")
                        .map(|s| unescape_ooxml_text(&s))
                        .unwrap_or_default();
                    rf.group_items.push(val);
                }
            }
            "calculatedItems" if !is_empty => {
                in_calc_items = true;
            }
            "calculatedItem" if in_calc_items && !is_empty => {
                in_calc_item = true;
                cur_ci_formula = get_attr(&e, "formula").map(|s| unescape_ooxml_text(&s));
                cur_ci_field = None;
                cur_ci_item = None;
            }
            "reference" if in_calc_item => {
                if let Some(fld) = get_attr_u32(&e, "field") {
                    cur_ci_field = Some(fld as usize);
                }
            }
            "x" if in_calc_item && cur_ci_item.is_none() => {
                if let Some(idx) = get_attr_u32(&e, "v") {
                    cur_ci_item = Some(idx as usize);
                }
            }
            "cacheMeta" => {
                if let Some(json) = get_attr(&e, "json") {
                    if let Ok(meta) = serde_json::from_str::<PivotCacheExtMeta>(&json) {
                        ext_meta = Some(meta);
                    }
                }
            }
            _ => {}
        }
        Ok(())
    })?;

    type BaseDateLevelsAcc = (Vec<PivotDateGroupingKind>, Option<f64>, Option<f64>);
    let mut raw_to_kept_idx: HashMap<usize, usize> = HashMap::new();
    let mut synthetic_date_fields: HashMap<usize, ParsedSyntheticDateField> = HashMap::new();
    let mut group_items_by_kept_idx: HashMap<usize, Vec<String>> = HashMap::new();
    let mut all_shared_items_by_kept_idx: HashMap<usize, Vec<String>> = HashMap::new();
    let mut raw_all_shared_items: HashMap<usize, Vec<String>> = HashMap::new();
    let mut raw_field_names: Vec<String> = Vec::with_capacity(raw_fields.len());
    let mut base_date_levels: HashMap<usize, BaseDateLevelsAcc> = HashMap::new();

    for (raw_idx, rf) in raw_fields.into_iter().enumerate() {
        raw_field_names.push(rf.field.name.clone());
        raw_all_shared_items.insert(raw_idx, rf.all_shared_item_labels.clone());
        let is_syn_date = !rf.field.database_field
            && rf.field.formula.is_none()
            && rf.group_base_raw_idx.is_some()
            && rf.group_date.is_some();
        if is_syn_date {
            let base_raw = rf.group_base_raw_idx.expect("checked");
            let (dk, s_ser, e_ser) = rf.group_date.expect("checked");
            synthetic_date_fields.insert(
                raw_idx,
                ParsedSyntheticDateField {
                    base_raw_idx: base_raw,
                    kind: dk,
                    start_serial: s_ser,
                    end_serial: e_ser,
                    group_items: rf.group_items,
                },
            );
            let entry = base_date_levels
                .entry(base_raw)
                .or_insert_with(|| (Vec::new(), s_ser, e_ser));
            if !entry.0.contains(&dk) {
                entry.0.push(dk);
            }
            if entry.1.is_none() {
                entry.1 = s_ser;
            }
            if entry.2.is_none() {
                entry.2 = e_ser;
            }
        } else {
            let kept_idx = cache.fields.len();
            raw_to_kept_idx.insert(raw_idx, kept_idx);
            if !rf.group_items.is_empty() {
                group_items_by_kept_idx.insert(kept_idx, rf.group_items);
            }
            if !rf.all_shared_item_labels.is_empty() {
                all_shared_items_by_kept_idx.insert(kept_idx, rf.all_shared_item_labels);
            }
            cache.fields.push(rf.field);
        }
    }

    let mut parsed_calc_items: Vec<PivotCalculatedItem> = Vec::new();
    for (fld_idx, item_idx, formula) in raw_calc_items {
        if let (Some(fname), Some(item_name)) = (
            raw_field_names.get(fld_idx),
            raw_all_shared_items
                .get(&fld_idx)
                .and_then(|v| v.get(item_idx)),
        ) {
            if !item_name.is_empty() && !formula.is_empty() {
                parsed_calc_items.push(PivotCalculatedItem {
                    field_name: fname.clone(),
                    name: item_name.clone(),
                    formula,
                });
            }
        }
    }

    for (base_raw, (mut lvls, s_ser, e_ser)) in base_date_levels {
        if let Some(&kept_idx) = raw_to_kept_idx.get(&base_raw) {
            if cache.fields[kept_idx].grouping.is_none() {
                lvls.sort_by_key(|dk| match dk {
                    PivotDateGroupingKind::Year => 0u8,
                    PivotDateGroupingKind::Quarter => 1u8,
                    PivotDateGroupingKind::Month => 2u8,
                    PivotDateGroupingKind::Day => 3u8,
                });
                cache.fields[kept_idx].grouping = Some(PivotGroupingSpec::Date {
                    levels: lvls,
                    start_serial: s_ser,
                    end_serial: e_ser,
                });
            }
        }
    }

    if let Some(meta) = ext_meta {
        cache.source_type = meta.source_type;
        cache.source_sheet = meta.source_sheet;
        cache.source_range = meta.source_range;
        cache.source_table = meta.source_table;
        cache.source_model_table = meta.source_model_table;
        for fm in meta.fields_meta {
            if let Some(field) = cache
                .fields
                .iter_mut()
                .find(|f| f.name.eq_ignore_ascii_case(&fm.name))
            {
                field.num_format = fm.num_format;
                field.grouping = fm.grouping;
                field.formula = fm.formula;
                field.database_field = fm.database_field;
            }
        }
    }

    if let Some(rec_bytes) = records_bytes {
        let db_cols: Vec<usize> = cache
            .fields
            .iter()
            .enumerate()
            .filter(|(_, f)| f.database_field)
            .map(|(i, _)| i)
            .collect();
        let mut cur_row: Option<Vec<PivotCacheValue>> = None;
        let mut col_cursor = 0usize;

        for_each_xml_event(rec_bytes, "pivotCacheRecords.xml", |ev| {
            match ev {
                Event::Start(e) if e.name().local_name().as_ref() == "r" => {
                    cur_row = Some(vec![PivotCacheValue::Missing; cache.fields.len()]);
                    col_cursor = 0;
                }
                Event::Empty(e) if e.name().local_name().as_ref() == "r" => {
                    cache
                        .records
                        .push(vec![PivotCacheValue::Missing; cache.fields.len()]);
                }
                Event::End(e) if e.name().local_name().as_ref() == "r" => {
                    if let Some(row) = cur_row.take() {
                        cache.records.push(row);
                    }
                }
                Event::Start(e) | Event::Empty(e) if cur_row.is_some() => {
                    let tag = e.name().local_name();
                    let col_idx = db_cols.get(col_cursor).copied();
                    col_cursor += 1;
                    if let (Some(row), Some(ci)) = (cur_row.as_mut(), col_idx) {
                        let val = if tag.as_ref() == "x" {
                            get_attr_u32(&e, "v")
                                .and_then(|idx| cache.fields[ci].shared_items.get(idx as usize))
                                .cloned()
                                .unwrap_or(PivotCacheValue::Missing)
                        } else {
                            parse_cache_value_tag(tag.as_ref(), &e, date_1904)
                                .unwrap_or(PivotCacheValue::Missing)
                        };
                        row[ci] = val;
                    }
                }
                _ => {}
            }
            Ok(())
        })?;
    }

    Ok(ParsedPivotCacheDef {
        cache,
        x14_pivot_cache_id,
        meta: ParsedPivotCacheMeta {
            raw_to_kept_idx,
            synthetic_date_fields,
            group_items_by_kept_idx,
            all_shared_items_by_kept_idx,
            calc_items: parsed_calc_items,
        },
    })
}

fn parse_cache_value_tag(
    tag: &str,
    e: &quick_xml::events::BytesStart<'_>,
    date_1904: bool,
) -> Option<PivotCacheValue> {
    match tag {
        "m" => Some(PivotCacheValue::Missing),
        "s" => Some(PivotCacheValue::String(
            get_attr(e, "v")
                .map(|s| unescape_ooxml_text(&s))
                .unwrap_or_default(),
        )),
        "n" => Some(PivotCacheValue::Number(get_attr_f64(e, "v").unwrap_or(0.0))),
        "b" => Some(PivotCacheValue::Boolean(
            get_attr_bool(e, "v").unwrap_or(false),
        )),
        "e" => {
            let err_s = get_attr(e, "v").unwrap_or_default();
            Some(PivotCacheValue::Error(
                ExcelError::parse(&err_s).unwrap_or(ExcelError::Value),
            ))
        }
        "d" => get_attr(e, "v")
            .and_then(|s| parse_iso_date_to_serial(&s, date_1904))
            .map(PivotCacheValue::DateTime)
            .or(Some(PivotCacheValue::Missing)),
        _ => None,
    }
}

// ============================================================================
// PivotTableDefinition Writer & Reader
// ============================================================================

pub(crate) fn write_pivot_table_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    pt: &PivotTable,
    cache: &PivotCache,
    ooxml_cache_id: u32,
    custom_fmt_map: Option<&HashMap<String, u32>>,
) -> Result<(), crate::grid::GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let cid_s = ooxml_cache_id.to_string();
    let esc_name = escape_ooxml_text(&pt.name);
    let date_1904 = wb.date_1904();

    let mut root = w
        .create_element("pivotTableDefinition")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("name", esc_name.as_str()))
        .with_attribute(("cacheId", cid_s.as_str()))
        .with_attribute(("applyNumberFormats", "1"))
        .with_attribute(("applyBorderFormats", "1"))
        .with_attribute(("applyFontFormats", "1"))
        .with_attribute(("applyPatternFormats", "1"))
        .with_attribute(("applyAlignmentFormats", "1"))
        .with_attribute(("applyWidthHeightFormats", "1"))
        .with_attribute(("dataCaption", "Values"))
        .with_attribute(("updatedVersion", "8"))
        .with_attribute(("minRefreshableVersion", "3"))
        .with_attribute(("createdVersion", "8"));
    let eff_layout = if pt.compact_layout {
        PivotReportLayout::Compact
    } else {
        pt.report_layout
    };
    if !pt.row_grand_totals {
        root = root.with_attribute(("rowGrandTotals", "0"));
    }
    if !pt.col_grand_totals {
        root = root.with_attribute(("colGrandTotals", "0"));
    }
    let down = pt.values_in_rows && pt.data_fields.len() > 1;
    if down {
        root = root.with_attribute(("dataOnRows", "1"));
    }
    match eff_layout {
        PivotReportLayout::Compact => {
            root = root
                .with_attribute(("compact", "1"))
                .with_attribute(("outline", "1"))
                .with_attribute(("outlineData", "1"))
                .with_attribute(("compactData", "1"));
        }
        PivotReportLayout::Outline => {
            root = root
                .with_attribute(("compact", "0"))
                .with_attribute(("outline", "1"))
                .with_attribute(("outlineData", "1"))
                .with_attribute(("compactData", "0"));
        }
        PivotReportLayout::Tabular => {
            root = root
                .with_attribute(("compact", "0"))
                .with_attribute(("outline", "0"))
                .with_attribute(("outlineData", "0"))
                .with_attribute(("compactData", "0"));
        }
    }

    let schema = build_cache_xml_schema(wb, cache);
    let find_combined_idx = |fname: &str| -> Option<usize> {
        schema.fields.iter().position(|sf| {
            matches!(
                sf.kind,
                SchemaFieldKind::Base { .. } | SchemaFieldKind::CalcField { .. }
            ) && sf.name.eq_ignore_ascii_case(fname.trim())
        })
    };
    let resolve_pt_field_grouping =
        |spec: &PivotFieldSpec, base_idx: usize| -> Option<PivotGroupingSpec> {
            spec.grouping
                .clone()
                .or_else(|| schema.effective_groupings.get(&base_idx).cloned())
        };
    let field_domain_labels = |xml_idx: usize| -> Vec<String> {
        match &schema.fields[xml_idx].kind {
            SchemaFieldKind::Base {
                base_idx,
                num_group,
                ..
            } => {
                if let Some(ref ng) = num_group {
                    ng.group_items.clone()
                } else {
                    cache.fields[*base_idx]
                        .shared_items
                        .iter()
                        .map(|v| v.display_string(date_1904))
                        .collect()
                }
            }
            SchemaFieldKind::DateLevel { group_items, .. } => group_items.clone(),
            SchemaFieldKind::CalcField { .. } => Vec::new(),
        }
    };
    // The order the field lists its items in. What points at an item counts in it.
    let item_order = |xml_idx: usize| -> Vec<usize> {
        let same = |f: &&PivotFieldSpec, base_idx: usize| {
            f.name.eq_ignore_ascii_case(&cache.fields[base_idx].name)
        };
        match &schema.fields[xml_idx].kind {
            SchemaFieldKind::Base {
                base_idx,
                num_group: None,
                ..
            } => match pt.fields.iter().find(|f| same(f, *base_idx)) {
                Some(f) if resolve_pt_field_grouping(f, *base_idx).is_none() => {
                    pivot_item_order(f, &cache.fields[*base_idx].shared_items, date_1904)
                }
                _ => (0..cache.fields[*base_idx].shared_items.len()).collect(),
            },
            SchemaFieldKind::Base { base_idx, .. }
            | SchemaFieldKind::DateLevel { base_idx, .. } => {
                let mut all: Vec<usize> = (0..field_domain_labels(xml_idx).len()).collect();
                let spec = pt.fields.iter().find(|f| same(f, *base_idx));
                if spec.is_some_and(|f| f.sort_order == Some(SortOrder::Descending)) {
                    all.reverse();
                }
                all
            }
            SchemaFieldKind::CalcField { .. } => Vec::new(),
        }
    };
    let ordered_labels = |xml_idx: usize| -> Vec<String> {
        let labels = field_domain_labels(xml_idx);
        item_order(xml_idx)
            .into_iter()
            .filter_map(|i| labels.get(i).cloned())
            .collect()
    };
    // The one item a page shows, by its place in that order.
    let page_item = |f: &PivotFieldSpec, xml_idx: usize| -> Option<usize> {
        if f.hidden_items.is_empty() && f.selected_items.is_none() {
            return None;
        }
        let labels = ordered_labels(xml_idx);
        let mut shown = (0..labels.len()).filter(|&i| f.allows_item(&labels[i]));
        let first = shown.next()?;
        shown.next().is_none().then_some(first)
    };
    let sorted_by = |f: &PivotFieldSpec| -> Option<usize> {
        let name = f.sort_by_data_field.as_ref()?;
        let named = |d: &PivotDataField| {
            d.caption.eq_ignore_ascii_case(name) || d.field_name.eq_ignore_ascii_case(name)
        };
        pt.data_fields.iter().position(named)
    };
    let write_sort_scope = |w: &mut Writer<&mut W>, data: usize| -> std::io::Result<()> {
        let data = data.to_string();
        w.create_element("autoSortScope").write_inner_content(|w| {
            w.create_element("pivotArea")
                .with_attribute(("dataOnly", "0"))
                .with_attribute(("outline", "0"))
                .with_attribute(("fieldPosition", "0"))
                .write_inner_content(|w| {
                    w.create_element("references")
                        .with_attribute(("count", "1"))
                        .write_inner_content(|w| {
                            w.create_element("reference")
                                .with_attribute(("field", "4294967294"))
                                .with_attribute(("count", "1"))
                                .with_attribute(("selected", "0"))
                                .write_inner_content(|w| {
                                    w.create_element("x")
                                        .with_attribute(("v", data.as_str()))
                                        .write_empty()?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                    Ok(())
                })?;
            Ok(())
        })?;
        Ok(())
    };

    root.write_inner_content(|w| {
        let (loc_tl, loc_br) = pt.location_bounds.unwrap_or((pt.top_left, pt.top_left));
        let ref_str = format_a1_range(loc_tl, loc_br);
        let fhr = pt.first_header_row.to_string();
        let fdr = pt.first_data_row.to_string();
        let fdc = pt.first_data_col.to_string();
        let pages = pt
            .fields
            .iter()
            .filter(|f| f.orientation == PivotFieldOrientation::PageField)
            .count()
            .to_string();
        let mut location = w
            .create_element("location")
            .with_attribute(("ref", ref_str.as_str()))
            .with_attribute(("firstHeaderRow", fhr.as_str()))
            .with_attribute(("firstDataRow", fdr.as_str()))
            .with_attribute(("firstDataCol", fdc.as_str()));
        if pages != "0" {
            location = location
                .with_attribute(("rowPageCount", pages.as_str()))
                .with_attribute(("colPageCount", "1"));
        }
        location.write_empty()?;

        struct XmlAxisLevel {
            xml_fld_idx: usize,
            items: Vec<String>,
        }
        let build_xml_axis = |orient: PivotFieldOrientation| -> Vec<XmlAxisLevel> {
            let mut fspecs: Vec<(usize, &PivotFieldSpec)> = pt
                .fields
                .iter()
                .enumerate()
                .filter(|(_, f)| f.orientation == orient)
                .collect();
            fspecs.sort_by_key(|(orig_i, f)| (f.position, *orig_i));
            let mut levels = Vec::new();
            for (_, fspec) in fspecs {
                let Some(base_idx) = find_combined_idx(&fspec.name) else {
                    continue;
                };
                match resolve_pt_field_grouping(fspec, base_idx) {
                    Some(PivotGroupingSpec::Date {
                        levels: ref d_lvls, ..
                    }) => {
                        for &dk in d_lvls {
                            if let Some(&syn_idx) = schema.date_level_idx.get(&(base_idx, dk)) {
                                levels.push(XmlAxisLevel {
                                    xml_fld_idx: syn_idx,
                                    items: ordered_labels(syn_idx),
                                });
                            }
                        }
                    }
                    Some(PivotGroupingSpec::Numeric { .. }) => {
                        levels.push(XmlAxisLevel {
                            xml_fld_idx: base_idx,
                            items: ordered_labels(base_idx),
                        });
                    }
                    None => {
                        levels.push(XmlAxisLevel {
                            xml_fld_idx: base_idx,
                            items: ordered_labels(base_idx),
                        });
                    }
                }
            }
            levels
        };
        let row_axis_levels = build_xml_axis(PivotFieldOrientation::RowField);
        let col_axis_levels = build_xml_axis(PivotFieldOrientation::ColumnField);
        let innermost_row_xml_idx = row_axis_levels.last().map(|l| l.xml_fld_idx);

        let pf_count = schema.fields.len().to_string();
        w.create_element("pivotFields")
            .with_attribute(("count", pf_count.as_str()))
            .write_inner_content(|w| {
                for sf in &schema.fields {
                    match &sf.kind {
                        SchemaFieldKind::CalcField { .. } => {
                            let is_data = pt
                                .data_fields
                                .iter()
                                .any(|df| df.field_name.eq_ignore_ascii_case(&sf.name));
                            let mut pf = w.create_element("pivotField");
                            if is_data {
                                pf = pf.with_attribute(("dataField", "1"));
                            }
                            pf = pf.with_attribute(("showAll", "0"));
                            pf.write_empty()?;
                        }
                        SchemaFieldKind::DateLevel {
                            base_idx,
                            kind,
                            group_items,
                            ..
                        } => {
                            let base_name = &cache.fields[*base_idx].name;
                            let fspec = pt
                                .fields
                                .iter()
                                .find(|f| f.name.eq_ignore_ascii_case(base_name));
                            let matched_spec = fspec.and_then(|spec| {
                                let eff_g = resolve_pt_field_grouping(spec, *base_idx)?;
                                match eff_g {
                                    PivotGroupingSpec::Date { levels, .. }
                                        if levels.contains(kind) =>
                                    {
                                        let is_last = levels.last() == Some(kind);
                                        Some((spec, is_last))
                                    }
                                    _ => None,
                                }
                            });
                            let mut pf = w.create_element("pivotField");
                            if eff_layout != PivotReportLayout::Compact {
                                pf = pf.with_attribute(("compact", "0"));
                            }
                            if eff_layout == PivotReportLayout::Tabular {
                                pf = pf.with_attribute(("outline", "0"));
                            }
                            if let Some((spec, _)) = matched_spec {
                                if let Some(axis) = spec.orientation.as_ooxml_axis() {
                                    pf = pf.with_attribute(("axis", axis));
                                }
                                if matches!(
                                    spec.orientation,
                                    PivotFieldOrientation::RowField
                                        | PivotFieldOrientation::ColumnField
                                ) {
                                    pf = pf.with_attribute((
                                        "subtotalTop",
                                        if eff_layout == PivotReportLayout::Tabular || spec.subtotals_below {
                                            "0"
                                        } else {
                                            "1"
                                        },
                                    ));
                                }
                                if !spec.show_subtotals {
                                    pf = pf.with_attribute(("defaultSubtotal", "0"));
                                }
                                let xml_fidx = schema.date_level_idx.get(&(*base_idx, *kind)).copied();
                                let is_outer_row_level = spec.orientation == PivotFieldOrientation::RowField
                                    && xml_fidx.is_some()
                                    && xml_fidx != innermost_row_xml_idx;
                                if spec.insert_blank_line || (pt.insert_blank_rows && is_outer_row_level) {
                                    pf = pf.with_attribute(("insertBlankRow", "1"));
                                }
                                if spec.orientation == PivotFieldOrientation::PageField
                                    && !group_items.iter().all(|i| spec.allows_item(i))
                                    && xml_fidx.and_then(|i| page_item(spec, i)).is_none()
                                {
                                    pf = pf
                                        .with_attribute(("multipleItemSelectionAllowed", "1"));
                                }
                                let sorted = spec.sort_order.or_else(|| {
 sorted_by(spec).map(|_| SortOrder::Ascending)
 });
 if let Some(so) = sorted {
                                    pf = pf.with_attribute((
                                        "sortType",
                                        match so {
                                            SortOrder::Ascending => "ascending",
                                            SortOrder::Descending => "descending",
                                        },
                                    ));
                                }
                            }
                            pf = pf.with_attribute(("showAll", "0"));
                            let need_fill_down = matched_spec.is_some_and(|(s, _)| {
                                s.repeat_labels || pt.repeat_all_labels
                            });
                            if let Some((spec, is_last)) = matched_spec.filter(|(s, _)| {
                                matches!(
                                    s.orientation,
                                    PivotFieldOrientation::RowField
                                        | PivotFieldOrientation::ColumnField
                                        | PivotFieldOrientation::PageField
                                ) && !group_items.is_empty()
                            }) {
                                let icnt =
                                    (group_items.len() + usize::from(spec.show_subtotals)).to_string();
                                let xml_fidx = schema.date_level_idx.get(&(*base_idx, *kind));
                                let (xml_fidx, page) = (
                                    xml_fidx.copied().unwrap_or(*base_idx),
                                    spec.orientation == PivotFieldOrientation::PageField,
                                );
                                let one = page && page_item(spec, xml_fidx).is_some();
                                pf.write_inner_content(|w| {
                                    w.create_element("items")
                                        .with_attribute(("count", icnt.as_str()))
                                        .write_inner_content(|w| {
                                            for i in item_order(xml_fidx) {
                                                let disp = &group_items[i];
                                                let idx_s = i.to_string();
                                                let mut it = w
                                                    .create_element("item")
                                                    .with_attribute(("x", idx_s.as_str()));
                                                if is_last && !one && !spec.allows_item(disp) {
                                                    it = it.with_attribute(("h", "1"));
                                                }
                                                if spec.is_item_collapsed(disp) {
                                                    it = it.with_attribute(("sd", "0"));
                                                }
                                                it.write_empty()?;
                                            }
                                            if spec.show_subtotals {
                                                w.create_element("item")
                                                    .with_attribute(("t", "default"))
                                                    .write_empty()?;
                                            }
                                            Ok(())
                                        })?;
                                    if let Some(i) = sorted_by(spec) {
 write_sort_scope(w, i)?;
 }
                                    if need_fill_down {
                                        w.create_element("extLst").write_inner_content(|w| {
                                            w.create_element("ext")
                                                .with_attribute(("uri", "{2946ED86-A175-432a-8AC1-64E0C546D7DE}"))
                                                .with_attribute(("xmlns:x14", NS_X14))
                                                .write_inner_content(|w| {
                                                    w.create_element("x14:pivotField")
                                                        .with_attribute(("fillDownLabels", "1"))
                                                        .write_empty()?;
                                                    Ok(())
                                                })?;
                                            Ok(())
                                        })?;
                                    }
                                    Ok(())
                                })?;
                            } else {
                                pf.write_empty()?;
                            }
                        }
                        SchemaFieldKind::Base {
                            base_idx,
                            num_group,
                            ..
                        } => {
                            let fspec = pt
                                .fields
                                .iter()
                                .find(|f| f.name.eq_ignore_ascii_case(&sf.name));
                            let is_data = pt
                                .data_fields
                                .iter()
                                .any(|df| df.field_name.eq_ignore_ascii_case(&sf.name));
                            let eff_g = fspec
                                .and_then(|s| resolve_pt_field_grouping(s, *base_idx));
                            let is_date_grouped_axis = matches!(
                                eff_g,
                                Some(PivotGroupingSpec::Date { .. })
                            ) && fspec.is_some_and(|s| {
                                matches!(
                                    s.orientation,
                                    PivotFieldOrientation::RowField
                                        | PivotFieldOrientation::ColumnField
                                        | PivotFieldOrientation::PageField
                                )
                            });
                            let mut pf = w.create_element("pivotField");
                            if eff_layout != PivotReportLayout::Compact {
                                pf = pf.with_attribute(("compact", "0"));
                            }
                            if eff_layout == PivotReportLayout::Tabular {
                                pf = pf.with_attribute(("outline", "0"));
                            }
                            if !is_date_grouped_axis {
                                if let Some(spec) = fspec {
                                    if let Some(axis) = spec.orientation.as_ooxml_axis() {
                                        pf = pf.with_attribute(("axis", axis));
                                    }
                                    if matches!(
                                        spec.orientation,
                                        PivotFieldOrientation::RowField
                                            | PivotFieldOrientation::ColumnField
                                    ) {
                                        pf = pf.with_attribute((
                                            "subtotalTop",
                                            if eff_layout == PivotReportLayout::Tabular || spec.subtotals_below {
                                                "0"
                                            } else {
                                                "1"
                                            },
                                        ));
                                    }
                                    if !spec.show_subtotals {
                                        pf = pf.with_attribute(("defaultSubtotal", "0"));
                                    }
                                    let is_outer_row_level = spec.orientation
                                        == PivotFieldOrientation::RowField
                                        && innermost_row_xml_idx != Some(*base_idx);
                                    if spec.insert_blank_line
                                        || (pt.insert_blank_rows && is_outer_row_level)
                                    {
                                        pf = pf.with_attribute(("insertBlankRow", "1"));
                                    }
                                    if spec.orientation == PivotFieldOrientation::PageField
                                        && !field_domain_labels(*base_idx)
                                            .iter()
                                            .all(|i| spec.allows_item(i))
                                        && page_item(spec, *base_idx).is_none()
                                    {
                                        pf = pf.with_attribute((
                                            "multipleItemSelectionAllowed",
                                            "1",
                                        ));
                                    }
                                    let sorted = spec.sort_order.or_else(|| {
 sorted_by(spec).map(|_| SortOrder::Ascending)
 });
 if let Some(so) = sorted {
                                        pf = pf.with_attribute((
                                            "sortType",
                                            match so {
                                                SortOrder::Ascending => "ascending",
                                                SortOrder::Descending => "descending",
                                            },
                                        ));
                                    }
                                }
                            }
                            if is_data {
                                pf = pf.with_attribute(("dataField", "1"));
                            }
                            pf = pf.with_attribute(("showAll", "0"));

                            let use_num_group = matches!(
                                eff_g,
                                Some(PivotGroupingSpec::Numeric { .. })
                            );
                            let cf = &cache.fields[*base_idx];
                            let items_for_pf: Option<(Option<&PivotFieldSpec>, Vec<String>)> =
                                if is_date_grouped_axis {
                                    if cf.shared_items.is_empty() {
                                        None
                                    } else {
                                        Some((
                                            None,
                                            cf.shared_items
                                                .iter()
                                                .map(|v| v.display_string(date_1904))
                                                .collect(),
                                        ))
                                    }
                                } else if let Some(spec) = fspec.filter(|s| {
                                    matches!(
                                        s.orientation,
                                        PivotFieldOrientation::RowField
                                            | PivotFieldOrientation::ColumnField
                                            | PivotFieldOrientation::PageField
                                    )
                                }) {
                                    let labels = if use_num_group {
                                        num_group
                                            .as_ref()
                                            .map(|ng| ng.group_items.clone())
                                            .unwrap_or_default()
                                    } else {
                                        cf.shared_items
                                            .iter()
                                            .map(|v| v.display_string(date_1904))
                                            .collect()
                                    };
                                    if labels.is_empty() {
                                        None
                                    } else {
                                        Some((Some(spec), labels))
                                    }
                                } else {
                                    None
                                };

                            let need_fill_down = fspec.is_some_and(|s| {
                                s.repeat_labels || pt.repeat_all_labels
                            });
                            if let Some((spec_opt, labels)) = items_for_pf {
                                let cache_calc_items = collect_cache_calc_items_for_field(
                                    wb,
                                    cache.id,
                                    &sf.name,
                                    &labels,
                                );
                                let calc_items_for_field: Vec<(usize, &PivotCalculatedItem)> =
                                    cache_calc_items
                                        .iter()
                                        .enumerate()
                                        .filter_map(|(off, (cname, _))| {
                                            pt.calculated_items
                                                .iter()
                                                .find(|ci| {
                                                    ci.field_name.eq_ignore_ascii_case(&sf.name)
                                                        && ci.name.eq_ignore_ascii_case(cname)
                                                })
                                                .map(|ci| (labels.len() + off, ci))
                                        })
                                        .collect();
                                let totals = spec_opt.is_none_or(|s| s.show_subtotals);
                                let icnt = labels.len()
                                    + calc_items_for_field.len()
                                    + usize::from(totals);
                                let icnt = icnt.to_string();
                                let one = spec_opt.is_some_and(|s| {
                                    s.orientation == PivotFieldOrientation::PageField
                                        && page_item(s, *base_idx).is_some()
                                });
                                pf.write_inner_content(|w| {
                                    w.create_element("items")
                                        .with_attribute(("count", icnt.as_str()))
                                        .write_inner_content(|w| {
                                            for i in item_order(*base_idx) {
                                                let Some(disp) = labels.get(i) else {
                                                    continue;
                                                };
                                                let idx_s = i.to_string();
                                                let mut it = w
                                                    .create_element("item")
                                                    .with_attribute(("x", idx_s.as_str()));
                                                if let Some(spec) = spec_opt {
                                                    if !one && !spec.allows_item(disp) {
                                                        it = it.with_attribute(("h", "1"));
                                                    }
                                                    if spec.is_item_collapsed(disp) {
                                                        it = it.with_attribute(("sd", "0"));
                                                    }
                                                }
                                                it.write_empty()?;
                                            }
                                            for &(shared_idx, ci) in &calc_items_for_field {
                                                let idx_s = shared_idx.to_string();
                                                let mut it = w
                                                    .create_element("item")
                                                    .with_attribute(("f", "1"))
                                                    .with_attribute(("x", idx_s.as_str()));
                                                if let Some(spec) = spec_opt {
                                                    if !spec.allows_item(&ci.name) {
                                                        it = it.with_attribute(("h", "1"));
                                                    }
                                                }
                                                it.write_empty()?;
                                            }
                                            if totals {
                                                w.create_element("item")
                                                    .with_attribute(("t", "default"))
                                                    .write_empty()?;
                                            }
                                            Ok(())
                                        })?;
                                    if let Some(i) = spec_opt.and_then(sorted_by) {
 write_sort_scope(w, i)?;
 }
                                    if need_fill_down {
                                        w.create_element("extLst").write_inner_content(|w| {
                                            w.create_element("ext")
                                                .with_attribute(("uri", "{2946ED86-A175-432a-8AC1-64E0C546D7DE}"))
                                                .with_attribute(("xmlns:x14", NS_X14))
                                                .write_inner_content(|w| {
                                                    w.create_element("x14:pivotField")
                                                        .with_attribute(("fillDownLabels", "1"))
                                                        .write_empty()?;
                                                    Ok(())
                                                })?;
                                            Ok(())
                                        })?;
                                    }
                                    Ok(())
                                })?;
                            } else {
                                pf.write_empty()?;
                            }
                        }
                    }
                }
                Ok(())
            })?;

        struct XmlAxisItem {
            item_type: Option<&'static str>,
            i_attr: Option<usize>,
            xs: Vec<usize>,
        }
        let write_axis_items = |w: &mut Writer<&mut W>,
                                tag: &str,
                                items: &[XmlAxisItem]|
         -> std::io::Result<()> {
            let cnt_s = items.len().to_string();
            w.create_element(tag)
                .with_attribute(("count", cnt_s.as_str()))
                .write_inner_content(|w| {
                    for it in items {
                        let mut el = w.create_element("i");
                        let i_s;
                        if let Some(t) = it.item_type {
                            el = el.with_attribute(("t", t));
                        }
                        if let Some(iv) = it.i_attr {
                            i_s = iv.to_string();
                            el = el.with_attribute(("i", i_s.as_str()));
                        }
                        if it.xs.is_empty() {
                            el.write_empty()?;
                        } else {
                            el.write_inner_content(|w| {
                                for &x in &it.xs {
                                    let xs;
                                    let mut xel = w.create_element("x");
                                    if x > 0 {
                                        xs = x.to_string();
                                        xel = xel.with_attribute(("v", xs.as_str()));
                                    }
                                    xel.write_empty()?;
                                }
                                Ok(())
                            })?;
                        }
                    }
                    Ok(())
                })?;
            Ok(())
        };

        let find_axis_label_idx = |lvl: &XmlAxisLevel, lbl: &str| -> Option<usize> {
            lvl.items
                .iter()
                .position(|s| s == lbl)
                .or_else(|| lvl.items.iter().position(|s| s.eq_ignore_ascii_case(lbl)))
        };

        // rowFields & rowItems
        let mut row_indices: Vec<i32> = row_axis_levels
            .iter()
            .map(|l| l.xml_fld_idx as i32)
            .collect();
        if pt.values_in_rows && pt.data_fields.len() > 1 {
            row_indices.push(-2);
        }
        if !row_indices.is_empty() {
            let cnt = row_indices.len().to_string();
            w.create_element("rowFields")
                .with_attribute(("count", cnt.as_str()))
                .write_inner_content(|w| {
                    for x in &row_indices {
                        let xs = x.to_string();
                        w.create_element("field")
                            .with_attribute(("x", xs.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
        }
        let d_len = pt.data_fields.len();
        let has_data_region = loc_br.row >= loc_tl.row + pt.first_data_row
            && loc_br.col >= loc_tl.col + pt.first_data_col;
        let single_empty_axis = [XmlAxisItem {
            item_type: None,
            i_attr: None,
            xs: Vec::new(),
        }];

        if !row_axis_levels.is_empty() {
            let mut r_items: Vec<XmlAxisItem> = Vec::new();
            let mut ok = has_data_region;
            if ok {
                let c0 = loc_tl.col + pt.first_data_col;
                for r in (loc_tl.row + pt.first_data_row)..=loc_br.row {
                    let Some(entry) = pt.cell_entries.get(&CellCoord { row: r, col: c0 }) else {
                        let line = (r - loc_tl.row - pt.first_data_row) as usize;
                        let blank = pt.plan.lines.get(line) == Some(&PivotLine::Blank);
                        match r_items.last().and_then(|i| i.xs.first().copied()) {
                            Some(x) if blank => {
                                r_items.push(XmlAxisItem {
                                    item_type: Some("blank"),
                                    i_attr: None,
                                    xs: vec![x],
                                });
                                continue;
                            }
                            _ => {
                                ok = false;
                                break;
                            }
                        }
                    };
                    let down = pt.values_in_rows && d_len > 1;
                    if entry.is_row_grand_total {
                        let df_i = entry.data_field_idx;
                        let i_attr = (pt.values_in_rows && d_len > 1 && df_i > 0).then_some(df_i);
                        let xs = if pt.values_in_rows && d_len > 1 {
                            vec![df_i]
                        } else {
                            vec![0]
                        };
                        r_items.push(XmlAxisItem {
                            item_type: Some("grand"),
                            i_attr,
                            xs,
                        });
                    } else if entry.row_items.is_empty() {
                        ok = false;
                        break;
                    } else {
                        let mut xs = Vec::new();
                        for (lvl_i, (_, lbl)) in entry.row_items.iter().enumerate() {
                            let Some(ax_lvl) = row_axis_levels.get(lvl_i) else {
                                ok = false;
                                break;
                            };
                            let Some(xi) = find_axis_label_idx(ax_lvl, lbl) else {
                                ok = false;
                                break;
                            };
                            xs.push(xi);
                        }
                        if !ok {
                            break;
                        }
                        let df_i = entry.data_field_idx;
                        if down && !entry.is_row_blank_parent && !entry.is_row_subtotal {
                            xs.push(df_i);
                        }
                        // A total over its lines is no line of its own.
                        let own = entry.is_row_subtotal
                            && (down || eff_layout == PivotReportLayout::Tabular);
                        r_items.push(XmlAxisItem {
                            item_type: own.then_some("default"),
                            i_attr: (pt.values_in_rows && d_len > 1 && df_i > 0).then_some(df_i),
                            xs,
                        });
                    }
                }
            }
            if ok && !r_items.is_empty() {
                write_axis_items(w, "rowItems", &r_items)?;
            } else {
                write_axis_items(w, "rowItems", &single_empty_axis)?;
            }
        } else if pt.values_in_rows && d_len > 1 {
            let r_items: Vec<XmlAxisItem> = (0..d_len)
                .map(|di| XmlAxisItem {
                    item_type: None,
                    i_attr: (di > 0).then_some(di),
                    xs: vec![di],
                })
                .collect();
            write_axis_items(w, "rowItems", &r_items)?;
        } else {
            write_axis_items(w, "rowItems", &single_empty_axis)?;
        }

        // colFields & colItems
        let mut col_indices: Vec<i32> = col_axis_levels
            .iter()
            .map(|l| l.xml_fld_idx as i32)
            .collect();
        if !pt.values_in_rows && pt.data_fields.len() > 1 {
            col_indices.push(-2);
        }
        if !col_indices.is_empty() {
            let cnt = col_indices.len().to_string();
            w.create_element("colFields")
                .with_attribute(("count", cnt.as_str()))
                .write_inner_content(|w| {
                    for x in &col_indices {
                        let xs = x.to_string();
                        w.create_element("field")
                            .with_attribute(("x", xs.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
        }
        if !col_axis_levels.is_empty() {
            let mut c_items: Vec<XmlAxisItem> = Vec::new();
            let mut ok = has_data_region;
            if ok {
                let r0 = loc_tl.row + pt.first_data_row;
                for c in (loc_tl.col + pt.first_data_col)..=loc_br.col {
                    let Some(entry) = pt.cell_entries.get(&CellCoord { row: r0, col: c }) else {
                        ok = false;
                        break;
                    };
                    if entry.is_col_grand_total {
                        let df_i = entry.data_field_idx;
                        let i_attr =
                            (!pt.values_in_rows && d_len > 1 && df_i > 0).then_some(df_i);
                        let xs = if !pt.values_in_rows && d_len > 1 {
                            vec![df_i]
                        } else {
                            vec![0]
                        };
                        c_items.push(XmlAxisItem {
                            item_type: Some("grand"),
                            i_attr,
                            xs,
                        });
                    } else if entry.col_items.is_empty() {
                        ok = false;
                        break;
                    } else {
                        let mut xs = Vec::new();
                        for (lvl_i, (_, lbl)) in entry.col_items.iter().enumerate() {
                            let Some(ax_lvl) = col_axis_levels.get(lvl_i) else {
                                ok = false;
                                break;
                            };
                            let Some(xi) = find_axis_label_idx(ax_lvl, lbl) else {
                                ok = false;
                                break;
                            };
                            xs.push(xi);
                        }
                        if !ok {
                            break;
                        }
                        let df_i = entry.data_field_idx;
                        if !pt.values_in_rows
                            && d_len > 1
                            && !entry.is_col_subtotal
                        {
                            xs.push(df_i);
                        }
                        c_items.push(XmlAxisItem {
                            item_type: entry.is_col_subtotal.then_some("default"),
                            i_attr: (!pt.values_in_rows && d_len > 1 && df_i > 0).then_some(df_i),
                            xs,
                        });
                    }
                }
            }
            if ok && !c_items.is_empty() {
                write_axis_items(w, "colItems", &c_items)?;
            } else {
                write_axis_items(w, "colItems", &single_empty_axis)?;
            }
        } else if !pt.values_in_rows && d_len > 1 {
            let c_items: Vec<XmlAxisItem> = (0..d_len)
                .map(|di| XmlAxisItem {
                    item_type: None,
                    i_attr: (di > 0).then_some(di),
                    xs: vec![di],
                })
                .collect();
            write_axis_items(w, "colItems", &c_items)?;
        } else {
            write_axis_items(w, "colItems", &single_empty_axis)?;
        }

        // pageFields
        let mut page_fields: Vec<(usize, &PivotFieldSpec)> = pt
            .fields
            .iter()
            .enumerate()
            .filter(|(_, f)| f.orientation == PivotFieldOrientation::PageField)
            .collect();
        page_fields.sort_by_key(|(orig_i, f)| (f.position, *orig_i));
        let page_entries: Vec<(usize, &PivotFieldSpec, Option<usize>)> = page_fields
            .into_iter()
            .filter_map(|(_, f)| {
                let base_idx = find_combined_idx(&f.name)?;
                let xml_idx = match resolve_pt_field_grouping(f, base_idx) {
                    Some(PivotGroupingSpec::Date { levels, .. }) => levels
                        .last()
                        .and_then(|dk| schema.date_level_idx.get(&(base_idx, *dk)).copied())
                        .unwrap_or(base_idx),
                    _ => base_idx,
                };
                Some((xml_idx, f, page_item(f, xml_idx)))
            })
            .collect();
        if !page_entries.is_empty() {
            let cnt = page_entries.len().to_string();
            w.create_element("pageFields")
                .with_attribute(("count", cnt.as_str()))
                .write_inner_content(|w| {
                    for (fld_idx, _, item_opt) in &page_entries {
                        let fs = fld_idx.to_string();
                        let is;
                        let mut pf_el = w
                            .create_element("pageField")
                            .with_attribute(("fld", fs.as_str()))
                            .with_attribute(("hier", "-1"));
                        if let Some(ii) = item_opt {
                            is = ii.to_string();
                            pf_el = pf_el.with_attribute(("item", is.as_str()));
                        }
                        pf_el.write_empty()?;
                    }
                    Ok(())
                })?;
        }

        // dataFields
        if !pt.data_fields.is_empty() {
            let df_entries: Vec<(usize, &PivotDataField)> = pt
                .data_fields
                .iter()
                .filter_map(|df| find_combined_idx(&df.field_name).map(|idx| (idx, df)))
                .collect();
            if !df_entries.is_empty() {
                let cnt = df_entries.len().to_string();
                w.create_element("dataFields")
                    .with_attribute(("count", cnt.as_str()))
                    .write_inner_content(|w| {
                        for (fld_idx, df) in &df_entries {
                            let fs = fld_idx.to_string();
                            let cap = escape_ooxml_text(&df.caption);
                            let mut el = w
                                .create_element("dataField")
                                .with_attribute(("name", cap.as_str()))
                                .with_attribute(("fld", fs.as_str()))
                                .with_attribute(("subtotal", df.function.as_ooxml_str()));
                            if let Some(show_as) = df.calculation.as_ooxml_show_data_as() {
                                el = el.with_attribute(("showDataAs", show_as));
                            }
                            let bf_idx_str;
                            let bi_str;
                            if let Some(ref bf) = df.base_field {
                                if let Some(bidx) = find_combined_idx(bf) {
                                    bf_idx_str = bidx.to_string();
                                    el = el.with_attribute(("baseField", bf_idx_str.as_str()));
                                    let bitem_opt: Option<u32> = if let Some(ref bi) = df.base_item {
                                        if bi.eq_ignore_ascii_case("(previous)") {
                                            Some(1_048_828)
                                        } else if bi.eq_ignore_ascii_case("(next)") {
                                            Some(1_048_829)
                                        } else {
                                            cache.fields.get(bidx).and_then(|cf| {
                                                cf.shared_items
                                                    .iter()
                                                    .position(|v| v.display_string(date_1904) == *bi)
                                                    .or_else(|| {
                                                        cf.shared_items.iter().position(|v| {
                                                            v.display_string(date_1904)
                                                                .eq_ignore_ascii_case(bi)
                                                        })
                                                    })
                                            })
                                            .and_then(|i| {
                                                item_order(bidx).iter().position(|&o| o == i)
                                            })
                                            .map(|idx| idx as u32)
                                        }
                                    } else if matches!(
                                        df.calculation,
                                        PivotFieldCalculation::DifferenceFrom
                                            | PivotFieldCalculation::PercentOf
                                            | PivotFieldCalculation::PercentDifferenceFrom
                                    ) {
                                        Some(1_048_832)
                                    } else {
                                        None
                                    };
                                    if let Some(bitem) = bitem_opt {
                                        bi_str = bitem.to_string();
                                        el = el.with_attribute(("baseItem", bi_str.as_str()));
                                    }
                                }
                            }
                            let eff_fmt = df.effective_num_format(None);
                            let nf_id_opt = eff_fmt.as_deref().and_then(|fmt| {
                                reverse_builtin_num_fmt(fmt).or_else(|| {
                                    custom_fmt_map.and_then(|m| m.get(fmt).copied())
                                })
                            });
                            let nf_id_str;
                            if let Some(nf_id) = nf_id_opt {
                                if nf_id != 0 || df.num_format.is_some() {
                                    nf_id_str = nf_id.to_string();
                                    el = el.with_attribute(("numFmtId", nf_id_str.as_str()));
                                }
                            }
                            let x14_show = df.calculation.as_x14_pivot_show_as();
                            if let Some(pivot_show_as) = x14_show {
                                el.write_inner_content(|w| {
                                    w.create_element("extLst").write_inner_content(|w| {
                                        w.create_element("ext")
                                            .with_attribute(("uri", X14_DATAFIELD_EXT_URI))
                                            .with_attribute(("xmlns:x14", NS_X14))
                                            .write_inner_content(|w| {
                                                w.create_element("x14:dataField")
                                                    .with_attribute((
                                                        "pivotShowAs",
                                                        pivot_show_as,
                                                    ))
                                                    .write_empty()?;
                                                Ok(())
                                            })?;
                                        Ok(())
                                    })?;
                                    Ok(())
                                })?;
                            } else {
                                el.write_empty()?;
                            }
                        }
                        Ok(())
                    })?;
            }
        }

        // pivotTableStyleInfo
        let st_name = escape_ooxml_text(&pt.style.name);
        w.create_element("pivotTableStyleInfo")
            .with_attribute(("name", st_name.as_str()))
            .with_attribute((
                "showRowHeaders",
                if pt.style.show_row_headers { "1" } else { "0" },
            ))
            .with_attribute((
                "showColHeaders",
                if pt.style.show_col_headers { "1" } else { "0" },
            ))
            .with_attribute((
                "showRowStripes",
                if pt.style.show_row_stripes { "1" } else { "0" },
            ))
            .with_attribute((
                "showColStripes",
                if pt.style.show_col_stripes { "1" } else { "0" },
            ))
            .with_attribute((
                "showLastColumn",
                if pt.style.show_last_column { "1" } else { "0" },
            ))
            .write_empty()?;

        // Collect filters for <filters> XML element
        let mut xml_filters: Vec<(usize, &PivotFieldFilter)> = Vec::new();
        for fspec in &pt.fields {
            if !fspec.filters.is_empty() {
                if let Some(fld_idx) = find_combined_idx(&fspec.name) {
                    for flt in &fspec.filters {
                        xml_filters.push((fld_idx, flt));
                    }
                }
            }
        }
        if !xml_filters.is_empty() {
            let fcnt = xml_filters.len().to_string();
            w.create_element("filters")
                .with_attribute(("count", fcnt.as_str()))
                .write_inner_content(|w| {
                    for (fi, (fld_idx, flt)) in xml_filters.iter().enumerate() {
                        let fld_s = fld_idx.to_string();
                        let id_s = (fi + 1).to_string();
                        let m_idx = flt
                            .data_field
                            .as_deref()
                            .and_then(|dn| {
                                pt.data_fields.iter().position(|d| {
                                    d.caption.eq_ignore_ascii_case(dn)
                                        || d.field_name.eq_ignore_ascii_case(dn)
                                })
                            })
                            .unwrap_or(0)
                            .to_string();
                        let v1_esc = escape_ooxml_text(&flt.value1);
                        let v2_esc = flt.value2.as_deref().map(escape_ooxml_text);
                        let cf_v1_str = match flt.filter_type {
                            PivotFilterType::LabelBeginsWith => format!("{}*", flt.value1),
                            PivotFilterType::LabelEndsWith => format!("*{}", flt.value1),
                            PivotFilterType::LabelContains | PivotFilterType::LabelNotContains => {
                                format!("*{}*", flt.value1)
                            }
                            _ => flt.value1.clone(),
                        };
                        let cf_v1_esc = escape_ooxml_text(&cf_v1_str);
                        let mut fel = w
                            .create_element("filter")
                            .with_attribute(("fld", fld_s.as_str()))
                            .with_attribute(("type", flt.filter_type.as_ooxml_type()))
                            .with_attribute(("evalOrder", "-1"))
                            .with_attribute(("id", id_s.as_str()));
                        if flt.filter_type.is_label_filter() {
                            fel = fel.with_attribute(("stringValue1", v1_esc.as_str()));
                            if let Some(ref s2) = v2_esc {
                                fel = fel.with_attribute(("stringValue2", s2.as_str()));
                            }
                        } else {
                            fel = fel.with_attribute(("iMeasureFld", m_idx.as_str()));
                        }
                        fel.write_inner_content(|w| {
                            w.create_element("autoFilter")
                                .with_attribute(("ref", "A1"))
                                .write_inner_content(|w| {
                                    w.create_element("filterColumn")
                                        .with_attribute(("colId", "0"))
                                        .write_inner_content(|w| {
                                            match flt.filter_type {
                                                PivotFilterType::TopCount
                                                | PivotFilterType::BottomCount
                                                | PivotFilterType::TopPercent
                                                | PivotFilterType::BottomPercent => {
                                                    let mut t10 = w
                                                        .create_element("top10")
                                                        .with_attribute(("val", v1_esc.as_str()))
                                                        .with_attribute(("filterVal", v1_esc.as_str()));
                                                    if matches!(
                                                        flt.filter_type,
                                                        PivotFilterType::BottomCount
                                                            | PivotFilterType::BottomPercent
                                                    ) {
                                                        t10 = t10.with_attribute(("top", "0"));
                                                    }
                                                    if matches!(
                                                        flt.filter_type,
                                                        PivotFilterType::TopPercent
                                                            | PivotFilterType::BottomPercent
                                                    ) {
                                                        t10 = t10.with_attribute(("percent", "1"));
                                                    }
                                                    t10.write_empty()?;
                                                }
                                                _ => {
                                                    let mut cflts = w.create_element("customFilters");
                                                    if v2_esc.is_some() {
                                                        cflts = cflts.with_attribute(("and", "1"));
                                                    }
                                                    cflts.write_inner_content(|w| {
                                                        let op1 = match flt.filter_type {
                                                            PivotFilterType::LabelNotEquals
                                                            | PivotFilterType::ValueNotEquals
                                                            | PivotFilterType::LabelNotContains => "notEqual",
                                                            PivotFilterType::LabelGreaterThan
                                                            | PivotFilterType::ValueGreaterThan => "greaterThan",
                                                            PivotFilterType::ValueGreaterOrEqual
                                                            | PivotFilterType::LabelBetween
                                                            | PivotFilterType::ValueBetween => {
                                                                "greaterThanOrEqual"
                                                            }
                                                            PivotFilterType::LabelLessThan
                                                            | PivotFilterType::ValueLessThan => "lessThan",
                                                            PivotFilterType::ValueLessOrEqual => {
                                                                "lessThanOrEqual"
                                                            }
                                                            _ => "equal",
                                                        };
                                                        w.create_element("customFilter")
                                                            .with_attribute(("operator", op1))
                                                            .with_attribute(("val", cf_v1_esc.as_str()))
                                                            .write_empty()?;
                                                        if let Some(ref v2) = v2_esc {
                                                            w.create_element("customFilter")
                                                                .with_attribute(("operator", "lessThanOrEqual"))
                                                                .with_attribute(("val", v2.as_str()))
                                                                .write_empty()?;
                                                        }
                                                        Ok(())
                                                    })?;
                                                }
                                            }
                                            Ok(())
                                        })?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                    }
                    Ok(())
                })?;
        }

        let meta = PivotTableExtMeta {
            name: pt.name.clone(),
            top_left: pt.top_left,
            fields: pt.fields.clone(),
            data_fields: pt.data_fields.clone(),
            calculated_fields: pt.calculated_fields.clone(),
            calculated_items: pt.calculated_items.clone(),
            row_grand_totals: pt.row_grand_totals,
            col_grand_totals: pt.col_grand_totals,
            style: pt.style.clone(),
            compact_layout: pt.compact_layout,
            report_layout: pt.report_layout,
            repeat_all_labels: pt.repeat_all_labels,
            insert_blank_rows: pt.insert_blank_rows,
            values_in_rows: pt.values_in_rows,
            location_bounds: pt.location_bounds,
            occupied_bounds: pt.occupied_bounds,
            first_header_row: pt.first_header_row,
            first_data_row: pt.first_data_row,
            first_data_col: pt.first_data_col,
        };
        if let Ok(json) = serde_json::to_string(&meta) {
            w.create_element("extLst").write_inner_content(|w| {
                w.create_element("ext")
                    .with_attribute(("uri", "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}"))
                    .with_attribute(("xmlns:x14", NS_X14))
                    .write_inner_content(|w| {
                        let mut more = w.create_element("x14:pivotTableDefinition");
                        if pt.repeat_all_labels {
                            more = more.with_attribute(("fillDownLabelsDefault", "1"));
                        }
                        more.with_attribute(("hideValuesRow", "1")).write_empty()?;
                        Ok(())
                    })?;
                w.create_element("ext")
                    .with_attribute(("uri", HMS_PIVOT_EXT_URI))
                    .with_attribute(("xmlns:hms", NS_HMS))
                    .write_inner_content(|w| {
                        w.create_element("hms:pivotMeta")
                            .with_attribute(("json", json.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                Ok(())
            })?;
        }

        Ok(())
    })
    .map_err(xml_io_err)?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
pub(crate) fn parse_pivot_table_xml(
    bytes: &[u8],
    sheet: &str,
    id: u32,
    mapped_cache_id: u32,
    cache: Option<&PivotCache>,
    cache_meta: Option<&ParsedPivotCacheMeta>,
    date_1904: bool,
    num_fmt_by_id: Option<&HashMap<u32, String>>,
) -> Result<PivotTable, crate::grid::GridError> {
    let mut pt = PivotTable::new(
        id,
        format!("PivotTable{id}"),
        mapped_cache_id,
        sheet.to_string(),
        CellCoord { row: 0, col: 0 },
    );

    struct RawPivotField {
        show_subtotals: bool,
        subtotals_below: bool,
        sort_order: Option<SortOrder>,
        /// What stands on each place of the list.
        items: Vec<usize>,
        by_value: Option<usize>,
        hidden_item_indices: Vec<usize>,
        collapsed_item_indices: Vec<usize>,
        insert_blank_line: bool,
        repeat_labels: bool,
    }

    struct RawXmlFilter {
        fld: usize,
        filter_type: PivotFilterType,
        measure_fld: Option<usize>,
        value1: String,
        value2: Option<String>,
    }

    let mut raw_pfields: Vec<RawPivotField> = Vec::new();
    let mut raw_filters: Vec<RawXmlFilter> = Vec::new();
    let mut cur_filter: Option<(usize, String, Option<usize>)> = None;
    let mut cur_flt_vals: Vec<(Option<String>, String)> = Vec::new();
    let mut cur_flt_attr_vals: Vec<String> = Vec::new();
    let mut cur_pfield_idx: Option<usize> = None;
    let mut in_pf_items = false;
    let mut in_sort_scope = false;
    let mut raw_row_indices: Vec<i32> = Vec::new();
    let mut raw_col_indices: Vec<i32> = Vec::new();
    let mut raw_page_entries: Vec<(usize, Option<usize>)> = Vec::new();
    struct RawDataField {
        name: String,
        fld_idx: usize,
        subtotal: ConsolidationFunction,
        calculation: PivotFieldCalculation,
        base_field_idx: Option<usize>,
        base_item_idx: Option<u32>,
        num_fmt_id: Option<u32>,
    }
    let mut raw_dfields: Vec<RawDataField> = Vec::new();
    let mut in_row_fields = false;
    let mut in_col_fields = false;
    let mut in_page_fields = false;
    let mut in_data_fields = false;
    let mut in_pt_calc_items = false;
    let mut in_pt_calc_item = false;
    let mut cur_pt_ci_formula: Option<String> = None;
    let mut cur_pt_ci_field: Option<usize> = None;
    let mut cur_pt_ci_item: Option<usize> = None;
    let mut raw_pt_calc_items: Vec<(usize, usize, String)> = Vec::new();
    let mut cur_df: Option<RawDataField> = None;
    let mut ext_meta: Option<PivotTableExtMeta> = None;

    for_each_xml_event(bytes, "pivotTable.xml", |ev| {
        let (is_empty, e) = match ev {
            Event::Start(e) => (false, e),
            Event::Empty(e) => (true, e),
            Event::End(e) => {
                match e.name().local_name().as_ref() {
                    "items" => in_pf_items = false,
                    "autoSortScope" => in_sort_scope = false,
                    "pivotField" => {
                        in_pf_items = false;
                        cur_pfield_idx = None;
                    }
                    "rowFields" => in_row_fields = false,
                    "colFields" => in_col_fields = false,
                    "pageFields" => in_page_fields = false,
                    "dataFields" => in_data_fields = false,
                    "calculatedItem" if in_pt_calc_item => {
                        if let (Some(fidx), Some(iidx), Some(formula)) = (
                            cur_pt_ci_field.take(),
                            cur_pt_ci_item.take(),
                            cur_pt_ci_formula.take(),
                        ) {
                            raw_pt_calc_items.push((fidx, iidx, formula));
                        }
                        in_pt_calc_item = false;
                    }
                    "calculatedItems" => in_pt_calc_items = false,
                    "filter" => {
                        if let Some((fld, ftype, mfld)) = cur_filter.take() {
                            let ft = match ftype.as_str() {
                                "count" => {
                                    let is_top = cur_flt_vals
                                        .first()
                                        .is_none_or(|(op, _)| op.as_deref() != Some("bottom"));
                                    if is_top {
                                        PivotFilterType::TopCount
                                    } else {
                                        PivotFilterType::BottomCount
                                    }
                                }
                                "percent" => {
                                    let is_top = cur_flt_vals
                                        .first()
                                        .is_none_or(|(op, _)| op.as_deref() != Some("bottom"));
                                    if is_top {
                                        PivotFilterType::TopPercent
                                    } else {
                                        PivotFilterType::BottomPercent
                                    }
                                }
                                _ => PivotFilterType::parse_flexible(&ftype)
                                    .unwrap_or(PivotFilterType::LabelEquals),
                            };
                            let strip_wc = |raw: &str| -> String {
                                match ft {
                                    PivotFilterType::LabelBeginsWith => {
                                        raw.strip_suffix('*').unwrap_or(raw).to_string()
                                    }
                                    PivotFilterType::LabelEndsWith => {
                                        raw.strip_prefix('*').unwrap_or(raw).to_string()
                                    }
                                    PivotFilterType::LabelContains
                                    | PivotFilterType::LabelNotContains => {
                                        let s = raw.strip_prefix('*').unwrap_or(raw);
                                        s.strip_suffix('*').unwrap_or(s).to_string()
                                    }
                                    _ => raw.to_string(),
                                }
                            };
                            let v1 = cur_flt_attr_vals
                                .first()
                                .cloned()
                                .or_else(|| cur_flt_vals.first().map(|(_, v)| strip_wc(v)))
                                .unwrap_or_default();
                            let v2 = cur_flt_attr_vals
                                .get(1)
                                .cloned()
                                .or_else(|| cur_flt_vals.get(1).map(|(_, v)| strip_wc(v)));
                            raw_filters.push(RawXmlFilter {
                                fld,
                                filter_type: ft,
                                measure_fld: mfld,
                                value1: v1,
                                value2: v2,
                            });
                        }
                        cur_flt_vals.clear();
                        cur_flt_attr_vals.clear();
                    }
                    "dataField" if !e.name().as_ref().contains(':') => {
                        if let Some(df) = cur_df.take() {
                            raw_dfields.push(df);
                        }
                    }
                    _ => {}
                }
                return Ok(());
            }
            _ => return Ok(()),
        };
        let local = e.name().local_name();
        match local.as_ref() {
            "pivotTableDefinition" => {
                if !e.name().as_ref().contains(':') {
                    if let Some(n) = get_attr(&e, "name") {
                        pt.name = unescape_ooxml_text(&n);
                    }
                    pt.row_grand_totals = get_attr_bool(&e, "rowGrandTotals").unwrap_or(true);
                    pt.col_grand_totals = get_attr_bool(&e, "colGrandTotals").unwrap_or(true);
                    let compact = get_attr_bool(&e, "compact").unwrap_or(true);
                    let outline = get_attr_bool(&e, "outline").unwrap_or(false);
                    pt.compact_layout = compact;
                    pt.report_layout = if compact {
                        PivotReportLayout::Compact
                    } else if outline {
                        PivotReportLayout::Outline
                    } else {
                        PivotReportLayout::Tabular
                    };
                } else if get_attr_bool(&e, "fillDownLabelsDefault") == Some(true) {
                    pt.repeat_all_labels = true;
                }
            }
            "location" => {
                if let Some(r) = get_attr(&e, "ref") {
                    if let Some((tl, br)) = parse_a1_range_ref(&r) {
                        pt.location_bounds = Some((tl, br));
                        pt.top_left = tl;
                    }
                }
                pt.first_header_row = get_attr_u32(&e, "firstHeaderRow").unwrap_or(0);
                pt.first_data_row = get_attr_u32(&e, "firstDataRow").unwrap_or(1);
                pt.first_data_col = get_attr_u32(&e, "firstDataCol").unwrap_or(1) as u16;
            }
            "pivotField" if !e.name().as_ref().contains(':') => {
                let subtotal_top = get_attr_bool(&e, "subtotalTop").unwrap_or(true);
                let default_sub = get_attr_bool(&e, "defaultSubtotal").unwrap_or(true);
                let insert_blank_line = get_attr_bool(&e, "insertBlankRow").unwrap_or(false);
                let sort_order = get_attr(&e, "sortType").and_then(|s| {
                    if s.eq_ignore_ascii_case("ascending") {
                        Some(SortOrder::Ascending)
                    } else if s.eq_ignore_ascii_case("descending") {
                        Some(SortOrder::Descending)
                    } else {
                        None
                    }
                });
                let outline = get_attr_bool(&e, "outline").unwrap_or(true);
                raw_pfields.push(RawPivotField {
                    show_subtotals: default_sub,
                    subtotals_below: outline && !subtotal_top,
                    sort_order,
                    items: Vec::new(),
                    by_value: None,
                    hidden_item_indices: Vec::new(),
                    collapsed_item_indices: Vec::new(),
                    insert_blank_line,
                    repeat_labels: false,
                });
                if !is_empty {
                    cur_pfield_idx = Some(raw_pfields.len() - 1);
                    in_pf_items = false;
                }
            }
            "pivotField" if e.name().as_ref().contains(':') => {
                if let Some(idx) = cur_pfield_idx {
                    if get_attr_bool(&e, "fillDownLabels") == Some(true) {
                        raw_pfields[idx].repeat_labels = true;
                    }
                }
            }
            "items" if cur_pfield_idx.is_some() && !is_empty => {
                in_pf_items = true;
            }
            "item" if in_pf_items && cur_pfield_idx.is_some() => {
                if let Some(idx) = cur_pfield_idx {
                    if let Some(x) = get_attr_u32(&e, "x") {
                        raw_pfields[idx].items.push(x as usize);
                    }
                    if get_attr_bool(&e, "h") == Some(true) {
                        if let Some(xi) = get_attr_u32(&e, "x") {
                            raw_pfields[idx].hidden_item_indices.push(xi as usize);
                        }
                    }
                    if get_attr_bool(&e, "sd") == Some(false) {
                        if let Some(xi) = get_attr_u32(&e, "x") {
                            raw_pfields[idx].collapsed_item_indices.push(xi as usize);
                        }
                    }
                }
            }
            "autoSortScope" => in_sort_scope = !is_empty,
            "x" if in_sort_scope => {
                if let Some(raw) = cur_pfield_idx.and_then(|i| raw_pfields.get_mut(i)) {
                    raw.by_value = Some(get_attr_u32(&e, "v").unwrap_or(0) as usize);
                }
            }
            "filter" => {
                if let (Some(fld), Some(ft_s)) = (get_attr_u32(&e, "fld"), get_attr(&e, "type")) {
                    let mfld = get_attr_u32(&e, "iMeasureFld").map(|x| x as usize);
                    let sv1 = get_attr(&e, "stringValue1").map(|s| unescape_ooxml_text(&s));
                    let sv2 = get_attr(&e, "stringValue2").map(|s| unescape_ooxml_text(&s));
                    if is_empty {
                        let ft = PivotFilterType::parse_flexible(&ft_s)
                            .unwrap_or(PivotFilterType::LabelEquals);
                        raw_filters.push(RawXmlFilter {
                            fld: fld as usize,
                            filter_type: ft,
                            measure_fld: mfld,
                            value1: sv1.unwrap_or_default(),
                            value2: sv2,
                        });
                    } else {
                        cur_filter = Some((fld as usize, ft_s, mfld));
                        cur_flt_vals.clear();
                        cur_flt_attr_vals.clear();
                        if let Some(v1) = sv1 {
                            cur_flt_attr_vals.push(v1);
                        }
                        if let Some(v2) = sv2 {
                            cur_flt_attr_vals.push(v2);
                        }
                    }
                }
            }
            "top10" if cur_filter.is_some() => {
                let top = get_attr_bool(&e, "top").unwrap_or(true);
                let val = get_attr(&e, "val").unwrap_or_else(|| "10".to_string());
                cur_flt_vals.push((Some(if top { "top" } else { "bottom" }.to_string()), val));
            }
            "customFilter" if cur_filter.is_some() => {
                let op = get_attr(&e, "operator");
                let val = get_attr(&e, "val")
                    .map(|v| unescape_ooxml_text(&v))
                    .unwrap_or_default();
                cur_flt_vals.push((op, val));
            }
            "calculatedItems" if !is_empty => {
                in_pt_calc_items = true;
            }
            "calculatedItem" if in_pt_calc_items && !is_empty => {
                in_pt_calc_item = true;
                cur_pt_ci_formula = get_attr(&e, "formula").map(|s| unescape_ooxml_text(&s));
                cur_pt_ci_field = None;
                cur_pt_ci_item = None;
            }
            "reference" if in_pt_calc_item => {
                if let Some(fld) = get_attr_u32(&e, "field") {
                    cur_pt_ci_field = Some(fld as usize);
                }
            }
            "x" if in_pt_calc_item && cur_pt_ci_item.is_none() => {
                if let Some(idx) = get_attr_u32(&e, "v") {
                    cur_pt_ci_item = Some(idx as usize);
                }
            }
            "rowFields" if !is_empty => in_row_fields = true,
            "colFields" if !is_empty => in_col_fields = true,
            "pageFields" if !is_empty => in_page_fields = true,
            "dataFields" if !is_empty => in_data_fields = true,
            "field" if in_row_fields || in_col_fields => {
                if let Some(x_str) = get_attr(&e, "x") {
                    if let Ok(x) = x_str.trim().parse::<i32>() {
                        if in_row_fields {
                            raw_row_indices.push(x);
                        } else {
                            raw_col_indices.push(x);
                        }
                    }
                }
            }
            "pageField" if in_page_fields => {
                if let Some(fld) = get_attr_u32(&e, "fld") {
                    let item_opt = get_attr_u32(&e, "item").map(|v| v as usize);
                    raw_page_entries.push((fld as usize, item_opt));
                }
            }
            "dataField" if in_data_fields => {
                if cur_df.is_some() || e.name().as_ref().contains(':') {
                    // x14:dataField inside <dataField>'s <extLst>
                    if let Some(ref mut df) = cur_df {
                        if let Some(psa) = get_attr(&e, "pivotShowAs") {
                            if let Ok(calc) = PivotFieldCalculation::parse_flexible(&psa) {
                                df.calculation = calc;
                            }
                        }
                    }
                } else {
                    let name = get_attr(&e, "name")
                        .map(|s| unescape_ooxml_text(&s))
                        .unwrap_or_default();
                    let fld_idx = get_attr_u32(&e, "fld").unwrap_or(0) as usize;
                    let subtotal = get_attr(&e, "subtotal")
                        .and_then(|s| ConsolidationFunction::parse_flexible(&s).ok())
                        .unwrap_or(ConsolidationFunction::Sum);
                    let calculation = get_attr(&e, "showDataAs")
                        .and_then(|s| PivotFieldCalculation::parse_flexible(&s).ok())
                        .unwrap_or(PivotFieldCalculation::Normal);
                    let base_field_idx = get_attr_u32(&e, "baseField").map(|x| x as usize);
                    let base_item_idx = get_attr_u32(&e, "baseItem");
                    let num_fmt_id = get_attr_u32(&e, "numFmtId");
                    let df = RawDataField {
                        name,
                        fld_idx,
                        subtotal,
                        calculation,
                        base_field_idx,
                        base_item_idx,
                        num_fmt_id,
                    };
                    if is_empty {
                        raw_dfields.push(df);
                    } else {
                        cur_df = Some(df);
                    }
                }
            }
            "pivotTableStyleInfo" => {
                if let Some(n) = get_attr(&e, "name") {
                    pt.style.name = unescape_ooxml_text(&n);
                }
                if let Some(v) = get_attr_bool(&e, "showRowHeaders") {
                    pt.style.show_row_headers = v;
                }
                if let Some(v) = get_attr_bool(&e, "showColHeaders") {
                    pt.style.show_col_headers = v;
                }
                if let Some(v) = get_attr_bool(&e, "showRowStripes") {
                    pt.style.show_row_stripes = v;
                }
                if let Some(v) = get_attr_bool(&e, "showColStripes") {
                    pt.style.show_col_stripes = v;
                }
                if let Some(v) = get_attr_bool(&e, "showLastColumn") {
                    pt.style.show_last_column = v;
                }
            }
            "pivotMeta" => {
                if let Some(json) = get_attr(&e, "json") {
                    if let Ok(meta) = serde_json::from_str::<PivotTableExtMeta>(&json) {
                        ext_meta = Some(meta);
                    }
                }
            }
            _ => {}
        }
        Ok(())
    })?;

    if let Some(meta) = ext_meta {
        pt.name = meta.name;
        pt.top_left = meta.top_left;
        pt.fields = meta.fields;
        pt.data_fields = meta.data_fields;
        pt.calculated_fields = meta.calculated_fields;
        pt.calculated_items = meta.calculated_items;
        pt.row_grand_totals = meta.row_grand_totals;
        pt.col_grand_totals = meta.col_grand_totals;
        pt.style = meta.style;
        pt.compact_layout = meta.compact_layout;
        pt.report_layout = if meta.compact_layout {
            PivotReportLayout::Compact
        } else {
            meta.report_layout
        };
        pt.repeat_all_labels = meta.repeat_all_labels;
        pt.insert_blank_rows = meta.insert_blank_rows;
        pt.values_in_rows = meta.values_in_rows;
        pt.location_bounds = meta.location_bounds;
        pt.occupied_bounds = meta.occupied_bounds;
        pt.first_header_row = meta.first_header_row;
        pt.first_data_row = meta.first_data_row;
        pt.first_data_col = meta.first_data_col;
        return Ok(pt);
    }

    // Standard OOXML fallback path (when opening external Excel .xlsx workbooks)
    if let Some(c) = cache {
        for cf in &c.fields {
            if !cf.database_field {
                if let Some(ref f) = cf.formula {
                    pt.calculated_fields.push(PivotCalculatedField {
                        name: cf.name.clone(),
                        formula: f.clone(),
                    });
                }
            }
        }
        if let Some(meta) = cache_meta {
            for ci in &meta.calc_items {
                if !pt.calculated_items.iter().any(|existing| {
                    existing.field_name.eq_ignore_ascii_case(&ci.field_name)
                        && existing.name.eq_ignore_ascii_case(&ci.name)
                }) {
                    pt.calculated_items.push(ci.clone());
                }
            }
        }
        for (raw_idx, item_idx, formula) in raw_pt_calc_items {
            let kept_idx = cache_meta
                .and_then(|m| m.raw_to_kept_idx.get(&raw_idx).copied())
                .unwrap_or(raw_idx);
            if let Some(cf) = c.fields.get(kept_idx) {
                let item_name_opt = cache_meta
                    .and_then(|m| m.all_shared_items_by_kept_idx.get(&kept_idx))
                    .and_then(|v| v.get(item_idx).cloned())
                    .or_else(|| {
                        cf.shared_items
                            .get(item_idx)
                            .map(|v| v.display_string(date_1904))
                    });
                if let Some(item_name) = item_name_opt {
                    if !item_name.is_empty()
                        && !formula.is_empty()
                        && !pt.calculated_items.iter().any(|existing| {
                            existing.field_name.eq_ignore_ascii_case(&cf.name)
                                && existing.name.eq_ignore_ascii_case(&item_name)
                        })
                    {
                        pt.calculated_items.push(PivotCalculatedItem {
                            field_name: cf.name.clone(),
                            name: item_name,
                            formula,
                        });
                    }
                }
            }
        }
        let field_name_at = |raw_idx: usize| -> Option<String> {
            let kept_idx = cache_meta
                .and_then(|m| m.raw_to_kept_idx.get(&raw_idx).copied())
                .unwrap_or(raw_idx);
            c.fields.get(kept_idx).map(|f| f.name.clone())
        };
        struct ResolvedAxisField {
            name: String,
            syn_date: Option<(PivotDateGroupingKind, Option<f64>, Option<f64>)>,
            domain_labels: Vec<String>,
        }
        let resolve_axis_xml_field = |raw_idx: usize| -> Option<ResolvedAxisField> {
            if let Some(syn) = cache_meta.and_then(|m| m.synthetic_date_fields.get(&raw_idx)) {
                let kept_idx =
                    cache_meta.and_then(|m| m.raw_to_kept_idx.get(&syn.base_raw_idx).copied())?;
                let cf = c.fields.get(kept_idx)?;
                return Some(ResolvedAxisField {
                    name: cf.name.clone(),
                    syn_date: Some((syn.kind, syn.start_serial, syn.end_serial)),
                    domain_labels: syn.group_items.clone(),
                });
            }
            let kept_idx = cache_meta
                .and_then(|m| m.raw_to_kept_idx.get(&raw_idx).copied())
                .unwrap_or(raw_idx);
            let cf = c.fields.get(kept_idx)?;
            let labels = cache_meta
                .and_then(|m| m.group_items_by_kept_idx.get(&kept_idx))
                .cloned()
                .unwrap_or_else(|| {
                    cf.shared_items
                        .iter()
                        .map(|v| v.display_string(date_1904))
                        .collect()
                });
            Some(ResolvedAxisField {
                name: cf.name.clone(),
                syn_date: None,
                domain_labels: labels,
            })
        };
        let push_axis_field = |pt: &mut PivotTable,
                               raw_idx: usize,
                               orient: PivotFieldOrientation,
                               page_item_idx: Option<usize>| {
            let Some(res) = resolve_axis_xml_field(raw_idx) else {
                return;
            };
            let fname = res.name;
            let syn_date_opt = res.syn_date;
            let domain_labels = res.domain_labels;
            // A page names its item by the place in the list.
            let listed = |i: usize| match raw_pfields.get(raw_idx) {
                Some(raw) if !raw.items.is_empty() => raw.items.get(i).copied(),
                _ => Some(i),
            };
            let page_item_idx = page_item_idx.and_then(listed);
            let hidden_set: HashSet<String> = raw_pfields
                .get(raw_idx)
                .map(|raw| {
                    raw.hidden_item_indices
                        .iter()
                        .filter_map(|&xi| domain_labels.get(xi).cloned())
                        .collect()
                })
                .unwrap_or_default();
            if let Some((dk, s_ser, e_ser)) = syn_date_opt {
                if let Some(prev) = pt
                    .fields
                    .iter_mut()
                    .rev()
                    .find(|f| f.orientation == orient && f.name.eq_ignore_ascii_case(&fname))
                {
                    if let Some(PivotGroupingSpec::Date { ref mut levels, .. }) = prev.grouping {
                        if !levels.contains(&dk) {
                            levels.push(dk);
                        }
                    }
                    if let Some(raw) = raw_pfields.get(raw_idx) {
                        prev.show_subtotals = raw.show_subtotals;
                        prev.insert_blank_line = prev.insert_blank_line || raw.insert_blank_line;
                        prev.subtotals_below |= raw.subtotals_below;
                        prev.repeat_labels = prev.repeat_labels || raw.repeat_labels;
                        for &xi in &raw.collapsed_item_indices {
                            if let Some(lbl) = domain_labels.get(xi) {
                                prev.collapsed_items.insert(lbl.clone());
                            }
                        }
                        if prev.sort_order.is_none() {
                            prev.sort_order = raw.sort_order;
                        }
                    }
                    prev.hidden_items.extend(hidden_set);
                    if let Some(ii) = page_item_idx {
                        if let Some(lbl) = domain_labels.get(ii) {
                            prev.selected_items = Some(HashSet::from([lbl.clone()]));
                        }
                    }
                    return;
                }
                let mut fs = PivotFieldSpec::new(fname, orient);
                fs.grouping = Some(PivotGroupingSpec::Date {
                    levels: vec![dk],
                    start_serial: s_ser,
                    end_serial: e_ser,
                });
                if let Some(raw) = raw_pfields.get(raw_idx) {
                    fs.show_subtotals = raw.show_subtotals;
                    fs.sort_order = raw.sort_order;
                    fs.insert_blank_line = raw.insert_blank_line;
                    fs.subtotals_below = raw.subtotals_below;
                    fs.repeat_labels = raw.repeat_labels;
                    for &xi in &raw.collapsed_item_indices {
                        if let Some(lbl) = domain_labels.get(xi) {
                            fs.collapsed_items.insert(lbl.clone());
                        }
                    }
                }
                fs.hidden_items = hidden_set;
                if let Some(ii) = page_item_idx {
                    if let Some(lbl) = domain_labels.get(ii) {
                        fs.selected_items = Some(HashSet::from([lbl.clone()]));
                    }
                }
                fs.position = pt.fields.len();
                pt.fields.push(fs);
                return;
            }
            let mut fs = PivotFieldSpec::new(fname, orient);
            if let Some(raw) = raw_pfields.get(raw_idx) {
                fs.show_subtotals = raw.show_subtotals;
                fs.sort_order = raw.sort_order;
                fs.insert_blank_line = raw.insert_blank_line;
                fs.subtotals_below = raw.subtotals_below;
                fs.repeat_labels = raw.repeat_labels;
                for &xi in &raw.collapsed_item_indices {
                    if let Some(lbl) = domain_labels.get(xi) {
                        fs.collapsed_items.insert(lbl.clone());
                    }
                }
            }
            for rf in &raw_filters {
                if rf.fld == raw_idx {
                    let df_name = rf
                        .measure_fld
                        .and_then(|mi| raw_dfields.get(mi).map(|rdf| rdf.name.clone()));
                    fs.filters.push(PivotFieldFilter {
                        filter_type: rf.filter_type,
                        data_field: df_name,
                        value1: rf.value1.clone(),
                        value2: rf.value2.clone(),
                    });
                }
            }
            fs.hidden_items = hidden_set;
            if let Some(ii) = page_item_idx {
                if let Some(lbl) = domain_labels.get(ii) {
                    fs.selected_items = Some(HashSet::from([lbl.clone()]));
                }
            }
            if let Some(raw) = raw_pfields.get(raw_idx) {
                fs.sort_by_data_field = raw
                    .by_value
                    .and_then(|i| raw_dfields.get(i).map(|d| d.name.clone()));
                let field = c.fields.iter().find(|f| f.name == fs.name);
                if let Some(f) = field.filter(|f| f.grouping.is_none() && !raw.items.is_empty()) {
                    if raw.sort_order.is_none()
                        && f.shared_items.len() == domain_labels.len()
                        && raw.items != pivot_item_order(&fs, &f.shared_items, date_1904)
                    {
                        let names = raw.items.iter().filter_map(|&i| domain_labels.get(i));
                        fs.item_order = names.cloned().collect();
                    }
                }
            }
            fs.position = pt.fields.len();
            pt.fields.push(fs);
        };

        for &rx in &raw_row_indices {
            if rx == -2 {
                pt.values_in_rows = true;
            } else if rx >= 0 {
                push_axis_field(&mut pt, rx as usize, PivotFieldOrientation::RowField, None);
            }
        }
        for &cx in &raw_col_indices {
            if cx >= 0 {
                push_axis_field(
                    &mut pt,
                    cx as usize,
                    PivotFieldOrientation::ColumnField,
                    None,
                );
            }
        }
        for &(px, item_opt) in &raw_page_entries {
            push_axis_field(&mut pt, px, PivotFieldOrientation::PageField, item_opt);
        }
        if pt.fields.iter().any(|f| f.insert_blank_line) {
            pt.insert_blank_rows = true;
        }
        for rdf in raw_dfields {
            if let Some(fname) = field_name_at(rdf.fld_idx) {
                let mut df = PivotDataField::new(fname, rdf.subtotal);
                if !rdf.name.is_empty() {
                    df.caption = rdf.name;
                }
                df.calculation = rdf.calculation;
                df.base_field = rdf.base_field_idx.and_then(field_name_at);
                df.base_item = match rdf.base_item_idx {
                    // The second of each was written by versions up to 0.1.10.
                    Some(1_048_828 | 1_048_832) => Some("(previous)".to_string()),
                    Some(1_048_829 | 1_048_833) => Some("(next)".to_string()),
                    Some(idx) => rdf.base_field_idx.and_then(|bidx| {
                        let idx = match raw_pfields.get(bidx) {
                            Some(raw) if !raw.items.is_empty() => *raw.items.get(idx as usize)?,
                            _ => idx as usize,
                        };
                        let kept = cache_meta
                            .and_then(|m| m.raw_to_kept_idx.get(&bidx).copied())
                            .unwrap_or(bidx);
                        c.fields
                            .get(kept)
                            .and_then(|cf| cf.shared_items.get(idx))
                            .map(|v| v.display_string(date_1904))
                    }),
                    None => None,
                };
                df.num_format = rdf.num_fmt_id.and_then(|id| {
                    if id == 0 {
                        Some("General".to_string())
                    } else {
                        num_fmt_by_id
                            .and_then(|m| m.get(&id).cloned())
                            .or_else(|| Some(builtin_num_fmt(id).to_string()))
                    }
                });
                pt.data_fields.push(df);
            }
        }
        if !raw_page_entries.is_empty() {
            if let Some((loc_tl, _)) = pt.location_bounds {
                pt.top_left = CellCoord {
                    row: loc_tl.row.saturating_sub(raw_page_entries.len() as u32 + 1),
                    col: loc_tl.col,
                };
            }
        }
        if let Some((loc_tl, loc_br)) = pt.location_bounds {
            pt.occupied_bounds = Some((pt.top_left, loc_br));
            let _ = loc_tl;
        }
    } else {
        let _ = raw_pfields;
    }

    Ok(pt)
}

// ============================================================================
// SlicerCacheDefinition & Slicers Writer & Reader
// ============================================================================

pub(crate) fn write_slicer_cache_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    slicer: &PivotSlicer,
    cache_name: &str,
    target_pivots: &[&PivotTable],
    ooxml_cache_id: u32,
    sheet_id_by_name: &HashMap<String, u32>,
) -> Result<(), crate::grid::GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let esc_cname = escape_ooxml_text(cache_name);
    let esc_fname = escape_ooxml_text(&slicer.field_name);
    let cid_s = ooxml_cache_id.to_string();
    let date_1904 = wb.date_1904();

    let items = crate::grid::pivot::slicer_items_all_states(wb, slicer.id).unwrap_or_default();
    let cache_field = wb
        .get_pivot_cache(slicer.pivot_cache_id)
        .and_then(|c| c.field_index(&slicer.field_name).map(|fi| &c.fields[fi]));
    let indexed_items: Vec<(usize, bool, bool)> = items
        .iter()
        .filter_map(|it| {
            let cf = cache_field?;
            let si_idx = cf
                .shared_items
                .iter()
                .position(|v| v.display_string(date_1904) == it.value)
                .or_else(|| {
                    cf.shared_items
                        .iter()
                        .position(|v| v.display_string(date_1904).eq_ignore_ascii_case(&it.value))
                })?;
            Some((si_idx, it.selected, it.has_data))
        })
        .collect();

    w.create_element("slicerCacheDefinition")
        .with_attribute(("xmlns", NS_X14))
        .with_attribute(("xmlns:x", NS_MAIN))
        .with_attribute(("name", esc_cname.as_str()))
        .with_attribute(("sourceName", esc_fname.as_str()))
        .write_inner_content(|w| {
            if !target_pivots.is_empty() {
                w.create_element("pivotTables").write_inner_content(|w| {
                    for pt in target_pivots {
                        let tab_id = sheet_id_by_name
                            .get(&pt.sheet.to_ascii_lowercase())
                            .copied()
                            .or_else(|| wb.sheet_index(&pt.sheet).map(|i| i as u32 + 1))
                            .unwrap_or(1)
                            .to_string();
                        let pname = escape_ooxml_text(&pt.name);
                        w.create_element("pivotTable")
                            .with_attribute(("tabId", tab_id.as_str()))
                            .with_attribute(("name", pname.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }

            w.create_element("data").write_inner_content(|w| {
                let mut tab = w
                    .create_element("tabular")
                    .with_attribute(("pivotCacheId", cid_s.as_str()));
                if slicer.sort_order == SlicerSort::Descending {
                    tab = tab.with_attribute(("sortOrder", "descending"));
                } else if slicer.sort_order == SlicerSort::Ascending {
                    tab = tab.with_attribute(("sortOrder", "ascending"));
                }
                match slicer.cross_filter {
                    SlicerCrossFilterType::NoCrossFilter => {
                        tab = tab.with_attribute(("crossFilter", "none"));
                    }
                    SlicerCrossFilterType::ShowItemsWithNoData => {
                        tab = tab.with_attribute(("crossFilter", "showItemsWithNoData"));
                    }
                    SlicerCrossFilterType::ShowItemsWithDataAtTop => {
                        tab = tab.with_attribute(("crossFilter", "showItemsWithDataAtTop"));
                    }
                    SlicerCrossFilterType::HideButtonsWithNoData => {
                        // Represented via x15:slicerCacheHideItemsWithNoData extension in Excel 2013+
                    }
                }
                tab.write_inner_content(|w| {
                    let cnt = indexed_items.len().to_string();
                    w.create_element("items")
                        .with_attribute(("count", cnt.as_str()))
                        .write_inner_content(|w| {
                            for &(x_idx, selected, has_data) in &indexed_items {
                                let xs = x_idx.to_string();
                                let mut el =
                                    w.create_element("i").with_attribute(("x", xs.as_str()));
                                if selected {
                                    el = el.with_attribute(("s", "1"));
                                }
                                if !has_data {
                                    el = el.with_attribute(("nd", "1"));
                                }
                                el.write_empty()?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
                Ok(())
            })?;

            let meta = SlicerCacheExtMeta {
                cache_name: cache_name.to_string(),
                field_name: slicer.field_name.clone(),
                pivot_cache_id: ooxml_cache_id,
                selected_items: slicer
                    .selected_items
                    .as_ref()
                    .map(|set| set.iter().cloned().collect()),
                cross_filter: slicer.cross_filter,
                sort_order: slicer.sort_order,
                target_pivot_names: target_pivots.iter().map(|p| p.name.clone()).collect(),
            };
            let meta_json = serde_json::to_string(&meta).ok();
            let hide_no_data = slicer.cross_filter == SlicerCrossFilterType::HideButtonsWithNoData;
            if hide_no_data || meta_json.is_some() {
                w.create_element("extLst").write_inner_content(|w| {
                    if hide_no_data {
                        w.create_element("x:ext")
                            .with_attribute(("xmlns:x15", NS_X15))
                            .with_attribute(("uri", X15_SLICER_HIDE_NO_DATA_EXT_URI))
                            .write_inner_content(|w| {
                                w.create_element("x15:slicerCacheHideItemsWithNoData")
                                    .write_empty()?;
                                Ok(())
                            })?;
                    }
                    if let Some(ref json) = meta_json {
                        w.create_element("x:ext")
                            .with_attribute(("uri", HMS_SLICER_EXT_URI))
                            .with_attribute(("xmlns:hms", NS_HMS))
                            .write_inner_content(|w| {
                                w.create_element("hms:slicerCacheMeta")
                                    .with_attribute(("json", json.as_str()))
                                    .write_empty()?;
                                Ok(())
                            })?;
                    }
                    Ok(())
                })?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

// ============================================================================
// TimelineCacheDefinition & Timelines Writer & Reader (x15)
// ============================================================================

#[derive(Debug, Clone, Serialize, Deserialize)]
struct TimelineCacheExtMeta {
    cache_name: String,
    field_name: String,
    pivot_cache_id: u32,
    start_date: Option<String>,
    end_date: Option<String>,
    target_pivot_names: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
struct TimelineExtMeta {
    name: String,
    cache_name: String,
    caption: String,
    sheet: String,
    anchor: crate::grid::AnchorKind,
    granularity: crate::grid::TimelineGranularity,
    style_name: Option<String>,
}

#[derive(Debug, Clone)]
pub(crate) struct ParsedTimelineCache {
    pub cache_name: String,
    pub field_name: String,
    pub ooxml_pivot_cache_id: Option<u32>,
    pub start_date: Option<(i32, u32, u32)>,
    pub end_date: Option<(i32, u32, u32)>,
    pub target_pivot_names: Vec<String>,
}

#[derive(Debug, Clone)]
pub(crate) struct ParsedTimelineView {
    pub name: String,
    pub cache_name: String,
    pub caption: String,
    pub sheet: Option<String>,
    pub granularity: crate::grid::TimelineGranularity,
    pub style_name: Option<String>,
    pub anchor: Option<crate::grid::AnchorKind>,
}

#[allow(clippy::too_many_arguments)]
pub(crate) fn write_timeline_cache_xml<W: Write>(
    dest: &mut W,
    timeline: &crate::grid::PivotTimeline,
    cache_name: &str,
    pivot_cache: Option<&PivotCache>,
    ooxml_cache_id: u32,
    target_pivots: &[&PivotTable],
    sheet_id_by_name: &HashMap<String, u32>,
    date_1904: bool,
) -> Result<(), crate::grid::GridError> {
    use crate::grid::{format_ymd_iso, parse_pivot_item_date_ymd};

    type YmdDate = (i32, u32, u32);
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let bounds: Option<(YmdDate, YmdDate)> = pivot_cache.and_then(|pc| {
        pc.field_index(&timeline.field_name).and_then(|fi| {
            let mut min_d: Option<(i32, u32, u32)> = None;
            let mut max_d: Option<(i32, u32, u32)> = None;
            for v in &pc.fields[fi].shared_items {
                if let Some(d) = parse_pivot_item_date_ymd(v, date_1904) {
                    min_d = Some(min_d.map_or(d, |cur| cur.min(d)));
                    max_d = Some(max_d.map_or(d, |cur| cur.max(d)));
                }
            }
            match (min_d, max_d) {
                (Some(a), Some(b)) => Some((a, b)),
                _ => None,
            }
        })
    });

    let cache_name_esc = escape_ooxml_text(cache_name);
    let field_esc = escape_ooxml_text(&timeline.field_name);
    w.create_element("timelineCacheDefinition")
        .with_attribute(("xmlns", NS_X15))
        .with_attribute(("xmlns:x", NS_MAIN))
        .with_attribute(("name", cache_name_esc.as_str()))
        .with_attribute(("sourceName", field_esc.as_str()))
        .write_inner_content(|w| {
            if !target_pivots.is_empty() {
                w.create_element("pivotTables").write_inner_content(|w| {
                    for pt in target_pivots {
                        let tab_id = sheet_id_by_name
                            .get(&pt.sheet.to_ascii_lowercase())
                            .copied()
                            .unwrap_or(1)
                            .to_string();
                        let pt_name_esc = escape_ooxml_text(&pt.name);
                        w.create_element("pivotTable")
                            .with_attribute(("tabId", tab_id.as_str()))
                            .with_attribute(("name", pt_name_esc.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }

            let has_selection = timeline.start_date.is_some() || timeline.end_date.is_some();
            if has_selection || bounds.is_some() {
                let pcid_s = ooxml_cache_id.to_string();
                let mut state_el = w
                    .create_element("state")
                    .with_attribute(("minimalRefreshVersion", "6"))
                    .with_attribute(("lastRefreshVersion", "6"))
                    .with_attribute(("pivotCacheId", pcid_s.as_str()));
                if has_selection {
                    state_el = state_el.with_attribute(("filterType", "dateBetween"));
                }
                state_el.write_inner_content(|w| {
                    if has_selection {
                        let eff_start = timeline
                            .start_date
                            .or_else(|| bounds.map(|b| b.0))
                            .or(timeline.end_date);
                        let eff_end = timeline
                            .end_date
                            .or_else(|| bounds.map(|b| b.1))
                            .or(timeline.start_date);
                        if let (Some(s), Some(e)) = (eff_start, eff_end) {
                            let s_dt = format!("{}T00:00:00", format_ymd_iso(s));
                            let e_dt = format!("{}T00:00:00", format_ymd_iso(e));
                            w.create_element("selection")
                                .with_attribute(("startDate", s_dt.as_str()))
                                .with_attribute(("endDate", e_dt.as_str()))
                                .write_empty()?;
                        }
                    }
                    if let Some((b_start, b_end)) = bounds {
                        let b_end_plus = (b_end.0 + 1, 1, 1);
                        let b_s_dt = format!("{}T00:00:00", format_ymd_iso((b_start.0, 1, 1)));
                        let b_e_dt = format!("{}T00:00:00", format_ymd_iso(b_end_plus));
                        w.create_element("bounds")
                            .with_attribute(("startDate", b_s_dt.as_str()))
                            .with_attribute(("endDate", b_e_dt.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }

            let meta = TimelineCacheExtMeta {
                cache_name: cache_name.to_string(),
                field_name: timeline.field_name.clone(),
                pivot_cache_id: ooxml_cache_id,
                start_date: timeline.start_date.map(format_ymd_iso),
                end_date: timeline.end_date.map(format_ymd_iso),
                target_pivot_names: target_pivots.iter().map(|p| p.name.clone()).collect(),
            };
            if let Ok(json) = serde_json::to_string(&meta) {
                w.create_element("extLst").write_inner_content(|w| {
                    w.create_element("x:ext")
                        .with_attribute(("uri", HMS_TIMELINE_CACHE_EXT_URI))
                        .with_attribute(("xmlns:hms", NS_HMS))
                        .write_inner_content(|w| {
                            w.create_element("hms:timelineCacheMeta")
                                .with_attribute(("json", json.as_str()))
                                .write_empty()?;
                            Ok(())
                        })?;
                    Ok(())
                })?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

pub(crate) fn write_timelines_xml<W: Write>(
    dest: &mut W,
    timelines: &[&crate::grid::PivotTimeline],
    cache_name_by_timeline_id: &HashMap<u32, String>,
) -> Result<(), crate::grid::GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    w.create_element("timelines")
        .with_attribute(("xmlns", NS_X15))
        .with_attribute(("xmlns:x", NS_MAIN))
        .write_inner_content(|w| {
            for tl in timelines {
                let cache_name = cache_name_by_timeline_id
                    .get(&tl.id)
                    .map(String::as_str)
                    .unwrap_or("NativeTimeline_1");
                let name_esc = escape_ooxml_text(&tl.name);
                let cache_esc = escape_ooxml_text(cache_name);
                let cap_esc = escape_ooxml_text(&tl.caption);
                let level_s = tl.granularity.as_ooxml_level().to_string();
                let mut el = w
                    .create_element("timeline")
                    .with_attribute(("name", name_esc.as_str()))
                    .with_attribute(("cache", cache_esc.as_str()))
                    .with_attribute(("caption", cap_esc.as_str()))
                    .with_attribute(("level", level_s.as_str()))
                    .with_attribute(("selectionLevel", level_s.as_str()));
                let style_esc = tl.style_name.as_deref().map(escape_ooxml_text);
                if let Some(ref st) = style_esc {
                    el = el.with_attribute(("style", st.as_str()));
                }

                let meta = TimelineExtMeta {
                    name: tl.name.clone(),
                    cache_name: cache_name.to_string(),
                    caption: tl.caption.clone(),
                    sheet: tl.sheet.clone(),
                    anchor: tl.anchor.clone(),
                    granularity: tl.granularity,
                    style_name: tl.style_name.clone(),
                };
                if let Ok(json) = serde_json::to_string(&meta) {
                    el.write_inner_content(|w| {
                        w.create_element("extLst").write_inner_content(|w| {
                            w.create_element("x:ext")
                                .with_attribute(("uri", HMS_TIMELINE_EXT_URI))
                                .with_attribute(("xmlns:hms", NS_HMS))
                                .write_inner_content(|w| {
                                    w.create_element("hms:timelineMeta")
                                        .with_attribute(("json", json.as_str()))
                                        .write_empty()?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                        Ok(())
                    })?;
                } else {
                    el.write_empty()?;
                }
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

pub(crate) fn parse_timeline_cache_xml(
    bytes: &[u8],
) -> Result<ParsedTimelineCache, crate::grid::GridError> {
    use crate::grid::parse_ymd_iso;

    let mut parsed = ParsedTimelineCache {
        cache_name: String::new(),
        field_name: String::new(),
        ooxml_pivot_cache_id: None,
        start_date: None,
        end_date: None,
        target_pivot_names: Vec::new(),
    };
    let mut ext_meta: Option<TimelineCacheExtMeta> = None;

    for_each_xml_event(bytes, "timelineCache.xml", |ev| {
        if let Event::Start(e) | Event::Empty(e) = ev {
            match e.name().local_name().as_ref() {
                "timelineCacheDefinition" => {
                    if let Some(n) = get_attr(&e, "name") {
                        parsed.cache_name = unescape_ooxml_text(&n);
                    }
                    if let Some(sn) = get_attr(&e, "sourceName") {
                        parsed.field_name = unescape_ooxml_text(&sn);
                    }
                }
                "pivotTable" => {
                    if let Some(n) = get_attr(&e, "name") {
                        parsed.target_pivot_names.push(unescape_ooxml_text(&n));
                    }
                }
                "state" => {
                    parsed.ooxml_pivot_cache_id = get_attr_u32(&e, "pivotCacheId");
                }
                "selection" => {
                    if let Some(s) = get_attr(&e, "startDate") {
                        let date_part = s.split('T').next().unwrap_or(s.as_str());
                        if let Ok(ymd) = parse_ymd_iso(date_part) {
                            parsed.start_date = Some(ymd);
                        }
                    }
                    if let Some(en) = get_attr(&e, "endDate") {
                        let date_part = en.split('T').next().unwrap_or(en.as_str());
                        if let Ok(ymd) = parse_ymd_iso(date_part) {
                            parsed.end_date = Some(ymd);
                        }
                    }
                }
                "timelineCacheMeta" => {
                    if let Some(json) = get_attr(&e, "json") {
                        if let Ok(meta) = serde_json::from_str::<TimelineCacheExtMeta>(&json) {
                            ext_meta = Some(meta);
                        }
                    }
                }
                _ => {}
            }
        }
        Ok(())
    })?;

    if let Some(meta) = ext_meta {
        parsed.cache_name = meta.cache_name;
        parsed.field_name = meta.field_name;
        parsed.ooxml_pivot_cache_id = Some(meta.pivot_cache_id);
        parsed.start_date = meta.start_date.and_then(|s| parse_ymd_iso(&s).ok());
        parsed.end_date = meta.end_date.and_then(|s| parse_ymd_iso(&s).ok());
        if !meta.target_pivot_names.is_empty() {
            parsed.target_pivot_names = meta.target_pivot_names;
        }
    }

    Ok(parsed)
}

pub(crate) fn parse_timelines_xml(
    bytes: &[u8],
) -> Result<Vec<ParsedTimelineView>, crate::grid::GridError> {
    use crate::grid::TimelineGranularity;

    let mut views = Vec::new();
    let mut cur: Option<ParsedTimelineView> = None;

    for_each_xml_event(bytes, "timeline.xml", |ev| {
        match ev {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let is_empty = matches!(ev, Event::Empty(_));
                match e.name().local_name().as_ref() {
                    "timeline" => {
                        let name = get_attr(e, "name")
                            .map(|s| unescape_ooxml_text(&s))
                            .unwrap_or_default();
                        let cache_name = get_attr(e, "cache")
                            .map(|s| unescape_ooxml_text(&s))
                            .unwrap_or_default();
                        let caption = get_attr(e, "caption")
                            .map(|s| unescape_ooxml_text(&s))
                            .unwrap_or_else(|| name.clone());
                        let level = get_attr_u32(e, "level")
                            .map(TimelineGranularity::from_ooxml_level)
                            .unwrap_or(TimelineGranularity::Months);
                        let view = ParsedTimelineView {
                            name,
                            cache_name,
                            caption,
                            sheet: None,
                            granularity: level,
                            style_name: get_attr(e, "style").map(|s| unescape_ooxml_text(&s)),
                            anchor: None,
                        };
                        if is_empty {
                            views.push(view);
                        } else {
                            cur = Some(view);
                        }
                    }
                    "timelineMeta" => {
                        if let Some(ref mut view) = cur {
                            if let Some(json) = get_attr(e, "json") {
                                if let Ok(meta) = serde_json::from_str::<TimelineExtMeta>(&json) {
                                    view.name = meta.name;
                                    view.cache_name = meta.cache_name;
                                    view.caption = meta.caption;
                                    view.sheet = Some(meta.sheet);
                                    view.anchor = Some(meta.anchor);
                                    view.granularity = meta.granularity;
                                    view.style_name = meta.style_name;
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) if e.name().local_name().as_ref() == "timeline" => {
                if let Some(view) = cur.take() {
                    views.push(view);
                }
            }
            _ => {}
        }
        Ok(())
    })?;

    Ok(views)
}

pub(crate) fn write_slicers_xml<W: Write>(
    dest: &mut W,
    slicers: &[&PivotSlicer],
    pivot_name_by_id: &HashMap<u32, String>,
    cache_name_by_slicer_id: &HashMap<u32, String>,
) -> Result<(), crate::grid::GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    w.create_element("slicers")
        .with_attribute(("xmlns", NS_X14))
        .with_attribute(("xmlns:mc", NS_MC))
        .with_attribute(("xmlns:x", NS_MAIN))
        .write_inner_content(|w| {
            for sl in slicers {
                let effective_cache_name = cache_name_by_slicer_id
                    .get(&sl.id)
                    .map(String::as_str)
                    .unwrap_or(sl.cache_name.as_str());
                let esc_n = escape_ooxml_text(&sl.name);
                let esc_c = escape_ooxml_text(effective_cache_name);
                let esc_cap = escape_ooxml_text(&sl.caption);
                let cols_s = sl.column_count.max(1).to_string();
                let rh_s = sl.row_height_emu.max(1).to_string();
                let mut el = w
                    .create_element("slicer")
                    .with_attribute(("name", esc_n.as_str()))
                    .with_attribute(("cache", esc_c.as_str()))
                    .with_attribute(("caption", esc_cap.as_str()))
                    .with_attribute(("startItem", "0"))
                    .with_attribute(("columnCount", cols_s.as_str()))
                    .with_attribute(("rowHeight", rh_s.as_str()));
                let st_esc;
                if let Some(ref st) = sl.style_name {
                    st_esc = escape_ooxml_text(st);
                    el = el.with_attribute(("style", st_esc.as_str()));
                }
                let target_pivot_names: Vec<String> = sl
                    .target_pivot_ids
                    .iter()
                    .filter_map(|id| pivot_name_by_id.get(id).cloned())
                    .collect();
                let meta = SlicerExtMeta {
                    name: sl.name.clone(),
                    caption: sl.caption.clone(),
                    cache_name: effective_cache_name.to_string(),
                    anchor: sl.anchor.clone(),
                    style_name: sl.style_name.clone(),
                    column_count: sl.column_count,
                    row_height_emu: sl.row_height_emu,
                    target_pivot_names,
                };
                if let Ok(json) = serde_json::to_string(&meta) {
                    el.write_inner_content(|w| {
                        w.create_element("extLst").write_inner_content(|w| {
                            w.create_element("x:ext")
                                .with_attribute(("uri", HMS_SLICER_EXT_URI))
                                .with_attribute(("xmlns:hms", NS_HMS))
                                .write_inner_content(|w| {
                                    w.create_element("hms:slicerMeta")
                                        .with_attribute(("json", json.as_str()))
                                        .write_empty()?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                        Ok(())
                    })?;
                } else {
                    el.write_empty()?;
                }
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

pub(crate) fn parse_slicer_cache_xml(
    bytes: &[u8],
    caches_by_ext_id: &HashMap<u32, &PivotCache>,
    date_1904: bool,
) -> Result<ParsedSlicerCache, crate::grid::GridError> {
    let mut parsed = ParsedSlicerCache {
        cache_name: String::new(),
        field_name: String::new(),
        ooxml_pivot_cache_id: None,
        selected_items: None,
        cross_filter: SlicerCrossFilterType::ShowItemsWithDataAtTop,
        sort_order: SlicerSort::DataSourceOrder,
        target_pivot_names: Vec::new(),
    };
    let mut indexed_items: Vec<(u32, bool)> = Vec::new();
    let mut legacy_item_states: Vec<(String, bool)> = Vec::new();
    let mut ext_meta: Option<SlicerCacheExtMeta> = None;

    for_each_xml_event(bytes, "slicerCache.xml", |ev| {
        if let Event::Start(e) | Event::Empty(e) = ev {
            match e.name().local_name().as_ref() {
                "slicerCacheDefinition" => {
                    if let Some(n) = get_attr(&e, "name") {
                        parsed.cache_name = unescape_ooxml_text(&n);
                    }
                    if let Some(sn) = get_attr(&e, "sourceName") {
                        parsed.field_name = unescape_ooxml_text(&sn);
                    }
                }
                "pivotTable" => {
                    if let Some(n) = get_attr(&e, "name") {
                        parsed.target_pivot_names.push(unescape_ooxml_text(&n));
                    }
                }
                "tabular" => {
                    parsed.ooxml_pivot_cache_id = get_attr_u32(&e, "pivotCacheId");
                    if let Some(cf) = get_attr(&e, "crossFilter") {
                        if let Ok(v) = SlicerCrossFilterType::parse_flexible(&cf) {
                            parsed.cross_filter = v;
                        }
                    }
                    if let Some(so) = get_attr(&e, "sortOrder") {
                        if let Ok(v) = SlicerSort::parse_flexible(&so) {
                            parsed.sort_order = v;
                        }
                    }
                }
                "slicerCacheHideItemsWithNoData" => {
                    parsed.cross_filter = SlicerCrossFilterType::HideButtonsWithNoData;
                }
                "i" => {
                    if let Some(x) = get_attr_u32(&e, "x") {
                        let sel = get_attr_bool(&e, "s").unwrap_or(false);
                        indexed_items.push((x, sel));
                    }
                }
                "item" => {
                    if let Some(val) = get_attr(&e, "n") {
                        let sel = get_attr_bool(&e, "s").unwrap_or(true);
                        legacy_item_states.push((unescape_ooxml_text(&val), sel));
                    }
                }
                "slicerCacheMeta" => {
                    if let Some(json) = get_attr(&e, "json") {
                        if let Ok(meta) = serde_json::from_str::<SlicerCacheExtMeta>(&json) {
                            ext_meta = Some(meta);
                        }
                    }
                }
                _ => {}
            }
        }
        Ok(())
    })?;

    if let Some(meta) = ext_meta {
        parsed.cache_name = meta.cache_name;
        parsed.field_name = meta.field_name;
        parsed.ooxml_pivot_cache_id = Some(meta.pivot_cache_id);
        parsed.selected_items = meta.selected_items.map(|v| v.into_iter().collect());
        parsed.cross_filter = meta.cross_filter;
        parsed.sort_order = meta.sort_order;
        if !meta.target_pivot_names.is_empty() {
            parsed.target_pivot_names = meta.target_pivot_names;
        }
    } else if !indexed_items.is_empty() {
        let cache_opt = parsed
            .ooxml_pivot_cache_id
            .and_then(|cid| caches_by_ext_id.get(&cid).copied());
        if let Some(cf) =
            cache_opt.and_then(|c| c.field_index(&parsed.field_name).map(|fi| &c.fields[fi]))
        {
            let resolved: Vec<(String, bool)> = indexed_items
                .into_iter()
                .filter_map(|(x_idx, sel)| {
                    cf.shared_items
                        .get(x_idx as usize)
                        .map(|v| (v.display_string(date_1904), sel))
                })
                .collect();
            if !resolved.is_empty() && resolved.iter().any(|(_, sel)| !*sel) {
                parsed.selected_items = Some(
                    resolved
                        .into_iter()
                        .filter_map(|(v, sel)| sel.then_some(v))
                        .collect(),
                );
            }
        }
    } else if !legacy_item_states.is_empty() && legacy_item_states.iter().any(|(_, sel)| !*sel) {
        parsed.selected_items = Some(
            legacy_item_states
                .into_iter()
                .filter_map(|(v, sel)| sel.then_some(v))
                .collect(),
        );
    }

    Ok(parsed)
}

pub(crate) fn parse_slicers_xml(
    bytes: &[u8],
    sheet: &str,
    slicer_caches: &HashMap<String, ParsedSlicerCache>,
    cache_id_by_ooxml: &HashMap<u32, u32>,
    pivot_id_by_name: &HashMap<String, (u32, u32)>,
    slicer_anchors: &HashMap<String, AnchorKind>,
    next_slicer_id: &mut u32,
) -> Result<Vec<PivotSlicer>, crate::grid::GridError> {
    let mut out = Vec::new();
    let mut cur: Option<PivotSlicer> = None;
    let mut cur_meta: Option<SlicerExtMeta> = None;

    for_each_xml_event(bytes, "slicer.xml", |ev| {
        let (is_empty, e) = match ev {
            Event::Start(e) => (false, e),
            Event::Empty(e) => (true, e),
            Event::End(e) if e.name().local_name().as_ref() == "slicer" => {
                if let Some(mut sl) = cur.take() {
                    if let Some(meta) = cur_meta.take() {
                        sl.name = meta.name;
                        sl.caption = meta.caption;
                        sl.cache_name = meta.cache_name;
                        sl.anchor = meta.anchor;
                        sl.style_name = meta.style_name;
                        sl.column_count = meta.column_count.max(1);
                        sl.row_height_emu = meta.row_height_emu.max(1);
                        if !meta.target_pivot_names.is_empty() {
                            sl.target_pivot_ids = meta
                                .target_pivot_names
                                .iter()
                                .filter_map(|pname| {
                                    pivot_id_by_name
                                        .get(&pname.to_ascii_lowercase())
                                        .map(|(pid, _)| *pid)
                                })
                                .collect();
                        }
                    }
                    if sl.pivot_cache_id > 0 && !sl.field_name.is_empty() {
                        out.push(sl);
                    }
                }
                return Ok(());
            }
            _ => return Ok(()),
        };
        match e.name().local_name().as_ref() {
            "slicer" => {
                let name = get_attr(&e, "name")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_else(|| format!("Slicer_{}", *next_slicer_id));
                let cache_name = get_attr(&e, "cache")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                let caption = get_attr(&e, "caption")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_else(|| name.clone());
                let column_count = get_attr_u32(&e, "columnCount").unwrap_or(1).max(1);
                let row_height_emu = get_attr_u32(&e, "rowHeight").unwrap_or(228_600).max(1);
                let style_name = get_attr(&e, "style").map(|s| unescape_ooxml_text(&s));

                let sc = slicer_caches.get(&cache_name.to_ascii_lowercase());
                let mut pivot_cache_id = sc
                    .and_then(|c| c.ooxml_pivot_cache_id)
                    .and_then(|oid| cache_id_by_ooxml.get(&oid).copied())
                    .unwrap_or(0);
                let mut target_pivot_ids = Vec::new();
                if let Some(c) = sc {
                    for pname in &c.target_pivot_names {
                        if let Some(&(pid, pcid)) =
                            pivot_id_by_name.get(&pname.to_ascii_lowercase())
                        {
                            target_pivot_ids.push(pid);
                            if pivot_cache_id == 0 {
                                pivot_cache_id = pcid;
                            }
                        }
                    }
                }

                let anchor = slicer_anchors
                    .get(&name.to_ascii_lowercase())
                    .cloned()
                    .unwrap_or(AnchorKind::Absolute {
                        x_emu: 0,
                        y_emu: 0,
                        width_emu: 1_800_000,
                        height_emu: 2_200_000,
                    });
                let id = *next_slicer_id;
                *next_slicer_id += 1;
                let sl = PivotSlicer {
                    id,
                    name,
                    caption,
                    cache_name,
                    pivot_cache_id,
                    field_name: sc.map(|c| c.field_name.clone()).unwrap_or_default(),
                    target_pivot_ids,
                    selected_items: sc.and_then(|c| c.selected_items.clone()),
                    cross_filter: sc
                        .map(|c| c.cross_filter)
                        .unwrap_or(SlicerCrossFilterType::ShowItemsWithDataAtTop),
                    sort_order: sc
                        .map(|c| c.sort_order)
                        .unwrap_or(SlicerSort::DataSourceOrder),
                    sheet: sheet.to_string(),
                    anchor,
                    style_name,
                    column_count,
                    row_height_emu,
                };
                if is_empty {
                    if sl.pivot_cache_id > 0 && !sl.field_name.is_empty() {
                        out.push(sl);
                    }
                } else {
                    cur = Some(sl);
                    cur_meta = None;
                }
            }
            "slicerMeta" if cur.is_some() => {
                if let Some(json) = get_attr(&e, "json") {
                    if let Ok(meta) = serde_json::from_str::<SlicerExtMeta>(&json) {
                        cur_meta = Some(meta);
                    }
                }
            }
            _ => {}
        }
        Ok(())
    })?;

    Ok(out)
}
