use std::collections::{HashMap, HashSet};
use std::fs;
use std::io::{Cursor, Read};
use std::path::Path;

use quick_xml::events::Event;
use zip::ZipArchive;

use crate::format::date_to_serial;
use crate::formula::shift_formula;
use crate::grid::sheet::DEFAULT_COL_WIDTH;
use crate::grid::{default_cell_size, screen_digit_px};
use crate::grid::{
    normalize_custom_view_guid, parse_legacy_password_hash, parse_sqref_str, rect_to_anchor,
    resolve_parent_style, AnchorKind, AnchorPlacement, AnchorPoint, AutoFilterState, CalcMode,
    CellComment, CellCoord, CellHyperlink, CellRecord, CfIconSetType, CfOperator, CfRuleKind,
    CfTextOperator, CfTimePeriod, Cfvo, CfvoType, ChartDisplayBlanksAs, ChartSpec,
    ConditionalFormatRule, CustomFilterCriterion, CustomFilterOp, CustomSheetViewSpec,
    CustomWorkbookViewSpec, DateGroupItem, DefinedName, DrawingKind, DrawingObject,
    DynamicFilterCriteria, ExcelError, ExcelTable, FileSharingSpec, FilterColumnRule,
    FilterDateGroup, FormControlKind, GridError, PageOrientation, PageSetupSpec, PaperSize,
    PasswordVerifier, PersonRecord, PivotCache, PivotSlicer, PivotTable, PivotTimeline,
    PrintCommentsMode, PrintErrorsMode, PrintOrder, ProtectedRange, RichTextRun, SheetProtection,
    SheetVisibility, SortKey, SortOn, SortOrder, SortSpec, SparklineColors, SparklineGroup,
    SparklineItem, SparklineScale, SparklineType, StoredValue, StringId, TableColumn, TextExtras,
    ThreadedComment, ThreadedMention, TotalsCalculation, ValidationAlertStyle, ValidationRule,
    ValidationType, WindowViewMode, Workbook, WorkbookProtection, Worksheet, DEFAULT_ROW_HEIGHT,
    EMU_PER_PX,
};
use crate::{MAX_COLS, MAX_ROWS};

use super::drawings_xml::parse_drawing_xml;
use super::pivot_xml::{
    parse_pivot_cache_def_xml, parse_pivot_table_xml, parse_slicer_cache_xml, parse_slicers_xml,
    parse_timeline_cache_xml, parse_timelines_xml, ParsedPivotCacheMeta, ParsedSlicerCache,
    ParsedTimelineCache,
};
use super::styles_xml::{parse_styles_xml_full_with_num_fmts, DxfColorEntry};
use super::theme::{parse_color_element, IndexedPalette, ThemePalette};
use super::{
    decode_xml_to_utf8, for_each_xml_event, get_attr, get_attr_bool, get_attr_f64, get_attr_u32,
    normalize_zip_path, ooxml_col_width_to_px, push_xml_text_or_ref, rels_path_for_part,
    resolve_rel_target, row_height_pt_to_px, unescape_ooxml_text, ContentTypesIndex,
    OoxmlArchiveCache, OoxmlSheetMeta,
};

#[derive(Debug, Clone)]
pub(crate) struct RelationshipEntry {
    pub(crate) id: String,
    pub(crate) rel_type: String,
    pub(crate) target: String,
    pub(crate) is_external: bool,
}

#[derive(Debug, Clone)]
struct WorkbookSheetRef {
    name: String,
    sheet_id: u32,
    rid: String,
    state: SheetVisibility,
}

#[derive(Debug, Clone)]
struct ParsedDefinedName {
    name: String,
    local_sheet_id: Option<u32>,
    comment: String,
    hidden: bool,
    formula_or_ref: String,
}

#[derive(Debug, Clone)]
struct ParsedCustomWorkbookView {
    name: String,
    guid: String,
    active_sheet_id: Option<u32>,
    include_print_settings: bool,
    include_hidden_rows_cols_filter: bool,
    show_formula_bar: bool,
    show_status_bar: bool,
    show_horizontal_scroll: bool,
    show_vertical_scroll: bool,
    show_sheet_tabs: bool,
}

#[derive(Debug, Default)]
struct ParsedWorkbookXml {
    date_1904: bool,
    filter_privacy: bool,
    hide_pivot_field_list: bool,
    tab_ratio: Option<u16>,
    show_horizontal_scroll: Option<bool>,
    show_vertical_scroll: Option<bool>,
    show_sheet_tabs: Option<bool>,
    show_objects: crate::grid::ShowObjectsMode,
    backup_file: bool,
    auto_compress_pictures: Option<bool>,
    full_precision: Option<bool>,
    force_full_calc: bool,
    concurrent_calc: Option<bool>,
    save_external_link_values: Option<bool>,
    check_compatibility: bool,
    refresh_all_connections: bool,
    update_links: crate::grid::UpdateLinksMode,
    allow_refresh_query: Option<bool>,
    auto_filter_date_grouping: Option<bool>,
    calc_on_save: Option<bool>,
    auto_recover: Option<bool>,
    show_border_unselected_tables: Option<bool>,
    show_ink_annotation: Option<bool>,
    window_visibility: Option<crate::grid::WorkbookWindowVisibility>,
    first_sheet: Option<u32>,
    show_pivot_chart_filter: bool,
    publish_items: bool,
    window_minimized: bool,
    window_x: Option<i32>,
    window_y: Option<i32>,
    window_width: Option<u32>,
    window_height: Option<u32>,
    concurrent_manual_count: Option<u32>,
    repair_load: bool,
    crash_save: bool,
    data_extract_load: bool,
    date_compatibility: Option<bool>,
    prompted_solutions: bool,
    builtin_function_group_count: Option<u32>,
    web_pub_css: Option<bool>,
    web_pub_thicket: Option<bool>,
    web_pub_long_file_names: Option<bool>,
    web_pub_vml: Option<bool>,
    web_pub_allow_png: Option<bool>,
    web_pub_target_screen_size: Option<crate::grid::TargetScreenSize>,
    web_pub_dpi: Option<u32>,
    web_pub_code_page: Option<u32>,
    default_theme_version: Option<u32>,
    ole_size_ref: Option<String>,
    smart_tag_embed: bool,
    smart_tag_show: Option<crate::grid::SmartTagShowMode>,
    smart_tag_types: Vec<crate::grid::SmartTagTypeSpec>,
    web_publish_objects: Vec<crate::grid::WebPublishObjectSpec>,
    calc_mode: CalcMode,
    r1c1_mode: bool,
    iterate: bool,
    iterate_count: Option<u32>,
    iterate_delta: Option<f64>,
    calc_id: Option<String>,
    full_calc_on_load: Option<bool>,
    active_tab: Option<u32>,
    defined_names: Vec<ParsedDefinedName>,
    sheets: Vec<WorkbookSheetRef>,
    external_reference_rids: Vec<String>,
    pivot_caches: Vec<(u32, String)>,
    slicer_cache_rids: Vec<String>,
    timeline_cache_rids: Vec<String>,
    custom_views: Vec<ParsedCustomWorkbookView>,
    workbook_protection: Option<WorkbookProtection>,
    file_sharing: Option<FileSharingSpec>,
}

struct PendingCustomSheetView {
    spec: CustomSheetViewSpec,
    pending_split: Option<PendingSplitPane>,
}

struct SheetLoadOutput {
    sheet: Worksheet,
    cached_formulas: Vec<(CellCoord, String)>,
    dirty_formulas: Vec<CellCoord>,
    default_row_height_pt: Option<f64>,
    default_col_width_chars: Option<f64>,
    show_grid_lines: Option<bool>,
    drawing_targets: Vec<String>,
    legacy_drawing_targets: Vec<String>,
    table_targets: Vec<String>,
    custom_sheet_views: Vec<PendingCustomSheetView>,
    custom_prop_targets: Vec<(String, String)>,
    background_image_target: Option<String>,
    legacy_drawing_hf_target: Option<String>,
    inline_rich: Vec<(CellCoord, Vec<RichTextRun>)>,
}

/// Reads an unencrypted workbook container or `.xlsx`/`.xlsm` workbook from an in-memory byte slice.
pub fn read_xlsx_bytes(bytes: &[u8]) -> Result<Workbook, GridError> {
    read_xlsx_bytes_with_password(bytes, None)
}

/// Reads an `.xlsx`, `.xlsm`, `.xlsb`, or `.xls` workbook from memory, decrypting encrypted
/// MS-OFFCRYPTO or BIFF8 `FILEPASS` containers when `password` is provided.
pub fn read_xlsx_bytes_with_password(
    bytes: &[u8],
    password: Option<&str>,
) -> Result<Workbook, GridError> {
    crate::biff::load_workbook_from_bytes_with_password(bytes, password)
}

/// Parses an unencrypted OOXML `.xlsx` / `.xlsm` ZIP buffer directly.
pub(crate) fn read_xlsx_bytes_plain(zip_bytes: &[u8]) -> Result<Workbook, GridError> {
    let mut archive = ZipArchive::new(Cursor::new(zip_bytes))
        .map_err(|e| GridError::Ooxml(format!("invalid ZIP archive: {e}")))?;

    let mut part_order = Vec::with_capacity(archive.len());
    let mut parts = HashMap::with_capacity(archive.len());
    for idx in 0..archive.len() {
        let mut entry = archive
            .by_index(idx)
            .map_err(|e| GridError::Ooxml(format!("failed reading ZIP entry #{idx}: {e}")))?;
        if entry.is_dir() {
            continue;
        }
        let norm_name = normalize_zip_path(entry.name());
        if norm_name.is_empty() {
            continue;
        }
        let mut data = Vec::with_capacity(entry.size().min(16 * 1024 * 1024) as usize);
        entry
            .read_to_end(&mut data)
            .map_err(|e| GridError::Ooxml(format!("failed decompressing '{norm_name}': {e}")))?;
        if !parts.contains_key(&norm_name) {
            part_order.push(norm_name.clone());
        }
        parts.insert(norm_name, data);
    }

    let tmp_cache = OoxmlArchiveCache::new(
        part_order,
        parts,
        "xl/workbook.xml".to_string(),
        "xl/_rels/workbook.xml.rels".to_string(),
    );

    let content_types = match tmp_cache.get_part("[Content_Types].xml") {
        Some(ct_bytes) => parse_content_types(ct_bytes)?,
        None => ContentTypesIndex::default(),
    };

    let root_rels = match tmp_cache.get_part("_rels/.rels") {
        Some(r_bytes) => parse_relationships("", r_bytes)?,
        None => Vec::new(),
    };

    let workbook_path = root_rels
        .iter()
        .find(|r| !r.is_external && r.rel_type.ends_with("/officeDocument"))
        .map(|r| r.target.clone())
        .unwrap_or_else(|| "xl/workbook.xml".to_string());
    let workbook_rels_path = rels_path_for_part(&workbook_path);

    let workbook_bytes = tmp_cache
        .get_part(&workbook_path)
        .ok_or_else(|| GridError::Ooxml(format!("missing workbook part '{workbook_path}'")))?;
    let wb_meta = parse_workbook_xml(workbook_bytes)?;
    if wb_meta.sheets.is_empty() {
        return Err(GridError::Ooxml(
            "workbook contains no worksheets".to_string(),
        ));
    }

    let wb_rels = match tmp_cache.get_part(&workbook_rels_path) {
        Some(bytes) => parse_relationships(&workbook_path, bytes)?,
        None => Vec::new(),
    };
    let wb_rel_map: HashMap<&str, &RelationshipEntry> =
        wb_rels.iter().map(|r| (r.id.as_str(), r)).collect();

    let find_wb_rel_target = |suffix: &str| -> Option<String> {
        wb_rels
            .iter()
            .find(|r| !r.is_external && r.rel_type.ends_with(suffix))
            .map(|r| r.target.clone())
    };

    let theme_path = find_wb_rel_target("/theme").or_else(|| {
        tmp_cache
            .get_part("xl/theme/theme1.xml")
            .map(|_| "xl/theme/theme1.xml".to_string())
    });
    let styles_path = find_wb_rel_target("/styles").or_else(|| {
        tmp_cache
            .get_part("xl/styles.xml")
            .map(|_| "xl/styles.xml".to_string())
    });
    let shared_strings_path = find_wb_rel_target("/sharedStrings").or_else(|| {
        tmp_cache
            .get_part("xl/sharedStrings.xml")
            .map(|_| "xl/sharedStrings.xml".to_string())
    });

    let theme_palette = match theme_path.as_deref().and_then(|p| tmp_cache.get_part(p)) {
        Some(t_bytes) => ThemePalette::from_xml(t_bytes)?,
        None => ThemePalette::default_office(),
    };

    let mut wb = Workbook::new();
    {
        let opts = wb.options_mut();
        opts.calc_mode = wb_meta.calc_mode;
        opts.date_1904 = wb_meta.date_1904;
        opts.filter_privacy = wb_meta.filter_privacy;
        opts.hide_pivot_field_list = wb_meta.hide_pivot_field_list;
        opts.tab_ratio = wb_meta.tab_ratio;
        if let Some(v) = wb_meta.show_horizontal_scroll {
            opts.show_horizontal_scroll = v;
        }
        if let Some(v) = wb_meta.show_vertical_scroll {
            opts.show_vertical_scroll = v;
        }
        if let Some(v) = wb_meta.show_sheet_tabs {
            opts.show_sheet_tabs = v;
        }
        opts.show_objects = wb_meta.show_objects;
        opts.backup_file = wb_meta.backup_file;
        if let Some(v) = wb_meta.auto_compress_pictures {
            opts.auto_compress_pictures = v;
        }
        if let Some(v) = wb_meta.full_precision {
            opts.full_precision = v;
        }
        opts.force_full_calc = wb_meta.force_full_calc;
        if let Some(v) = wb_meta.concurrent_calc {
            opts.concurrent_calc = v;
        }
        if let Some(v) = wb_meta.save_external_link_values {
            opts.save_external_link_values = v;
        }
        opts.check_compatibility = wb_meta.check_compatibility;
        opts.refresh_all_connections = wb_meta.refresh_all_connections;
        opts.update_links = wb_meta.update_links;
        if let Some(v) = wb_meta.allow_refresh_query {
            opts.allow_refresh_query = v;
        }
        if let Some(v) = wb_meta.auto_filter_date_grouping {
            opts.auto_filter_date_grouping = v;
        }
        if let Some(v) = wb_meta.calc_on_save {
            opts.calc_on_save = v;
        }
        if let Some(v) = wb_meta.auto_recover {
            opts.auto_recover = v;
        }
        if let Some(v) = wb_meta.show_border_unselected_tables {
            opts.show_border_unselected_tables = v;
        }
        if let Some(v) = wb_meta.show_ink_annotation {
            opts.show_ink_annotation = v;
        }
        if let Some(v) = wb_meta.window_visibility {
            opts.window_visibility = v;
        }
        if let Some(fs) = wb_meta.first_sheet {
            opts.first_sheet = fs;
        }
        opts.show_pivot_chart_filter = wb_meta.show_pivot_chart_filter;
        opts.publish_items = wb_meta.publish_items;
        opts.window_minimized = wb_meta.window_minimized;
        opts.window_x = wb_meta.window_x;
        opts.window_y = wb_meta.window_y;
        opts.window_width = wb_meta.window_width;
        opts.window_height = wb_meta.window_height;
        opts.concurrent_manual_count = wb_meta.concurrent_manual_count;
        opts.repair_load = wb_meta.repair_load;
        opts.crash_save = wb_meta.crash_save;
        opts.data_extract_load = wb_meta.data_extract_load;
        opts.date_compatibility = wb_meta.date_compatibility;
        opts.prompted_solutions = wb_meta.prompted_solutions;
        opts.builtin_function_group_count = wb_meta.builtin_function_group_count;
        opts.web_pub_css = wb_meta.web_pub_css;
        opts.web_pub_thicket = wb_meta.web_pub_thicket;
        opts.web_pub_long_file_names = wb_meta.web_pub_long_file_names;
        opts.web_pub_vml = wb_meta.web_pub_vml;
        opts.web_pub_allow_png = wb_meta.web_pub_allow_png;
        opts.web_pub_target_screen_size = wb_meta.web_pub_target_screen_size;
        opts.web_pub_dpi = wb_meta.web_pub_dpi;
        opts.web_pub_code_page = wb_meta.web_pub_code_page;
        opts.default_theme_version = wb_meta.default_theme_version;
        opts.smart_tag_embed = wb_meta.smart_tag_embed;
        opts.smart_tag_show = wb_meta.smart_tag_show;
        opts.r1c1_mode = wb_meta.r1c1_mode;
        opts.iterate = wb_meta.iterate;
        if let Some(cnt) = wb_meta.iterate_count {
            opts.iterate_count = cnt;
        }
        if let Some(delta) = wb_meta.iterate_delta {
            opts.iterate_delta = delta;
        }
    }
    wb.set_ole_size_ref(wb_meta.ole_size_ref.clone());
    if !wb_meta.smart_tag_types.is_empty() {
        wb.set_smart_tag_types(wb_meta.smart_tag_types.clone());
    }
    if !wb_meta.web_publish_objects.is_empty() {
        wb.set_web_publish_objects(wb_meta.web_publish_objects.clone());
    }

    let (xf_style_ids, indexed_palette, dxf_styles, custom_num_fmts, table_style_defaults) =
        match styles_path.as_deref().and_then(|p| tmp_cache.get_part(p)) {
            Some(s_bytes) => {
                parse_styles_xml_full_with_num_fmts(s_bytes, &theme_palette, wb.styles_mut())?
            }
            None => (
                Vec::new(),
                IndexedPalette::default_ecmascript(),
                Vec::new(),
                HashMap::new(),
                super::styles_xml::ParsedTableStyleDefaults::default(),
            ),
        };
    if table_style_defaults.default_table_style.is_some() {
        wb.set_default_table_style(table_style_defaults.default_table_style);
    }
    if table_style_defaults.default_pivot_style.is_some() {
        wb.set_default_pivot_style(table_style_defaults.default_pivot_style);
    }
    if !table_style_defaults.indexed_overrides.is_empty() {
        let mut overrides = std::collections::BTreeMap::new();
        for (i, &rgb) in table_style_defaults
            .indexed_overrides
            .iter()
            .take(super::theme::DEFAULT_INDEXED_COLORS.len())
            .enumerate()
        {
            let rgb24 = rgb & 0x00FF_FFFF;
            if rgb24 != super::theme::DEFAULT_INDEXED_COLORS[i] {
                overrides.insert(i as u8, rgb24);
            }
        }
        if !overrides.is_empty() {
            wb.set_indexed_palette_overrides(overrides);
        }
    }
    if !table_style_defaults.mru_colors.is_empty() {
        wb.set_mru_colors(table_style_defaults.mru_colors);
    }
    if !table_style_defaults.named_cell_styles.is_empty() {
        wb.set_named_cell_styles(table_style_defaults.named_cell_styles);
    }
    let dxf_id_map: Vec<u32> = dxf_styles
        .iter()
        .map(|d| wb.intern_dxf(d.clone()))
        .collect();
    let dxf_colors: Vec<DxfColorEntry> = dxf_styles
        .iter()
        .map(|d| DxfColorEntry {
            fill_rgb: d.effective_fill_rgb(),
            font_rgb: d.effective_font_color_rgb(),
        })
        .collect();

    let sst_ids = match shared_strings_path
        .as_deref()
        .and_then(|p| tmp_cache.get_part(p))
    {
        Some(sst_bytes) => {
            parse_shared_strings(sst_bytes, &mut wb, &theme_palette, &indexed_palette)?
        }
        None => Vec::new(),
    };

    let mut loaded_sheets = Vec::with_capacity(wb_meta.sheets.len());
    let mut sheet_metas = Vec::with_capacity(wb_meta.sheets.len());
    let mut all_cached_formulas: Vec<(String, CellCoord, String)> = Vec::new();
    let mut all_dirty_formulas: Vec<(String, CellCoord)> = Vec::new();
    let mut managed_drawing_paths: HashSet<String> = HashSet::new();
    let mut managed_media_paths: HashSet<String> = HashSet::new();
    let mut managed_chart_paths: HashSet<String> = HashSet::new();
    let mut managed_pivot_cache_paths: HashSet<String> = HashSet::new();
    let mut managed_pivot_table_paths: HashSet<String> = HashSet::new();
    let mut managed_slicer_paths: HashSet<String> = HashSet::new();
    let mut managed_timeline_paths: HashSet<String> = HashSet::new();
    let mut managed_threaded_comment_paths: HashSet<String> = HashSet::new();
    let mut loaded_charts: Vec<ChartSpec> = Vec::new();
    let mut unmanaged_chart_targets: HashMap<u32, String> = HashMap::new();
    let mut next_chart_id = 1u32;

    let mut loaded_pivot_caches: Vec<PivotCache> = Vec::new();
    let mut cache_meta_by_id: HashMap<u32, ParsedPivotCacheMeta> = HashMap::new();
    let mut cache_id_by_ooxml: HashMap<u32, u32> = HashMap::new();
    let mut cache_id_by_x14: HashMap<u32, u32> = HashMap::new();
    let mut cache_id_by_path: HashMap<String, u32> = HashMap::new();
    for (ooxml_cid, rid) in &wb_meta.pivot_caches {
        let Some(rel) = wb_rel_map.get(rid.as_str()).filter(|r| !r.is_external) else {
            continue;
        };
        let norm_def = normalize_zip_path(&rel.target);
        let Some(def_bytes) = tmp_cache.get_part(&norm_def) else {
            continue;
        };
        managed_pivot_cache_paths.insert(norm_def.to_ascii_lowercase());
        let def_rels_path = rels_path_for_part(&norm_def);
        let rec_bytes = if let Some(rb) = tmp_cache.get_part(&def_rels_path) {
            managed_pivot_cache_paths.insert(def_rels_path.to_ascii_lowercase());
            let def_rels = parse_relationships(&norm_def, rb)?;
            def_rels
                .into_iter()
                .find(|r| !r.is_external && r.rel_type.ends_with("/pivotCacheRecords"))
                .and_then(|r| {
                    let norm_rec = normalize_zip_path(&r.target);
                    managed_pivot_cache_paths.insert(norm_rec.to_ascii_lowercase());
                    tmp_cache.get_part(&norm_rec)
                })
        } else {
            None
        };
        let internal_cid = loaded_pivot_caches.len() as u32 + 1;
        let parsed_def =
            parse_pivot_cache_def_xml(def_bytes, internal_cid, rec_bytes, wb_meta.date_1904)?;
        cache_id_by_ooxml.insert(*ooxml_cid, internal_cid);
        if let Some(x14_cid) = parsed_def.x14_pivot_cache_id {
            cache_id_by_x14.insert(x14_cid, internal_cid);
        }
        cache_id_by_path.insert(norm_def.to_ascii_lowercase(), internal_cid);
        cache_meta_by_id.insert(internal_cid, parsed_def.meta);
        loaded_pivot_caches.push(parsed_def.cache);
    }

    let mut slicer_cache_id_map: HashMap<u32, u32> = cache_id_by_ooxml.clone();
    for (&x14_cid, &internal_cid) in &cache_id_by_x14 {
        slicer_cache_id_map.insert(x14_cid, internal_cid);
    }
    let cache_by_internal_id: HashMap<u32, &PivotCache> =
        loaded_pivot_caches.iter().map(|c| (c.id, c)).collect();
    let caches_by_ext_id: HashMap<u32, &PivotCache> = slicer_cache_id_map
        .iter()
        .filter_map(|(&ext_id, &internal_cid)| {
            cache_by_internal_id
                .get(&internal_cid)
                .map(|&c| (ext_id, c))
        })
        .collect();

    let mut parsed_slicer_caches: HashMap<String, ParsedSlicerCache> = HashMap::new();
    let mut seen_sc_paths: HashSet<String> = HashSet::new();
    for rid in &wb_meta.slicer_cache_rids {
        if let Some(rel) = wb_rel_map.get(rid.as_str()).filter(|r| !r.is_external) {
            let norm_sc = normalize_zip_path(&rel.target);
            if seen_sc_paths.insert(norm_sc.to_ascii_lowercase()) {
                if let Some(sc_bytes) = tmp_cache.get_part(&norm_sc) {
                    managed_slicer_paths.insert(norm_sc.to_ascii_lowercase());
                    let sc =
                        parse_slicer_cache_xml(sc_bytes, &caches_by_ext_id, wb_meta.date_1904)?;
                    parsed_slicer_caches.insert(sc.cache_name.to_ascii_lowercase(), sc);
                }
            }
        }
    }
    for rel in wb_rel_map.values() {
        if !rel.is_external && rel.rel_type.ends_with("/slicerCache") {
            let norm_sc = normalize_zip_path(&rel.target);
            if seen_sc_paths.insert(norm_sc.to_ascii_lowercase()) {
                if let Some(sc_bytes) = tmp_cache.get_part(&norm_sc) {
                    managed_slicer_paths.insert(norm_sc.to_ascii_lowercase());
                    let sc =
                        parse_slicer_cache_xml(sc_bytes, &caches_by_ext_id, wb_meta.date_1904)?;
                    parsed_slicer_caches.insert(sc.cache_name.to_ascii_lowercase(), sc);
                }
            }
        }
    }

    let mut parsed_timeline_caches: HashMap<String, ParsedTimelineCache> = HashMap::new();
    let mut seen_tc_paths: HashSet<String> = HashSet::new();
    for rid in &wb_meta.timeline_cache_rids {
        if let Some(rel) = wb_rel_map.get(rid.as_str()).filter(|r| !r.is_external) {
            let norm_tc = normalize_zip_path(&rel.target);
            if seen_tc_paths.insert(norm_tc.to_ascii_lowercase()) {
                if let Some(tc_bytes) = tmp_cache.get_part(&norm_tc) {
                    managed_timeline_paths.insert(norm_tc.to_ascii_lowercase());
                    let tc = parse_timeline_cache_xml(tc_bytes)?;
                    parsed_timeline_caches.insert(tc.cache_name.to_ascii_lowercase(), tc);
                }
            }
        }
    }
    for rel in wb_rel_map.values() {
        if !rel.is_external && rel.rel_type.ends_with("/timelineCache") {
            let norm_tc = normalize_zip_path(&rel.target);
            if seen_tc_paths.insert(norm_tc.to_ascii_lowercase()) {
                if let Some(tc_bytes) = tmp_cache.get_part(&norm_tc) {
                    managed_timeline_paths.insert(norm_tc.to_ascii_lowercase());
                    let tc = parse_timeline_cache_xml(tc_bytes)?;
                    parsed_timeline_caches.insert(tc.cache_name.to_ascii_lowercase(), tc);
                }
            }
        }
    }

    let mut loaded_pivot_tables: Vec<PivotTable> = Vec::new();
    let mut pivot_id_by_name: HashMap<String, (u32, u32)> = HashMap::new();
    let mut next_pivot_id = 1u32;
    let mut pending_sheet_slicers: Vec<(String, Vec<String>)> = Vec::new();
    let mut slicer_anchors_by_sheet: HashMap<String, HashMap<String, AnchorKind>> = HashMap::new();
    let mut pending_sheet_timelines: Vec<(String, Vec<String>)> = Vec::new();
    let mut timeline_anchors_by_sheet: HashMap<String, HashMap<String, AnchorKind>> =
        HashMap::new();

    let mut custom_views_by_sheet: HashMap<String, Vec<PendingCustomSheetView>> = HashMap::new();
    for (idx, sref) in wb_meta.sheets.iter().enumerate() {
        let part_path = wb_rel_map
            .get(sref.rid.as_str())
            .filter(|r| !r.is_external)
            .map(|r| r.target.clone())
            .unwrap_or_else(|| format!("xl/worksheets/sheet{}.xml", idx + 1));

        let sheet_bytes = tmp_cache.get_part(&part_path).ok_or_else(|| {
            GridError::Ooxml(format!(
                "missing worksheet part '{part_path}' for sheet '{}'",
                sref.name
            ))
        })?;

        let rels_path = rels_path_for_part(&part_path);
        let sheet_rels = match tmp_cache.get_part(&rels_path) {
            Some(r_bytes) => parse_relationships(&part_path, r_bytes)?,
            None => Vec::new(),
        };
        let has_rels = tmp_cache.get_part(&rels_path).is_some();

        let comments_path = sheet_rels
            .iter()
            .find(|r| !r.is_external && r.rel_type.ends_with("/comments"))
            .map(|r| r.target.clone());
        let threaded_comments_targets: Vec<String> = sheet_rels
            .iter()
            .filter(|r| !r.is_external && r.rel_type.ends_with("/threadedComment"))
            .map(|r| normalize_zip_path(&r.target))
            .collect();

        let normal_font = &wb
            .styles()
            .get(xf_style_ids.first().copied().unwrap_or(0))
            .font;
        let normal_digit_px = screen_digit_px(&normal_font.name, normal_font.size);
        let mut loaded = parse_worksheet_xml(
            &sref.name,
            sref.state,
            sheet_bytes,
            &sheet_rels,
            &sst_ids,
            &xf_style_ids,
            &theme_palette,
            &indexed_palette,
            &dxf_colors,
            &dxf_id_map,
            wb_meta.date_1904,
            normal_digit_px,
        )?;

        if let Some(c_path) = comments_path.as_deref() {
            if let Some(c_bytes) = tmp_cache.get_part(c_path) {
                parse_comments_xml(c_bytes, &mut loaded.sheet)?;
            }
        }
        loaded.sheet.mark_comments_clean();
        for tc_path in &threaded_comments_targets {
            if let Some(tc_bytes) = tmp_cache.get_part(tc_path) {
                managed_threaded_comment_paths.insert(tc_path.to_ascii_lowercase());
                let items = parse_threaded_comments_xml(tc_bytes)?;
                if !items.is_empty() {
                    let mut merged = loaded.sheet.threaded_comments().to_vec();
                    merged.extend(items);
                    loaded.sheet.set_threaded_comments(merged);
                }
            }
        }

        for (coord, runs) in std::mem::take(&mut loaded.inline_rich) {
            if let Some(mut rec) = loaded.sheet.get_record(coord).cloned() {
                let text: String = runs.iter().map(|r| r.text.as_str()).collect();
                let extras = TextExtras {
                    runs,
                    phonetic: None,
                };
                rec.value = StoredValue::SharedText(
                    wb.shared_strings_mut().intern_with_extras(&text, extras),
                );
                loaded.sheet.set_record(coord, Some(rec));
            }
        }

        for t_path in &loaded.table_targets {
            if let Some(t_bytes) = tmp_cache.get_part(t_path) {
                parse_table_xml(t_bytes, &dxf_colors, &mut loaded.sheet)?;
            }
        }
        if !loaded.custom_prop_targets.is_empty() {
            let mut props = Vec::with_capacity(loaded.custom_prop_targets.len());
            for (cp_name, cp_path) in &loaded.custom_prop_targets {
                if let Some(raw) = tmp_cache.get_part(cp_path) {
                    let slice = if raw.len() >= 2 && raw[0] == 0xFF && raw[1] == 0xFE {
                        &raw[2..]
                    } else {
                        raw
                    };
                    let units: Vec<u16> = slice
                        .as_chunks::<2>()
                        .0
                        .iter()
                        .map(|&c| u16::from_le_bytes(c))
                        .collect();
                    let val = String::from_utf16_lossy(&units);
                    props.push((cp_name.clone(), val));
                }
            }
            if !props.is_empty() {
                loaded.sheet.set_custom_properties(props);
            }
        }

        let mut sheet_drawings: Vec<DrawingObject> = Vec::new();
        let mut sheet_slicer_anchors: HashMap<String, AnchorKind> = HashMap::new();
        let mut sheet_timeline_anchors: HashMap<String, AnchorKind> = HashMap::new();
        for d_path in &loaded.drawing_targets {
            let norm_d = normalize_zip_path(d_path);
            managed_drawing_paths.insert(norm_d.to_ascii_lowercase());
            let d_rels_path = rels_path_for_part(&norm_d);
            let d_rels = match tmp_cache.get_part(&d_rels_path) {
                Some(r_bytes) => {
                    managed_drawing_paths.insert(d_rels_path.to_ascii_lowercase());
                    parse_relationships(&norm_d, r_bytes)?
                }
                None => Vec::new(),
            };
            if let Some(d_bytes) = tmp_cache.get_part(&norm_d) {
                parse_drawing_xml(
                    d_bytes,
                    &norm_d,
                    &d_rels,
                    &tmp_cache,
                    &theme_palette,
                    &sref.name,
                    &mut wb,
                    &mut sheet_drawings,
                    &mut loaded_charts,
                    &mut sheet_slicer_anchors,
                    &mut sheet_timeline_anchors,
                    &mut managed_media_paths,
                    &mut managed_chart_paths,
                    &mut unmanaged_chart_targets,
                    &mut next_chart_id,
                )?;
            }
        }
        if !sheet_slicer_anchors.is_empty() {
            slicer_anchors_by_sheet.insert(sref.name.to_ascii_lowercase(), sheet_slicer_anchors);
        }
        if !sheet_timeline_anchors.is_empty() {
            timeline_anchors_by_sheet
                .insert(sref.name.to_ascii_lowercase(), sheet_timeline_anchors);
        }
        for vp in &loaded.legacy_drawing_targets {
            let norm_v = normalize_zip_path(vp);
            if let Some(v_bytes) = tmp_cache.get_part(&norm_v) {
                parse_vml_form_controls(v_bytes, &loaded.sheet, &mut sheet_drawings);
            }
        }
        let ctrl_prop_targets: Vec<String> = sheet_rels
            .iter()
            .filter(|r| !r.is_external && r.rel_type.ends_with("/ctrlProp"))
            .map(|r| normalize_zip_path(&r.target))
            .collect();
        if !ctrl_prop_targets.is_empty() {
            enrich_form_controls_from_ctrl_props(
                &tmp_cache,
                &ctrl_prop_targets,
                &mut sheet_drawings,
            );
        }
        if !sheet_drawings.is_empty() {
            loaded.sheet.set_drawings(sheet_drawings);
        }
        loaded.sheet.mark_form_controls_clean();
        if let Some(bg_path) = loaded.background_image_target.as_deref() {
            let norm_bg = normalize_zip_path(bg_path);
            if let Some(img_bytes) = tmp_cache.get_part(&norm_bg) {
                managed_media_paths.insert(norm_bg.to_ascii_lowercase());
                let ext = norm_bg
                    .rsplit_once('.')
                    .map(|(_, e)| e)
                    .filter(|e| !e.is_empty());
                if let Ok(mid) = wb.intern_media(img_bytes.to_vec(), None, ext) {
                    loaded.sheet.set_background_image_media_id(Some(mid));
                }
            }
        }
        if let Some(hf_vml_path) = loaded.legacy_drawing_hf_target.as_deref() {
            let norm_vml = normalize_zip_path(hf_vml_path);
            if let Some(vml_bytes) = tmp_cache.get_part(&norm_vml) {
                let vml_rels_p = rels_path_for_part(&norm_vml);
                let mut vml_rel_map: HashMap<String, String> = HashMap::new();
                if let Some(raw_vr) = tmp_cache.get_part(&vml_rels_p) {
                    if let Ok(vrels) = parse_relationships(&norm_vml, raw_vr) {
                        for vr in vrels {
                            if !vr.is_external {
                                vml_rel_map.insert(vr.id, normalize_zip_path(&vr.target));
                            }
                        }
                    }
                }
                for (slot, rel_id, title, w_pt, h_pt) in parse_header_footer_vml_shapes(vml_bytes) {
                    if let Some(img_path) = vml_rel_map.get(&rel_id) {
                        if let Some(img_bytes) = tmp_cache.get_part(img_path) {
                            managed_media_paths.insert(img_path.to_ascii_lowercase());
                            let ext = img_path
                                .rsplit_once('.')
                                .map(|(_, e)| e)
                                .filter(|e| !e.is_empty());
                            if let Ok(mid) = wb.intern_media(img_bytes.to_vec(), None, ext) {
                                loaded.sheet.set_header_footer_picture(
                                    &slot,
                                    Some(crate::grid::HeaderFooterPictureSpec {
                                        media_id: mid,
                                        title,
                                        width_pt: w_pt,
                                        height_pt: h_pt,
                                    }),
                                );
                            }
                        }
                    }
                }
            }
        }

        for (coord, f_str) in loaded.cached_formulas {
            all_cached_formulas.push((sref.name.clone(), coord, f_str));
        }
        for coord in loaded.dirty_formulas {
            all_dirty_formulas.push((sref.name.clone(), coord));
        }

        let pivot_table_targets: Vec<String> = sheet_rels
            .iter()
            .filter(|r| !r.is_external && r.rel_type.ends_with("/pivotTable"))
            .map(|r| normalize_zip_path(&r.target))
            .collect();
        let slicer_targets: Vec<String> = sheet_rels
            .iter()
            .filter(|r| !r.is_external && r.rel_type.ends_with("/slicer"))
            .map(|r| normalize_zip_path(&r.target))
            .collect();
        let timeline_targets: Vec<String> = sheet_rels
            .iter()
            .filter(|r| !r.is_external && r.rel_type.ends_with("/timeline"))
            .map(|r| normalize_zip_path(&r.target))
            .collect();

        for pt_path in &pivot_table_targets {
            let Some(pt_bytes) = tmp_cache.get_part(pt_path) else {
                continue;
            };
            managed_pivot_table_paths.insert(pt_path.to_ascii_lowercase());
            let pt_rels_path = rels_path_for_part(pt_path);
            let mut mapped_cid = 0u32;
            if let Some(rb) = tmp_cache.get_part(&pt_rels_path) {
                managed_pivot_table_paths.insert(pt_rels_path.to_ascii_lowercase());
                let pt_rels = parse_relationships(pt_path, rb)?;
                if let Some(c_rel) = pt_rels
                    .into_iter()
                    .find(|r| !r.is_external && r.rel_type.ends_with("/pivotCacheDefinition"))
                {
                    let norm_c = normalize_zip_path(&c_rel.target);
                    if let Some(&cid) = cache_id_by_path.get(&norm_c.to_ascii_lowercase()) {
                        mapped_cid = cid;
                    }
                }
            }
            if mapped_cid == 0 {
                if let Some(raw_cid) = parse_pivot_table_cache_id_attr(pt_bytes) {
                    if let Some(&cid) = cache_id_by_ooxml.get(&raw_cid) {
                        mapped_cid = cid;
                    }
                }
            }
            if mapped_cid == 0 {
                mapped_cid = loaded_pivot_caches.first().map(|c| c.id).unwrap_or(1);
            }
            let cache_opt = loaded_pivot_caches.iter().find(|c| c.id == mapped_cid);
            let cache_meta_opt = cache_meta_by_id.get(&mapped_cid);
            let pid = next_pivot_id;
            next_pivot_id += 1;
            let pt = parse_pivot_table_xml(
                pt_bytes,
                &sref.name,
                pid,
                mapped_cid,
                cache_opt,
                cache_meta_opt,
                wb_meta.date_1904,
                Some(&custom_num_fmts),
            )?;
            pivot_id_by_name.insert(pt.name.to_ascii_lowercase(), (pt.id, pt.cache_id));
            loaded_pivot_tables.push(pt);
        }

        if !slicer_targets.is_empty() {
            pending_sheet_slicers.push((sref.name.clone(), slicer_targets.clone()));
        }
        if !timeline_targets.is_empty() {
            pending_sheet_timelines.push((sref.name.clone(), timeline_targets.clone()));
        }

        sheet_metas.push(OoxmlSheetMeta {
            name: sref.name.clone(),
            sheet_id: sref.sheet_id,
            rid: sref.rid.clone(),
            state: sref.state,
            part_path,
            rels_path: has_rels.then_some(rels_path),
            comments_path,
            threaded_comments_targets,
            drawing_targets: loaded.drawing_targets,
            legacy_drawing_targets: loaded.legacy_drawing_targets,
            table_targets: loaded.table_targets,
            pivot_table_targets,
            slicer_targets,
            timeline_targets,
            default_row_height_pt: loaded.default_row_height_pt,
            default_col_width_chars: loaded.default_col_width_chars,
            show_grid_lines: loaded.show_grid_lines,
        });
        if !loaded.custom_sheet_views.is_empty() {
            custom_views_by_sheet.insert(sref.name.clone(), loaded.custom_sheet_views);
        }
        let mut sheet = loaded.sheet;
        let normal_sid = xf_style_ids.first().copied().unwrap_or(0);
        let font = &wb.styles().get(normal_sid).font;
        let digit_px = screen_digit_px(&font.name, font.size);
        let (col_px, row_px) = default_cell_size(
            &font.name,
            font.size,
            loaded
                .default_col_width_chars
                .map(|w| ooxml_col_width_to_px(w, digit_px)),
            loaded.default_row_height_pt.map(row_height_pt_to_px),
            sheet.base_col_width(),
        );
        sheet.set_normal_cell(normal_sid, digit_px, col_px, row_px);
        loaded_sheets.push(sheet);
    }

    let mut loaded_slicers: Vec<PivotSlicer> = Vec::new();
    let mut next_slicer_id = 1u32;
    let empty_slicer_anchors: HashMap<String, AnchorKind> = HashMap::new();
    for (sheet_name, s_targets) in &pending_sheet_slicers {
        let sheet_anchors = slicer_anchors_by_sheet
            .get(&sheet_name.to_ascii_lowercase())
            .unwrap_or(&empty_slicer_anchors);
        for s_path in s_targets {
            let Some(s_bytes) = tmp_cache.get_part(s_path) else {
                continue;
            };
            managed_slicer_paths.insert(s_path.to_ascii_lowercase());
            let sl_rels = rels_path_for_part(s_path);
            if tmp_cache.get_part(&sl_rels).is_some() {
                managed_slicer_paths.insert(sl_rels.to_ascii_lowercase());
            }
            let mut sls = parse_slicers_xml(
                s_bytes,
                sheet_name,
                &parsed_slicer_caches,
                &slicer_cache_id_map,
                &pivot_id_by_name,
                sheet_anchors,
                &mut next_slicer_id,
            )?;
            loaded_slicers.append(&mut sls);
        }
    }

    let mut loaded_timelines: Vec<PivotTimeline> = Vec::new();
    let mut next_timeline_id = 1u32;
    let empty_timeline_anchors: HashMap<String, AnchorKind> = HashMap::new();
    for (sheet_name, t_targets) in &pending_sheet_timelines {
        let sheet_anchors = timeline_anchors_by_sheet
            .get(&sheet_name.to_ascii_lowercase())
            .unwrap_or(&empty_timeline_anchors);
        for t_path in t_targets {
            let Some(t_bytes) = tmp_cache.get_part(t_path) else {
                continue;
            };
            managed_timeline_paths.insert(t_path.to_ascii_lowercase());
            let tl_rels = rels_path_for_part(t_path);
            if tmp_cache.get_part(&tl_rels).is_some() {
                managed_timeline_paths.insert(tl_rels.to_ascii_lowercase());
            }
            let views = parse_timelines_xml(t_bytes)?;
            for view in views {
                let tc_opt = parsed_timeline_caches.get(&view.cache_name.to_ascii_lowercase());
                let mut target_pivot_ids = Vec::new();
                let mut pivot_hint_cid: Option<u32> = None;
                if let Some(tc) = tc_opt {
                    for pt_name in &tc.target_pivot_names {
                        if let Some(&(pid, cid)) =
                            pivot_id_by_name.get(&pt_name.to_ascii_lowercase())
                        {
                            target_pivot_ids.push(pid);
                            if pivot_hint_cid.is_none() {
                                pivot_hint_cid = Some(cid);
                            }
                        }
                    }
                }
                let resolved_cid = tc_opt
                    .and_then(|tc| tc.ooxml_pivot_cache_id)
                    .and_then(|ext| slicer_cache_id_map.get(&ext).copied())
                    .or(pivot_hint_cid)
                    .or_else(|| {
                        tc_opt.and_then(|tc| {
                            loaded_pivot_caches
                                .iter()
                                .find(|pc| pc.field_index(&tc.field_name).is_some())
                                .map(|pc| pc.id)
                        })
                    })
                    .or_else(|| loaded_pivot_caches.first().map(|pc| pc.id));
                let Some(pivot_cache_id) = resolved_cid else {
                    continue;
                };
                let field_name = tc_opt
                    .map(|tc| tc.field_name.clone())
                    .filter(|s| !s.is_empty())
                    .unwrap_or_else(|| view.caption.clone());
                if field_name.trim().is_empty() {
                    continue;
                }
                let anchor = view
                    .anchor
                    .or_else(|| sheet_anchors.get(&view.name.to_ascii_lowercase()).cloned())
                    .unwrap_or(AnchorKind::OneCell {
                        from: AnchorPoint {
                            col: 4,
                            col_off_emu: 0,
                            row: 1,
                            row_off_emu: 0,
                        },
                        width_emu: 260 * EMU_PER_PX as i64,
                        height_emu: 120 * EMU_PER_PX as i64,
                    });
                let id = next_timeline_id;
                next_timeline_id += 1;
                loaded_timelines.push(PivotTimeline {
                    id,
                    name: view.name,
                    caption: view.caption,
                    cache_name: view.cache_name,
                    pivot_cache_id,
                    field_name,
                    target_pivot_ids,
                    granularity: view.granularity,
                    start_date: tc_opt.and_then(|tc| tc.start_date),
                    end_date: tc_opt.and_then(|tc| tc.end_date),
                    sheet: view.sheet.unwrap_or_else(|| sheet_name.clone()),
                    anchor,
                    style_name: view.style_name,
                });
            }
        }
    }

    let mut defined_names: Vec<DefinedName> = wb_meta
        .defined_names
        .into_iter()
        .filter(|dn| !dn.name.is_empty())
        .filter(|dn| {
            let formula_trimmed = dn.formula_or_ref.trim();
            !(dn.local_sheet_id.is_none()
                && (formula_trimmed.eq_ignore_ascii_case("#N/A")
                    || formula_trimmed.eq_ignore_ascii_case("=#N/A"))
                && (parsed_slicer_caches.contains_key(&dn.name.to_ascii_lowercase())
                    || parsed_timeline_caches.contains_key(&dn.name.to_ascii_lowercase())))
        })
        .filter_map(|dn| {
            let scope = match dn.local_sheet_id {
                Some(idx) => Some(wb_meta.sheets.get(idx as usize)?.name.clone()),
                None => None,
            };
            Some(DefinedName {
                name: dn.name,
                scope,
                formula_or_ref: crate::formula::normalize_ooxml_xlpm_formula(&dn.formula_or_ref),
                comment: dn.comment,
                hidden: dn.hidden,
            })
        })
        .collect();

    let mut cache = tmp_cache;
    cache.content_types = content_types;
    cache.workbook_path = workbook_path;
    cache.workbook_rels_path = workbook_rels_path;
    cache.styles_path = styles_path;
    cache.theme_path = theme_path;
    cache.shared_strings_path = shared_strings_path;
    cache.sheet_metas = sheet_metas;
    cache.active_tab = wb_meta.active_tab;
    cache.calc_id = wb_meta.calc_id;
    cache.full_calc_on_load = wb_meta.full_calc_on_load;
    cache.theme_palette = theme_palette;
    cache.indexed_palette = indexed_palette;
    cache.managed_drawing_paths = managed_drawing_paths;
    cache.managed_media_paths = managed_media_paths;
    cache.managed_chart_paths = managed_chart_paths;
    cache.managed_pivot_cache_paths = managed_pivot_cache_paths;
    cache.managed_pivot_table_paths = managed_pivot_table_paths;
    cache.managed_slicer_paths = managed_slicer_paths;
    cache.managed_timeline_paths = managed_timeline_paths;
    cache.managed_threaded_comment_paths = managed_threaded_comment_paths;
    cache.unmanaged_chart_targets = unmanaged_chart_targets;

    let persons_target = find_wb_rel_target("/person").or_else(|| {
        cache
            .get_part("xl/persons/person.xml")
            .map(|_| "xl/persons/person.xml".to_string())
    });
    let loaded_persons = if let Some(ref pp) = persons_target {
        let norm_pp = normalize_zip_path(pp);
        let parsed_opt = cache
            .get_part(&norm_pp)
            .map(parse_persons_xml)
            .transpose()?;
        if let Some(persons) = parsed_opt {
            cache.managed_person_path = Some(norm_pp.to_ascii_lowercase());
            persons
        } else {
            Vec::new()
        }
    } else {
        Vec::new()
    };

    let vba_target = find_wb_rel_target("/vbaProject").or_else(|| {
        cache
            .get_part("xl/vbaProject.bin")
            .map(|_| "xl/vbaProject.bin".to_string())
    });
    let mut parsed_vba_project =
        vba_target
            .as_deref()
            .and_then(|p| cache.get_part(p))
            .map(
                |vba_bytes| match crate::vba::parse_vba_project_bin(vba_bytes) {
                    Ok(info) => info,
                    Err(e) => crate::vba::VbaProjectInfo::with_parse_error(e.to_string()),
                },
            );
    if let Some(vba_xml_bytes) = cache.get_part(crate::vba::HMS_VBA_MODULES_PART) {
        crate::vba::VbaProjectInfo::merge_custom_modules_xml_bytes(
            &mut parsed_vba_project,
            vba_xml_bytes,
        )?;
    }

    let mut loaded_external_links: Vec<crate::grid::ExternalWorkbookLink> = Vec::new();
    let mut ext_index_to_book: HashMap<String, String> = HashMap::new();
    let mut seen_ext_paths: HashSet<String> = HashSet::new();
    let mut ordered_ext_paths: Vec<String> = Vec::new();
    for rid in &wb_meta.external_reference_rids {
        if let Some(rel) = wb_rel_map.get(rid.as_str()).filter(|r| !r.is_external) {
            let norm = normalize_zip_path(&rel.target);
            if seen_ext_paths.insert(norm.to_ascii_lowercase()) {
                ordered_ext_paths.push(norm);
            }
        }
    }
    for rel in &wb_rels {
        if !rel.is_external && rel.rel_type.ends_with("/externalLink") {
            let norm = normalize_zip_path(&rel.target);
            if seen_ext_paths.insert(norm.to_ascii_lowercase()) {
                ordered_ext_paths.push(norm);
            }
        }
    }
    for (idx0, ext_path) in ordered_ext_paths.iter().enumerate() {
        let Some(ext_bytes) = cache.get_part(ext_path) else {
            continue;
        };
        let ext_rels_path = rels_path_for_part(ext_path);
        let raw_target = cache
            .get_part(&ext_rels_path)
            .and_then(|rb| parse_relationships(ext_path, rb).ok())
            .and_then(|rels| {
                rels.into_iter()
                    .find(|r| r.rel_type.ends_with("/externalLinkPath"))
                    .map(|r| r.target)
            })
            .unwrap_or_default();
        let clean_target = crate::grid::Workbook::decode_file_uri_path(&raw_target);
        let file_name = clean_target
            .rsplit(['/', '\\'])
            .next()
            .filter(|s| !s.is_empty())
            .map(str::to_string)
            .unwrap_or_else(|| format!("ExternalBook{}.xlsx", idx0 + 1));
        if let Ok(link) = parse_external_link_xml(
            ext_bytes,
            &file_name,
            if raw_target.is_empty() {
                file_name.clone()
            } else {
                clean_target
            },
            &sst_ids,
            wb_meta.date_1904,
        ) {
            ext_index_to_book.insert((idx0 + 1).to_string(), link.name.clone());
            loaded_external_links.push(link);
        }
    }

    wb.set_loaded_sheets(loaded_sheets);
    wb.set_loaded_external_links(loaded_external_links);
    if !ext_index_to_book.is_empty() {
        for (s_name, coord, f_str) in &mut all_cached_formulas {
            let rewritten = crate::formula::rewrite_external_workbook_refs(f_str, |b| {
                ext_index_to_book.get(b).cloned()
            });
            if rewritten != *f_str {
                *f_str = rewritten.clone();
                if let Ok(ws) = wb.sheet_mut(s_name) {
                    if let Some(mut rec) = ws.get_record(*coord).cloned() {
                        rec.formula = Some(rewritten);
                        ws.set_record(*coord, Some(rec));
                    }
                }
            }
        }
        for (s_name, coord) in &all_dirty_formulas {
            if let Ok(ws) = wb.sheet_mut(s_name) {
                if let Some(mut rec) = ws.get_record(*coord).cloned() {
                    if let Some(ref f_str) = rec.formula {
                        let rewritten =
                            crate::formula::rewrite_external_workbook_refs(f_str, |b| {
                                ext_index_to_book.get(b).cloned()
                            });
                        if rewritten != *f_str {
                            rec.formula = Some(rewritten);
                            ws.set_record(*coord, Some(rec));
                        }
                    }
                }
            }
        }
        for dn in &mut defined_names {
            let rewritten =
                crate::formula::rewrite_external_workbook_refs(&dn.formula_or_ref, |b| {
                    ext_index_to_book.get(b).cloned()
                });
            if rewritten != dn.formula_or_ref {
                dn.formula_or_ref = rewritten;
            }
        }
    }
    wb.set_persons(loaded_persons);
    wb.set_workbook_protection(wb_meta.workbook_protection);
    wb.set_file_sharing(wb_meta.file_sharing);
    wb.set_loaded_defined_names(defined_names);
    wb.set_loaded_charts(loaded_charts);
    wb.set_loaded_pivots(
        loaded_pivot_caches,
        loaded_pivot_tables,
        loaded_slicers,
        loaded_timelines,
    );
    wb.relink_pivot_charts();
    if let Some(dm_bytes) = cache.get_part(crate::grid::HMS_DATA_MODEL_PART) {
        let dm = crate::grid::DataModel::from_xml_bytes(dm_bytes)?;
        wb.set_loaded_data_model(dm);
    }
    if let Some(ink_bytes) = cache.get_part(crate::grid::HMS_INK_ANNOTATIONS_PART) {
        wb.apply_ink_annotations_xml_bytes(ink_bytes)?;
    }
    if let Some(tc_bytes) = cache.get_part(crate::grid::HMS_TRACK_CHANGES_PART) {
        wb.apply_track_changes_xml_bytes(tc_bytes)?;
    }
    if !wb_meta.custom_views.is_empty() {
        let mut built_views = Vec::with_capacity(wb_meta.custom_views.len());
        for pcv in &wb_meta.custom_views {
            let active_sheet = pcv
                .active_sheet_id
                .and_then(|sid| wb_meta.sheets.iter().find(|s| s.sheet_id == sid))
                .or_else(|| wb_meta.sheets.first())
                .map(|s| s.name.clone())
                .unwrap_or_else(|| "Sheet1".to_string());
            let mut sheets_map = std::collections::BTreeMap::new();
            for (sname, pcsvs) in &custom_views_by_sheet {
                if let Some(found) = pcsvs.iter().find(|csv| csv.spec.guid == pcv.guid) {
                    let mut spec = found.spec.clone();
                    if let Some(ref sp) = found.pending_split {
                        if let Ok(ws) = wb.sheet(sname) {
                            let sc = sp
                                .x_split
                                .map_or(0, |t| resolve_split_col_from_twips(t, ws));
                            let sr = sp
                                .y_split
                                .map_or(0, |t| resolve_split_row_from_twips(t, ws));
                            if sr > 0 || sc > 0 {
                                spec.split_panes = (sr, sc);
                                spec.freeze_panes = (0, 0);
                                spec.split_active_pane = sp.active_pane.clone();
                            }
                        }
                    }
                    sheets_map.insert(sname.clone(), spec);
                }
            }
            built_views.push(CustomWorkbookViewSpec {
                name: pcv.name.clone(),
                guid: pcv.guid.clone(),
                active_sheet,
                include_print_settings: pcv.include_print_settings,
                include_hidden_rows_cols_filter: pcv.include_hidden_rows_cols_filter,
                show_formula_bar: pcv.show_formula_bar,
                show_status_bar: pcv.show_status_bar,
                show_horizontal_scroll: pcv.show_horizontal_scroll,
                show_vertical_scroll: pcv.show_vertical_scroll,
                show_sheet_tabs: pcv.show_sheet_tabs,
                sheets: sheets_map,
            });
        }
        wb.set_custom_views_direct(built_views);
    }
    if let Some(cv_bytes) = cache.get_part(crate::grid::HMS_CUSTOM_VIEWS_PART) {
        if wb.custom_views().is_empty() {
            wb.apply_custom_views_xml_bytes(cv_bytes)?;
        } else {
            let mut tmp_wb = Workbook::new();
            tmp_wb.apply_custom_views_xml_bytes(cv_bytes)?;
            let hms_views = tmp_wb.custom_views().to_vec();
            let mut merged = wb.custom_views().to_vec();
            for cv in &mut merged {
                let Some(hms) = hms_views.iter().find(|hv| {
                    normalize_custom_view_guid(&hv.guid) == normalize_custom_view_guid(&cv.guid)
                        || hv.name.eq_ignore_ascii_case(&cv.name)
                }) else {
                    continue;
                };
                if !hms.active_sheet.is_empty() {
                    cv.active_sheet = hms.active_sheet.clone();
                }
                for (sname, hsv) in &hms.sheets {
                    let matched_key = cv
                        .sheets
                        .keys()
                        .find(|k| k.eq_ignore_ascii_case(sname))
                        .cloned();
                    if let Some(key) = matched_key {
                        if let Some(cur_sv) = cv.sheets.get_mut(&key) {
                            cur_sv.hidden_state = hsv.hidden_state.clone();
                            cur_sv.right_to_left = hsv.right_to_left;
                            cur_sv.auto_filter = hsv.auto_filter.clone();
                            cur_sv.top_left_cell = hsv.top_left_cell.or(cur_sv.top_left_cell);
                            cur_sv.selection = hsv.selection.or(cur_sv.selection);
                            cur_sv.freeze_panes = hsv.freeze_panes;
                            cur_sv.split_panes = hsv.split_panes;
                            cur_sv.split_active_pane = hsv
                                .split_active_pane
                                .clone()
                                .or(cur_sv.split_active_pane.clone());
                            if hsv.page_setup.is_some() {
                                cur_sv.page_setup = hsv.page_setup.clone();
                            }
                            if !hsv.manual_row_breaks.is_empty() {
                                cur_sv.manual_row_breaks = hsv.manual_row_breaks.clone();
                            }
                            if !hsv.manual_col_breaks.is_empty() {
                                cur_sv.manual_col_breaks = hsv.manual_col_breaks.clone();
                            }
                        }
                    } else {
                        cv.sheets.insert(sname.clone(), hsv.clone());
                    }
                }
            }
            wb.set_custom_views_direct(merged);
        }
    }
    let parsed_doc_props = parse_workbook_doc_properties(&cache);
    wb.set_doc_properties_direct(parsed_doc_props);
    if let Some(cc_bytes) = cache.get_part("xl/calcChain.xml") {
        let entries = parse_calc_chain_xml(cc_bytes);
        if !entries.is_empty() {
            wb.set_calc_chain_entries(entries);
        }
    }
    wb.set_vba_project(parsed_vba_project);
    // HMS-ECELL up to 0.1.2 gave no sign of the formulas that work on whole ranges.
    if !cache.name_newer_program() {
        crate::formula::array_class::mark_loaded_formulas(&mut wb);
        for (sheet, coord, formula) in &mut all_cached_formulas {
            let now = wb.sheet(sheet).ok().and_then(|ws| ws.get_record(*coord));
            if let Some(marked) = now.and_then(|rec| rec.formula.as_ref()) {
                if marked != formula {
                    formula.clone_from(marked);
                }
            }
        }
    }
    wb.set_ooxml_cache(Some(cache));

    let loaded_pids: Vec<u32> = wb.pivot_tables().iter().map(|p| p.id).collect();
    for pid in loaded_pids {
        let _ = crate::grid::pivot::rebuild_loaded_pivot_index(&mut wb, pid);
    }

    for (sheet_name, coord, formula_str) in all_cached_formulas {
        wb.sync_formula_deps_only(&sheet_name, coord, &formula_str);
    }
    for (sheet_name, coord) in all_dirty_formulas {
        wb.mark_cell_dirty(&sheet_name, coord);
    }

    wb.reconcile_loaded_filter_hidden_rows();
    wb.eval_if_auto();
    Ok(wb)
}

/// Reads an unencrypted OOXML `.xlsx` / `.xlsm` workbook from disk.
pub fn read_xlsx_path(path: &Path) -> Result<Workbook, GridError> {
    read_xlsx_path_with_password(path, None)
}

/// Reads an OOXML `.xlsx` / `.xlsm` workbook from disk, decrypting when password-protected.
pub fn read_xlsx_path_with_password(
    path: &Path,
    password: Option<&str>,
) -> Result<Workbook, GridError> {
    let bytes = fs::read(path)?;
    read_xlsx_bytes_with_password(&bytes, password)
}

fn parse_content_types(bytes: &[u8]) -> Result<ContentTypesIndex, GridError> {
    let mut index = ContentTypesIndex::default();
    for_each_xml_event(bytes, "[Content_Types].xml", |ev| {
        if let Event::Empty(e) | Event::Start(e) = ev {
            match e.name().local_name().as_ref() {
                "Default" => {
                    if let (Some(ext), Some(ct)) =
                        (get_attr(&e, "Extension"), get_attr(&e, "ContentType"))
                    {
                        index.defaults.push((ext, ct));
                    }
                }
                "Override" => {
                    if let (Some(part), Some(ct)) =
                        (get_attr(&e, "PartName"), get_attr(&e, "ContentType"))
                    {
                        index.overrides.push((part, ct));
                    }
                }
                _ => {}
            }
        }
        Ok(())
    })?;
    Ok(index)
}

pub(crate) fn parse_relationships(
    owner_part: &str,
    bytes: &[u8],
) -> Result<Vec<RelationshipEntry>, GridError> {
    let mut rels = Vec::new();
    for_each_xml_event(bytes, owner_part, |ev| {
        if let Event::Empty(e) | Event::Start(e) = ev {
            if e.name().local_name().as_ref() == "Relationship" {
                let Some(id) = get_attr(&e, "Id") else {
                    return Ok(());
                };
                let Some(rel_type) = get_attr(&e, "Type") else {
                    return Ok(());
                };
                let Some(raw_target) = get_attr(&e, "Target") else {
                    return Ok(());
                };
                let is_external =
                    get_attr(&e, "TargetMode").is_some_and(|m| m.eq_ignore_ascii_case("External"));
                let target = if is_external {
                    raw_target
                } else {
                    resolve_rel_target(owner_part, &raw_target)
                };
                rels.push(RelationshipEntry {
                    id,
                    rel_type,
                    target,
                    is_external,
                });
            }
        }
        Ok(())
    })?;
    Ok(rels)
}

fn parse_workbook_xml(bytes: &[u8]) -> Result<ParsedWorkbookXml, GridError> {
    let mut parsed = ParsedWorkbookXml::default();
    let mut in_defined_names = false;
    let mut cur_dn: Option<(String, Option<u32>, String, bool, String)> = None;

    for_each_xml_event(bytes, "xl/workbook.xml", |ev| {
        if in_defined_names {
            match ev {
                Event::Start(e) if e.name().local_name().as_ref() == "definedName" => {
                    let name = get_attr(&e, "name").unwrap_or_default();
                    let local_sheet_id = get_attr_u32(&e, "localSheetId");
                    let comment = get_attr(&e, "comment")
                        .map(|c| unescape_ooxml_text(&c))
                        .unwrap_or_default();
                    let hidden = get_attr_bool(&e, "hidden").unwrap_or(false);
                    cur_dn = Some((name, local_sheet_id, comment, hidden, String::new()));
                }
                Event::Empty(e) if e.name().local_name().as_ref() == "definedName" => {
                    let name = get_attr(&e, "name").unwrap_or_default();
                    if !name.is_empty() {
                        parsed.defined_names.push(ParsedDefinedName {
                            name,
                            local_sheet_id: get_attr_u32(&e, "localSheetId"),
                            comment: get_attr(&e, "comment")
                                .map(|c| unescape_ooxml_text(&c))
                                .unwrap_or_default(),
                            hidden: get_attr_bool(&e, "hidden").unwrap_or(false),
                            formula_or_ref: String::new(),
                        });
                    }
                }
                Event::End(e) if e.name().local_name().as_ref() == "definedName" => {
                    if let Some((name, local_sheet_id, comment, hidden, text)) = cur_dn.take() {
                        if !name.is_empty() {
                            parsed.defined_names.push(ParsedDefinedName {
                                name,
                                local_sheet_id,
                                comment,
                                hidden,
                                formula_or_ref: unescape_ooxml_text(text.trim()),
                            });
                        }
                    }
                }
                Event::End(e) if e.name().local_name().as_ref() == "definedNames" => {
                    in_defined_names = false;
                    cur_dn = None;
                }
                ref other if cur_dn.is_some() => {
                    if let Some((_, _, _, _, ref mut text)) = cur_dn {
                        push_xml_text_or_ref(text, other)?;
                    }
                }
                _ => {}
            }
            return Ok(());
        }

        if let Event::Start(e) = &ev {
            if e.name().local_name().as_ref() == "definedNames" {
                in_defined_names = true;
                return Ok(());
            }
        }

        if let Event::Empty(e) | Event::Start(e) = ev {
            match e.name().local_name().as_ref() {
                "workbookPr" => {
                    if let Some(d1904) = get_attr_bool(&e, "date1904") {
                        parsed.date_1904 = d1904;
                    }
                    if let Some(so) = get_attr(&e, "showObjects")
                        .and_then(|s| crate::grid::ShowObjectsMode::parse_ooxml(&s))
                    {
                        parsed.show_objects = so;
                    }
                    if let Some(bf) = get_attr_bool(&e, "backupFile") {
                        parsed.backup_file = bf;
                    }
                    if let Some(acp) = get_attr_bool(&e, "autoCompressPictures") {
                        parsed.auto_compress_pictures = Some(acp);
                    }
                    if let Some(fp) = get_attr_bool(&e, "filterPrivacy") {
                        parsed.filter_privacy = fp;
                    }
                    if let Some(hpfl) = get_attr_bool(&e, "hidePivotFieldList") {
                        parsed.hide_pivot_field_list = hpfl;
                    }
                    if let Some(selv) = get_attr_bool(&e, "saveExternalLinkValues") {
                        parsed.save_external_link_values = Some(selv);
                    }
                    if let Some(cc) = get_attr_bool(&e, "checkCompatibility") {
                        parsed.check_compatibility = cc;
                    }
                    if let Some(rac) = get_attr_bool(&e, "refreshAllConnections") {
                        parsed.refresh_all_connections = rac;
                    }
                    if let Some(ul) = get_attr(&e, "updateLinks")
                        .and_then(|s| crate::grid::UpdateLinksMode::parse_ooxml(&s))
                    {
                        parsed.update_links = ul;
                    }
                    if let Some(arq) = get_attr_bool(&e, "allowRefreshQuery") {
                        parsed.allow_refresh_query = Some(arq);
                    }
                    if let Some(sbut) = get_attr_bool(&e, "showBorderUnselectedTables") {
                        parsed.show_border_unselected_tables = Some(sbut);
                    }
                    if let Some(sia) = get_attr_bool(&e, "showInkAnnotation") {
                        parsed.show_ink_annotation = Some(sia);
                    }
                    if let Some(spcf) = get_attr_bool(&e, "showPivotChartFilter") {
                        parsed.show_pivot_chart_filter = spcf;
                    }
                    if let Some(pi) = get_attr_bool(&e, "publishItems") {
                        parsed.publish_items = pi;
                    }
                    if let Some(dc) = get_attr_bool(&e, "dateCompatibility") {
                        parsed.date_compatibility = Some(dc);
                    }
                    if let Some(ps) = get_attr_bool(&e, "promptedSolutions") {
                        parsed.prompted_solutions = ps;
                    }
                    if let Some(dtv) = get_attr_u32(&e, "defaultThemeVersion").filter(|&v| v > 0) {
                        parsed.default_theme_version = Some(dtv);
                    }
                }
                "fileSharing" => {
                    let fs_spec = FileSharingSpec {
                        read_only_recommended: get_attr_bool(&e, "readOnlyRecommended")
                            .unwrap_or(false),
                        user_name: get_attr(&e, "userName").filter(|s| !s.is_empty()),
                        password_verifier: parse_verifier_attrs(&e, "", "reservationPassword"),
                    };
                    if fs_spec.is_active() {
                        parsed.file_sharing = Some(fs_spec);
                    }
                }
                "workbookProtection" => {
                    let wp = WorkbookProtection {
                        lock_structure: get_attr_bool(&e, "lockStructure").unwrap_or(false),
                        lock_windows: get_attr_bool(&e, "lockWindows").unwrap_or(false),
                        lock_revision: get_attr_bool(&e, "lockRevision").unwrap_or(false),
                        password_verifier: parse_verifier_attrs(&e, "workbook", "workbookPassword")
                            .or_else(|| parse_verifier_attrs(&e, "", "workbookPassword")),
                        revisions_password_verifier: parse_verifier_attrs(
                            &e,
                            "revisions",
                            "revisionsPassword",
                        ),
                    };
                    if wp.is_active()
                        || wp.password_verifier.is_some()
                        || wp.revisions_password_verifier.is_some()
                    {
                        parsed.workbook_protection = Some(wp);
                    }
                }
                "workbookView" => {
                    if let Some(tab) = get_attr_u32(&e, "activeTab") {
                        parsed.active_tab = Some(tab);
                    }
                    if let Some(tr) = get_attr_u32(&e, "tabRatio") {
                        parsed.tab_ratio = Some(tr.min(1000) as u16);
                    }
                    if let Some(v) = get_attr_bool(&e, "showHorizontalScroll") {
                        parsed.show_horizontal_scroll = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "showVerticalScroll") {
                        parsed.show_vertical_scroll = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "showSheetTabs") {
                        parsed.show_sheet_tabs = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "autoFilterDateGrouping") {
                        parsed.auto_filter_date_grouping = Some(v);
                    }
                    if let Some(vis) = get_attr(&e, "visibility")
                        .and_then(|s| crate::grid::WorkbookWindowVisibility::parse_ooxml(&s))
                    {
                        parsed.window_visibility = Some(vis);
                    }
                    if let Some(fs) = get_attr_u32(&e, "firstSheet") {
                        parsed.first_sheet = Some(fs);
                    }
                    if let Some(m) = get_attr_bool(&e, "minimized") {
                        parsed.window_minimized = m;
                    }
                    if let Some(v) =
                        get_attr(&e, "xWindow").and_then(|s| s.trim().parse::<i32>().ok())
                    {
                        parsed.window_x = Some(v);
                    }
                    if let Some(v) =
                        get_attr(&e, "yWindow").and_then(|s| s.trim().parse::<i32>().ok())
                    {
                        parsed.window_y = Some(v);
                    }
                    if let Some(v) = get_attr_u32(&e, "windowWidth") {
                        parsed.window_width = Some(v);
                    }
                    if let Some(v) = get_attr_u32(&e, "windowHeight") {
                        parsed.window_height = Some(v);
                    }
                }
                "calcPr" => {
                    if let Some(mode) = get_attr(&e, "calcMode") {
                        if mode.eq_ignore_ascii_case("manual") {
                            parsed.calc_mode = CalcMode::Manual;
                        } else if mode.eq_ignore_ascii_case("autoNoTable")
                            || mode.eq_ignore_ascii_case("autoExceptTables")
                        {
                            parsed.calc_mode = CalcMode::AutoExceptTables;
                        } else {
                            parsed.calc_mode = CalcMode::Auto;
                        }
                    }
                    if let Some(rm) = get_attr(&e, "refMode") {
                        parsed.r1c1_mode = rm.eq_ignore_ascii_case("r1c1");
                    }
                    if let Some(iter) = get_attr_bool(&e, "iterate") {
                        parsed.iterate = iter;
                    }
                    if let Some(cnt) = get_attr_u32(&e, "iterateCount") {
                        parsed.iterate_count = Some(cnt.clamp(1, 32_767));
                    }
                    if let Some(delta_str) = get_attr(&e, "iterateDelta") {
                        if let Ok(d) = delta_str.trim().parse::<f64>() {
                            if d.is_finite() && d >= 0.0 {
                                parsed.iterate_delta = Some(d);
                            }
                        }
                    }
                    if let Some(cid) = get_attr(&e, "calcId") {
                        parsed.calc_id = Some(cid);
                    }
                    if let Some(full) = get_attr_bool(&e, "fullCalcOnLoad") {
                        parsed.full_calc_on_load = Some(full);
                    }
                    if let Some(fp) = get_attr_bool(&e, "fullPrecision") {
                        parsed.full_precision = Some(fp);
                    }
                    if let Some(ffc) = get_attr_bool(&e, "forceFullCalc") {
                        parsed.force_full_calc = ffc;
                    }
                    if let Some(cc) = get_attr_bool(&e, "concurrentCalc") {
                        parsed.concurrent_calc = Some(cc);
                    }
                    if let Some(cos) = get_attr_bool(&e, "calcOnSave") {
                        parsed.calc_on_save = Some(cos);
                    }
                    if let Some(cmc) = get_attr_u32(&e, "concurrentManualCount") {
                        if cmc > 0 {
                            parsed.concurrent_manual_count = Some(cmc);
                        }
                    }
                }
                "fileRecoveryPr" => {
                    if let Some(ar) = get_attr_bool(&e, "autoRecover") {
                        parsed.auto_recover = Some(ar);
                    }
                    if let Some(rl) = get_attr_bool(&e, "repairLoad") {
                        parsed.repair_load = rl;
                    }
                    if let Some(cs) = get_attr_bool(&e, "crashSave") {
                        parsed.crash_save = cs;
                    }
                    if let Some(de) = get_attr_bool(&e, "dataExtractLoad") {
                        parsed.data_extract_load = de;
                    }
                }
                "functionGroups" => {
                    if let Some(fgc) = get_attr_u32(&e, "builtInGroupCount").filter(|&c| c > 0) {
                        parsed.builtin_function_group_count = Some(fgc);
                    }
                }
                "oleSize" => {
                    if let Some(r) = get_attr(&e, "ref").filter(|s| !s.trim().is_empty()) {
                        parsed.ole_size_ref = Some(r);
                    }
                }
                "smartTagPr" => {
                    if let Some(em) = get_attr_bool(&e, "embed") {
                        parsed.smart_tag_embed = em;
                    }
                    if let Some(sh) = get_attr(&e, "show")
                        .and_then(|s| crate::grid::SmartTagShowMode::parse_ooxml(&s))
                    {
                        parsed.smart_tag_show = Some(sh);
                    }
                }
                "smartTagType" => {
                    if let (Some(ns), Some(nm)) =
                        (get_attr(&e, "namespaceUri"), get_attr(&e, "name"))
                    {
                        if !ns.is_empty() && !nm.is_empty() {
                            parsed.smart_tag_types.push(crate::grid::SmartTagTypeSpec {
                                namespace_uri: ns,
                                name: nm,
                                url: get_attr(&e, "url").filter(|s| !s.is_empty()),
                            });
                        }
                    }
                }
                "webPublishing" => {
                    if let Some(v) = get_attr_bool(&e, "css") {
                        parsed.web_pub_css = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "thicket") {
                        parsed.web_pub_thicket = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "longFileNames") {
                        parsed.web_pub_long_file_names = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "vml") {
                        parsed.web_pub_vml = Some(v);
                    }
                    if let Some(v) = get_attr_bool(&e, "allowPng") {
                        parsed.web_pub_allow_png = Some(v);
                    }
                    if let Some(sz) = get_attr(&e, "targetScreenSize")
                        .and_then(|s| crate::grid::TargetScreenSize::parse_ooxml(&s))
                    {
                        parsed.web_pub_target_screen_size = Some(sz);
                    }
                    if let Some(dpi) = get_attr_u32(&e, "dpi").filter(|&d| d > 0) {
                        parsed.web_pub_dpi = Some(dpi.clamp(72, 600));
                    }
                    if let Some(cp) = get_attr_u32(&e, "codePage").filter(|&c| c > 0) {
                        parsed.web_pub_code_page = Some(cp);
                    }
                }
                "webPublishObject" => {
                    if let (Some(id), Some(div_id), Some(dest_file)) = (
                        get_attr_u32(&e, "id"),
                        get_attr(&e, "divId"),
                        get_attr(&e, "destinationFile"),
                    ) {
                        parsed
                            .web_publish_objects
                            .push(crate::grid::WebPublishObjectSpec {
                                id,
                                div_id,
                                source_object: get_attr(&e, "sourceObject")
                                    .filter(|s| !s.is_empty()),
                                destination_file: dest_file,
                                title: get_attr(&e, "title").filter(|s| !s.is_empty()),
                                auto_republish: get_attr_bool(&e, "autoRepublish").unwrap_or(false),
                            });
                    }
                }
                "sheet" => {
                    let Some(name) = get_attr(&e, "name") else {
                        return Ok(());
                    };
                    let sheet_id = get_attr_u32(&e, "sheetId").unwrap_or(1);
                    let rid = get_attr(&e, "id").unwrap_or_default();
                    let state = get_attr(&e, "state")
                        .as_deref()
                        .map(SheetVisibility::parse_ooxml)
                        .unwrap_or(SheetVisibility::Visible);
                    parsed.sheets.push(WorkbookSheetRef {
                        name,
                        sheet_id,
                        rid,
                        state,
                    });
                }
                "pivotCache" => {
                    if let (Some(cid), Some(rid)) =
                        (get_attr_u32(&e, "cacheId"), get_attr(&e, "id"))
                    {
                        parsed.pivot_caches.push((cid, rid));
                    }
                }
                "slicerCache" => {
                    if let Some(rid) = get_attr(&e, "id") {
                        parsed.slicer_cache_rids.push(rid);
                    }
                }
                "timelineCacheRef" => {
                    if let Some(rid) = get_attr(&e, "id") {
                        parsed.timeline_cache_rids.push(rid);
                    }
                }
                "externalReference" => {
                    if let Some(rid) = get_attr(&e, "id") {
                        parsed.external_reference_rids.push(rid);
                    }
                }
                "customWorkbookView" => {
                    if let Some(name) = get_attr(&e, "name").filter(|s| !s.trim().is_empty()) {
                        let guid = get_attr(&e, "guid")
                            .map(|g| normalize_custom_view_guid(&g))
                            .unwrap_or_else(crate::grid::generate_custom_view_guid);
                        parsed.custom_views.push(ParsedCustomWorkbookView {
                            name: unescape_ooxml_text(&name),
                            guid,
                            active_sheet_id: get_attr_u32(&e, "activeSheetId"),
                            include_print_settings: get_attr_bool(&e, "includePrintSettings")
                                .unwrap_or(true),
                            include_hidden_rows_cols_filter: get_attr_bool(
                                &e,
                                "includeHiddenRowCol",
                            )
                            .unwrap_or(true),
                            show_formula_bar: get_attr_bool(&e, "showFormulaBar").unwrap_or(true),
                            show_status_bar: get_attr_bool(&e, "showStatusbar").unwrap_or(true),
                            show_horizontal_scroll: get_attr_bool(&e, "showHorizontalScroll")
                                .unwrap_or(true),
                            show_vertical_scroll: get_attr_bool(&e, "showVerticalScroll")
                                .unwrap_or(true),
                            show_sheet_tabs: get_attr_bool(&e, "showSheetTabs").unwrap_or(true),
                        });
                    }
                }
                _ => {}
            }
        }
        Ok(())
    })?;
    Ok(parsed)
}

fn parse_pivot_table_cache_id_attr(bytes: &[u8]) -> Option<u32> {
    let mut found = None;
    let _ = for_each_xml_event(bytes, "pivotTable.xml", |ev| {
        if let Event::Start(e) | Event::Empty(e) = ev {
            if e.name().local_name().as_ref() == "pivotTableDefinition" {
                found = get_attr_u32(&e, "cacheId");
            }
        }
        Ok(())
    });
    found
}

/// One child of `<rPr>` in a formatted run of a cell text.
fn apply_run_property(
    run: &mut RichTextRun,
    name: &str,
    e: &quick_xml::events::BytesStart<'_>,
    theme: &ThemePalette,
    indexed: &IndexedPalette,
) {
    match name {
        "b" => run.bold = get_attr_bool(e, "val").unwrap_or(true),
        "i" => run.italic = get_attr_bool(e, "val").unwrap_or(true),
        "u" => {
            run.underline = get_attr(e, "val")
                .map(|v| !v.eq_ignore_ascii_case("none"))
                .unwrap_or(true);
        }
        "strike" => run.strike = get_attr_bool(e, "val").unwrap_or(true),
        "rFont" => {
            if let Some(f) = get_attr(e, "val").filter(|s| !s.is_empty()) {
                run.font_name = Some(f);
            }
        }
        "sz" => {
            if let Some(sz) = get_attr_f64(e, "val").filter(|&v| v > 0.0 && v <= 4096.0) {
                run.font_size_tenth_pt = Some((sz * 10.0).round() as u16);
            }
        }
        "color" => {
            if let Some(rgb) = get_attr(e, "rgb").filter(|s| !s.is_empty()) {
                run.color_argb = Some(rgb);
            } else if let Some(rgb) = parse_color_element(e).and_then(|c| c.resolve(theme, indexed))
            {
                run.color_argb = Some(format!("FF{:06X}", rgb & 0xFF_FFFF));
            }
        }
        "vertAlign" => {
            run.vert_align = get_attr(e, "val")
                .and_then(|v| crate::grid::FontVertAlign::parse_str(&v))
                .unwrap_or_default();
        }
        _ => {}
    }
}

fn parse_shared_strings(
    bytes: &[u8],
    wb: &mut Workbook,
    theme: &ThemePalette,
    indexed: &IndexedPalette,
) -> Result<Vec<StringId>, GridError> {
    let mut ids = Vec::new();
    let mut in_si = false;
    let mut in_r = false;
    let mut in_rpr = false;
    let mut rph_depth = 0usize;
    let mut in_rph_t = false;
    let mut in_t = false;
    let mut cur = String::new();
    let mut cur_phonetic = String::new();
    let mut run_t = String::new();
    let mut cur_run = RichTextRun::default();
    let mut cur_runs: Vec<RichTextRun> = Vec::new();

    for_each_xml_event(bytes, "xl/sharedStrings.xml", |ev| {
        match ev {
            Event::Start(e) => match e.name().local_name().as_ref() {
                "si" => {
                    in_si = true;
                    in_r = false;
                    in_rpr = false;
                    rph_depth = 0;
                    in_rph_t = false;
                    in_t = false;
                    cur.clear();
                    cur_phonetic.clear();
                    run_t.clear();
                    cur_runs.clear();
                }
                "rPh" if in_si => {
                    rph_depth += 1;
                }
                "r" if in_si && rph_depth == 0 => {
                    in_r = true;
                    in_rpr = false;
                    cur_run = RichTextRun::default();
                    run_t.clear();
                }
                "rPr" if in_r && rph_depth == 0 => {
                    in_rpr = true;
                }
                name if in_rpr => apply_run_property(&mut cur_run, name, &e, theme, indexed),
                "t" if in_si && rph_depth == 0 => {
                    in_t = true;
                    if in_r {
                        run_t.clear();
                    }
                }
                "t" if in_si && rph_depth > 0 => {
                    in_rph_t = true;
                }
                _ => {}
            },
            Event::Empty(e) => match e.name().local_name().as_ref() {
                "si" => {
                    ids.push(wb.shared_strings_mut().intern(""));
                }
                name if in_rpr => apply_run_property(&mut cur_run, name, &e, theme, indexed),
                _ => {}
            },
            Event::End(e) => match e.name().local_name().as_ref() {
                "t" if in_t => {
                    in_t = false;
                    if in_r {
                        cur_run.text.push_str(&unescape_ooxml_text(&run_t));
                        run_t.clear();
                    }
                }
                "t" if in_rph_t => {
                    in_rph_t = false;
                }
                "rPr" if in_rpr => {
                    in_rpr = false;
                }
                "r" if in_r => {
                    in_r = false;
                    in_rpr = false;
                    cur_runs.push(std::mem::take(&mut cur_run));
                }
                "rPh" if rph_depth > 0 => {
                    rph_depth -= 1;
                    if rph_depth == 0 {
                        in_rph_t = false;
                    }
                }
                "si" if in_si => {
                    in_si = false;
                    let decoded = unescape_ooxml_text(&cur);
                    let extras = TextExtras {
                        runs: std::mem::take(&mut cur_runs),
                        phonetic: Some(unescape_ooxml_text(&cur_phonetic)),
                    };
                    ids.push(wb.shared_strings_mut().intern_with_extras(&decoded, extras));
                }
                _ => {}
            },
            ref other if in_t && rph_depth == 0 => {
                push_xml_text_or_ref(&mut cur, other)?;
                if in_r {
                    push_xml_text_or_ref(&mut run_t, other)?;
                }
            }
            ref other if in_rph_t && rph_depth > 0 => {
                push_xml_text_or_ref(&mut cur_phonetic, other)?;
            }
            _ => {}
        }
        Ok(())
    })?;

    Ok(ids)
}

fn parse_comments_xml(bytes: &[u8], ws: &mut Worksheet) -> Result<(), GridError> {
    let mut authors: Vec<String> = Vec::new();
    let mut in_author = false;
    let mut cur_author = String::new();

    let mut cur_comment_ref: Option<CellCoord> = None;
    let mut cur_author_id: Option<u32> = None;
    let mut in_text = false;
    let mut in_t = false;
    let mut rph_depth = 0usize;
    let mut cur_text = String::new();

    for_each_xml_event(bytes, "comments.xml", |ev| {
        match ev {
            Event::Start(e) => match e.name().local_name().as_ref() {
                "author" => {
                    in_author = true;
                    cur_author.clear();
                }
                "comment" => {
                    cur_comment_ref =
                        get_attr(&e, "ref").and_then(|r| CellCoord::from_a1(r.trim()).ok());
                    cur_author_id = get_attr_u32(&e, "authorId");
                    cur_text.clear();
                }
                "text" if cur_comment_ref.is_some() => {
                    in_text = true;
                    rph_depth = 0;
                    in_t = false;
                }
                "rPh" if in_text => {
                    rph_depth += 1;
                }
                "t" if in_text && rph_depth == 0 => {
                    in_t = true;
                }
                _ => {}
            },
            Event::Empty(e) => {
                if e.name().local_name().as_ref() == "author" {
                    authors.push(String::new());
                }
            }
            Event::End(e) => match e.name().local_name().as_ref() {
                "author" if in_author => {
                    in_author = false;
                    authors.push(unescape_ooxml_text(&cur_author));
                }
                "t" if in_t => {
                    in_t = false;
                }
                "rPh" if rph_depth > 0 => {
                    rph_depth -= 1;
                }
                "text" if in_text => {
                    in_text = false;
                }
                "comment" => {
                    if let Some(coord) = cur_comment_ref.take() {
                        let author = cur_author_id
                            .and_then(|id| authors.get(id as usize))
                            .cloned();
                        let text = unescape_ooxml_text(&cur_text);
                        ws.set_comment(coord, Some(CellComment { text, author }));
                    }
                    cur_author_id = None;
                }
                _ => {}
            },
            ref other if in_author => {
                push_xml_text_or_ref(&mut cur_author, other)?;
            }
            ref other if in_t && rph_depth == 0 => {
                push_xml_text_or_ref(&mut cur_text, other)?;
            }
            _ => {}
        }
        Ok(())
    })?;

    Ok(())
}

fn parse_persons_xml(bytes: &[u8]) -> Result<Vec<PersonRecord>, GridError> {
    let mut persons = Vec::new();
    for_each_xml_event(bytes, "person.xml", |ev| {
        if let Event::Start(e) | Event::Empty(e) = ev {
            if e.name().local_name().as_ref() == "person" {
                let id = get_attr(&e, "id").unwrap_or_default();
                let display_name = get_attr(&e, "displayName")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                let user_id = get_attr(&e, "userId")
                    .map(|s| unescape_ooxml_text(&s))
                    .filter(|s| !s.is_empty());
                let provider_id = get_attr(&e, "providerId")
                    .map(|s| unescape_ooxml_text(&s))
                    .filter(|s| !s.is_empty());
                if !id.is_empty() {
                    persons.push(PersonRecord {
                        id,
                        display_name: if display_name.is_empty() {
                            "User".to_string()
                        } else {
                            display_name
                        },
                        user_id,
                        provider_id,
                    });
                }
            }
        }
        Ok(())
    })?;
    Ok(persons)
}

fn parse_threaded_comments_xml(bytes: &[u8]) -> Result<Vec<ThreadedComment>, GridError> {
    let mut comments = Vec::new();
    let mut cur: Option<ThreadedComment> = None;
    let mut in_text = false;
    let mut cur_text = String::new();

    for_each_xml_event(bytes, "threadedComment.xml", |ev| {
        match ev {
            Event::Start(e) => match e.name().local_name().as_ref() {
                "threadedComment" => {
                    let ref_str = get_attr(&e, "ref").unwrap_or_default();
                    if let Ok(coord) = CellCoord::from_a1(ref_str.trim()) {
                        let id = get_attr(&e, "id").unwrap_or_default();
                        let person_id = get_attr(&e, "personId").unwrap_or_default();
                        let parent_id = get_attr(&e, "parentId").filter(|s| !s.is_empty());
                        let d_t = get_attr(&e, "dT").unwrap_or_default();
                        let done = get_attr_bool(&e, "done").unwrap_or(false);
                        if !id.is_empty() {
                            cur = Some(ThreadedComment {
                                id,
                                coord,
                                parent_id,
                                person_id,
                                done,
                                d_t,
                                text: String::new(),
                                mentions: Vec::new(),
                            });
                        }
                    }
                }
                "text" if cur.is_some() => {
                    in_text = true;
                    cur_text.clear();
                }
                "mention" => {
                    if let Some(ref mut tc) = cur {
                        let mention_person_id = get_attr(&e, "mentionpersonId").unwrap_or_default();
                        let mention_id = get_attr(&e, "mentionId").unwrap_or_default();
                        let start_index = get_attr_u32(&e, "startIndex").unwrap_or(0);
                        let length = get_attr_u32(&e, "length").unwrap_or(0);
                        if !mention_id.is_empty() || !mention_person_id.is_empty() {
                            tc.mentions.push(ThreadedMention {
                                mention_person_id,
                                mention_id,
                                start_index,
                                length,
                            });
                        }
                    }
                }
                _ => {}
            },
            Event::Empty(e) => match e.name().local_name().as_ref() {
                "mention" => {
                    if let Some(ref mut tc) = cur {
                        let mention_person_id = get_attr(&e, "mentionpersonId").unwrap_or_default();
                        let mention_id = get_attr(&e, "mentionId").unwrap_or_default();
                        let start_index = get_attr_u32(&e, "startIndex").unwrap_or(0);
                        let length = get_attr_u32(&e, "length").unwrap_or(0);
                        if !mention_id.is_empty() || !mention_person_id.is_empty() {
                            tc.mentions.push(ThreadedMention {
                                mention_person_id,
                                mention_id,
                                start_index,
                                length,
                            });
                        }
                    }
                }
                "threadedComment" => {
                    let ref_str = get_attr(&e, "ref").unwrap_or_default();
                    if let Ok(coord) = CellCoord::from_a1(ref_str.trim()) {
                        let id = get_attr(&e, "id").unwrap_or_default();
                        let person_id = get_attr(&e, "personId").unwrap_or_default();
                        let parent_id = get_attr(&e, "parentId").filter(|s| !s.is_empty());
                        let d_t = get_attr(&e, "dT").unwrap_or_default();
                        let done = get_attr_bool(&e, "done").unwrap_or(false);
                        if !id.is_empty() {
                            comments.push(ThreadedComment {
                                id,
                                coord,
                                parent_id,
                                person_id,
                                done,
                                d_t,
                                text: String::new(),
                                mentions: Vec::new(),
                            });
                        }
                    }
                }
                _ => {}
            },
            Event::End(e) => match e.name().local_name().as_ref() {
                "text" if in_text => {
                    in_text = false;
                    if let Some(ref mut tc) = cur {
                        tc.text = unescape_ooxml_text(&cur_text);
                    }
                }
                "threadedComment" => {
                    if let Some(tc) = cur.take() {
                        comments.push(tc);
                    }
                }
                _ => {}
            },
            ref other if in_text => {
                push_xml_text_or_ref(&mut cur_text, other)?;
            }
            _ => {}
        }
        Ok(())
    })?;
    Ok(comments)
}

#[derive(Debug, Default)]
struct PendingCell {
    coord: Option<CellCoord>,
    raw_s: Option<u32>,
    /// `cm`: the array formula is a dynamic one, not entered with Ctrl+Shift+Enter.
    has_cell_meta: bool,
    cell_type: String,
    f_type: Option<String>,
    f_ref: Option<String>,
    f_si: Option<u32>,
    /// `ca`: the value in the file is to be worked out again.
    f_ca: bool,
    f_dt2d: bool,
    f_dtr: bool,
    f_r1: Option<String>,
    f_r2: Option<String>,
    f_text: String,
    has_f_tag: bool,
    v_text: String,
    has_v_tag: bool,
    is_text: String,
    has_is_tag: bool,
    is_runs: Vec<RichTextRun>,
    /// Inside `<rPr>` of the last of `is_runs`.
    in_run_props: bool,
}

impl PendingCell {
    /// The text run being read when it is inside `<rPr>`.
    fn run_with_props(&mut self) -> Option<&mut RichTextRun> {
        if self.in_run_props {
            self.is_runs.last_mut()
        } else {
            None
        }
    }
}

fn apply_f_tag_attrs(cell: &mut PendingCell, e: &quick_xml::events::BytesStart<'_>) {
    cell.has_f_tag = true;
    cell.f_type = get_attr(e, "t");
    cell.f_ref = get_attr(e, "ref");
    cell.f_si = get_attr_u32(e, "si");
    cell.f_ca = get_attr(e, "ca").is_some_and(|v| v == "1" || v == "true");
    cell.f_dt2d = get_attr_bool(e, "dt2D").unwrap_or(false);
    cell.f_dtr = get_attr_bool(e, "dtr").unwrap_or(false);
    cell.f_r1 = get_attr(e, "r1");
    cell.f_r2 = get_attr(e, "r2");
}

#[derive(Default)]
struct ScenariosParser {
    scenarios: Vec<crate::grid::ScenarioSpec>,
    cur_scenario: Option<crate::grid::ScenarioSpec>,
    current: Option<usize>,
    show: Option<usize>,
}

impl ScenariosParser {
    fn from_start(e: &quick_xml::events::BytesStart<'_>) -> Self {
        Self {
            scenarios: Vec::new(),
            cur_scenario: None,
            current: get_attr_u32(e, "current").map(|v| v as usize),
            show: get_attr_u32(e, "show").map(|v| v as usize),
        }
    }

    fn handle_start(&mut self, e: &quick_xml::events::BytesStart<'_>) -> Result<(), GridError> {
        match e.name().local_name().as_ref() {
            "scenario" => {
                let name = get_attr(e, "name")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                if name.is_empty() {
                    self.cur_scenario = None;
                } else {
                    self.cur_scenario = Some(crate::grid::ScenarioSpec {
                        name,
                        changing_cells: Vec::new(),
                        comment: get_attr(e, "comment")
                            .map(|s| unescape_ooxml_text(&s))
                            .unwrap_or_default(),
                        user: get_attr(e, "user")
                            .map(|s| unescape_ooxml_text(&s))
                            .unwrap_or_default(),
                        locked: get_attr_bool(e, "locked").unwrap_or(true),
                        hidden: get_attr_bool(e, "hidden").unwrap_or(false),
                    });
                }
            }
            "inputCells" => {
                if let Some(sc) = self.cur_scenario.as_mut() {
                    if let Some(r_attr) = get_attr(e, "r") {
                        if let Ok(coord) = CellCoord::from_a1(r_attr.trim()) {
                            let val = get_attr(e, "val")
                                .map(|s| unescape_ooxml_text(&s))
                                .unwrap_or_default();
                            sc.changing_cells
                                .push(crate::grid::ScenarioInputCell { coord, value: val });
                        }
                    }
                }
            }
            _ => {}
        }
        Ok(())
    }

    fn handle_end(&mut self, local: &str) {
        if local == "scenario" {
            if let Some(sc) = self.cur_scenario.take() {
                self.scenarios.push(sc);
            }
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum CellChildState {
    None,
    Formula,
    Value,
    InlineStr,
    InlineStrText,
}

struct RawColAttr {
    start_1based: u32,
    end_1based: u32,
    hidden: bool,
    apply_width: Option<f64>,
    col_style_sid: Option<u32>,
    outline_level: u8,
    collapsed: bool,
}

#[derive(Default)]
struct DataValidationsParser {
    rules: Vec<ValidationRule>,
    cur_rule: Option<ValidationRule>,
    formula_idx: u8,
    formula_buf: String,
    is_x14: bool,
    in_xm_f: bool,
    in_x14_sqref: bool,
    sqref_buf: String,
}

impl DataValidationsParser {
    fn new_x14() -> Self {
        Self {
            is_x14: true,
            ..Self::default()
        }
    }

    fn handle_start(&mut self, e: &quick_xml::events::BytesStart<'_>) -> Result<(), GridError> {
        let local = e.name().local_name();
        match local.as_ref() {
            "dataValidation" => {
                let sqref_raw = get_attr(e, "sqref").unwrap_or_default();
                let sqref = if sqref_raw.trim().is_empty() {
                    Vec::new()
                } else {
                    parse_sqref_str(&sqref_raw)?
                };
                if sqref.is_empty() && !self.is_x14 {
                    self.cur_rule = None;
                    return Ok(());
                }
                let mut rule = ValidationRule::new(sqref);
                rule.dv_type = match get_attr(e, "type").as_deref() {
                    None | Some("none") => ValidationType::Any,
                    Some(other) => {
                        ValidationType::parse_flexible(other).unwrap_or(ValidationType::Any)
                    }
                };
                rule.operator = get_attr(e, "operator")
                    .and_then(|s| CfOperator::parse_flexible(&s).ok())
                    .unwrap_or(CfOperator::Between);
                rule.alert_style = match get_attr(e, "errorStyle").as_deref() {
                    None => ValidationAlertStyle::Stop,
                    Some(other) => ValidationAlertStyle::parse_flexible(other)
                        .unwrap_or(ValidationAlertStyle::Stop),
                };
                rule.allow_blank = get_attr_bool(e, "allowBlank").unwrap_or(false);
                // ECMA-376 inverted polarity: showDropDown="1" SUPPRESSES the in-cell dropdown arrow.
                let suppress_dropdown = get_attr_bool(e, "showDropDown").unwrap_or(false);
                rule.show_dropdown = !suppress_dropdown;
                rule.show_input = get_attr_bool(e, "showInputMessage").unwrap_or(false);
                rule.show_error = get_attr_bool(e, "showErrorMessage").unwrap_or(false);
                rule.input_title = get_attr(e, "promptTitle")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                rule.input_message = get_attr(e, "prompt")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                rule.error_title = get_attr(e, "errorTitle")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                rule.error_message = get_attr(e, "error")
                    .map(|s| unescape_ooxml_text(&s))
                    .unwrap_or_default();
                rule.ime_mode = get_attr(e, "imeMode").filter(|s| !s.trim().is_empty());
                self.cur_rule = Some(rule);
                self.formula_idx = 0;
                self.formula_buf.clear();
                self.in_xm_f = false;
                self.in_x14_sqref = false;
                self.sqref_buf.clear();
            }
            "formula1" if self.cur_rule.is_some() => {
                self.formula_idx = 1;
                self.formula_buf.clear();
                self.in_xm_f = false;
            }
            "formula2" if self.cur_rule.is_some() => {
                self.formula_idx = 2;
                self.formula_buf.clear();
                self.in_xm_f = false;
            }
            "f" if self.is_x14 && self.formula_idx != 0 && self.cur_rule.is_some() => {
                self.in_xm_f = true;
                self.formula_buf.clear();
            }
            "sqref" if self.is_x14 && self.cur_rule.is_some() => {
                self.in_x14_sqref = true;
                self.sqref_buf.clear();
            }
            _ => {}
        }
        Ok(())
    }

    fn handle_text(&mut self, ev: &Event<'_>) -> Result<(), GridError> {
        if self.in_x14_sqref && self.cur_rule.is_some() {
            push_xml_text_or_ref(&mut self.sqref_buf, ev)?;
        } else if self.formula_idx != 0 && self.cur_rule.is_some() && (!self.is_x14 || self.in_xm_f)
        {
            push_xml_text_or_ref(&mut self.formula_buf, ev)?;
        }
        Ok(())
    }

    fn handle_end(&mut self, local: &str) {
        match local {
            "f" if self.is_x14 && self.in_xm_f => {
                self.in_xm_f = false;
            }
            "sqref" if self.is_x14 && self.in_x14_sqref => {
                let raw = unescape_ooxml_text(self.sqref_buf.trim());
                if let (Some(rule), Ok(sqref)) = (self.cur_rule.as_mut(), parse_sqref_str(&raw)) {
                    if !sqref.is_empty() {
                        rule.sqref = sqref;
                    }
                }
                self.in_x14_sqref = false;
                self.sqref_buf.clear();
            }
            "formula1" | "formula2" if self.cur_rule.is_some() => {
                let decoded = unescape_ooxml_text(self.formula_buf.trim());
                if let Some(rule) = self.cur_rule.as_mut() {
                    if !decoded.is_empty() {
                        let stored = match rule.dv_type {
                            ValidationType::Custom => {
                                if decoded.starts_with('=') {
                                    decoded
                                } else {
                                    format!("={decoded}")
                                }
                            }
                            ValidationType::List => {
                                // Typed lists stand in quotes; anything else is a range, a name
                                // or a formula. A few programs leave the quotes out.
                                let is_formula = || {
                                    decoded.contains([':', '!', '[', '$', '#', '('])
                                        || crate::formula::parse_formula(&format!("={decoded}"))
                                            .is_ok()
                                };
                                if !decoded.starts_with(['"', '=']) && is_formula() {
                                    format!("={decoded}")
                                } else {
                                    decoded
                                }
                            }
                            _ => decoded,
                        };
                        let stored = crate::formula::normalize_ooxml_xlpm_formula(&stored);
                        if self.formula_idx == 1 {
                            rule.formula1 = Some(stored);
                        } else if self.formula_idx == 2 {
                            rule.formula2 = Some(stored);
                        }
                    }
                }
                self.formula_idx = 0;
                self.formula_buf.clear();
                self.in_xm_f = false;
            }
            "dataValidation" => {
                if let Some(rule) = self.cur_rule.take() {
                    if !rule.sqref.is_empty() {
                        self.rules.push(rule);
                    }
                }
                self.formula_idx = 0;
                self.formula_buf.clear();
                self.in_xm_f = false;
                self.in_x14_sqref = false;
                self.sqref_buf.clear();
            }
            _ => {}
        }
    }
}

struct SortStateParser {
    range: (CellCoord, CellCoord),
    base_col: u16,
    has_header: bool,
    case_sensitive: bool,
    keys: Vec<SortKey>,
}

impl SortStateParser {
    fn from_start(
        e: &quick_xml::events::BytesStart<'_>,
        default_range: Option<(CellCoord, CellCoord)>,
        base_col_override: Option<u16>,
    ) -> Result<Option<Self>, GridError> {
        let parsed_range = match get_attr(e, "ref") {
            Some(r) => parse_merge_range(&r)?,
            None => None,
        }
        .or(default_range);
        let Some((tl, br)) = parsed_range else {
            return Ok(None);
        };
        let base_col = base_col_override.unwrap_or(tl.col);
        let case_sensitive = get_attr_bool(e, "caseSensitive").unwrap_or(false);
        let has_header = default_range.is_some_and(|(af_tl, _)| tl.row > af_tl.row);
        Ok(Some(Self {
            range: (tl, br),
            base_col,
            has_header,
            case_sensitive,
            keys: Vec::new(),
        }))
    }

    fn handle_sort_condition(
        &mut self,
        e: &quick_xml::events::BytesStart<'_>,
        dxf_colors: &[DxfColorEntry],
    ) -> Result<(), GridError> {
        let cond_range = match get_attr(e, "ref") {
            Some(r) => parse_merge_range(&r)?,
            None => None,
        };
        let col_offset = cond_range
            .map(|(ctl, _)| ctl.col.saturating_sub(self.base_col))
            .unwrap_or(0);
        let descending = get_attr_bool(e, "descending").unwrap_or(false);
        let order = if descending {
            SortOrder::Descending
        } else {
            SortOrder::Ascending
        };
        let sort_on = get_attr(e, "sortBy")
            .as_deref()
            .and_then(|s| SortOn::parse_flexible(s).ok())
            .unwrap_or(SortOn::Values);
        let dxf_entry = get_attr_u32(e, "dxfId").and_then(|id| dxf_colors.get(id as usize));
        let target_rgb = match sort_on {
            SortOn::CellColor => dxf_entry.and_then(|d| d.fill_rgb.or(d.font_rgb)),
            SortOn::FontColor => dxf_entry.and_then(|d| d.font_rgb.or(d.fill_rgb)),
            SortOn::Values | SortOn::Icon => None,
        };
        let custom_list = get_attr(e, "customList").map(|s| {
            unescape_ooxml_text(&s)
                .split(',')
                .map(|part| part.trim().to_string())
                .filter(|part| !part.is_empty())
                .collect::<Vec<_>>()
        });
        self.keys.push(SortKey {
            col_offset,
            order,
            sort_on,
            target_rgb,
            case_sensitive: self.case_sensitive,
            custom_list,
        });
        Ok(())
    }

    fn finish(self) -> Option<SortSpec> {
        (!self.keys.is_empty()).then_some(SortSpec {
            range: self.range,
            keys: self.keys,
            has_header: self.has_header,
            case_sensitive: self.case_sensitive,
        })
    }
}

struct AutoFilterParser {
    state: AutoFilterState,
    cur_col_id: Option<u16>,
    cur_values: Option<(Vec<String>, bool, Vec<DateGroupItem>)>,
    cur_custom: Option<(Vec<CustomFilterCriterion>, bool)>,
    sort_parser: Option<SortStateParser>,
}

impl AutoFilterParser {
    fn from_start(e: &quick_xml::events::BytesStart<'_>) -> Result<Option<Self>, GridError> {
        let Some(ref_str) = get_attr(e, "ref") else {
            return Ok(None);
        };
        let Some((tl, br)) = parse_merge_range(&ref_str)? else {
            return Ok(None);
        };
        Ok(Some(Self {
            state: AutoFilterState::new(tl, br),
            cur_col_id: None,
            cur_values: None,
            cur_custom: None,
            sort_parser: None,
        }))
    }

    fn handle_start(
        &mut self,
        e: &quick_xml::events::BytesStart<'_>,
        dxf_colors: &[DxfColorEntry],
    ) -> Result<(), GridError> {
        let local = e.name().local_name();
        match local.as_ref() {
            "filterColumn" => {
                self.cur_col_id =
                    get_attr_u32(e, "colId").map(|c| c.min(MAX_COLS as u32 - 1) as u16);
                self.cur_values = None;
                self.cur_custom = None;
            }
            "filters" if self.cur_col_id.is_some() => {
                let blank = get_attr_bool(e, "blank").unwrap_or(false);
                self.cur_values = Some((Vec::new(), blank, Vec::new()));
            }
            "filter" if self.cur_values.is_some() => {
                if let Some(val) = get_attr(e, "val") {
                    if let Some((vals, _, _)) = self.cur_values.as_mut() {
                        vals.push(unescape_ooxml_text(&val));
                    }
                }
            }
            "dateGroupItem" if self.cur_values.is_some() => {
                if let Some(item) = parse_date_group_item(e) {
                    if let Some((_, _, dates)) = self.cur_values.as_mut() {
                        dates.push(item);
                    }
                }
            }
            "customFilters" if self.cur_col_id.is_some() => {
                let and_mode = get_attr_bool(e, "and").unwrap_or(false);
                self.cur_custom = Some((Vec::new(), and_mode));
            }
            "customFilter" if self.cur_custom.is_some() => {
                if let Some(crit) = parse_custom_filter(e) {
                    if let Some((crits, _)) = self.cur_custom.as_mut() {
                        crits.push(crit);
                    }
                }
            }
            "top10" => {
                if let Some(col_id) = self.cur_col_id {
                    self.state.columns.insert(col_id, parse_top10_rule(e));
                }
            }
            "dynamicFilter" => {
                if let Some(col_id) = self.cur_col_id {
                    if let Some(rule) = parse_dynamic_rule(e) {
                        self.state.columns.insert(col_id, rule);
                    }
                }
            }
            "colorFilter" => {
                if let Some(col_id) = self.cur_col_id {
                    self.state
                        .columns
                        .insert(col_id, parse_color_rule(e, dxf_colors));
                }
            }
            "sortState" => {
                self.sort_parser = SortStateParser::from_start(e, Some(self.state.range), None)?;
            }
            "sortCondition" if self.sort_parser.is_some() => {
                if let Some(sp) = self.sort_parser.as_mut() {
                    sp.handle_sort_condition(e, dxf_colors)?;
                }
            }
            _ => {}
        }
        Ok(())
    }

    fn handle_end(&mut self, local_name: &str) {
        match local_name {
            "filters" => {
                if let (Some(col_id), Some((values, include_blank, date_groups))) =
                    (self.cur_col_id, self.cur_values.take())
                {
                    self.state.columns.insert(
                        col_id,
                        FilterColumnRule::Values {
                            values,
                            include_blank,
                            date_groups,
                        },
                    );
                }
            }
            "customFilters" => {
                if let (Some(col_id), Some((criteria, and_mode))) =
                    (self.cur_col_id, self.cur_custom.take())
                {
                    if !criteria.is_empty() {
                        self.state
                            .columns
                            .insert(col_id, FilterColumnRule::Custom { criteria, and_mode });
                    }
                }
            }
            "filterColumn" => {
                self.cur_col_id = None;
                self.cur_values = None;
                self.cur_custom = None;
            }
            "sortState" => {
                if let Some(sp) = self.sort_parser.take() {
                    self.state.sort_state = sp.finish();
                }
            }
            _ => {}
        }
    }
}

fn parse_date_group_item(e: &quick_xml::events::BytesStart<'_>) -> Option<DateGroupItem> {
    let year = get_attr(e, "year")?.trim().parse::<i32>().ok()?;
    let grouping = get_attr(e, "dateTimeGrouping")
        .as_deref()
        .and_then(|s| FilterDateGroup::parse_flexible(s).ok())
        .unwrap_or(FilterDateGroup::Day);
    Some(DateGroupItem {
        grouping,
        year,
        month: get_attr_u32(e, "month"),
        day: get_attr_u32(e, "day"),
        hour: get_attr_u32(e, "hour"),
        minute: get_attr_u32(e, "minute"),
        second: get_attr_u32(e, "second"),
    })
}

fn parse_custom_filter(e: &quick_xml::events::BytesStart<'_>) -> Option<CustomFilterCriterion> {
    let val = get_attr(e, "val")
        .map(|v| unescape_ooxml_text(&v))
        .unwrap_or_default();
    let op = get_attr(e, "operator")
        .as_deref()
        .and_then(|s| CustomFilterOp::parse_flexible(s).ok())
        .unwrap_or(CustomFilterOp::Equals);
    Some(CustomFilterCriterion { op, val })
}

fn parse_top10_rule(e: &quick_xml::events::BytesStart<'_>) -> FilterColumnRule {
    let top = get_attr_bool(e, "top").unwrap_or(true);
    let percent = get_attr_bool(e, "percent").unwrap_or(false);
    let val = get_attr_f64(e, "val").unwrap_or(10.0);
    let filter_val = get_attr_f64(e, "filterVal");
    FilterColumnRule::Top10 {
        top,
        percent,
        val,
        filter_val,
    }
}

fn parse_dynamic_rule(e: &quick_xml::events::BytesStart<'_>) -> Option<FilterColumnRule> {
    let type_str = get_attr(e, "type")?;
    let criteria = DynamicFilterCriteria::parse_flexible(&type_str).ok()?;
    Some(FilterColumnRule::Dynamic {
        criteria,
        val: get_attr_f64(e, "val"),
        max_val: get_attr_f64(e, "maxVal"),
    })
}

fn parse_color_rule(
    e: &quick_xml::events::BytesStart<'_>,
    dxf_colors: &[DxfColorEntry],
) -> FilterColumnRule {
    let cell_color = get_attr_bool(e, "cellColor").unwrap_or(true);
    let is_font = !cell_color;
    let dxf_entry = get_attr_u32(e, "dxfId").and_then(|id| dxf_colors.get(id as usize));
    let target_rgb = if is_font {
        dxf_entry.and_then(|d| d.font_rgb.or(d.fill_rgb))
    } else {
        dxf_entry.and_then(|d| d.fill_rgb.or(d.font_rgb))
    };
    FilterColumnRule::Color {
        target_rgb,
        is_font,
    }
}

#[derive(Debug, Clone)]
struct PendingCfRule {
    rule_type: String,
    priority: u32,
    stop_if_true: bool,
    dxf_id: Option<u32>,
    operator: Option<String>,
    text: Option<String>,
    time_period: Option<String>,
    bottom: bool,
    percent: bool,
    rank: u32,
    above_average: bool,
    equal_average: bool,
    std_dev: Option<u8>,
    formulas: Vec<String>,
    cfvos: Vec<Cfvo>,
    colors: Vec<u32>,
    show_value: bool,
    reverse: bool,
    icon_set: CfIconSetType,
    x14_id: Option<String>,
}

struct X14DataBarExt {
    id: String,
    gradient: Option<bool>,
    border: bool,
    negative_same: bool,
    negative_color_rgb: Option<u32>,
    border_color_rgb: Option<u32>,
    cfvos: Vec<Cfvo>,
}

struct ConditionalFormattingParser {
    sqref: Vec<(CellCoord, CellCoord)>,
    cur_rule: Option<PendingCfRule>,
    in_formula: bool,
    formula_buf: String,
    in_x14_id: bool,
    x14_id_buf: String,
    out_rules: Vec<(ConditionalFormatRule, Option<String>)>,
}

impl ConditionalFormattingParser {
    fn from_start(e: &quick_xml::events::BytesStart<'_>) -> Option<Self> {
        let sqref_raw = get_attr(e, "sqref")?;
        let sqref = parse_sqref_str(&sqref_raw).ok()?;
        Some(Self {
            sqref,
            cur_rule: None,
            in_formula: false,
            formula_buf: String::new(),
            in_x14_id: false,
            x14_id_buf: String::new(),
            out_rules: Vec::new(),
        })
    }

    fn handle_start(
        &mut self,
        e: &quick_xml::events::BytesStart<'_>,
        theme: &ThemePalette,
        indexed: &IndexedPalette,
        dxf_id_map: &[u32],
    ) {
        let local = e.name().local_name();
        match local.as_ref() {
            "cfRule" => {
                let dxf_id =
                    get_attr_u32(e, "dxfId").and_then(|id| dxf_id_map.get(id as usize).copied());
                self.cur_rule = Some(PendingCfRule {
                    rule_type: get_attr(e, "type").unwrap_or_default(),
                    priority: get_attr_u32(e, "priority").unwrap_or(1),
                    stop_if_true: get_attr_bool(e, "stopIfTrue").unwrap_or(false),
                    dxf_id,
                    operator: get_attr(e, "operator"),
                    text: get_attr(e, "text").map(|s| unescape_ooxml_text(&s)),
                    time_period: get_attr(e, "timePeriod"),
                    bottom: get_attr_bool(e, "bottom").unwrap_or(false),
                    percent: get_attr_bool(e, "percent").unwrap_or(false),
                    rank: get_attr_u32(e, "rank").unwrap_or(10),
                    above_average: get_attr_bool(e, "aboveAverage").unwrap_or(true),
                    equal_average: get_attr_bool(e, "equalAverage").unwrap_or(false),
                    std_dev: get_attr_u32(e, "stdDev").map(|v| v.min(3) as u8),
                    formulas: Vec::new(),
                    cfvos: Vec::new(),
                    colors: Vec::new(),
                    show_value: true,
                    reverse: false,
                    icon_set: CfIconSetType::TrafficLights1_3,
                    x14_id: None,
                });
            }
            "formula" if self.cur_rule.is_some() => {
                self.in_formula = true;
                self.formula_buf.clear();
            }
            "dataBar" => {
                if let Some(r) = self.cur_rule.as_mut() {
                    r.show_value = get_attr_bool(e, "showValue").unwrap_or(true);
                }
            }
            "iconSet" => {
                if let Some(r) = self.cur_rule.as_mut() {
                    r.icon_set = get_attr(e, "iconSet")
                        .as_deref()
                        .and_then(|s| CfIconSetType::parse_flexible(s).ok())
                        .unwrap_or(CfIconSetType::TrafficLights1_3);
                    r.reverse = get_attr_bool(e, "reverse").unwrap_or(false);
                    r.show_value = get_attr_bool(e, "showValue").unwrap_or(true);
                }
            }
            "cfvo" => {
                if let Some(r) = self.cur_rule.as_mut() {
                    if let Some(t) = get_attr(e, "type")
                        .as_deref()
                        .and_then(|s| CfvoType::parse_flexible(s).ok())
                    {
                        r.cfvos.push(Cfvo {
                            cfvo_type: t,
                            val: get_attr(e, "val").map(|s| unescape_ooxml_text(&s)),
                            gte: get_attr_bool(e, "gte").unwrap_or(true),
                        });
                    }
                }
            }
            "color" => {
                if let Some(r) = self.cur_rule.as_mut() {
                    if let Some(rgb) =
                        parse_color_element(e).and_then(|c| c.resolve(theme, indexed))
                    {
                        r.colors.push(rgb);
                    }
                }
            }
            "id" if self.cur_rule.is_some() => {
                self.in_x14_id = true;
                self.x14_id_buf.clear();
            }
            _ => {}
        }
    }

    fn handle_text(&mut self, ev: &Event<'_>) -> Result<(), GridError> {
        if self.in_formula {
            push_xml_text_or_ref(&mut self.formula_buf, ev)?;
        } else if self.in_x14_id {
            push_xml_text_or_ref(&mut self.x14_id_buf, ev)?;
        }
        Ok(())
    }

    fn handle_end(&mut self, local_name: &str) {
        match local_name {
            "formula" if self.in_formula => {
                self.in_formula = false;
                if let Some(r) = self.cur_rule.as_mut() {
                    r.formulas
                        .push(unescape_ooxml_text(self.formula_buf.trim()));
                }
                self.formula_buf.clear();
            }
            "id" if self.in_x14_id => {
                self.in_x14_id = false;
                let trimmed = self.x14_id_buf.trim().to_string();
                if !trimmed.is_empty() {
                    if let Some(r) = self.cur_rule.as_mut() {
                        r.x14_id = Some(trimmed);
                    }
                }
                self.x14_id_buf.clear();
            }
            "cfRule" => {
                if let Some(p) = self.cur_rule.take() {
                    if let Some((rule, x14_id)) = finalize_pending_cf_rule(&self.sqref, p) {
                        self.out_rules.push((rule, x14_id));
                    }
                }
                self.in_formula = false;
                self.in_x14_id = false;
            }
            _ => {}
        }
    }
}

fn finalize_pending_cf_rule(
    sqref: &[(CellCoord, CellCoord)],
    mut p: PendingCfRule,
) -> Option<(ConditionalFormatRule, Option<String>)> {
    for formula in &mut p.formulas {
        *formula = crate::formula::normalize_ooxml_xlpm_formula(formula);
    }
    let dxf_id = p.dxf_id;
    let kind = match p.rule_type.as_str() {
        "cellIs" => {
            let op = p
                .operator
                .as_deref()
                .and_then(|s| CfOperator::parse_flexible(s).ok())
                .unwrap_or(CfOperator::Equal);
            let f1 = p.formulas.first().cloned().unwrap_or_default();
            let f2 = p.formulas.get(1).cloned();
            CfRuleKind::CellIs {
                operator: op,
                formula1: f1,
                formula2: f2,
                dxf_id,
            }
        }
        "expression" => CfRuleKind::Expression {
            formula: p.formulas.into_iter().next().unwrap_or_default(),
            dxf_id,
        },
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => {
            let op = match p.rule_type.as_str() {
                "notContainsText" => CfTextOperator::NotContains,
                "beginsWith" => CfTextOperator::BeginsWith,
                "endsWith" => CfTextOperator::EndsWith,
                _ => CfTextOperator::ContainsText,
            };
            CfRuleKind::TextRule {
                op,
                text: p.text.unwrap_or_default(),
                dxf_id,
            }
        }
        "containsBlanks" => CfRuleKind::Blanks {
            invert: false,
            dxf_id,
        },
        "notContainsBlanks" => CfRuleKind::Blanks {
            invert: true,
            dxf_id,
        },
        "containsErrors" => CfRuleKind::Errors {
            invert: false,
            dxf_id,
        },
        "notContainsErrors" => CfRuleKind::Errors {
            invert: true,
            dxf_id,
        },
        "timePeriod" => {
            let period = p
                .time_period
                .as_deref()
                .and_then(|s| CfTimePeriod::parse_flexible(s).ok())
                .unwrap_or(CfTimePeriod::Today);
            CfRuleKind::TimePeriod { period, dxf_id }
        }
        "top10" => CfRuleKind::TopBottom {
            bottom: p.bottom,
            percent: p.percent,
            rank: p.rank.max(1),
            dxf_id,
        },
        "aboveAverage" => CfRuleKind::AboveAverage {
            above: p.above_average,
            equal_average: p.equal_average,
            std_dev: p.std_dev,
            dxf_id,
        },
        "uniqueValues" => CfRuleKind::UniqueDuplicate {
            unique: true,
            dxf_id,
        },
        "duplicateValues" => CfRuleKind::UniqueDuplicate {
            unique: false,
            dxf_id,
        },
        "dataBar" => {
            let min_cfvo = p.cfvos.first().cloned().unwrap_or_else(Cfvo::min);
            let max_cfvo = p.cfvos.get(1).cloned().unwrap_or_else(Cfvo::max);
            let color_rgb = p.colors.first().copied().unwrap_or(0x638EC6);
            CfRuleKind::DataBar {
                min_cfvo,
                max_cfvo,
                color_rgb,
                negative_color_rgb: None,
                gradient: true,
                show_value: p.show_value,
                border_color_rgb: None,
            }
        }
        "colorScale" => {
            let mut points = Vec::new();
            for (cfvo, color) in p.cfvos.into_iter().zip(p.colors) {
                points.push((cfvo, color));
            }
            if points.len() < 2 {
                return None;
            }
            CfRuleKind::ColorScale { points }
        }
        "iconSet" => {
            let thresholds = if p.cfvos.is_empty() {
                p.icon_set.default_thresholds()
            } else {
                p.cfvos
            };
            CfRuleKind::IconSet {
                icon_set: p.icon_set,
                thresholds,
                reverse: p.reverse,
                show_value: p.show_value,
            }
        }
        _ => return None,
    };

    Some((
        ConditionalFormatRule {
            id: 0,
            sqref: sqref.to_vec(),
            priority: p.priority,
            stop_if_true: p.stop_if_true,
            kind,
        },
        p.x14_id,
    ))
}

#[derive(Default)]
struct X14IconSetBuild {
    priority: u32,
    icon_set: CfIconSetType,
    reverse: bool,
    show_value: bool,
    cfvos: Vec<Cfvo>,
}

#[derive(Default)]
struct X14CfParser {
    cur: Option<X14DataBarExt>,
    cur_icon: Option<X14IconSetBuild>,
    cur_block_icon_rules: Vec<X14IconSetBuild>,
    cur_sqref: String,
    in_sqref: bool,
    in_databar: bool,
    in_iconset: bool,
    in_cfvo: bool,
    in_f: bool,
    f_buf: String,
    exts: HashMap<String, X14DataBarExt>,
    standalone_rules: Vec<ConditionalFormatRule>,
}

impl X14CfParser {
    fn handle_start(
        &mut self,
        e: &quick_xml::events::BytesStart<'_>,
        theme: &ThemePalette,
        indexed: &IndexedPalette,
    ) {
        let local = e.name().local_name();
        match local.as_ref() {
            "conditionalFormatting" => {
                self.cur_block_icon_rules.clear();
                self.cur_sqref.clear();
                self.in_sqref = false;
            }
            "sqref" => {
                self.in_sqref = true;
                self.cur_sqref.clear();
            }
            "cfRule" => {
                let rtype = get_attr(e, "type");
                if rtype.as_deref() == Some("dataBar") {
                    if let Some(id) = get_attr(e, "id") {
                        self.cur = Some(X14DataBarExt {
                            id,
                            gradient: None,
                            border: false,
                            negative_same: false,
                            negative_color_rgb: None,
                            border_color_rgb: None,
                            cfvos: Vec::new(),
                        });
                    }
                } else if rtype.as_deref() == Some("iconSet") {
                    self.cur_icon = Some(X14IconSetBuild {
                        priority: get_attr_u32(e, "priority").unwrap_or(1).max(1),
                        icon_set: CfIconSetType::TrafficLights1_3,
                        reverse: false,
                        show_value: true,
                        cfvos: Vec::new(),
                    });
                }
            }
            "dataBar" if self.cur.is_some() => {
                self.in_databar = true;
                self.in_cfvo = false;
                self.in_f = false;
                if let Some(c) = self.cur.as_mut() {
                    c.gradient = get_attr_bool(e, "gradient");
                    c.border = get_attr_bool(e, "border").unwrap_or(false);
                    c.negative_same =
                        get_attr_bool(e, "negativeBarColorSameAsPositive").unwrap_or(false);
                }
            }
            "iconSet" if self.cur_icon.is_some() => {
                self.in_iconset = true;
                self.in_cfvo = false;
                self.in_f = false;
                if let Some(ic) = self.cur_icon.as_mut() {
                    ic.icon_set = get_attr(e, "iconSet")
                        .as_deref()
                        .and_then(|s| CfIconSetType::parse_flexible(s).ok())
                        .unwrap_or(CfIconSetType::TrafficLights1_3);
                    ic.show_value = get_attr_bool(e, "showValue").unwrap_or(true);
                    ic.reverse = get_attr_bool(e, "reverse").unwrap_or(false);
                }
            }
            "cfvo" if self.in_databar || self.in_iconset => {
                self.in_cfvo = true;
                self.in_f = false;
                self.f_buf.clear();
                if let Some(t) = get_attr(e, "type")
                    .as_deref()
                    .and_then(|s| CfvoType::parse_flexible(s).ok())
                {
                    let cfvo = Cfvo {
                        cfvo_type: t,
                        val: get_attr(e, "val").map(|s| unescape_ooxml_text(&s)),
                        gte: get_attr_bool(e, "gte").unwrap_or(true),
                    };
                    if self.in_databar {
                        if let Some(c) = self.cur.as_mut() {
                            c.cfvos.push(cfvo);
                        }
                    } else if let Some(ic) = self.cur_icon.as_mut() {
                        ic.cfvos.push(cfvo);
                    }
                }
            }
            "f" if self.in_cfvo => {
                self.in_f = true;
                self.f_buf.clear();
            }
            "borderColor" if self.in_databar => {
                if let Some(c) = self.cur.as_mut() {
                    c.border_color_rgb =
                        parse_color_element(e).and_then(|cs| cs.resolve(theme, indexed));
                }
            }
            "negativeFillColor" if self.in_databar => {
                if let Some(c) = self.cur.as_mut() {
                    c.negative_color_rgb =
                        parse_color_element(e).and_then(|cs| cs.resolve(theme, indexed));
                }
            }
            _ => {}
        }
    }

    fn handle_text(&mut self, ev: &Event<'_>) -> Result<(), GridError> {
        if self.in_f {
            push_xml_text_or_ref(&mut self.f_buf, ev)?;
        } else if self.in_sqref {
            push_xml_text_or_ref(&mut self.cur_sqref, ev)?;
        }
        Ok(())
    }

    fn handle_end(&mut self, local_name: &str) {
        match local_name {
            "f" if self.in_f => {
                self.in_f = false;
                let trimmed = unescape_ooxml_text(self.f_buf.trim());
                if !trimmed.is_empty() {
                    if self.in_databar {
                        if let Some(c) = self.cur.as_mut() {
                            if let Some(last) = c.cfvos.last_mut() {
                                last.val = Some(trimmed);
                            }
                        }
                    } else if self.in_iconset {
                        if let Some(ic) = self.cur_icon.as_mut() {
                            if let Some(last) = ic.cfvos.last_mut() {
                                last.val = Some(trimmed);
                            }
                        }
                    }
                }
                self.f_buf.clear();
            }
            "sqref" if self.in_sqref => {
                self.in_sqref = false;
            }
            "cfvo" => {
                self.in_cfvo = false;
                self.in_f = false;
                self.f_buf.clear();
            }
            "dataBar" => {
                self.in_databar = false;
                self.in_cfvo = false;
                self.in_f = false;
                self.f_buf.clear();
            }
            "iconSet" => {
                self.in_iconset = false;
                self.in_cfvo = false;
                self.in_f = false;
                self.f_buf.clear();
            }
            "cfRule" => {
                if let Some(c) = self.cur.take() {
                    self.exts.insert(c.id.clone(), c);
                }
                if let Some(ic) = self.cur_icon.take() {
                    self.cur_block_icon_rules.push(ic);
                }
                self.in_databar = false;
                self.in_iconset = false;
                self.in_cfvo = false;
                self.in_f = false;
                self.f_buf.clear();
            }
            "conditionalFormatting" => {
                let sq = parse_sqref_str(self.cur_sqref.trim()).unwrap_or_default();
                if !sq.is_empty() {
                    for ic in self.cur_block_icon_rules.drain(..) {
                        let thresholds = if ic.cfvos.is_empty() {
                            ic.icon_set.default_thresholds()
                        } else {
                            ic.cfvos
                        };
                        self.standalone_rules.push(ConditionalFormatRule {
                            id: 0,
                            priority: ic.priority,
                            sqref: sq.clone(),
                            stop_if_true: false,
                            kind: CfRuleKind::IconSet {
                                icon_set: ic.icon_set,
                                thresholds,
                                reverse: ic.reverse,
                                show_value: ic.show_value,
                            },
                        });
                    }
                } else {
                    self.cur_block_icon_rules.clear();
                }
                self.cur_sqref.clear();
                self.in_sqref = false;
            }
            _ => {}
        }
    }
}

fn parse_header_footer_vml_shapes(vml_bytes: &[u8]) -> Vec<(String, String, String, f64, f64)> {
    let text = String::from_utf8_lossy(vml_bytes);
    let mut out = Vec::new();
    let mut rest = text.as_ref();
    while let Some(pos) = rest.find("<v:shape") {
        let after = &rest[pos..];
        let next_ch = after.as_bytes().get("<v:shape".len()).copied().unwrap_or(0);
        if !matches!(next_ch, b' ' | b'\t' | b'\r' | b'\n' | b'>') {
            rest = &after["<v:shape".len()..];
            continue;
        }
        let Some(end_pos) = after.find("</v:shape>") else {
            break;
        };
        let chunk = &after[..end_pos];
        let extract_attr = |src: &str, key: &str| -> Option<String> {
            for q in ['"', '\''] {
                let needle = format!("{key}={q}");
                if let Some(idx) = src.find(&needle) {
                    let vstart = idx + needle.len();
                    if let Some(vend) = src[vstart..].find(q) {
                        return Some(src[vstart..vstart + vend].to_string());
                    }
                }
            }
            None
        };
        if let Some(slot) = extract_attr(chunk, "id") {
            let slot_u = slot.trim().to_ascii_uppercase();
            if matches!(slot_u.as_str(), "LH" | "CH" | "RH" | "LF" | "CF" | "RF") {
                if let Some(rel_id) = extract_attr(chunk, "o:relid") {
                    let title = extract_attr(chunk, "o:title").unwrap_or_default();
                    let style = extract_attr(chunk, "style").unwrap_or_default();
                    let parse_pt = |prop: &str, default_v: f64| -> f64 {
                        for part in style.split(';') {
                            let kv: Vec<&str> = part.split(':').collect();
                            if kv.len() == 2 && kv[0].trim().eq_ignore_ascii_case(prop) {
                                let num = kv[1].trim().trim_end_matches("pt").trim();
                                if let Ok(v) = num.parse::<f64>() {
                                    return v;
                                }
                            }
                        }
                        default_v
                    };
                    let w_pt = parse_pt("width", 24.0);
                    let h_pt = parse_pt("height", 12.0);
                    out.push((slot_u, rel_id, title, w_pt, h_pt));
                }
            }
        }
        rest = &after[end_pos + "</v:shape>".len()..];
    }
    out
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
enum SparklineTextTarget {
    #[default]
    None,
    GroupDateFormula,
    ItemFormula,
    ItemSqref,
}

#[derive(Default)]
struct X14SparklineParser {
    groups: Vec<SparklineGroup>,
    cur_group: Option<SparklineGroup>,
    in_sparklines: bool,
    in_sparkline: bool,
    cur_item_formula: Option<String>,
    cur_item_sqref: Option<String>,
    text_target: SparklineTextTarget,
    text_buf: String,
    next_id: u32,
}

impl X14SparklineParser {
    fn handle_start(
        &mut self,
        e: &quick_xml::events::BytesStart<'_>,
        theme: &ThemePalette,
        indexed: &IndexedPalette,
    ) {
        let local = e.name().local_name();
        match local.as_ref() {
            "sparklineGroup" => {
                let spark_type = get_attr(e, "type")
                    .as_deref()
                    .and_then(|s| SparklineType::parse_flexible(s).ok())
                    .unwrap_or(SparklineType::Line);
                let min_axis_type = get_attr(e, "minAxisType")
                    .as_deref()
                    .and_then(|s| SparklineScale::parse_flexible(s).ok())
                    .unwrap_or(SparklineScale::Individual);
                let max_axis_type = get_attr(e, "maxAxisType")
                    .as_deref()
                    .and_then(|s| SparklineScale::parse_flexible(s).ok())
                    .unwrap_or(SparklineScale::Individual);
                let display_blanks_as = match get_attr(e, "displayEmptyCellsAs").as_deref() {
                    Some("gap") => ChartDisplayBlanksAs::NotPlotted,
                    Some("span") => ChartDisplayBlanksAs::Interpolated,
                    _ => ChartDisplayBlanksAs::Zero,
                };
                self.next_id += 1;
                let mut grp = SparklineGroup::new(Vec::new(), spark_type);
                grp.id = self.next_id;
                grp.min_axis_type = min_axis_type;
                grp.max_axis_type = max_axis_type;
                grp.manual_min = get_attr_f64(e, "manualMin");
                grp.manual_max = get_attr_f64(e, "manualMax");
                grp.display_blanks_as = display_blanks_as;
                grp.line_weight_pt = get_attr_f64(e, "lineWeight").unwrap_or(0.75);
                grp.date_axis = get_attr_bool(e, "dateAxis").unwrap_or(false);
                grp.right_to_left = get_attr_bool(e, "rightToLeft").unwrap_or(false);
                grp.display_x_axis = get_attr_bool(e, "displayXAxis").unwrap_or(false);
                grp.display_hidden = get_attr_bool(e, "displayHidden").unwrap_or(false);
                grp.show_markers = get_attr_bool(e, "markers").unwrap_or(false);
                grp.show_high = get_attr_bool(e, "high").unwrap_or(false);
                grp.show_low = get_attr_bool(e, "low").unwrap_or(false);
                grp.show_first = get_attr_bool(e, "first").unwrap_or(false);
                grp.show_last = get_attr_bool(e, "last").unwrap_or(false);
                grp.show_negative = get_attr_bool(e, "negative").unwrap_or(false);
                grp.colors = SparklineColors::default();
                self.cur_group = Some(grp);
                self.in_sparklines = false;
                self.in_sparkline = false;
                self.text_target = SparklineTextTarget::None;
                self.text_buf.clear();
            }
            "colorSeries" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.series_rgb = rgb;
                }
            }
            "colorNegative" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.negative_rgb = rgb;
                }
            }
            "colorAxis" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.axis_rgb = rgb;
                }
            }
            "colorMarkers" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.markers_rgb = rgb;
                }
            }
            "colorFirst" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.first_rgb = rgb;
                }
            }
            "colorLast" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.last_rgb = rgb;
                }
            }
            "colorHigh" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.high_rgb = rgb;
                }
            }
            "colorLow" => {
                if let (Some(grp), Some(rgb)) = (
                    self.cur_group.as_mut(),
                    parse_color_element(e).and_then(|c| c.resolve(theme, indexed)),
                ) {
                    grp.colors.low_rgb = rgb;
                }
            }
            "sparklines" if self.cur_group.is_some() => {
                self.in_sparklines = true;
            }
            "sparkline" if self.in_sparklines => {
                self.in_sparkline = true;
                self.cur_item_formula = None;
                self.cur_item_sqref = None;
            }
            "f" if self.in_sparkline => {
                self.text_target = SparklineTextTarget::ItemFormula;
                self.text_buf.clear();
            }
            "f" if !self.in_sparkline && self.cur_group.is_some() => {
                self.text_target = SparklineTextTarget::GroupDateFormula;
                self.text_buf.clear();
            }
            "sqref" if self.in_sparkline => {
                self.text_target = SparklineTextTarget::ItemSqref;
                self.text_buf.clear();
            }
            _ => {}
        }
    }

    fn handle_text(&mut self, ev: &Event<'_>) -> Result<(), GridError> {
        if self.text_target != SparklineTextTarget::None {
            push_xml_text_or_ref(&mut self.text_buf, ev)?;
        }
        Ok(())
    }

    fn handle_end(&mut self, local_name: &str) {
        match local_name {
            "f" if self.text_target == SparklineTextTarget::ItemFormula => {
                let raw = unescape_ooxml_text(self.text_buf.trim());
                let cleaned = raw
                    .trim()
                    .strip_prefix('=')
                    .unwrap_or(raw.trim())
                    .to_string();
                if !cleaned.is_empty() {
                    self.cur_item_formula = Some(cleaned);
                }
                self.text_buf.clear();
                self.text_target = SparklineTextTarget::None;
            }
            "f" if self.text_target == SparklineTextTarget::GroupDateFormula => {
                let raw = unescape_ooxml_text(self.text_buf.trim());
                let cleaned = raw
                    .trim()
                    .strip_prefix('=')
                    .unwrap_or(raw.trim())
                    .to_string();
                if !cleaned.is_empty() {
                    if let Some(grp) = self.cur_group.as_mut() {
                        grp.date_formula = Some(cleaned);
                    }
                }
                self.text_buf.clear();
                self.text_target = SparklineTextTarget::None;
            }
            "sqref" if self.text_target == SparklineTextTarget::ItemSqref => {
                let raw = unescape_ooxml_text(self.text_buf.trim());
                let trimmed = raw.trim();
                if !trimmed.is_empty() {
                    self.cur_item_sqref = Some(trimmed.to_string());
                }
                self.text_buf.clear();
                self.text_target = SparklineTextTarget::None;
            }
            "sparkline" if self.in_sparkline => {
                self.in_sparkline = false;
                if let (Some(grp), Some(formula), Some(sqref)) = (
                    self.cur_group.as_mut(),
                    self.cur_item_formula.take(),
                    self.cur_item_sqref.take(),
                ) {
                    let a1 = sqref.split(':').next().unwrap_or(&sqref).trim();
                    if let Ok(coord) = CellCoord::from_a1(a1) {
                        grp.items.push(SparklineItem {
                            location: coord,
                            data_formula: formula,
                        });
                    }
                }
            }
            "sparklines" if self.in_sparklines => {
                self.in_sparklines = false;
            }
            "sparklineGroup" => {
                if let Some(grp) = self.cur_group.take() {
                    if !grp.items.is_empty() {
                        self.groups.push(grp);
                    }
                }
                self.in_sparklines = false;
                self.in_sparkline = false;
                self.text_target = SparklineTextTarget::None;
                self.text_buf.clear();
            }
            _ => {}
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn parse_worksheet_xml(
    name: &str,
    visibility: SheetVisibility,
    bytes: &[u8],
    sheet_rels: &[RelationshipEntry],
    sst_ids: &[StringId],
    xf_style_ids: &[u32],
    theme: &ThemePalette,
    indexed: &IndexedPalette,
    dxf_colors: &[DxfColorEntry],
    dxf_id_map: &[u32],
    date_1904: bool,
    digit_px: f64,
) -> Result<SheetLoadOutput, GridError> {
    let mut ws = Worksheet::new(name);
    ws.set_visibility(visibility);
    let normal_sid = xf_style_ids.first().copied().unwrap_or(0);
    if normal_sid != 0 {
        ws.set_default_style_id(normal_sid);
    }

    let rel_map: HashMap<&str, &RelationshipEntry> =
        sheet_rels.iter().map(|r| (r.id.as_str(), r)).collect();

    let mut inline_rich: Vec<(CellCoord, Vec<RichTextRun>)> = Vec::new();
    let mut default_row_height_pt: Option<f64> = None;
    let mut default_col_width_chars: Option<f64> = None;
    let mut show_grid_lines: Option<bool> = None;
    let mut pending_split_pane: Option<PendingSplitPane> = None;
    let mut custom_sheet_views: Vec<PendingCustomSheetView> = Vec::new();
    let mut in_custom_sheet_views = false;
    let mut cur_csv: Option<PendingCustomSheetView> = None;
    let mut csv_in_row_breaks = false;
    let mut csv_in_col_breaks = false;
    let mut csv_in_header_footer = false;
    let mut csv_hf_child: Option<HfChild> = None;
    let mut drawing_targets: Vec<String> = Vec::new();
    let mut legacy_drawing_targets: Vec<String> = Vec::new();
    let mut table_targets: Vec<String> = Vec::new();
    let mut custom_prop_targets: Vec<(String, String)> = Vec::new();
    let mut background_image_target: Option<String> = None;
    let mut legacy_drawing_hf_target: Option<String> = None;
    let mut cur_data_consolidate: Option<crate::grid::DataConsolidateSpec> = None;
    let mut pending_cols: Vec<RawColAttr> = Vec::new();
    let mut cols_finalized = false;

    let mut in_sheet_pr = false;
    let mut in_primary_sheet_view = false;
    let mut in_sheet_data = false;
    let mut in_header_footer = false;
    let mut in_row_breaks = false;
    let mut in_col_breaks = false;
    let mut in_protected_ranges = false;
    let mut parsed_protected_ranges: Vec<ProtectedRange> = Vec::new();
    let mut scenario_parser: Option<ScenariosParser> = None;
    #[derive(Clone, Copy)]
    enum HfChild {
        OddHeader,
        OddFooter,
        EvenHeader,
        EvenFooter,
        FirstHeader,
        FirstFooter,
    }
    let mut hf_child: Option<HfChild> = None;
    let mut hf_buf = String::new();
    let mut page_setup = PageSetupSpec::default();
    let mut current_row_1based: u32 = 0;
    let mut prev_col_next: u16 = 0;

    let mut cur_cell: Option<PendingCell> = None;
    let mut cell_child = CellChildState::None;
    let mut rph_depth = 0usize;

    let mut shared_masters: HashMap<u32, (CellCoord, String)> = HashMap::new();
    let mut pending_shared: Vec<(CellCoord, u32)> = Vec::new();
    let mut cached_formulas: Vec<(CellCoord, String)> = Vec::new();
    let mut dirty_formulas: Vec<CellCoord> = Vec::new();
    let mut merged_ranges: Vec<(CellCoord, CellCoord)> = Vec::new();
    let mut af_parser: Option<AutoFilterParser> = None;
    let mut sheet_sort_parser: Option<SortStateParser> = None;
    let mut cf_parser: Option<ConditionalFormattingParser> = None;
    let mut parsed_cf_rules: Vec<(ConditionalFormatRule, Option<String>)> = Vec::new();
    let mut dv_parser: Option<DataValidationsParser> = None;
    let mut parsed_dv_rules: Vec<ValidationRule> = Vec::new();
    let mut x14_cf_parser: Option<X14CfParser> = None;
    let mut x14_cf_exts: HashMap<String, X14DataBarExt> = HashMap::new();
    let mut x14_cf_standalone: Vec<ConditionalFormatRule> = Vec::new();
    let mut x14_spark_parser: Option<X14SparklineParser> = None;
    let mut parsed_sparkline_groups: Vec<SparklineGroup> = Vec::new();
    let mut ext_depth = 0usize;

    for_each_xml_event(bytes, name, |ev| {
        if let Some(scp) = scenario_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    scp.handle_start(e)?;
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    scp.handle_start(e)?;
                    scp.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "scenarios" {
                        if let Some(finished) = scenario_parser.take() {
                            ws.set_scenarios(finished.scenarios);
                            ws.set_current_scenario(finished.current);
                            ws.set_show_scenario(finished.show);
                        }
                    } else {
                        scp.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                _ => return Ok(()),
            }
        }
        if let Some(dvp) = dv_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    dvp.handle_start(e)?;
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    dvp.handle_start(e)?;
                    dvp.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "dataValidations" {
                        if let Some(finished) = dv_parser.take() {
                            parsed_dv_rules.extend(finished.rules);
                        }
                    } else {
                        dvp.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                other => {
                    dvp.handle_text(other)?;
                    return Ok(());
                }
            }
        }
        if let Some(cfp) = cf_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    cfp.handle_start(e, theme, indexed, dxf_id_map);
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    cfp.handle_start(e, theme, indexed, dxf_id_map);
                    cfp.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "conditionalFormatting" {
                        if let Some(finished) = cf_parser.take() {
                            parsed_cf_rules.extend(finished.out_rules);
                        }
                    } else {
                        cfp.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                other => {
                    cfp.handle_text(other)?;
                    return Ok(());
                }
            }
        }
        if let Some(x14p) = x14_cf_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    x14p.handle_start(e, theme, indexed);
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    x14p.handle_start(e, theme, indexed);
                    x14p.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "conditionalFormattings" {
                        if let Some(finished) = x14_cf_parser.take() {
                            x14_cf_exts.extend(finished.exts);
                            x14_cf_standalone.extend(finished.standalone_rules);
                        }
                    } else {
                        x14p.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                other => {
                    x14p.handle_text(other)?;
                    return Ok(());
                }
            }
        }
        if let Some(sp) = x14_spark_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    sp.handle_start(e, theme, indexed);
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    sp.handle_start(e, theme, indexed);
                    sp.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "sparklineGroups" {
                        if let Some(finished) = x14_spark_parser.take() {
                            parsed_sparkline_groups.extend(finished.groups);
                        }
                    } else {
                        sp.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                other => {
                    sp.handle_text(other)?;
                    return Ok(());
                }
            }
        }
        if in_custom_sheet_views {
            match &ev {
                Event::Start(e) => {
                    let local = e.name().local_name();
                    if csv_in_header_footer {
                        csv_hf_child = match local.as_ref() {
                            "oddHeader" => Some(HfChild::OddHeader),
                            "oddFooter" => Some(HfChild::OddFooter),
                            "evenHeader" => Some(HfChild::EvenHeader),
                            "evenFooter" => Some(HfChild::EvenFooter),
                            "firstHeader" => Some(HfChild::FirstHeader),
                            "firstFooter" => Some(HfChild::FirstFooter),
                            _ => None,
                        };
                        hf_buf.clear();
                        return Ok(());
                    }
                    match local.as_ref() {
                        "customSheetView" => cur_csv = Some(parse_custom_sheet_view_attrs(e)),
                        "pane" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                apply_pane_attrs_to_custom_view(e, csv);
                            }
                        }
                        "selection" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                if let Some(ac) = get_attr(e, "activeCell")
                                    .and_then(|s| CellCoord::from_a1(s.trim()).ok())
                                {
                                    csv.spec.selection = Some((ac.row, ac.col));
                                }
                            }
                        }
                        "rowBreaks" => csv_in_row_breaks = true,
                        "colBreaks" => csv_in_col_breaks = true,
                        "brk" if csv_in_row_breaks || csv_in_col_breaks => {
                            if let Some(csv) = cur_csv.as_mut() {
                                apply_page_break_attrs_to_sets(
                                    e,
                                    csv_in_row_breaks,
                                    &mut csv.spec.manual_row_breaks,
                                    &mut csv.spec.manual_col_breaks,
                                );
                            }
                        }
                        "pageMargins" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                let ps = csv
                                    .spec
                                    .page_setup
                                    .get_or_insert_with(PageSetupSpec::default);
                                apply_page_margins_attrs(e, ps);
                            }
                        }
                        "pageSetup" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                let ps = csv
                                    .spec
                                    .page_setup
                                    .get_or_insert_with(PageSetupSpec::default);
                                apply_page_setup_attrs(e, ps);
                            }
                        }
                        "headerFooter" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                let ps = csv
                                    .spec
                                    .page_setup
                                    .get_or_insert_with(PageSetupSpec::default);
                                apply_header_footer_attrs(e, ps);
                                csv_in_header_footer = true;
                                csv_hf_child = None;
                                hf_buf.clear();
                            }
                        }
                        _ => {}
                    }
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    if csv_in_header_footer {
                        if let Some(ps) = cur_csv.as_mut().and_then(|c| c.spec.page_setup.as_mut())
                        {
                            match local.as_ref() {
                                "oddHeader" => ps.header_footer.odd_header.clear(),
                                "oddFooter" => ps.header_footer.odd_footer.clear(),
                                "evenHeader" => ps.header_footer.even_header.clear(),
                                "evenFooter" => ps.header_footer.even_footer.clear(),
                                "firstHeader" => ps.header_footer.first_header.clear(),
                                "firstFooter" => ps.header_footer.first_footer.clear(),
                                _ => {}
                            }
                        }
                        return Ok(());
                    }
                    match local.as_ref() {
                        "customSheetView" => {
                            custom_sheet_views.push(parse_custom_sheet_view_attrs(e))
                        }
                        "pane" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                apply_pane_attrs_to_custom_view(e, csv);
                            }
                        }
                        "selection" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                if let Some(ac) = get_attr(e, "activeCell")
                                    .and_then(|s| CellCoord::from_a1(s.trim()).ok())
                                {
                                    csv.spec.selection = Some((ac.row, ac.col));
                                }
                            }
                        }
                        "brk" if csv_in_row_breaks || csv_in_col_breaks => {
                            if let Some(csv) = cur_csv.as_mut() {
                                apply_page_break_attrs_to_sets(
                                    e,
                                    csv_in_row_breaks,
                                    &mut csv.spec.manual_row_breaks,
                                    &mut csv.spec.manual_col_breaks,
                                );
                            }
                        }
                        "pageMargins" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                let ps = csv
                                    .spec
                                    .page_setup
                                    .get_or_insert_with(PageSetupSpec::default);
                                apply_page_margins_attrs(e, ps);
                            }
                        }
                        "pageSetup" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                let ps = csv
                                    .spec
                                    .page_setup
                                    .get_or_insert_with(PageSetupSpec::default);
                                apply_page_setup_attrs(e, ps);
                            }
                        }
                        "headerFooter" => {
                            if let Some(csv) = cur_csv.as_mut() {
                                let ps = csv
                                    .spec
                                    .page_setup
                                    .get_or_insert_with(PageSetupSpec::default);
                                apply_header_footer_attrs(e, ps);
                            }
                        }
                        _ => {}
                    }
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if csv_in_header_footer {
                        match local.as_ref() {
                            "headerFooter" => {
                                csv_in_header_footer = false;
                                csv_hf_child = None;
                                hf_buf.clear();
                            }
                            "oddHeader" | "oddFooter" | "evenHeader" | "evenFooter"
                            | "firstHeader" | "firstFooter" => {
                                let text = unescape_ooxml_text(&hf_buf);
                                if let Some(ps) =
                                    cur_csv.as_mut().and_then(|c| c.spec.page_setup.as_mut())
                                {
                                    match csv_hf_child.take() {
                                        Some(HfChild::OddHeader) => {
                                            ps.header_footer.odd_header = text
                                        }
                                        Some(HfChild::OddFooter) => {
                                            ps.header_footer.odd_footer = text
                                        }
                                        Some(HfChild::EvenHeader) => {
                                            ps.header_footer.even_header = text
                                        }
                                        Some(HfChild::EvenFooter) => {
                                            ps.header_footer.even_footer = text
                                        }
                                        Some(HfChild::FirstHeader) => {
                                            ps.header_footer.first_header = text
                                        }
                                        Some(HfChild::FirstFooter) => {
                                            ps.header_footer.first_footer = text
                                        }
                                        None => {}
                                    }
                                }
                                hf_buf.clear();
                            }
                            _ => {}
                        }
                        return Ok(());
                    }
                    match local.as_ref() {
                        "rowBreaks" => csv_in_row_breaks = false,
                        "colBreaks" => csv_in_col_breaks = false,
                        "customSheetView" => {
                            if let Some(finished) = cur_csv.take() {
                                custom_sheet_views.push(finished);
                            }
                        }
                        "customSheetViews" => {
                            if let Some(finished) = cur_csv.take() {
                                custom_sheet_views.push(finished);
                            }
                            in_custom_sheet_views = false;
                            csv_in_row_breaks = false;
                            csv_in_col_breaks = false;
                            csv_in_header_footer = false;
                            csv_hf_child = None;
                            hf_buf.clear();
                        }
                        _ => {}
                    }
                    return Ok(());
                }
                other if csv_in_header_footer && csv_hf_child.is_some() => {
                    push_xml_text_or_ref(&mut hf_buf, other)?;
                    return Ok(());
                }
                _ => return Ok(()),
            }
        }
        if let Some(afp) = af_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    afp.handle_start(e, dxf_colors)?;
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    afp.handle_start(e, dxf_colors)?;
                    afp.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "autoFilter" {
                        if let Some(finished) = af_parser.take() {
                            ws.set_auto_filter(Some(finished.state));
                        }
                    } else {
                        afp.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                _ => return Ok(()),
            }
        }
        if let Some(sp) = sheet_sort_parser.as_mut() {
            match &ev {
                Event::Start(e) | Event::Empty(e) => {
                    if e.name().local_name().as_ref() == "sortCondition" {
                        sp.handle_sort_condition(e, dxf_colors)?;
                    }
                    return Ok(());
                }
                Event::End(e) => {
                    if e.name().local_name().as_ref() == "sortState" {
                        if let Some(finished) = sheet_sort_parser.take() {
                            ws.set_sort_state(finished.finish());
                        }
                    }
                    return Ok(());
                }
                _ => return Ok(()),
            }
        }

        match ev {
            Event::Start(e) => {
                let local = e.name().local_name();
                if in_header_footer {
                    hf_child = match local.as_ref() {
                        "oddHeader" => Some(HfChild::OddHeader),
                        "oddFooter" => Some(HfChild::OddFooter),
                        "evenHeader" => Some(HfChild::EvenHeader),
                        "evenFooter" => Some(HfChild::EvenFooter),
                        "firstHeader" => Some(HfChild::FirstHeader),
                        "firstFooter" => Some(HfChild::FirstFooter),
                        _ => None,
                    };
                    hf_buf.clear();
                    return Ok(());
                }
                if let Some(run) = cur_cell.as_mut().and_then(PendingCell::run_with_props) {
                    apply_run_property(run, local.as_ref(), &e, theme, indexed);
                    return Ok(());
                }
                match local.as_ref() {
                    "r" if cell_child == CellChildState::InlineStr && rph_depth == 0 => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.is_runs.push(RichTextRun::default());
                        }
                    }
                    "rPr" if cell_child == CellChildState::InlineStr && rph_depth == 0 => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.in_run_props = true;
                        }
                    }
                    "sheetPr" => {
                        in_sheet_pr = true;
                        if let Some(cn) = get_attr(&e, "codeName") {
                            ws.set_code_name(Some(cn));
                        }
                        if let Some(v) = get_attr_bool(&e, "enableFormatConditionsCalculation") {
                            ws.set_enable_format_conditions_calc(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "transitionEvaluation") {
                            ws.set_transition_evaluation(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "transitionEntry") {
                            ws.set_transition_entry(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "published") {
                            ws.set_published(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "syncHorizontal") {
                            ws.set_sync_horizontal(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "syncVertical") {
                            ws.set_sync_vertical(v);
                        }
                        if let Some(sr) = get_attr(&e, "syncRef") {
                            ws.set_sync_ref(Some(sr));
                        }
                        if let Some(fm) = get_attr_bool(&e, "filterMode") {
                            ws.set_filter_mode(fm);
                        }
                    }
                    "tabColor" if in_sheet_pr => {
                        if let Some(spec) = parse_color_element(&e) {
                            let _ = ws.set_tab_color_rgb(spec.resolve(theme, indexed));
                        }
                    }
                    "outlinePr" if in_sheet_pr => {
                        if let Some(aps) = get_attr_bool(&e, "applyStyles") {
                            ws.set_outline_apply_styles(aps);
                        }
                        if let Some(sb) = get_attr_bool(&e, "summaryBelow") {
                            ws.set_outline_summary_below(sb);
                        }
                        if let Some(sr) = get_attr_bool(&e, "summaryRight") {
                            ws.set_outline_summary_right(sr);
                        }
                        if let Some(sos) = get_attr_bool(&e, "showOutlineSymbols") {
                            ws.set_show_outline_symbols(sos);
                        }
                    }
                    "pageSetUpPr" if in_sheet_pr => {
                        if let Some(apb) = get_attr_bool(&e, "autoPageBreaks") {
                            ws.set_auto_page_breaks(apb);
                        }
                        if let Some(ftp) = get_attr_bool(&e, "fitToPage") {
                            page_setup.fit_to_page = ftp;
                        }
                    }
                    "sheetView" => {
                        if get_attr_u32(&e, "workbookViewId").unwrap_or(0) == 0 {
                            in_primary_sheet_view = true;
                            if let Some(gl) = get_attr_bool(&e, "showGridLines") {
                                show_grid_lines = Some(gl);
                                ws.set_show_gridlines(gl);
                            }
                            if get_attr_bool(&e, "defaultGridColor") == Some(false) {
                                if let Some(cid) = get_attr_u32(&e, "colorId") {
                                    ws.set_gridline_color_id(Some(cid.min(64) as u8));
                                }
                            }
                            if let Some(sws) = get_attr_bool(&e, "showWhiteSpace") {
                                ws.set_show_white_space(sws);
                            }
                            if let Some(sr) = get_attr_bool(&e, "showRuler") {
                                ws.set_show_ruler(sr);
                            }
                            if let Some(wp) = get_attr_bool(&e, "windowProtection") {
                                ws.set_window_protection(wp);
                            }
                            if let Some(tl) = get_attr(&e, "topLeftCell") {
                                ws.set_top_left_cell(Some(tl));
                            }
                            if let Some(sh) = get_attr_bool(&e, "showRowColHeaders") {
                                ws.set_show_headings(sh);
                            }
                            if let Some(sos) = get_attr_bool(&e, "showOutlineSymbols") {
                                ws.set_show_outline_symbols(sos);
                            }
                            if let Some(sf) = get_attr_bool(&e, "showFormulas") {
                                ws.set_show_formulas(sf);
                            }
                            if let Some(sz) = get_attr_bool(&e, "showZeros") {
                                ws.set_show_zeros(sz);
                            }
                            if let Some(rtl) = get_attr_bool(&e, "rightToLeft") {
                                ws.set_right_to_left(rtl);
                            }
                            if let Some(v) =
                                get_attr(&e, "view").and_then(|s| WindowViewMode::parse_ooxml(&s))
                            {
                                ws.set_window_view(v);
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScale") {
                                ws.set_zoom_scale(Some(z.min(400) as u16));
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScaleNormal") {
                                ws.set_zoom_scale_normal(Some(z.min(400) as u16));
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScalePageLayoutView") {
                                ws.set_zoom_scale_page_layout(Some(z.min(400) as u16));
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScaleSheetLayoutView") {
                                ws.set_zoom_scale_page_break(Some(z.min(400) as u16));
                            }
                        }
                    }
                    "pane" => {
                        if let Some(sp) = apply_pane_attrs(&e, &mut ws) {
                            pending_split_pane = Some(sp);
                        }
                    }
                    "selection" if in_primary_sheet_view => {
                        if let Some(ac) = get_attr(&e, "activeCell") {
                            ws.set_active_cell(Some(ac));
                        }
                        if let Some(sq) = get_attr(&e, "sqref") {
                            ws.set_selection_sqref(Some(sq));
                        }
                    }
                    "sheetFormatPr" => {
                        if let Some(h) = get_attr_f64(&e, "defaultRowHeight") {
                            default_row_height_pt = Some(h);
                            if get_attr_bool(&e, "customHeight").unwrap_or(false) {
                                let _ = ws.set_row_heights_range(
                                    0,
                                    MAX_ROWS - 1,
                                    Some(row_height_pt_to_px(h)),
                                );
                            }
                        }
                        if get_attr_bool(&e, "zeroHeight").unwrap_or(false) {
                            let _ = ws.set_rows_hidden_range(0, MAX_ROWS - 1, true);
                        }
                        if let Some(w) = get_attr_f64(&e, "defaultColWidth") {
                            default_col_width_chars = Some(w);
                        }
                        if let Some(bcw) =
                            get_attr_u32(&e, "baseColWidth").filter(|&v| v > 0 && v <= 255)
                        {
                            ws.set_base_col_width(Some(bcw as u8));
                        }
                        if let Some(tt) = get_attr_bool(&e, "thickTop") {
                            ws.set_sheet_format_thick_top(tt);
                        }
                        if let Some(tb) = get_attr_bool(&e, "thickBottom") {
                            ws.set_sheet_format_thick_bottom(tb);
                        }
                    }
                    "col" => {
                        if let Some(raw_col) =
                            parse_col_attr(&e, xf_style_ids, default_col_width_chars, digit_px)
                        {
                            pending_cols.push(raw_col);
                        }
                    }
                    "sheetData" => {
                        if !cols_finalized {
                            finalize_cols(&pending_cols, normal_sid, &mut ws);
                            cols_finalized = true;
                        }
                        in_sheet_data = true;
                    }
                    "row" if in_sheet_data => {
                        let r1 = get_attr_u32(&e, "r").unwrap_or(current_row_1based + 1);
                        current_row_1based = r1;
                        prev_col_next = 0;
                        apply_row_attrs(&e, r1, xf_style_ids, &mut ws)?;
                    }
                    "c" if in_sheet_data => {
                        let coord = match get_attr(&e, "r") {
                            Some(a1) => CellCoord::from_a1(a1.trim())?,
                            None => {
                                let row0 = current_row_1based.saturating_sub(1);
                                CellCoord::new(row0, prev_col_next)?
                            }
                        };
                        prev_col_next = coord.col.saturating_add(1);
                        cur_cell = Some(PendingCell {
                            coord: Some(coord),
                            raw_s: get_attr_u32(&e, "s"),
                            has_cell_meta: get_attr_u32(&e, "cm").is_some_and(|cm| cm > 0),
                            cell_type: get_attr(&e, "t").unwrap_or_else(|| "n".to_string()),
                            ..PendingCell::default()
                        });
                        cell_child = CellChildState::None;
                        rph_depth = 0;
                    }
                    "f" if cur_cell.is_some() => {
                        if let Some(cell) = cur_cell.as_mut() {
                            apply_f_tag_attrs(cell, &e);
                        }
                        cell_child = CellChildState::Formula;
                    }
                    "v" if cur_cell.is_some() => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.has_v_tag = true;
                        }
                        cell_child = CellChildState::Value;
                    }
                    "is" if cur_cell.is_some() => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.has_is_tag = true;
                        }
                        cell_child = CellChildState::InlineStr;
                        rph_depth = 0;
                    }
                    "rPh"
                        if matches!(
                            cell_child,
                            CellChildState::InlineStr | CellChildState::InlineStrText
                        ) =>
                    {
                        rph_depth += 1;
                    }
                    "t" if cell_child == CellChildState::InlineStr && rph_depth == 0 => {
                        cell_child = CellChildState::InlineStrText;
                    }
                    "mergeCell" => {
                        if let Some(r) = get_attr(&e, "ref") {
                            if let Some(pair) = parse_merge_range(&r)? {
                                merged_ranges.push(pair);
                            }
                        }
                    }
                    "extLst" => {
                        ext_depth += 1;
                    }
                    "conditionalFormattings" if ext_depth > 0 => {
                        x14_cf_parser = Some(X14CfParser::default());
                    }
                    "sparklineGroups" if ext_depth > 0 => {
                        x14_spark_parser = Some(X14SparklineParser::default());
                    }
                    "conditionalFormatting" if ext_depth == 0 => {
                        cf_parser = ConditionalFormattingParser::from_start(&e);
                    }
                    "dataValidations" if ext_depth == 0 => {
                        dv_parser = Some(DataValidationsParser::default());
                    }
                    "dataValidations" if ext_depth > 0 => {
                        dv_parser = Some(DataValidationsParser::new_x14());
                    }
                    "autoFilter" => {
                        af_parser = AutoFilterParser::from_start(&e)?;
                    }
                    "sheetCalcPr" => {
                        if let Some(v) = get_attr_bool(&e, "fullCalcOnLoad") {
                            ws.set_sheet_calc_full_on_load(v);
                        }
                    }
                    "phoneticPr" => {
                        if let Some(t) = get_attr(&e, "type") {
                            ws.set_phonetic_type(Some(t));
                        }
                        if let Some(a) = get_attr(&e, "alignment") {
                            ws.set_phonetic_alignment(Some(a));
                        }
                    }
                    "cellWatch" => {
                        if let Some(r) = get_attr(&e, "r") {
                            ws.push_cell_watch(r);
                        }
                    }
                    "sheetProtection" => {
                        let sp = parse_sheet_protection_attrs(&e);
                        ws.set_sheet_protection(sp.is_active().then_some(sp));
                    }
                    "protectedRanges" => in_protected_ranges = true,
                    "scenarios" => scenario_parser = Some(ScenariosParser::from_start(&e)),
                    "protectedRange" if in_protected_ranges => {
                        parsed_protected_ranges.push(parse_protected_range_attrs(&e)?);
                    }
                    "sortState" => {
                        sheet_sort_parser = SortStateParser::from_start(&e, None, None)?;
                    }
                    "dataConsolidate" => {
                        cur_data_consolidate = Some(crate::grid::DataConsolidateSpec {
                            function: get_attr(&e, "function")
                                .filter(|s| !s.is_empty())
                                .unwrap_or_else(|| "sum".to_string()),
                            start_labels: get_attr_bool(&e, "startLabels").unwrap_or(false),
                            left_labels: get_attr_bool(&e, "leftLabels").unwrap_or(false),
                            top_labels: get_attr_bool(&e, "topLabels").unwrap_or(false),
                            link: get_attr_bool(&e, "link").unwrap_or(false),
                            refs: Vec::new(),
                        });
                    }
                    "dataRef" if cur_data_consolidate.is_some() => {
                        if let Some(dc) = cur_data_consolidate.as_mut() {
                            dc.refs.push(crate::grid::DataConsolidateRef {
                                ref_range: get_attr(&e, "ref").unwrap_or_default(),
                                name: get_attr(&e, "name").filter(|s| !s.is_empty()),
                                sheet: get_attr(&e, "sheet").filter(|s| !s.is_empty()),
                                rid: get_attr(&e, "id").filter(|s| !s.is_empty()),
                            });
                        }
                    }
                    "customPr" => {
                        if let (Some(cp_name), Some(rid)) =
                            (get_attr(&e, "name"), get_attr(&e, "id"))
                        {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                custom_prop_targets.push((cp_name, normalize_zip_path(&r.target)));
                            }
                        }
                    }
                    "customSheetViews" => {
                        in_custom_sheet_views = true;
                        cur_csv = None;
                        csv_in_row_breaks = false;
                        csv_in_col_breaks = false;
                        csv_in_header_footer = false;
                        csv_hf_child = None;
                    }
                    "hyperlink" => apply_hyperlink_attrs(&e, &rel_map, &mut ws)?,
                    "printOptions" => apply_print_options_attrs(&e, &mut page_setup),
                    "pageMargins" => apply_page_margins_attrs(&e, &mut page_setup),
                    "pageSetup" => apply_page_setup_attrs(&e, &mut page_setup),
                    "headerFooter" => {
                        apply_header_footer_attrs(&e, &mut page_setup);
                        in_header_footer = true;
                        hf_child = None;
                        hf_buf.clear();
                    }
                    "rowBreaks" => in_row_breaks = true,
                    "colBreaks" => in_col_breaks = true,
                    "brk" if in_row_breaks || in_col_breaks => {
                        apply_page_break_attrs(&e, in_row_breaks, &mut ws);
                    }
                    "ignoredError" => {
                        if let Some(sqref) = get_attr(&e, "sqref") {
                            ws.push_ignored_error(crate::grid::IgnoredErrorEntry {
                                sqref,
                                eval_error: get_attr_bool(&e, "evalError").unwrap_or(false),
                                two_digit_text_year: get_attr_bool(&e, "twoDigitTextYear")
                                    .unwrap_or(false),
                                number_stored_as_text: get_attr_bool(&e, "numberStoredAsText")
                                    .unwrap_or(false),
                                formula: get_attr_bool(&e, "formula").unwrap_or(false),
                                formula_range: get_attr_bool(&e, "formulaRange").unwrap_or(false),
                                unlocked_formula: get_attr_bool(&e, "unlockedFormula")
                                    .unwrap_or(false),
                                empty_cell_reference: get_attr_bool(&e, "emptyCellReference")
                                    .unwrap_or(false),
                                list_data_validation: get_attr_bool(&e, "listDataValidation")
                                    .unwrap_or(false),
                                calculated_column: get_attr_bool(&e, "calculatedColumn")
                                    .unwrap_or(false),
                            });
                        }
                    }
                    "drawing" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                drawing_targets.push(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "legacyDrawing" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                legacy_drawing_targets.push(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "legacyDrawingHF" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                legacy_drawing_hf_target = Some(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "webPublishItem" => {
                        if let (Some(id), Some(div_id), Some(source_type), Some(dest_file)) = (
                            get_attr_u32(&e, "id"),
                            get_attr(&e, "divId"),
                            get_attr(&e, "sourceType"),
                            get_attr(&e, "destinationFile"),
                        ) {
                            let mut items = ws.web_publish_items().to_vec();
                            items.push(crate::grid::WebPublishItemSpec {
                                id,
                                div_id,
                                source_type,
                                source_ref: get_attr(&e, "sourceRef").filter(|s| !s.is_empty()),
                                source_object: get_attr(&e, "sourceObject")
                                    .filter(|s| !s.is_empty()),
                                destination_file: dest_file,
                                title: get_attr(&e, "title").filter(|s| !s.is_empty()),
                                auto_republish: get_attr_bool(&e, "autoRepublish").unwrap_or(false),
                            });
                            ws.set_web_publish_items(items);
                        }
                    }
                    "tablePart" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                table_targets.push(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "picture" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                background_image_target = Some(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let local = e.name().local_name();
                if in_header_footer {
                    match local.as_ref() {
                        "oddHeader" => page_setup.header_footer.odd_header.clear(),
                        "oddFooter" => page_setup.header_footer.odd_footer.clear(),
                        "evenHeader" => page_setup.header_footer.even_header.clear(),
                        "evenFooter" => page_setup.header_footer.even_footer.clear(),
                        "firstHeader" => page_setup.header_footer.first_header.clear(),
                        "firstFooter" => page_setup.header_footer.first_footer.clear(),
                        _ => {}
                    }
                    return Ok(());
                }
                if let Some(run) = cur_cell.as_mut().and_then(PendingCell::run_with_props) {
                    apply_run_property(run, local.as_ref(), &e, theme, indexed);
                    return Ok(());
                }
                match local.as_ref() {
                    "sheetPr" => {
                        if let Some(cn) = get_attr(&e, "codeName") {
                            ws.set_code_name(Some(cn));
                        }
                        if let Some(v) = get_attr_bool(&e, "enableFormatConditionsCalculation") {
                            ws.set_enable_format_conditions_calc(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "transitionEvaluation") {
                            ws.set_transition_evaluation(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "transitionEntry") {
                            ws.set_transition_entry(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "published") {
                            ws.set_published(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "syncHorizontal") {
                            ws.set_sync_horizontal(v);
                        }
                        if let Some(v) = get_attr_bool(&e, "syncVertical") {
                            ws.set_sync_vertical(v);
                        }
                        if let Some(sr) = get_attr(&e, "syncRef") {
                            ws.set_sync_ref(Some(sr));
                        }
                        if let Some(fm) = get_attr_bool(&e, "filterMode") {
                            ws.set_filter_mode(fm);
                        }
                    }
                    "tabColor" if in_sheet_pr => {
                        if let Some(spec) = parse_color_element(&e) {
                            let _ = ws.set_tab_color_rgb(spec.resolve(theme, indexed));
                        }
                    }
                    "outlinePr" if in_sheet_pr => {
                        if let Some(aps) = get_attr_bool(&e, "applyStyles") {
                            ws.set_outline_apply_styles(aps);
                        }
                        if let Some(sb) = get_attr_bool(&e, "summaryBelow") {
                            ws.set_outline_summary_below(sb);
                        }
                        if let Some(sr) = get_attr_bool(&e, "summaryRight") {
                            ws.set_outline_summary_right(sr);
                        }
                        if let Some(sos) = get_attr_bool(&e, "showOutlineSymbols") {
                            ws.set_show_outline_symbols(sos);
                        }
                    }
                    "pageSetUpPr" if in_sheet_pr => {
                        if let Some(apb) = get_attr_bool(&e, "autoPageBreaks") {
                            ws.set_auto_page_breaks(apb);
                        }
                        if let Some(ftp) = get_attr_bool(&e, "fitToPage") {
                            page_setup.fit_to_page = ftp;
                        }
                    }
                    "sheetView" => {
                        if get_attr_u32(&e, "workbookViewId").unwrap_or(0) == 0 {
                            if let Some(gl) = get_attr_bool(&e, "showGridLines") {
                                show_grid_lines = Some(gl);
                                ws.set_show_gridlines(gl);
                            }
                            if get_attr_bool(&e, "defaultGridColor") == Some(false) {
                                if let Some(cid) = get_attr_u32(&e, "colorId") {
                                    ws.set_gridline_color_id(Some(cid.min(64) as u8));
                                }
                            }
                            if let Some(sws) = get_attr_bool(&e, "showWhiteSpace") {
                                ws.set_show_white_space(sws);
                            }
                            if let Some(sr) = get_attr_bool(&e, "showRuler") {
                                ws.set_show_ruler(sr);
                            }
                            if let Some(wp) = get_attr_bool(&e, "windowProtection") {
                                ws.set_window_protection(wp);
                            }
                            if let Some(tl) = get_attr(&e, "topLeftCell") {
                                ws.set_top_left_cell(Some(tl));
                            }
                            if let Some(sh) = get_attr_bool(&e, "showRowColHeaders") {
                                ws.set_show_headings(sh);
                            }
                            if let Some(sos) = get_attr_bool(&e, "showOutlineSymbols") {
                                ws.set_show_outline_symbols(sos);
                            }
                            if let Some(sf) = get_attr_bool(&e, "showFormulas") {
                                ws.set_show_formulas(sf);
                            }
                            if let Some(sz) = get_attr_bool(&e, "showZeros") {
                                ws.set_show_zeros(sz);
                            }
                            if let Some(rtl) = get_attr_bool(&e, "rightToLeft") {
                                ws.set_right_to_left(rtl);
                            }
                            if let Some(v) =
                                get_attr(&e, "view").and_then(|s| WindowViewMode::parse_ooxml(&s))
                            {
                                ws.set_window_view(v);
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScale") {
                                ws.set_zoom_scale(Some(z.min(400) as u16));
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScaleNormal") {
                                ws.set_zoom_scale_normal(Some(z.min(400) as u16));
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScalePageLayoutView") {
                                ws.set_zoom_scale_page_layout(Some(z.min(400) as u16));
                            }
                            if let Some(z) = get_attr_u32(&e, "zoomScaleSheetLayoutView") {
                                ws.set_zoom_scale_page_break(Some(z.min(400) as u16));
                            }
                        }
                    }
                    "pane" => {
                        if let Some(sp) = apply_pane_attrs(&e, &mut ws) {
                            pending_split_pane = Some(sp);
                        }
                    }
                    "selection" if in_primary_sheet_view => {
                        if let Some(ac) = get_attr(&e, "activeCell") {
                            ws.set_active_cell(Some(ac));
                        }
                        if let Some(sq) = get_attr(&e, "sqref") {
                            ws.set_selection_sqref(Some(sq));
                        }
                    }
                    "sheetFormatPr" => {
                        if let Some(h) = get_attr_f64(&e, "defaultRowHeight") {
                            default_row_height_pt = Some(h);
                            if get_attr_bool(&e, "customHeight").unwrap_or(false) {
                                let _ = ws.set_row_heights_range(
                                    0,
                                    MAX_ROWS - 1,
                                    Some(row_height_pt_to_px(h)),
                                );
                            }
                        }
                        if get_attr_bool(&e, "zeroHeight").unwrap_or(false) {
                            let _ = ws.set_rows_hidden_range(0, MAX_ROWS - 1, true);
                        }
                        if let Some(w) = get_attr_f64(&e, "defaultColWidth") {
                            default_col_width_chars = Some(w);
                        }
                        if let Some(bcw) =
                            get_attr_u32(&e, "baseColWidth").filter(|&v| v > 0 && v <= 255)
                        {
                            ws.set_base_col_width(Some(bcw as u8));
                        }
                        if let Some(tt) = get_attr_bool(&e, "thickTop") {
                            ws.set_sheet_format_thick_top(tt);
                        }
                        if let Some(tb) = get_attr_bool(&e, "thickBottom") {
                            ws.set_sheet_format_thick_bottom(tb);
                        }
                    }
                    "col" => {
                        if let Some(raw_col) =
                            parse_col_attr(&e, xf_style_ids, default_col_width_chars, digit_px)
                        {
                            pending_cols.push(raw_col);
                        }
                    }
                    "sheetData" => {
                        if !cols_finalized {
                            finalize_cols(&pending_cols, normal_sid, &mut ws);
                            cols_finalized = true;
                        }
                    }
                    "row" if in_sheet_data => {
                        let r1 = get_attr_u32(&e, "r").unwrap_or(current_row_1based + 1);
                        current_row_1based = r1;
                        prev_col_next = 0;
                        apply_row_attrs(&e, r1, xf_style_ids, &mut ws)?;
                    }
                    "c" if in_sheet_data => {
                        let coord = match get_attr(&e, "r") {
                            Some(a1) => CellCoord::from_a1(a1.trim())?,
                            None => {
                                let row0 = current_row_1based.saturating_sub(1);
                                CellCoord::new(row0, prev_col_next)?
                            }
                        };
                        prev_col_next = coord.col.saturating_add(1);
                        let cell = PendingCell {
                            coord: Some(coord),
                            raw_s: get_attr_u32(&e, "s"),
                            has_cell_meta: get_attr_u32(&e, "cm").is_some_and(|cm| cm > 0),
                            cell_type: get_attr(&e, "t").unwrap_or_else(|| "n".to_string()),
                            ..PendingCell::default()
                        };
                        finalize_cell(
                            cell,
                            &mut ws,
                            sst_ids,
                            xf_style_ids,
                            normal_sid,
                            date_1904,
                            &mut shared_masters,
                            &mut pending_shared,
                            &mut cached_formulas,
                            &mut dirty_formulas,
                        )?;
                    }
                    "f" if cur_cell.is_some() => {
                        if let Some(cell) = cur_cell.as_mut() {
                            apply_f_tag_attrs(cell, &e);
                        }
                    }
                    "v" if cur_cell.is_some() => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.has_v_tag = true;
                        }
                    }
                    "mergeCell" => {
                        if let Some(r) = get_attr(&e, "ref") {
                            if let Some(pair) = parse_merge_range(&r)? {
                                merged_ranges.push(pair);
                            }
                        }
                    }
                    // Self-closing <extLst/>, <conditionalFormattings/>, and <conditionalFormatting/> have no body or End event.
                    "autoFilter" => {
                        if let Some(p) = AutoFilterParser::from_start(&e)? {
                            ws.set_auto_filter(Some(p.state));
                        }
                    }
                    "sheetCalcPr" => {
                        if let Some(v) = get_attr_bool(&e, "fullCalcOnLoad") {
                            ws.set_sheet_calc_full_on_load(v);
                        }
                    }
                    "phoneticPr" => {
                        if let Some(t) = get_attr(&e, "type") {
                            ws.set_phonetic_type(Some(t));
                        }
                        if let Some(a) = get_attr(&e, "alignment") {
                            ws.set_phonetic_alignment(Some(a));
                        }
                    }
                    "cellWatch" => {
                        if let Some(r) = get_attr(&e, "r") {
                            ws.push_cell_watch(r);
                        }
                    }
                    "sheetProtection" => {
                        let sp = parse_sheet_protection_attrs(&e);
                        ws.set_sheet_protection(sp.is_active().then_some(sp));
                    }
                    "protectedRange" if in_protected_ranges => {
                        parsed_protected_ranges.push(parse_protected_range_attrs(&e)?);
                    }
                    "sortState" => {
                        if let Some(sp) = SortStateParser::from_start(&e, None, None)? {
                            ws.set_sort_state(sp.finish());
                        }
                    }
                    "dataConsolidate" => {
                        ws.set_data_consolidate(Some(crate::grid::DataConsolidateSpec {
                            function: get_attr(&e, "function")
                                .filter(|s| !s.is_empty())
                                .unwrap_or_else(|| "sum".to_string()),
                            start_labels: get_attr_bool(&e, "startLabels").unwrap_or(false),
                            left_labels: get_attr_bool(&e, "leftLabels").unwrap_or(false),
                            top_labels: get_attr_bool(&e, "topLabels").unwrap_or(false),
                            link: get_attr_bool(&e, "link").unwrap_or(false),
                            refs: Vec::new(),
                        }));
                    }
                    "dataRef" if cur_data_consolidate.is_some() => {
                        if let Some(dc) = cur_data_consolidate.as_mut() {
                            dc.refs.push(crate::grid::DataConsolidateRef {
                                ref_range: get_attr(&e, "ref").unwrap_or_default(),
                                name: get_attr(&e, "name").filter(|s| !s.is_empty()),
                                sheet: get_attr(&e, "sheet").filter(|s| !s.is_empty()),
                                rid: get_attr(&e, "id").filter(|s| !s.is_empty()),
                            });
                        }
                    }
                    "customPr" => {
                        if let (Some(cp_name), Some(rid)) =
                            (get_attr(&e, "name"), get_attr(&e, "id"))
                        {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                custom_prop_targets.push((cp_name, normalize_zip_path(&r.target)));
                            }
                        }
                    }
                    "hyperlink" => apply_hyperlink_attrs(&e, &rel_map, &mut ws)?,
                    "printOptions" => apply_print_options_attrs(&e, &mut page_setup),
                    "pageMargins" => apply_page_margins_attrs(&e, &mut page_setup),
                    "pageSetup" => apply_page_setup_attrs(&e, &mut page_setup),
                    "headerFooter" => apply_header_footer_attrs(&e, &mut page_setup),
                    "brk" if in_row_breaks || in_col_breaks => {
                        apply_page_break_attrs(&e, in_row_breaks, &mut ws);
                    }
                    "ignoredError" => {
                        if let Some(sqref) = get_attr(&e, "sqref") {
                            ws.push_ignored_error(crate::grid::IgnoredErrorEntry {
                                sqref,
                                eval_error: get_attr_bool(&e, "evalError").unwrap_or(false),
                                two_digit_text_year: get_attr_bool(&e, "twoDigitTextYear")
                                    .unwrap_or(false),
                                number_stored_as_text: get_attr_bool(&e, "numberStoredAsText")
                                    .unwrap_or(false),
                                formula: get_attr_bool(&e, "formula").unwrap_or(false),
                                formula_range: get_attr_bool(&e, "formulaRange").unwrap_or(false),
                                unlocked_formula: get_attr_bool(&e, "unlockedFormula")
                                    .unwrap_or(false),
                                empty_cell_reference: get_attr_bool(&e, "emptyCellReference")
                                    .unwrap_or(false),
                                list_data_validation: get_attr_bool(&e, "listDataValidation")
                                    .unwrap_or(false),
                                calculated_column: get_attr_bool(&e, "calculatedColumn")
                                    .unwrap_or(false),
                            });
                        }
                    }
                    "drawing" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                drawing_targets.push(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "legacyDrawing" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                legacy_drawing_targets.push(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "legacyDrawingHF" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                legacy_drawing_hf_target = Some(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "webPublishItem" => {
                        if let (Some(id), Some(div_id), Some(source_type), Some(dest_file)) = (
                            get_attr_u32(&e, "id"),
                            get_attr(&e, "divId"),
                            get_attr(&e, "sourceType"),
                            get_attr(&e, "destinationFile"),
                        ) {
                            let mut items = ws.web_publish_items().to_vec();
                            items.push(crate::grid::WebPublishItemSpec {
                                id,
                                div_id,
                                source_type,
                                source_ref: get_attr(&e, "sourceRef").filter(|s| !s.is_empty()),
                                source_object: get_attr(&e, "sourceObject")
                                    .filter(|s| !s.is_empty()),
                                destination_file: dest_file,
                                title: get_attr(&e, "title").filter(|s| !s.is_empty()),
                                auto_republish: get_attr_bool(&e, "autoRepublish").unwrap_or(false),
                            });
                            ws.set_web_publish_items(items);
                        }
                    }
                    "tablePart" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                table_targets.push(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    "picture" => {
                        if let Some(rid) = get_attr(&e, "id") {
                            if let Some(r) = rel_map.get(rid.as_str()) {
                                background_image_target = Some(normalize_zip_path(&r.target));
                            }
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                let local = e.name().local_name();
                if in_header_footer {
                    match local.as_ref() {
                        "headerFooter" => {
                            in_header_footer = false;
                            hf_child = None;
                            hf_buf.clear();
                        }
                        "oddHeader" | "oddFooter" | "evenHeader" | "evenFooter" | "firstHeader"
                        | "firstFooter" => {
                            let text = unescape_ooxml_text(&hf_buf);
                            match hf_child.take() {
                                Some(HfChild::OddHeader) => {
                                    page_setup.header_footer.odd_header = text
                                }
                                Some(HfChild::OddFooter) => {
                                    page_setup.header_footer.odd_footer = text
                                }
                                Some(HfChild::EvenHeader) => {
                                    page_setup.header_footer.even_header = text
                                }
                                Some(HfChild::EvenFooter) => {
                                    page_setup.header_footer.even_footer = text
                                }
                                Some(HfChild::FirstHeader) => {
                                    page_setup.header_footer.first_header = text
                                }
                                Some(HfChild::FirstFooter) => {
                                    page_setup.header_footer.first_footer = text
                                }
                                None => {}
                            }
                            hf_buf.clear();
                        }
                        _ => {}
                    }
                    return Ok(());
                }
                match local.as_ref() {
                    "sheetPr" => in_sheet_pr = false,
                    "dataConsolidate" => {
                        if let Some(dc) = cur_data_consolidate.take() {
                            ws.set_data_consolidate(Some(dc));
                        }
                    }
                    "sheetView" => in_primary_sheet_view = false,
                    "protectedRanges" => in_protected_ranges = false,
                    "rowBreaks" => in_row_breaks = false,
                    "colBreaks" => in_col_breaks = false,
                    "cols" => {
                        if !cols_finalized {
                            finalize_cols(&pending_cols, normal_sid, &mut ws);
                            cols_finalized = true;
                        }
                    }
                    "sheetData" => in_sheet_data = false,
                    "extLst" if ext_depth > 0 => {
                        ext_depth -= 1;
                    }
                    "t" if cell_child == CellChildState::InlineStrText => {
                        cell_child = CellChildState::InlineStr;
                    }
                    "rPr" if cell_child == CellChildState::InlineStr => {
                        if let Some(cell) = cur_cell.as_mut() {
                            cell.in_run_props = false;
                        }
                    }
                    "rPh" if rph_depth > 0 => {
                        rph_depth -= 1;
                    }
                    "f" | "v" | "is" if cur_cell.is_some() => {
                        cell_child = CellChildState::None;
                    }
                    "c" => {
                        if let Some(mut cell) = cur_cell.take() {
                            if let (false, Some(coord)) = (cell.is_runs.is_empty(), cell.coord) {
                                let mut runs = std::mem::take(&mut cell.is_runs);
                                for run in &mut runs {
                                    run.text = unescape_ooxml_text(&run.text);
                                }
                                inline_rich.push((coord, runs));
                            }
                            finalize_cell(
                                cell,
                                &mut ws,
                                sst_ids,
                                xf_style_ids,
                                normal_sid,
                                date_1904,
                                &mut shared_masters,
                                &mut pending_shared,
                                &mut cached_formulas,
                                &mut dirty_formulas,
                            )?;
                        }
                        cell_child = CellChildState::None;
                        rph_depth = 0;
                    }
                    _ => {}
                }
            }
            ref other if in_header_footer && hf_child.is_some() => {
                push_xml_text_or_ref(&mut hf_buf, other)?;
            }
            ref other if cur_cell.is_some() => match cell_child {
                CellChildState::Formula => {
                    if let Some(cell) = cur_cell.as_mut() {
                        push_xml_text_or_ref(&mut cell.f_text, other)?;
                    }
                }
                CellChildState::Value => {
                    if let Some(cell) = cur_cell.as_mut() {
                        push_xml_text_or_ref(&mut cell.v_text, other)?;
                    }
                }
                CellChildState::InlineStrText if rph_depth == 0 => {
                    if let Some(cell) = cur_cell.as_mut() {
                        push_xml_text_or_ref(&mut cell.is_text, other)?;
                        if let Some(run) = cell.is_runs.last_mut() {
                            push_xml_text_or_ref(&mut run.text, other)?;
                        }
                    }
                }
                _ => {}
            },
            _ => {}
        }
        Ok(())
    })?;

    if !cols_finalized && !pending_cols.is_empty() {
        finalize_cols(&pending_cols, normal_sid, &mut ws);
    }
    if let Some(sp) = pending_split_pane {
        resolve_pending_split_pane(&sp, &mut ws);
    }

    // Resolve any shared formula followers encountered out-of-order before their master
    for (coord, si) in pending_shared {
        if let Some((m_coord, m_formula)) = shared_masters.get(&si) {
            let expanded = shift_formula(
                m_formula,
                coord.row as i32 - m_coord.row as i32,
                coord.col as i32 - m_coord.col as i32,
            );
            if let Some(mut rec) = ws.get_record(coord).cloned() {
                let has_cached = !matches!(rec.value, StoredValue::Empty);
                rec.formula = Some(expanded.clone());
                ws.set_record(coord, Some(rec));
                if has_cached {
                    cached_formulas.push((coord, expanded));
                } else {
                    dirty_formulas.push(coord);
                }
            }
        }
    }

    if !merged_ranges.is_empty() {
        ws.set_merged_ranges(merged_ranges);
    }
    let _ = ws.set_page_setup(page_setup);

    if !parsed_cf_rules.is_empty() || !x14_cf_standalone.is_empty() {
        let mut final_rules = Vec::with_capacity(parsed_cf_rules.len() + x14_cf_standalone.len());
        for (idx, (mut rule, x14_id_opt)) in parsed_cf_rules.into_iter().enumerate() {
            rule.id = (idx + 1) as u32;
            if let (
                Some(xid),
                CfRuleKind::DataBar {
                    min_cfvo,
                    max_cfvo,
                    color_rgb,
                    negative_color_rgb,
                    gradient,
                    border_color_rgb,
                    ..
                },
            ) = (x14_id_opt.as_deref(), &mut rule.kind)
            {
                if let Some(ext) = x14_cf_exts.get(xid) {
                    if let Some(g) = ext.gradient {
                        *gradient = g;
                    }
                    if ext.border && ext.border_color_rgb.is_some() {
                        *border_color_rgb = ext.border_color_rgb;
                    }
                    if ext.negative_same {
                        *negative_color_rgb = Some(*color_rgb);
                    } else if ext.negative_color_rgb.is_some() {
                        *negative_color_rgb = ext.negative_color_rgb;
                    }
                    if let Some(c0) = ext.cfvos.first() {
                        if c0.cfvo_type == CfvoType::AutoMin || c0.val.is_some() {
                            *min_cfvo = c0.clone();
                        }
                    }
                    if let Some(c1) = ext.cfvos.get(1) {
                        if c1.cfvo_type == CfvoType::AutoMax || c1.val.is_some() {
                            *max_cfvo = c1.clone();
                        }
                    }
                }
            }
            final_rules.push(rule);
        }
        for mut xrule in x14_cf_standalone {
            xrule.id = (final_rules.len() + 1) as u32;
            final_rules.push(xrule);
        }
        ws.set_cf_rules(final_rules);
    }

    if !parsed_dv_rules.is_empty() {
        ws.set_validation_rules(parsed_dv_rules);
    }

    if !parsed_protected_ranges.is_empty() {
        ws.set_protected_ranges(parsed_protected_ranges);
    }

    if !parsed_sparkline_groups.is_empty() {
        for (i, grp) in parsed_sparkline_groups.iter_mut().enumerate() {
            grp.id = (i as u32) + 1;
        }
        ws.set_sparkline_groups(parsed_sparkline_groups);
    }

    if !ws.row_outline_levels().is_empty()
        || !ws.col_outline_levels().is_empty()
        || !ws.collapsed_outline_rows().is_empty()
        || !ws.collapsed_outline_cols().is_empty()
    {
        ws.reconcile_outline_hidden_after_load();
    }

    Ok(SheetLoadOutput {
        sheet: ws,
        cached_formulas,
        dirty_formulas,
        default_row_height_pt,
        default_col_width_chars,
        show_grid_lines,
        drawing_targets,
        legacy_drawing_targets,
        table_targets,
        custom_sheet_views,
        custom_prop_targets,
        background_image_target,
        legacy_drawing_hf_target,
        inline_rich,
    })
}

fn parse_table_xml(
    bytes: &[u8],
    dxf_colors: &[DxfColorEntry],
    ws: &mut Worksheet,
) -> Result<(), GridError> {
    let mut table_id = 1u32;
    let mut name = String::new();
    let mut display_name = String::new();
    let mut range: Option<(CellCoord, CellCoord)> = None;
    let mut header_row_count = 1u8;
    let mut totals_row_count = 0u8;
    let mut auto_filter: Option<AutoFilterState> = None;
    let mut sibling_sort_state: Option<SortSpec> = None;
    let mut af_parser: Option<AutoFilterParser> = None;
    let mut sort_parser: Option<SortStateParser> = None;

    let mut columns: Vec<TableColumn> = Vec::new();
    let mut cur_col: Option<TableColumn> = None;
    let mut in_calc_formula = false;
    let mut in_totals_formula = false;
    let mut formula_buf = String::new();

    let mut style_name = "TableStyleMedium2".to_string();
    let mut show_first_column = false;
    let mut show_last_column = false;
    let mut show_row_stripes = true;
    let mut show_column_stripes = false;

    for_each_xml_event(bytes, "table.xml", |ev| {
        if let Some(afp) = af_parser.as_mut() {
            match &ev {
                Event::Start(e) => {
                    afp.handle_start(e, dxf_colors)?;
                    return Ok(());
                }
                Event::Empty(e) => {
                    let local = e.name().local_name();
                    afp.handle_start(e, dxf_colors)?;
                    afp.handle_end(local.as_ref());
                    return Ok(());
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if local.as_ref() == "autoFilter" {
                        if let Some(finished) = af_parser.take() {
                            auto_filter = Some(finished.state);
                        }
                    } else {
                        afp.handle_end(local.as_ref());
                    }
                    return Ok(());
                }
                _ => return Ok(()),
            }
        }
        if let Some(sp) = sort_parser.as_mut() {
            match &ev {
                Event::Start(e) | Event::Empty(e) => {
                    if e.name().local_name().as_ref() == "sortCondition" {
                        sp.handle_sort_condition(e, dxf_colors)?;
                    }
                    return Ok(());
                }
                Event::End(e) => {
                    if e.name().local_name().as_ref() == "sortState" {
                        if let Some(finished) = sort_parser.take() {
                            sibling_sort_state = finished.finish();
                        }
                    }
                    return Ok(());
                }
                _ => return Ok(()),
            }
        }

        match ev {
            Event::Start(e) => match e.name().local_name().as_ref() {
                "table" => {
                    table_id = get_attr_u32(&e, "id").unwrap_or(1);
                    name = get_attr(&e, "name")
                        .map(|s| unescape_ooxml_text(&s))
                        .unwrap_or_default();
                    display_name = get_attr(&e, "displayName")
                        .map(|s| unescape_ooxml_text(&s))
                        .unwrap_or_else(|| name.clone());
                    if let Some(r) = get_attr(&e, "ref") {
                        range = parse_merge_range(&r)?;
                    }
                    if let Some(hc) = get_attr_u32(&e, "headerRowCount") {
                        header_row_count = hc.min(1) as u8;
                    }
                    if let Some(tc) = get_attr_u32(&e, "totalsRowCount") {
                        totals_row_count = tc.min(1) as u8;
                    }
                }
                "autoFilter" => {
                    af_parser = AutoFilterParser::from_start(&e)?;
                }
                "sortState" => {
                    sort_parser = SortStateParser::from_start(&e, range, None)?;
                }
                "tableColumn" => {
                    let cid = get_attr_u32(&e, "id").unwrap_or((columns.len() + 1) as u32);
                    let cname = get_attr(&e, "name")
                        .map(|s| unescape_ooxml_text(&s))
                        .unwrap_or_else(|| format!("Column{}", columns.len() + 1));
                    let mut col = TableColumn::new(cid, cname);
                    col.totals_label =
                        get_attr(&e, "totalsRowLabel").map(|s| unescape_ooxml_text(&s));
                    if let Some(func) = get_attr(&e, "totalsRowFunction") {
                        col.totals_calculation = TotalsCalculation::parse_ooxml(&func);
                    }
                    cur_col = Some(col);
                }
                "calculatedColumnFormula" if cur_col.is_some() => {
                    in_calc_formula = true;
                    formula_buf.clear();
                }
                "totalsRowFormula" if cur_col.is_some() => {
                    in_totals_formula = true;
                    formula_buf.clear();
                }
                "tableStyleInfo" => {
                    if let Some(sn) = get_attr(&e, "name").filter(|s| !s.trim().is_empty()) {
                        style_name = sn;
                    }
                    if let Some(v) = get_attr_bool(&e, "showFirstColumn") {
                        show_first_column = v;
                    }
                    if let Some(v) = get_attr_bool(&e, "showLastColumn") {
                        show_last_column = v;
                    }
                    if let Some(v) = get_attr_bool(&e, "showRowStripes") {
                        show_row_stripes = v;
                    }
                    if let Some(v) = get_attr_bool(&e, "showColumnStripes") {
                        show_column_stripes = v;
                    }
                }
                _ => {}
            },
            Event::Empty(e) => match e.name().local_name().as_ref() {
                "autoFilter" => {
                    if let Some(p) = AutoFilterParser::from_start(&e)? {
                        auto_filter = Some(p.state);
                    }
                }
                "sortState" => {
                    if let Some(sp) = SortStateParser::from_start(&e, range, None)? {
                        sibling_sort_state = sp.finish();
                    }
                }
                "tableColumn" => {
                    let cid = get_attr_u32(&e, "id").unwrap_or((columns.len() + 1) as u32);
                    let cname = get_attr(&e, "name")
                        .map(|s| unescape_ooxml_text(&s))
                        .unwrap_or_else(|| format!("Column{}", columns.len() + 1));
                    let mut col = TableColumn::new(cid, cname);
                    col.totals_label =
                        get_attr(&e, "totalsRowLabel").map(|s| unescape_ooxml_text(&s));
                    if let Some(func) = get_attr(&e, "totalsRowFunction") {
                        col.totals_calculation = TotalsCalculation::parse_ooxml(&func);
                    }
                    columns.push(col);
                }
                "tableStyleInfo" => {
                    if let Some(sn) = get_attr(&e, "name").filter(|s| !s.trim().is_empty()) {
                        style_name = sn;
                    }
                    if let Some(v) = get_attr_bool(&e, "showFirstColumn") {
                        show_first_column = v;
                    }
                    if let Some(v) = get_attr_bool(&e, "showLastColumn") {
                        show_last_column = v;
                    }
                    if let Some(v) = get_attr_bool(&e, "showRowStripes") {
                        show_row_stripes = v;
                    }
                    if let Some(v) = get_attr_bool(&e, "showColumnStripes") {
                        show_column_stripes = v;
                    }
                }
                _ => {}
            },
            Event::End(e) => match e.name().local_name().as_ref() {
                "calculatedColumnFormula" if in_calc_formula => {
                    in_calc_formula = false;
                    let decoded = unescape_ooxml_text(formula_buf.trim());
                    if !decoded.is_empty() {
                        if let Some(col) = cur_col.as_mut() {
                            col.calculated_column_formula = Some(normalize_formula(&decoded));
                        }
                    }
                    formula_buf.clear();
                }
                "totalsRowFormula" if in_totals_formula => {
                    in_totals_formula = false;
                    let decoded = unescape_ooxml_text(formula_buf.trim());
                    if !decoded.is_empty() {
                        if let Some(col) = cur_col.as_mut() {
                            col.totals_formula = Some(normalize_formula(&decoded));
                        }
                    }
                    formula_buf.clear();
                }
                "tableColumn" => {
                    if let Some(col) = cur_col.take() {
                        columns.push(col);
                    }
                }
                _ => {}
            },
            ref other if in_calc_formula || in_totals_formula => {
                push_xml_text_or_ref(&mut formula_buf, other)?;
            }
            _ => {}
        }
        Ok(())
    })?;

    let Some(table_range) = range else {
        return Ok(());
    };
    if let Some(ss) = sibling_sort_state {
        if let Some(af) = auto_filter.as_mut() {
            if af.sort_state.is_none() {
                af.sort_state = Some(ss);
            }
        }
    }
    if name.trim().is_empty() {
        name = format!("Table{}", table_id.max(1));
    }
    if display_name.trim().is_empty() {
        display_name = name.clone();
    }
    let expected_cols = (table_range.1.col - table_range.0.col + 1) as usize;
    while columns.len() < expected_cols {
        let idx = columns.len() + 1;
        columns.push(TableColumn::new(idx as u32, format!("Column{idx}")));
    }

    ws.tables_mut().push(ExcelTable {
        id: table_id.max(1),
        name,
        display_name,
        range: table_range,
        header_row_count,
        totals_row_count,
        show_first_column,
        show_last_column,
        show_row_stripes,
        show_column_stripes,
        style_name,
        columns,
        auto_filter,
    });
    Ok(())
}

struct PendingSplitPane {
    x_split: Option<f64>,
    y_split: Option<f64>,
    active_pane: Option<String>,
}

fn resolve_split_col_from_twips(twips: f64, ws: &Worksheet) -> u16 {
    if !twips.is_finite() || twips <= 0.0 {
        return 0;
    }
    let target_px = (twips - 390.0).max(0.0) / 15.0;
    let mut acc = 0.0f64;
    let mut c = 0u16;
    while c < MAX_COLS.saturating_sub(1) {
        let vis = ws
            .next_visible_col_in_range(c, MAX_COLS)
            .unwrap_or(MAX_COLS);
        if vis >= MAX_COLS {
            break;
        }
        let w = ws.get_col_width(vis).unwrap_or(DEFAULT_COL_WIDTH);
        if acc + w * 0.5 < target_px {
            acc += w;
            c = vis.saturating_add(1);
        } else {
            break;
        }
    }
    c.max(1).min(MAX_COLS.saturating_sub(1))
}

fn resolve_split_row_from_twips(twips: f64, ws: &Worksheet) -> u32 {
    if !twips.is_finite() || twips <= 0.0 {
        return 0;
    }
    let target_px = (twips - 300.0).max(0.0) / 15.0;
    let mut acc = 0.0f64;
    let mut r = 0u32;
    while r < MAX_ROWS.saturating_sub(1) {
        let vis = ws
            .next_visible_row_in_range(r, MAX_ROWS)
            .unwrap_or(MAX_ROWS);
        if vis >= MAX_ROWS {
            break;
        }
        let h = ws.get_row_height(vis).unwrap_or(DEFAULT_ROW_HEIGHT);
        if acc + h * 0.5 < target_px {
            acc += h;
            r = vis.saturating_add(1);
        } else {
            break;
        }
    }
    r.max(1).min(MAX_ROWS.saturating_sub(1))
}

fn resolve_pending_split_pane(sp: &PendingSplitPane, ws: &mut Worksheet) {
    let sc = sp
        .x_split
        .map_or(0, |t| resolve_split_col_from_twips(t, ws));
    let sr = sp
        .y_split
        .map_or(0, |t| resolve_split_row_from_twips(t, ws));
    if sr > 0 || sc > 0 {
        let _ = ws.set_split_panes(sr, sc);
        ws.set_split_active_pane(sp.active_pane.clone());
    }
}

enum ParsedPaneAttrs {
    None,
    Frozen(u32, u16),
    Split(PendingSplitPane),
}

fn parse_pane_attrs(e: &quick_xml::events::BytesStart<'_>) -> ParsedPaneAttrs {
    let state = get_attr(e, "state");
    if matches!(state.as_deref(), Some("frozen" | "frozenSplit")) {
        let cols = get_attr_f64(e, "xSplit")
            .map(|n| n.round().clamp(0.0, (MAX_COLS - 1) as f64) as u16)
            .unwrap_or(0);
        let rows = get_attr_f64(e, "ySplit")
            .map(|n| n.round().clamp(0.0, (MAX_ROWS - 1) as f64) as u32)
            .unwrap_or(0);
        return ParsedPaneAttrs::Frozen(rows, cols);
    }
    if state.as_deref().is_none() || matches!(state.as_deref(), Some("split")) {
        let x_split = get_attr_f64(e, "xSplit").filter(|v| v.is_finite() && *v > 0.0);
        let y_split = get_attr_f64(e, "ySplit").filter(|v| v.is_finite() && *v > 0.0);
        if x_split.is_some() || y_split.is_some() {
            return ParsedPaneAttrs::Split(PendingSplitPane {
                x_split,
                y_split,
                active_pane: get_attr(e, "activePane"),
            });
        }
    }
    ParsedPaneAttrs::None
}

fn apply_pane_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    ws: &mut Worksheet,
) -> Option<PendingSplitPane> {
    match parse_pane_attrs(e) {
        ParsedPaneAttrs::Frozen(rows, cols) => {
            let _ = ws.set_freeze_panes(rows, cols);
            None
        }
        ParsedPaneAttrs::Split(sp) => Some(sp),
        ParsedPaneAttrs::None => None,
    }
}

fn apply_pane_attrs_to_custom_view(
    e: &quick_xml::events::BytesStart<'_>,
    csv: &mut PendingCustomSheetView,
) {
    match parse_pane_attrs(e) {
        ParsedPaneAttrs::Frozen(rows, cols) => {
            csv.spec.freeze_panes = (rows, cols);
            csv.spec.split_panes = (0, 0);
            csv.spec.split_active_pane = None;
            csv.pending_split = None;
        }
        ParsedPaneAttrs::Split(sp) => {
            csv.spec.freeze_panes = (0, 0);
            csv.pending_split = Some(sp);
        }
        ParsedPaneAttrs::None => {}
    }
}

fn parse_custom_sheet_view_attrs(e: &quick_xml::events::BytesStart<'_>) -> PendingCustomSheetView {
    let guid = get_attr(e, "guid")
        .map(|g| normalize_custom_view_guid(&g))
        .unwrap_or_else(crate::grid::generate_custom_view_guid);
    let scale = get_attr_u32(e, "scale")
        .map(|s| s.clamp(10, 400) as u16)
        .unwrap_or(100);
    let show_gridlines = get_attr_bool(e, "showGridLines").unwrap_or(true);
    let show_headings = get_attr_bool(e, "showRowCol")
        .or_else(|| get_attr_bool(e, "showRowColHeaders"))
        .unwrap_or(true);
    let show_outline_symbols = get_attr_bool(e, "outlineSymbols")
        .or_else(|| get_attr_bool(e, "showOutlineSymbols"))
        .unwrap_or(true);
    let right_to_left = get_attr_bool(e, "rightToLeft").unwrap_or(false);
    let window_view = get_attr(e, "view")
        .and_then(|s| WindowViewMode::parse_ooxml(&s))
        .unwrap_or(WindowViewMode::Normal);
    let top_left_cell = get_attr(e, "topLeftCell")
        .and_then(|s| CellCoord::from_a1(s.trim()).ok().map(|c| (c.row, c.col)));
    PendingCustomSheetView {
        spec: CustomSheetViewSpec {
            guid,
            window_view,
            scale,
            show_gridlines,
            show_headings,
            show_outline_symbols,
            right_to_left,
            top_left_cell,
            ..CustomSheetViewSpec::default()
        },
        pending_split: None,
    }
}

fn apply_page_break_attrs_to_sets(
    e: &quick_xml::events::BytesStart<'_>,
    is_row_break: bool,
    row_breaks: &mut std::collections::BTreeSet<u32>,
    col_breaks: &mut std::collections::BTreeSet<u16>,
) {
    if get_attr_bool(e, "man") != Some(true) {
        return;
    }
    let Some(id) = get_attr_u32(e, "id") else {
        return;
    };
    if is_row_break {
        if (1..MAX_ROWS).contains(&id) {
            row_breaks.insert(id);
        }
    } else if (1..MAX_COLS as u32).contains(&id) {
        col_breaks.insert(id as u16);
    }
}

fn apply_print_options_attrs(e: &quick_xml::events::BytesStart<'_>, ps: &mut PageSetupSpec) {
    if let Some(v) = get_attr_bool(e, "gridLines") {
        ps.options.gridlines = v;
    }
    if let Some(v) = get_attr_bool(e, "headings") {
        ps.options.headings = v;
    }
    if let Some(v) = get_attr_bool(e, "horizontalCentered") {
        ps.options.horizontal_centered = v;
    }
    if let Some(v) = get_attr_bool(e, "verticalCentered") {
        ps.options.vertical_centered = v;
    }
}

fn apply_page_margins_attrs(e: &quick_xml::events::BytesStart<'_>, ps: &mut PageSetupSpec) {
    if let Some(v) = get_attr_f64(e, "left").filter(|v| v.is_finite() && *v >= 0.0) {
        ps.margins.left = v;
    }
    if let Some(v) = get_attr_f64(e, "right").filter(|v| v.is_finite() && *v >= 0.0) {
        ps.margins.right = v;
    }
    if let Some(v) = get_attr_f64(e, "top").filter(|v| v.is_finite() && *v >= 0.0) {
        ps.margins.top = v;
    }
    if let Some(v) = get_attr_f64(e, "bottom").filter(|v| v.is_finite() && *v >= 0.0) {
        ps.margins.bottom = v;
    }
    if let Some(v) = get_attr_f64(e, "header").filter(|v| v.is_finite() && *v >= 0.0) {
        ps.margins.header = v;
    }
    if let Some(v) = get_attr_f64(e, "footer").filter(|v| v.is_finite() && *v >= 0.0) {
        ps.margins.footer = v;
    }
}

fn apply_page_setup_attrs(e: &quick_xml::events::BytesStart<'_>, ps: &mut PageSetupSpec) {
    if let Some(code) = get_attr_u32(e, "paperSize") {
        if let Some(paper) = PaperSize::from_typelib_i32(code as i32) {
            ps.paper_size = paper;
        }
    }
    if let Some(s) = get_attr_u32(e, "scale") {
        ps.scale = (s.clamp(10, 400)) as u16;
    }
    if let Some(w) = get_attr_u32(e, "fitToWidth") {
        ps.fit_to_width = w.min(u16::MAX as u32) as u16;
    }
    if let Some(h) = get_attr_u32(e, "fitToHeight") {
        ps.fit_to_height = h.min(u16::MAX as u32) as u16;
    }
    if let Some(po) = get_attr(e, "pageOrder").and_then(|s| PrintOrder::parse_ooxml(&s)) {
        ps.page_order = po;
    }
    if let Some(or) = get_attr(e, "orientation").and_then(|s| PageOrientation::parse_ooxml(&s)) {
        ps.orientation = or;
    }
    if let Some(bw) = get_attr_bool(e, "blackAndWhite") {
        ps.black_and_white = bw;
    }
    if let Some(dr) = get_attr_bool(e, "draft") {
        ps.draft = dr;
    }
    if let Some(cc) = get_attr(e, "cellComments").and_then(|s| PrintCommentsMode::parse_ooxml(&s)) {
        ps.print_comments = cc;
    }
    if let Some(err) = get_attr(e, "errors").and_then(|s| PrintErrorsMode::parse_ooxml(&s)) {
        ps.print_errors = err;
    }
    if get_attr_bool(e, "useFirstPageNumber") == Some(true) {
        ps.first_page_number = Some(get_attr_u32(e, "firstPageNumber").unwrap_or(1));
    }
    if let Some(upd) = get_attr_bool(e, "usePrinterDefaults") {
        ps.use_printer_defaults = Some(upd);
    }
    if let Some(hdpi) = get_attr_u32(e, "horizontalDpi").filter(|&d| d > 0) {
        ps.horizontal_dpi = Some(hdpi);
    }
    if let Some(vdpi) = get_attr_u32(e, "verticalDpi").filter(|&d| d > 0) {
        ps.vertical_dpi = Some(vdpi);
    }
    if let Some(cp) = get_attr_u32(e, "copies").filter(|&c| c > 0) {
        ps.copies = Some(cp.min(9999));
    }
    if let Some(pw) = get_attr(e, "paperWidth").and_then(|s| parse_universal_measure_mm(&s)) {
        ps.paper_width_mm = Some(pw);
    }
    if let Some(ph) = get_attr(e, "paperHeight").and_then(|s| parse_universal_measure_mm(&s)) {
        ps.paper_height_mm = Some(ph);
    }
}

fn parse_universal_measure_mm(raw: &str) -> Option<f64> {
    let s = raw.trim();
    if s.is_empty() {
        return None;
    }
    let lower = s.to_ascii_lowercase();
    let (num_str, factor) = if let Some(n) = lower.strip_suffix("mm") {
        (n, 1.0)
    } else if let Some(n) = lower.strip_suffix("cm") {
        (n, 10.0)
    } else if let Some(n) = lower.strip_suffix("in") {
        (n, 25.4)
    } else if let Some(n) = lower.strip_suffix("pt") {
        (n, 25.4 / 72.0)
    } else if let Some(n) = lower
        .strip_suffix("pc")
        .or_else(|| lower.strip_suffix("pi"))
    {
        (n, 25.4 / 6.0)
    } else {
        (lower.as_str(), 1.0)
    };
    let val = num_str.trim().parse::<f64>().ok()?;
    let mm = val * factor;
    if mm.is_finite() && mm > 0.0 {
        Some(mm)
    } else {
        None
    }
}

fn apply_header_footer_attrs(e: &quick_xml::events::BytesStart<'_>, ps: &mut PageSetupSpec) {
    if let Some(v) = get_attr_bool(e, "differentOddEven") {
        ps.header_footer.different_odd_even = v;
    }
    if let Some(v) = get_attr_bool(e, "differentFirst") {
        ps.header_footer.different_first = v;
    }
    if let Some(v) = get_attr_bool(e, "scaleWithDoc") {
        ps.header_footer.scale_with_doc = v;
    }
    if let Some(v) = get_attr_bool(e, "alignWithMargins") {
        ps.header_footer.align_with_margins = v;
    }
}

fn apply_page_break_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    is_row_break: bool,
    ws: &mut Worksheet,
) {
    if get_attr_bool(e, "man") != Some(true) {
        return;
    }
    let Some(id) = get_attr_u32(e, "id") else {
        return;
    };
    if is_row_break {
        if (1..MAX_ROWS).contains(&id) {
            let _ = ws.set_manual_row_break(id, true);
        }
    } else if (1..MAX_COLS as u32).contains(&id) {
        let _ = ws.set_manual_col_break(id as u16, true);
    }
}

fn parse_col_attr(
    e: &quick_xml::events::BytesStart<'_>,
    xf_style_ids: &[u32],
    default_col_width_chars: Option<f64>,
    digit_px: f64,
) -> Option<RawColAttr> {
    let min_1 = get_attr_u32(e, "min")?;
    let max_1 = get_attr_u32(e, "max")?;
    let start_1based = min_1.max(1);
    let end_1based = max_1.min(MAX_COLS as u32);
    if start_1based > end_1based {
        return None;
    }

    let hidden = get_attr_bool(e, "hidden").unwrap_or(false);
    let custom_width = get_attr_bool(e, "customWidth");
    let width_chars = get_attr_f64(e, "width");
    let width_px = width_chars.map(|w| ooxml_col_width_to_px(w, digit_px));
    let range_len = end_1based - start_1based + 1;
    let is_excel_default_width = width_chars.is_some_and(|w| {
        (w - 9.140625).abs() < 0.05
            || default_col_width_chars.is_some_and(|dc| (w - dc).abs() < 0.05)
    });
    let apply_width = match (width_px, custom_width) {
        (Some(px), Some(true)) => (!(hidden && px == 0.0)).then_some(px),
        (Some(_), Some(false)) => None,
        (Some(px), None)
            if range_len < MAX_COLS as u32
                && !is_excel_default_width
                && (px - DEFAULT_COL_WIDTH).abs() > 0.5 =>
        {
            Some(px)
        }
        _ => None,
    };

    let col_style_sid =
        get_attr_u32(e, "style").and_then(|s_idx| xf_style_ids.get(s_idx as usize).copied());
    let outline_level = get_attr_u32(e, "outlineLevel").unwrap_or(0).min(8) as u8;
    let collapsed = get_attr_bool(e, "collapsed").unwrap_or(false);

    Some(RawColAttr {
        start_1based,
        end_1based,
        hidden,
        apply_width,
        col_style_sid,
        outline_level,
        collapsed,
    })
}

fn finalize_cols(pending_cols: &[RawColAttr], normal_sid: u32, ws: &mut Worksheet) {
    if pending_cols.is_empty() {
        return;
    }
    if pending_cols.len() == 1
        && pending_cols[0].start_1based == 1
        && pending_cols[0].end_1based == MAX_COLS as u32
    {
        let c = &pending_cols[0];
        let def_sid = c.col_style_sid.unwrap_or(normal_sid);
        ws.set_default_style_id(def_sid);
        if c.hidden || c.apply_width.is_some() || c.outline_level > 0 || c.collapsed {
            if c.hidden {
                let _ = ws.set_cols_hidden_range(0, MAX_COLS - 1, true);
            }
            if let Some(px) = c.apply_width {
                let _ = ws.set_col_widths_range(0, MAX_COLS - 1, Some(px));
            }
            if c.outline_level > 0 || c.collapsed {
                for col_1based in c.start_1based..=c.end_1based {
                    let col = (col_1based - 1) as u16;
                    if c.outline_level > 0 {
                        let _ = ws.set_col_outline_level(col, c.outline_level);
                    }
                    if c.collapsed {
                        let _ = ws.set_col_outline_collapsed(col, true);
                    }
                }
            }
        }
        return;
    }

    let total_span: u64 = pending_cols
        .iter()
        .map(|c| (c.end_1based - c.start_1based + 1) as u64)
        .sum();

    if total_span > 1000 {
        let mut eff = vec![normal_sid; MAX_COLS as usize];
        for c in pending_cols {
            let sid = c.col_style_sid.unwrap_or(normal_sid);
            for idx in (c.start_1based - 1)..c.end_1based {
                eff[idx as usize] = sid;
            }
        }
        let mut counts: HashMap<u32, u32> = HashMap::new();
        for &sid in &eff {
            *counts.entry(sid).or_insert(0) += 1;
        }
        let dominant_sid = counts
            .into_iter()
            .max_by_key(|&(sid, cnt)| (cnt, u8::from(sid == normal_sid), std::cmp::Reverse(sid)))
            .map(|(sid, _)| sid)
            .unwrap_or(normal_sid);
        ws.set_default_style_id(dominant_sid);
        for (col_idx, &sid) in eff.iter().enumerate() {
            if sid != dominant_sid {
                let _ = ws.set_col_style(col_idx as u16, Some(sid));
            }
        }
        for c in pending_cols {
            if !c.hidden && c.apply_width.is_none() && c.outline_level == 0 && !c.collapsed {
                continue;
            }
            let c0 = (c.start_1based - 1) as u16;
            let c1 = (c.end_1based - 1) as u16;
            if c.hidden {
                let _ = ws.set_cols_hidden_range(c0, c1, true);
            }
            if let Some(px) = c.apply_width {
                let _ = ws.set_col_widths_range(c0, c1, Some(px));
            }
            if c.outline_level > 0 || c.collapsed {
                for col_1based in c.start_1based..=c.end_1based {
                    let col = (col_1based - 1) as u16;
                    if c.outline_level > 0 {
                        let _ = ws.set_col_outline_level(col, c.outline_level);
                    }
                    if c.collapsed {
                        let _ = ws.set_col_outline_collapsed(col, true);
                    }
                }
            }
        }
        return;
    }

    for c in pending_cols {
        let sid_opt = c.col_style_sid.filter(|&sid| sid != normal_sid);
        if !c.hidden
            && c.apply_width.is_none()
            && sid_opt.is_none()
            && c.outline_level == 0
            && !c.collapsed
        {
            continue;
        }
        let c0 = (c.start_1based - 1) as u16;
        let c1 = (c.end_1based - 1) as u16;
        if (c1 as u32 - c0 as u32 + 1) > 256 {
            if c.hidden {
                let _ = ws.set_cols_hidden_range(c0, c1, true);
            }
            if let Some(px) = c.apply_width {
                let _ = ws.set_col_widths_range(c0, c1, Some(px));
            }
            if sid_opt.is_some() || c.outline_level > 0 || c.collapsed {
                for col_1based in c.start_1based..=c.end_1based {
                    let col = (col_1based - 1) as u16;
                    if let Some(sid) = sid_opt {
                        let _ = ws.set_col_style(col, Some(sid));
                    }
                    if c.outline_level > 0 {
                        let _ = ws.set_col_outline_level(col, c.outline_level);
                    }
                    if c.collapsed {
                        let _ = ws.set_col_outline_collapsed(col, true);
                    }
                }
            }
            continue;
        }
        for col_1based in c.start_1based..=c.end_1based {
            let col = (col_1based - 1) as u16;
            if c.hidden {
                let _ = ws.set_col_hidden(col, true);
            }
            if let Some(px) = c.apply_width {
                let _ = ws.set_col_width(col, Some(px));
            }
            if let Some(sid) = sid_opt {
                let _ = ws.set_col_style(col, Some(sid));
            }
            if c.outline_level > 0 {
                let _ = ws.set_col_outline_level(col, c.outline_level);
            }
            if c.collapsed {
                let _ = ws.set_col_outline_collapsed(col, true);
            }
        }
    }
}

fn apply_row_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    row_1based: u32,
    xf_style_ids: &[u32],
    ws: &mut Worksheet,
) -> Result<(), GridError> {
    if row_1based == 0 || row_1based > MAX_ROWS {
        return Err(GridError::RowOutOfBounds {
            row: row_1based.saturating_sub(1),
            max: MAX_ROWS,
        });
    }
    let row = row_1based - 1;
    let custom_height = get_attr_bool(e, "customHeight");
    if let Some(ht_pt) = get_attr_f64(e, "ht") {
        let px = if ht_pt <= 0.0 {
            0.0
        } else {
            row_height_pt_to_px(ht_pt)
        };
        if px == 0.0
            || custom_height == Some(true)
            || (custom_height.is_none() && (px - DEFAULT_ROW_HEIGHT).abs() > 0.05)
        {
            ws.set_row_height(row, Some(px))?;
        }
    }
    if let Some(h_flag) = get_attr_bool(e, "hidden") {
        if h_flag {
            ws.set_row_hidden(row, true)?;
        } else if ws.is_row_manually_hidden_in_band(row) {
            ws.set_row_hidden(row, false)?;
        }
    }
    if let Some(lvl) = get_attr_u32(e, "outlineLevel") {
        if lvl > 0 {
            ws.set_row_outline_level(row, lvl.min(8) as u8)?;
        }
    }
    if get_attr_bool(e, "collapsed").unwrap_or(false) {
        ws.set_row_outline_collapsed(row, true)?;
    }

    if get_attr_bool(e, "customFormat") != Some(false) {
        if let Some(s_idx) = get_attr_u32(e, "s") {
            if let Some(&sid) = xf_style_ids.get(s_idx as usize) {
                if sid != ws.default_style_id() {
                    ws.set_row_style(row, Some(sid))?;
                }
            }
        }
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn finalize_cell(
    cell: PendingCell,
    ws: &mut Worksheet,
    sst_ids: &[StringId],
    xf_style_ids: &[u32],
    normal_sid: u32,
    date_1904: bool,
    shared_masters: &mut HashMap<u32, (CellCoord, String)>,
    pending_shared: &mut Vec<(CellCoord, u32)>,
    cached_formulas: &mut Vec<(CellCoord, String)>,
    dirty_formulas: &mut Vec<CellCoord>,
) -> Result<(), GridError> {
    let Some(coord) = cell.coord else {
        return Ok(());
    };
    let s_idx = cell.raw_s.unwrap_or(0);
    let resolved_sid = xf_style_ids
        .get(s_idx as usize)
        .copied()
        .unwrap_or(normal_sid);

    let row_style = ws.get_row_style_override(coord.row).ok().flatten();
    let col_style = ws.get_col_style_override(coord.col).ok().flatten();
    let parent_sid = resolve_parent_style(row_style, col_style, ws.default_style_id());

    let style_id = if resolved_sid == parent_sid {
        0
    } else if resolved_sid == 0 {
        ws.set_default_style_override(coord, true);
        0
    } else {
        resolved_sid
    };

    let is_data_table = cell.has_f_tag
        && cell
            .f_type
            .as_deref()
            .is_some_and(|t| t.eq_ignore_ascii_case("dataTable"));

    let mut deferred_shared_si: Option<u32> = None;
    let formula: Option<String> = if cell.has_f_tag && !is_data_table {
        let is_shared = cell
            .f_type
            .as_deref()
            .is_some_and(|t| t.eq_ignore_ascii_case("shared"));
        if is_shared {
            let trimmed_f = cell.f_text.trim();
            if !trimmed_f.is_empty() {
                let normalized = normalize_formula(trimmed_f);
                if let Some(si) = cell.f_si {
                    shared_masters.insert(si, (coord, normalized.clone()));
                }
                Some(normalized)
            } else if let Some(si) = cell.f_si {
                if let Some((m_coord, m_formula)) = shared_masters.get(&si) {
                    Some(shift_formula(
                        m_formula,
                        coord.row as i32 - m_coord.row as i32,
                        coord.col as i32 - m_coord.col as i32,
                    ))
                } else {
                    deferred_shared_si = Some(si);
                    None
                }
            } else {
                None
            }
        } else if !cell.f_text.trim().is_empty() {
            Some(normalize_formula(cell.f_text.trim()))
        } else {
            None
        }
    } else {
        None
    };

    let value = parse_cell_stored_value(&cell, sst_ids, date_1904)?;
    let has_cached_value = cell.has_v_tag && !matches!(value, StoredValue::Empty);

    let mut array = crate::grid::ArrayExtent::default();
    let is_array_formula = cell
        .f_type
        .as_deref()
        .is_some_and(|t| t.eq_ignore_ascii_case("array"));
    if is_array_formula {
        if let Some(ref_str) = cell.f_ref.as_deref() {
            if let Ok(Some((tl, br))) = parse_merge_range(ref_str) {
                if tl == coord {
                    let rows = br.row - tl.row + 1;
                    let cols = br.col - tl.col + 1;
                    if rows >= 1 && cols >= 1 && (rows as u64) * (cols as u64) <= 262_144 {
                        ws.register_spill_metadata(tl, rows, cols);
                        if !cell.has_cell_meta {
                            array = crate::grid::ArrayExtent::new(rows, cols).unwrap_or_default();
                        }
                    }
                }
            }
        }
    }
    if is_data_table {
        let (tl, br) = cell
            .f_ref
            .as_deref()
            .and_then(|s| parse_merge_range(s).ok().flatten())
            .unwrap_or((coord, coord));
        let r1 = cell
            .f_r1
            .as_deref()
            .and_then(|s| CellCoord::from_a1(s.trim()).ok());
        let r2 = cell
            .f_r2
            .as_deref()
            .and_then(|s| CellCoord::from_a1(s.trim()).ok());
        let (row_input, col_input) = if cell.f_dt2d {
            (r1, r2)
        } else if cell.f_dtr {
            (r1, None)
        } else {
            (None, r1)
        };
        if row_input.is_some() || col_input.is_some() {
            ws.push_data_table(crate::grid::DataTableSpec {
                result_tl: tl,
                result_br: br,
                row_input,
                col_input,
            });
        }
    }

    // `#SPILL!` and `#CALC!` are kept in a file as `#VALUE!` with `ca="1"`.
    let is_cached_spill_err = matches!(value, StoredValue::Error(ExcelError::Spill))
        || (cell.f_ca && matches!(value, StoredValue::Error(ExcelError::Value)));
    let rec = CellRecord {
        value,
        formula: formula.clone(),
        style_id,
        array,
    };
    if !rec.is_empty() || deferred_shared_si.is_some() {
        ws.set_record(coord, Some(rec));
    }

    if let Some(si) = deferred_shared_si {
        pending_shared.push((coord, si));
    } else if let Some(f_str) = formula {
        if (has_cached_value && !is_cached_spill_err) || (cell.has_v_tag && cell.cell_type == "str")
        {
            cached_formulas.push((coord, f_str));
        } else {
            dirty_formulas.push(coord);
        }
    }

    Ok(())
}

fn parse_cell_stored_value(
    cell: &PendingCell,
    sst_ids: &[StringId],
    date_1904: bool,
) -> Result<StoredValue, GridError> {
    if cell.cell_type == "inlineStr" {
        if cell.has_is_tag {
            return Ok(StoredValue::InlineText(unescape_ooxml_text(&cell.is_text)));
        }
        if cell.has_v_tag {
            return Ok(StoredValue::InlineText(unescape_ooxml_text(&cell.v_text)));
        }
        return Ok(StoredValue::Empty);
    }
    if !cell.has_v_tag {
        return Ok(StoredValue::Empty);
    }

    match cell.cell_type.as_str() {
        "s" => {
            let trimmed = cell.v_text.trim();
            if trimmed.is_empty() {
                return Ok(StoredValue::Empty);
            }
            let idx: usize = trimmed.parse().map_err(|_| {
                GridError::Ooxml(format!("invalid shared string index '{trimmed}'"))
            })?;
            let id = sst_ids.get(idx).copied().ok_or_else(|| {
                GridError::Ooxml(format!("shared string index {idx} out of bounds"))
            })?;
            Ok(StoredValue::SharedText(id))
        }
        "b" => {
            let trimmed = cell.v_text.trim();
            let b = matches!(trimmed, "1" | "true" | "TRUE");
            Ok(StoredValue::Bool(b))
        }
        "e" => {
            let trimmed = cell.v_text.trim();
            Ok(match ExcelError::parse(trimmed) {
                Some(err) => StoredValue::Error(err),
                None => StoredValue::InlineText(trimmed.to_string()),
            })
        }
        "str" => Ok(StoredValue::InlineText(unescape_ooxml_text(&cell.v_text))),
        "d" => {
            let trimmed = cell.v_text.trim();
            if let Some(serial) = parse_iso8601_to_serial(trimmed, date_1904) {
                Ok(StoredValue::Number(serial))
            } else {
                Ok(StoredValue::InlineText(trimmed.to_string()))
            }
        }
        _ => {
            let trimmed = cell.v_text.trim();
            if trimmed.is_empty() {
                return Ok(StoredValue::Empty);
            }
            match trimmed.parse::<f64>() {
                Ok(n) if n.is_finite() => Ok(StoredValue::Number(if n == 0.0 { 0.0 } else { n })),
                _ => Ok(StoredValue::InlineText(unescape_ooxml_text(&cell.v_text))),
            }
        }
    }
}

fn normalize_formula(raw: &str) -> String {
    let with_eq = if raw.starts_with('=') {
        raw.to_string()
    } else {
        format!("={raw}")
    };
    crate::formula::normalize_ooxml_xlpm_formula(&with_eq)
}

fn parse_merge_range(range_ref: &str) -> Result<Option<(CellCoord, CellCoord)>, GridError> {
    let trimmed = range_ref.trim();
    if trimmed.is_empty() {
        return Ok(None);
    }
    let (a, b) = match trimmed.split_once(':') {
        Some((left, right)) => (
            CellCoord::from_a1(left.trim())?,
            CellCoord::from_a1(right.trim())?,
        ),
        None => {
            let single = CellCoord::from_a1(trimmed)?;
            (single, single)
        }
    };
    let tl = CellCoord {
        row: a.row.min(b.row),
        col: a.col.min(b.col),
    };
    let br = CellCoord {
        row: a.row.max(b.row),
        col: a.col.max(b.col),
    };
    Ok(Some((tl, br)))
}

fn apply_hyperlink_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    rel_map: &HashMap<&str, &RelationshipEntry>,
    ws: &mut Worksheet,
) -> Result<(), GridError> {
    let Some(ref_str) = get_attr(e, "ref") else {
        return Ok(());
    };
    let Some((tl, br)) = parse_merge_range(&ref_str)? else {
        return Ok(());
    };
    let target = get_attr(e, "id")
        .and_then(|rid| rel_map.get(rid.as_str()).map(|r| r.target.clone()))
        .unwrap_or_default();
    let location = get_attr(e, "location");
    let display = get_attr(e, "display");
    let tooltip = get_attr(e, "tooltip");

    let link = CellHyperlink {
        target,
        location,
        display,
        tooltip,
    };
    if link.effective_target().is_empty() {
        return Ok(());
    }

    // Hyperlinks usually target a single cell; bound range expansion safely.
    let area = (br.row - tl.row + 1) as u64 * (br.col - tl.col + 1) as u64;
    if area <= 1024 {
        for r in tl.row..=br.row {
            for c in tl.col..=br.col {
                ws.set_hyperlink(CellCoord { row: r, col: c }, Some(link.clone()));
            }
        }
    } else {
        ws.set_hyperlink(tl, Some(link));
    }
    Ok(())
}

fn parse_iso8601_to_serial(s: &str, date_1904: bool) -> Option<f64> {
    let (date_part, time_part) = match s.split_once('T') {
        Some((d, t)) => (d, Some(t)),
        None => (s, None),
    };
    let mut parts = date_part.split('-');
    let year: i64 = parts.next()?.parse().ok()?;
    let month: i64 = parts.next()?.parse().ok()?;
    let day: i64 = parts.next()?.parse().ok()?;
    let days = date_to_serial(year, month, day, date_1904).ok()? as f64;

    let frac = if let Some(tp) = time_part {
        let clean = tp
            .trim_end_matches('Z')
            .split(['+', '-'])
            .next()
            .unwrap_or(tp);
        let mut tparts = clean.split(':');
        let h: f64 = tparts.next()?.parse().ok()?;
        let m: f64 = tparts.next().unwrap_or("0").parse().ok()?;
        let sec: f64 = tparts.next().unwrap_or("0").parse().ok()?;
        (h * 3600.0 + m * 60.0 + sec) / 86400.0
    } else {
        0.0
    };
    Some(days + frac)
}

fn parse_verifier_attrs(
    e: &quick_xml::events::BytesStart<'_>,
    prefix: &str,
    legacy_attr: &str,
) -> Option<PasswordVerifier> {
    let alg_attr;
    let salt_attr;
    let hash_attr;
    let spin_attr;
    let (alg_k, salt_k, hash_k, spin_k) = if prefix.is_empty() {
        ("algorithmName", "saltValue", "hashValue", "spinCount")
    } else {
        alg_attr = format!("{prefix}AlgorithmName");
        salt_attr = format!("{prefix}SaltValue");
        hash_attr = format!("{prefix}HashValue");
        spin_attr = format!("{prefix}SpinCount");
        (
            alg_attr.as_str(),
            salt_attr.as_str(),
            hash_attr.as_str(),
            spin_attr.as_str(),
        )
    };
    if let (Some(salt_b64), Some(hash_b64)) = (get_attr(e, salt_k), get_attr(e, hash_k)) {
        if !salt_b64.is_empty() && !hash_b64.is_empty() {
            let algorithm_name = get_attr(e, alg_k)
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| "SHA-512".to_string());
            let spin_count = get_attr_u32(e, spin_k).unwrap_or(100_000);
            return Some(PasswordVerifier::SaltedHash {
                algorithm_name,
                salt_b64,
                hash_b64,
                spin_count,
            });
        }
    }
    if let Some(raw_legacy) = get_attr(e, legacy_attr) {
        if let Some(hash) = parse_legacy_password_hash(&raw_legacy) {
            return Some(PasswordVerifier::LegacyXor { hash });
        }
    }
    None
}

fn parse_sheet_protection_attrs(e: &quick_xml::events::BytesStart<'_>) -> SheetProtection {
    SheetProtection {
        sheet: get_attr_bool(e, "sheet").unwrap_or(false),
        objects: get_attr_bool(e, "objects").unwrap_or(false),
        scenarios: get_attr_bool(e, "scenarios").unwrap_or(false),
        allow_select_locked_cells: !get_attr_bool(e, "selectLockedCells").unwrap_or(false),
        allow_select_unlocked_cells: !get_attr_bool(e, "selectUnlockedCells").unwrap_or(false),
        allow_format_cells: !get_attr_bool(e, "formatCells").unwrap_or(true),
        allow_format_columns: !get_attr_bool(e, "formatColumns").unwrap_or(true),
        allow_format_rows: !get_attr_bool(e, "formatRows").unwrap_or(true),
        allow_insert_columns: !get_attr_bool(e, "insertColumns").unwrap_or(true),
        allow_insert_rows: !get_attr_bool(e, "insertRows").unwrap_or(true),
        allow_insert_hyperlinks: !get_attr_bool(e, "insertHyperlinks").unwrap_or(true),
        allow_delete_columns: !get_attr_bool(e, "deleteColumns").unwrap_or(true),
        allow_delete_rows: !get_attr_bool(e, "deleteRows").unwrap_or(true),
        allow_sort: !get_attr_bool(e, "sort").unwrap_or(true),
        allow_auto_filter: !get_attr_bool(e, "autoFilter").unwrap_or(true),
        allow_pivot_tables: !get_attr_bool(e, "pivotTables").unwrap_or(true),
        password_verifier: parse_verifier_attrs(e, "", "password"),
    }
}

fn parse_protected_range_attrs(
    e: &quick_xml::events::BytesStart<'_>,
) -> Result<ProtectedRange, GridError> {
    let title = get_attr(e, "name")
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| "Range".to_string());
    let sqref_str = get_attr(e, "sqref").unwrap_or_default();
    let sqref = parse_sqref_str(&sqref_str)?;
    let mut pr = ProtectedRange {
        title,
        sqref,
        password_verifier: parse_verifier_attrs(e, "", "password"),
        security_descriptor: get_attr(e, "securityDescriptor").filter(|s| !s.is_empty()),
    };
    pr.validate_and_normalize()?;
    Ok(pr)
}

fn parse_vml_style_dim_px(style: &str, key: &str) -> Option<f64> {
    let key_low = key.to_ascii_lowercase();
    for part in style.split(';') {
        let Some((k, v)) = part.split_once(':') else {
            continue;
        };
        if !k.trim().eq_ignore_ascii_case(&key_low) {
            continue;
        }
        let val = v.trim().to_ascii_lowercase();
        let (num_s, mult) = if let Some(s) = val.strip_suffix("pt") {
            (s.trim(), 96.0 / 72.0)
        } else if let Some(s) = val.strip_suffix("px") {
            (s.trim(), 1.0)
        } else if let Some(s) = val.strip_suffix("in") {
            (s.trim(), 96.0)
        } else {
            (val.as_str(), 1.0)
        };
        if let Ok(n) = num_s.parse::<f64>() {
            if n.is_finite() {
                return Some((n * mult).max(0.0));
            }
        }
    }
    None
}

fn parse_vml_anchor_str(raw: &str) -> Option<AnchorKind> {
    let nums: Vec<i64> = raw
        .split(',')
        .filter_map(|p| p.trim().parse::<i64>().ok())
        .collect();
    if nums.len() < 8 {
        return None;
    }
    let clamp_col = |c: i64| c.clamp(0, (MAX_COLS - 1) as i64) as u16;
    let clamp_row = |r: i64| r.clamp(0, (MAX_ROWS - 1) as i64) as u32;
    let to_emu = |px: i64| px.max(0).saturating_mul(EMU_PER_PX as i64);
    Some(AnchorKind::TwoCell {
        from: AnchorPoint {
            col: clamp_col(nums[0]),
            col_off_emu: to_emu(nums[1]),
            row: clamp_row(nums[2]),
            row_off_emu: to_emu(nums[3]),
        },
        to: AnchorPoint {
            col: clamp_col(nums[4]),
            col_off_emu: to_emu(nums[5]),
            row: clamp_row(nums[6]),
            row_off_emu: to_emu(nums[7]),
        },
        edit_as: AnchorPlacement::MoveAndSize,
    })
}

fn parse_vml_form_controls(bytes: &[u8], ws: &Worksheet, out: &mut Vec<DrawingObject>) {
    let Some(text) = decode_xml_to_utf8(bytes) else {
        return;
    };
    let mut r = quick_xml::reader::Reader::from_str(&text);
    r.config_mut().trim_text(false);
    r.config_mut().check_end_names = false;

    #[derive(Clone, Copy, PartialEq, Eq)]
    enum ActiveTag {
        Textbox,
        Anchor,
        Macro,
        Link,
        FmlaRange,
        Val,
        Sel,
        Checked,
        Min,
        Max,
        Inc,
    }

    let mut next_id = out.iter().map(|d| d.id).max().unwrap_or(0) + 1;
    let mut shape_depth = 0usize;
    let mut active_tag: Option<ActiveTag> = None;

    let mut id_attr = String::new();
    let mut alt_attr = String::new();
    let mut style_attr = String::new();
    let mut obj_type: Option<String> = None;
    let mut label_buf = String::new();
    let mut anchor_buf = String::new();
    let mut macro_buf = String::new();
    let mut link_buf = String::new();
    let mut range_buf = String::new();
    let mut val_buf = String::new();
    let mut sel_buf = String::new();
    let mut checked_buf = String::new();
    let mut has_checked_tag = false;
    let mut has_first_button = false;
    let mut active_radio_link: Option<String> = None;
    let mut min_buf = String::new();
    let mut max_buf = String::new();
    let mut inc_buf = String::new();

    let mut buf = Vec::new();
    loop {
        buf.clear();
        let ev = match r.read_event_into(&mut buf) {
            Ok(ev) => ev,
            Err(_) => break,
        };
        match ev {
            Event::Start(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "shape" => {
                        if shape_depth == 0 {
                            id_attr = get_attr(&e, "id").unwrap_or_default();
                            alt_attr = get_attr(&e, "alt").unwrap_or_default();
                            style_attr = get_attr(&e, "style").unwrap_or_default();
                            obj_type = None;
                            label_buf.clear();
                            anchor_buf.clear();
                            macro_buf.clear();
                            link_buf.clear();
                            range_buf.clear();
                            val_buf.clear();
                            sel_buf.clear();
                            checked_buf.clear();
                            has_checked_tag = false;
                            has_first_button = false;
                            min_buf.clear();
                            max_buf.clear();
                            inc_buf.clear();
                            active_tag = None;
                        }
                        shape_depth += 1;
                    }
                    "group" | "rect" | "roundrect" | "oval" | "line" | "polyline" | "curve"
                    | "arc"
                        if shape_depth > 0 =>
                    {
                        shape_depth += 1;
                    }
                    "textbox" if shape_depth > 0 => active_tag = Some(ActiveTag::Textbox),
                    "ClientData" if shape_depth > 0 => {
                        obj_type = get_attr(&e, "ObjectType");
                    }
                    "Anchor" if shape_depth > 0 => active_tag = Some(ActiveTag::Anchor),
                    "FmlaMacro" if shape_depth > 0 => active_tag = Some(ActiveTag::Macro),
                    "FmlaLink" if shape_depth > 0 => active_tag = Some(ActiveTag::Link),
                    "FmlaRange" if shape_depth > 0 => active_tag = Some(ActiveTag::FmlaRange),
                    "Val" if shape_depth > 0 => active_tag = Some(ActiveTag::Val),
                    "Sel" if shape_depth > 0 => active_tag = Some(ActiveTag::Sel),
                    "Checked" if shape_depth > 0 => {
                        has_checked_tag = true;
                        active_tag = Some(ActiveTag::Checked);
                    }
                    "FirstButton" if shape_depth > 0 => {
                        has_first_button = true;
                    }
                    "Min" if shape_depth > 0 => active_tag = Some(ActiveTag::Min),
                    "Max" if shape_depth > 0 => active_tag = Some(ActiveTag::Max),
                    "Inc" if shape_depth > 0 => active_tag = Some(ActiveTag::Inc),
                    _ => {}
                }
            }
            Event::Empty(e) => {
                if shape_depth > 0 {
                    match e.name().local_name().as_ref() {
                        "ClientData" => {
                            obj_type = get_attr(&e, "ObjectType");
                        }
                        "Checked" => {
                            has_checked_tag = true;
                            checked_buf = "1".to_string();
                        }
                        "FirstButton" => {
                            has_first_button = true;
                        }
                        "br" if active_tag == Some(ActiveTag::Textbox)
                            && !label_buf.is_empty()
                            && !label_buf.ends_with('\n') =>
                        {
                            label_buf.push('\n');
                        }
                        _ => {}
                    }
                }
            }
            Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {
                if let Some(tag) = active_tag {
                    let target = match tag {
                        ActiveTag::Textbox => &mut label_buf,
                        ActiveTag::Anchor => &mut anchor_buf,
                        ActiveTag::Macro => &mut macro_buf,
                        ActiveTag::Link => &mut link_buf,
                        ActiveTag::FmlaRange => &mut range_buf,
                        ActiveTag::Val => &mut val_buf,
                        ActiveTag::Sel => &mut sel_buf,
                        ActiveTag::Checked => &mut checked_buf,
                        ActiveTag::Min => &mut min_buf,
                        ActiveTag::Max => &mut max_buf,
                        ActiveTag::Inc => &mut inc_buf,
                    };
                    let _ = push_xml_text_or_ref(target, &ev);
                }
            }
            Event::End(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "textbox" if active_tag == Some(ActiveTag::Textbox) => active_tag = None,
                    "Anchor" if active_tag == Some(ActiveTag::Anchor) => active_tag = None,
                    "FmlaMacro" if active_tag == Some(ActiveTag::Macro) => active_tag = None,
                    "FmlaLink" if active_tag == Some(ActiveTag::Link) => active_tag = None,
                    "FmlaRange" if active_tag == Some(ActiveTag::FmlaRange) => active_tag = None,
                    "Val" if active_tag == Some(ActiveTag::Val) => active_tag = None,
                    "Sel" if active_tag == Some(ActiveTag::Sel) => active_tag = None,
                    "Checked" if active_tag == Some(ActiveTag::Checked) => active_tag = None,
                    "Min" if active_tag == Some(ActiveTag::Min) => active_tag = None,
                    "Max" if active_tag == Some(ActiveTag::Max) => active_tag = None,
                    "Inc" if active_tag == Some(ActiveTag::Inc) => active_tag = None,
                    "shape" if shape_depth > 0 => {
                        shape_depth -= 1;
                        if shape_depth == 0 {
                            if let Some(control_kind) = obj_type
                                .as_deref()
                                .and_then(FormControlKind::from_vml_object_type)
                            {
                                let anchor =
                                    parse_vml_anchor_str(&anchor_buf).unwrap_or_else(|| {
                                        let x = parse_vml_style_dim_px(&style_attr, "margin-left")
                                            .unwrap_or(64.0);
                                        let y = parse_vml_style_dim_px(&style_attr, "margin-top")
                                            .unwrap_or(20.0);
                                        let w = parse_vml_style_dim_px(&style_attr, "width")
                                            .unwrap_or(110.0);
                                        let h = parse_vml_style_dim_px(&style_attr, "height")
                                            .unwrap_or(26.0);
                                        rect_to_anchor(
                                            ws,
                                            x,
                                            y,
                                            w,
                                            h,
                                            AnchorPlacement::MoveAndSize,
                                            DEFAULT_COL_WIDTH,
                                            DEFAULT_ROW_HEIGHT,
                                        )
                                    });
                                let parsed_val = val_buf.trim().parse::<i32>().ok();
                                let parsed_sel = sel_buf.trim().parse::<i32>().ok();
                                let checked = if has_checked_tag {
                                    checked_buf.trim() != "0"
                                        && !checked_buf.trim().eq_ignore_ascii_case("false")
                                } else {
                                    parsed_val.unwrap_or(0) != 0
                                };
                                let min = min_buf.trim().parse::<i32>().unwrap_or(0);
                                let step = inc_buf.trim().parse::<i32>().unwrap_or(1).max(1);
                                let (value, max) = if matches!(
                                    control_kind,
                                    FormControlKind::ListBox | FormControlKind::ComboBox
                                ) {
                                    let sel_v = parsed_sel.or(parsed_val).unwrap_or(0).max(0);
                                    let raw_max = max_buf.trim().parse::<i32>().unwrap_or(100);
                                    (sel_v, raw_max.max(min).max(sel_v))
                                } else {
                                    let mx = max_buf.trim().parse::<i32>().unwrap_or(100).max(min);
                                    (parsed_val.unwrap_or(i32::from(checked)).clamp(min, mx), mx)
                                };
                                let range_trimmed =
                                    unescape_ooxml_text(&range_buf).trim().to_string();
                                let input_range = if range_trimmed.is_empty() {
                                    None
                                } else {
                                    Some(range_trimmed)
                                };
                                let raw_label = unescape_ooxml_text(&label_buf).trim().to_string();
                                let label = if raw_label.is_empty() {
                                    control_kind.default_label().to_string()
                                } else {
                                    raw_label
                                };
                                let macro_trimmed =
                                    unescape_ooxml_text(&macro_buf).trim().to_string();
                                let macro_name = if macro_trimmed.is_empty() {
                                    None
                                } else {
                                    Some(macro_trimmed)
                                };
                                let link_trimmed =
                                    unescape_ooxml_text(&link_buf).trim().to_string();
                                let mut linked_cell = if link_trimmed.is_empty() {
                                    None
                                } else {
                                    Some(link_trimmed)
                                };
                                if control_kind == FormControlKind::OptionButton {
                                    if has_first_button || linked_cell.is_some() {
                                        active_radio_link = linked_cell.clone();
                                    } else {
                                        linked_cell = active_radio_link.clone();
                                    }
                                } else {
                                    active_radio_link = None;
                                }
                                let hidden = style_attr
                                    .to_ascii_lowercase()
                                    .contains("visibility:hidden");
                                let name = if !alt_attr.trim().is_empty() {
                                    alt_attr.trim().to_string()
                                } else if !label.is_empty() {
                                    format!("{label} {next_id}")
                                } else if !id_attr.trim().is_empty() {
                                    id_attr.trim().to_string()
                                } else {
                                    format!("{} {next_id}", control_kind.to_vml_object_type())
                                };
                                let z_order = out.len() as u32;
                                out.push(DrawingObject {
                                    source: None,
                                    id: next_id,
                                    name,
                                    anchor,
                                    z_order,
                                    rotation_deg: 0.0,
                                    hidden,
                                    locked: false,
                                    kind: DrawingKind::FormControl {
                                        control_kind,
                                        label,
                                        macro_name,
                                        linked_cell,
                                        checked,
                                        value,
                                        min,
                                        max,
                                        step,
                                        input_range,
                                    },
                                });
                                next_id += 1;
                            } else {
                                // Non-form shapes (e.g. GBox GroupBox) terminate preceding radio groups.
                                active_radio_link = None;
                            }
                            active_tag = None;
                        }
                    }
                    "group" | "rect" | "roundrect" | "oval" | "line" | "polyline" | "curve"
                    | "arc"
                        if shape_depth > 0 =>
                    {
                        shape_depth -= 1;
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
}

fn decode_xml_attr_or_default(e: &quick_xml::events::BytesStart<'_>, attr: &str) -> String {
    get_attr(e, attr)
        .map(|s| unescape_ooxml_text(&s))
        .unwrap_or_default()
}

fn parse_external_link_xml(
    bytes: &[u8],
    name: &str,
    target: String,
    sst_ids: &[StringId],
    date_1904: bool,
) -> Result<crate::grid::ExternalWorkbookLink, GridError> {
    let mut sheet_names: Vec<String> = Vec::new();
    let mut cached_cells: HashMap<String, HashMap<CellCoord, crate::grid::CellValue>> =
        HashMap::new();
    let mut cur_sheet_id: Option<usize> = None;
    let mut cur_cell_coord: Option<CellCoord> = None;
    let mut cur_cell_type = String::from("n");
    let mut in_v = false;
    let mut v_buf = String::new();

    for_each_xml_event(bytes, "xl/externalLinks/externalLink.xml", |ev| {
        match ev {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "sheetName" => {
                        let s = decode_xml_attr_or_default(&e, "val");
                        if !s.is_empty() {
                            sheet_names.push(s);
                        }
                    }
                    "sheetData" => {
                        cur_sheet_id = get_attr_u32(&e, "sheetId").map(|v| v as usize);
                    }
                    "cell" => {
                        cur_cell_coord =
                            get_attr(&e, "r").and_then(|s| CellCoord::from_a1(s.trim()).ok());
                        cur_cell_type = get_attr(&e, "t").unwrap_or_else(|| "n".to_string());
                        v_buf.clear();
                    }
                    "v" if cur_cell_coord.is_some() => {
                        in_v = true;
                        v_buf.clear();
                    }
                    _ => {}
                }
            }
            Event::End(e) => match e.name().local_name().as_ref() {
                "sheetData" => cur_sheet_id = None,
                "v" if in_v => {
                    in_v = false;
                }
                "cell" => {
                    if let (Some(sid), Some(coord)) = (cur_sheet_id, cur_cell_coord.take()) {
                        if let Some(sname) = sheet_names.get(sid) {
                            let val = parse_external_cell_value(
                                &cur_cell_type,
                                &v_buf,
                                sst_ids,
                                date_1904,
                            );
                            if !matches!(val, crate::grid::CellValue::Empty) {
                                cached_cells
                                    .entry(sname.to_lowercase())
                                    .or_default()
                                    .insert(coord, val);
                            }
                        }
                    }
                    in_v = false;
                    v_buf.clear();
                }
                _ => {}
            },
            ref other if in_v => {
                push_xml_text_or_ref(&mut v_buf, other)?;
            }
            _ => {}
        }
        Ok(())
    })?;

    Ok(crate::grid::ExternalWorkbookLink {
        name: name.to_string(),
        target,
        sheet_names,
        cached_cells,
    })
}

fn parse_external_cell_value(
    cell_type: &str,
    v_raw: &str,
    _sst_ids: &[StringId],
    date_1904: bool,
) -> crate::grid::CellValue {
    let trimmed = v_raw.trim();
    match cell_type {
        "b" => crate::grid::CellValue::Bool(matches!(trimmed, "1" | "true" | "TRUE")),
        "e" => match ExcelError::parse(trimmed) {
            Some(err) => crate::grid::CellValue::Error(err),
            None => crate::grid::CellValue::Text(
                crate::formula::excel_formula_xll_calc::excel_escape_raw_str(&unescape_ooxml_text(
                    v_raw,
                )),
            ),
        },
        "str" | "s" | "inlineStr" => crate::grid::CellValue::Text(
            crate::formula::excel_formula_xll_calc::excel_escape_raw_str(&unescape_ooxml_text(
                v_raw,
            )),
        ),
        "d" => {
            if let Some(serial) = parse_iso8601_to_serial(trimmed, date_1904) {
                crate::grid::CellValue::Number(serial)
            } else {
                crate::grid::CellValue::Text(
                    crate::formula::excel_formula_xll_calc::excel_escape_raw_str(trimmed),
                )
            }
        }
        _ => {
            if trimmed.is_empty() {
                crate::grid::CellValue::Empty
            } else if let Ok(n) = trimmed.parse::<f64>() {
                if n.is_finite() {
                    crate::grid::CellValue::Number(if n == 0.0 { 0.0 } else { n })
                } else {
                    crate::grid::CellValue::Empty
                }
            } else {
                crate::grid::CellValue::Text(
                    crate::formula::excel_formula_xll_calc::excel_escape_raw_str(
                        &unescape_ooxml_text(v_raw),
                    ),
                )
            }
        }
    }
}

fn parse_workbook_doc_properties(
    cache: &OoxmlArchiveCache,
) -> crate::grid::WorkbookDocumentProperties {
    let mut props = crate::grid::WorkbookDocumentProperties::default();
    let find_part = |target_lower: &str| -> Option<&[u8]> {
        let matched = cache
            .part_names()
            .find(|p| normalize_zip_path(p).eq_ignore_ascii_case(target_lower))?;
        cache.get_part(matched)
    };
    let local_name_str = |s: &str| -> String { s.rsplit(':').next().unwrap_or(s).to_string() };

    if let Some(xml) = find_part("docprops/core.xml").and_then(decode_xml_to_utf8) {
        let mut reader = quick_xml::Reader::from_str(&xml);
        let mut buf = Vec::new();
        let mut cur_tag = String::new();
        let mut cur_text = String::new();
        while let Ok(ev) = reader.read_event_into(&mut buf) {
            match &ev {
                Event::Start(e) => {
                    cur_tag = local_name_str(e.name().as_ref());
                    cur_text.clear();
                }
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {
                    let _ = push_xml_text_or_ref(&mut cur_text, &ev);
                }
                Event::End(e) => {
                    let lname = local_name_str(e.name().as_ref());
                    if lname == cur_tag && !cur_text.is_empty() {
                        let val = Some(cur_text.clone());
                        match lname.as_str() {
                            "title" => props.title = val,
                            "subject" => props.subject = val,
                            "creator" => props.creator = val,
                            "keywords" => props.keywords = val,
                            "description" => props.description = val,
                            "category" => props.category = val,
                            "lastModifiedBy" => props.last_modified_by = val,
                            "contentStatus" => props.content_status = val,
                            "language" => props.language = val,
                            "version" => props.version = val,
                            "identifier" => props.identifier = val,
                            "lastPrinted" => props.last_printed = val,
                            "revision" => props.revision = val,
                            "created" => props.created_utc = val,
                            "modified" => props.modified_utc = val,
                            _ => {}
                        }
                    }
                    cur_tag.clear();
                    cur_text.clear();
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    if let Some(xml) = find_part("docprops/app.xml").and_then(decode_xml_to_utf8) {
        let mut reader = quick_xml::Reader::from_str(&xml);
        let mut buf = Vec::new();
        let mut cur_tag = String::new();
        let mut cur_text = String::new();
        while let Ok(ev) = reader.read_event_into(&mut buf) {
            match &ev {
                Event::Start(e) => {
                    cur_tag = local_name_str(e.name().as_ref());
                    cur_text.clear();
                }
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {
                    let _ = push_xml_text_or_ref(&mut cur_text, &ev);
                }
                Event::End(e) => {
                    let lname = local_name_str(e.name().as_ref());
                    if lname == cur_tag && !cur_text.is_empty() {
                        match lname.as_str() {
                            "Company" => props.company = Some(cur_text.clone()),
                            "Manager" => props.manager = Some(cur_text.clone()),
                            "HyperlinkBase" => props.hyperlink_base = Some(cur_text.clone()),
                            "Template" => props.template = Some(cur_text.clone()),
                            "DocSecurity" => {
                                if let Ok(v) = cur_text.trim().parse::<u32>() {
                                    props.doc_security = Some(v);
                                }
                            }
                            "ScaleCrop" => {
                                props.scale_crop = matches!(
                                    cur_text.trim().to_ascii_lowercase().as_str(),
                                    "true" | "1"
                                );
                            }
                            "SharedDoc" => {
                                props.shared_doc = matches!(
                                    cur_text.trim().to_ascii_lowercase().as_str(),
                                    "true" | "1"
                                );
                            }
                            "LinksUpToDate" => {
                                props.links_up_to_date = matches!(
                                    cur_text.trim().to_ascii_lowercase().as_str(),
                                    "true" | "1"
                                );
                            }
                            "HyperlinksChanged" => {
                                props.hyperlinks_changed = matches!(
                                    cur_text.trim().to_ascii_lowercase().as_str(),
                                    "true" | "1"
                                );
                            }
                            _ => {}
                        }
                    }
                    cur_tag.clear();
                    cur_text.clear();
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    if let Some(xml) = find_part("docprops/custom.xml").and_then(decode_xml_to_utf8) {
        let mut reader = quick_xml::Reader::from_str(&xml);
        let mut buf = Vec::new();
        let mut cur_prop_name: Option<String> = None;
        let mut cur_val_tag = String::new();
        let mut cur_text = String::new();
        while let Ok(ev) = reader.read_event_into(&mut buf) {
            match &ev {
                Event::Start(e) => {
                    let lname = local_name_str(e.name().as_ref());
                    if lname == "property" {
                        cur_prop_name = get_attr(e, "name");
                        cur_val_tag.clear();
                        cur_text.clear();
                    } else if cur_prop_name.is_some() {
                        cur_val_tag = lname;
                        cur_text.clear();
                    }
                }
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => {
                    if !cur_val_tag.is_empty() {
                        let _ = push_xml_text_or_ref(&mut cur_text, &ev);
                    }
                }
                Event::End(e) => {
                    let lname = local_name_str(e.name().as_ref());
                    if lname == "property" {
                        cur_prop_name = None;
                        cur_val_tag.clear();
                        cur_text.clear();
                    } else if let Some(ref pname) = cur_prop_name {
                        if lname == cur_val_tag {
                            let parsed = match lname.as_str() {
                                "i4" | "i2" | "int" => cur_text
                                    .trim()
                                    .parse::<i32>()
                                    .ok()
                                    .map(crate::grid::CustomPropertyValue::Int),
                                "r8" | "r4" => cur_text
                                    .trim()
                                    .parse::<f64>()
                                    .ok()
                                    .filter(|v| v.is_finite())
                                    .map(crate::grid::CustomPropertyValue::Float),
                                "bool" => Some(crate::grid::CustomPropertyValue::Bool(matches!(
                                    cur_text.trim().to_ascii_lowercase().as_str(),
                                    "true" | "1"
                                ))),
                                _ => Some(crate::grid::CustomPropertyValue::Text(cur_text.clone())),
                            };
                            if let Some(val) = parsed {
                                props.custom.insert(pname.clone(), val);
                            }
                            cur_val_tag.clear();
                            cur_text.clear();
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    props.dirty = false;
    props
}

fn parse_calc_chain_xml(bytes: &[u8]) -> Vec<crate::grid::CalcChainEntry> {
    let Some(xml) = decode_xml_to_utf8(bytes) else {
        return Vec::new();
    };
    let mut reader = quick_xml::Reader::from_str(&xml);
    let mut buf = Vec::new();
    let mut out = Vec::new();
    let mut cur_sheet_id = 1u32;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                let qn = e.name();
                let tag = qn.as_ref().rsplit(':').next().unwrap_or("");
                if tag == "c" {
                    let mut cell_ref = String::new();
                    let mut new_dep_level = false;
                    let mut is_array = false;
                    for a in e.attributes().flatten() {
                        let k = a.key.as_ref();
                        let v = a.value.as_ref().trim();
                        match k {
                            "r" => cell_ref = v.to_string(),
                            "i" => {
                                if let Ok(id) = v.parse::<u32>() {
                                    if id > 0 {
                                        cur_sheet_id = id;
                                    }
                                }
                            }
                            "l" => new_dep_level = v == "1",
                            "a" => is_array = v == "1",
                            _ => {}
                        }
                    }
                    if !cell_ref.is_empty() {
                        out.push(crate::grid::CalcChainEntry {
                            sheet_id: cur_sheet_id,
                            cell_ref,
                            new_dep_level,
                            is_array,
                        });
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    out
}

fn enrich_form_controls_from_ctrl_props(
    cache: &OoxmlArchiveCache,
    ctrl_paths: &[String],
    drawings: &mut [DrawingObject],
) {
    let form_indices: Vec<usize> = drawings
        .iter()
        .enumerate()
        .filter_map(|(i, d)| matches!(d.kind, DrawingKind::FormControl { .. }).then_some(i))
        .collect();
    for (pos, path) in ctrl_paths.iter().enumerate() {
        let Some(&d_idx) = form_indices.get(pos) else {
            break;
        };
        let Some(xml) = cache.get_part(path).and_then(decode_xml_to_utf8) else {
            continue;
        };
        let mut reader = quick_xml::Reader::from_str(&xml);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => {
                    let qn = e.name();
                    let tag = qn.as_ref().rsplit(':').next().unwrap_or("");
                    if tag == "formControlPr" {
                        if let DrawingKind::FormControl {
                            linked_cell,
                            checked,
                            value,
                            min,
                            max,
                            step,
                            input_range,
                            ..
                        } = &mut drawings[d_idx].kind
                        {
                            for a in e.attributes().flatten() {
                                let k = a.key.as_ref();
                                let v = a.value.as_ref().trim();
                                match k {
                                    "fmlaLink" if linked_cell.is_none() && !v.is_empty() => {
                                        *linked_cell = Some(v.to_string());
                                    }
                                    "fmlaRange" if input_range.is_none() && !v.is_empty() => {
                                        *input_range = Some(v.to_string());
                                    }
                                    "checked" => {
                                        *checked = v.eq_ignore_ascii_case("Checked");
                                    }
                                    "val" => {
                                        if let Ok(n) = v.parse::<i32>() {
                                            *value = n;
                                        }
                                    }
                                    "min" => {
                                        if let Ok(n) = v.parse::<i32>() {
                                            *min = n;
                                        }
                                    }
                                    "max" => {
                                        if let Ok(n) = v.parse::<i32>() {
                                            *max = n;
                                        }
                                    }
                                    "inc" => {
                                        if let Ok(n) = v.parse::<i32>() {
                                            *step = n.max(1);
                                        }
                                    }
                                    _ => {}
                                }
                            }
                        }
                        break;
                    }
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
            buf.clear();
        }
    }
}
