use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::io::{Cursor, Seek, Write};
use std::ops::ControlFlow;
use std::path::Path;

use quick_xml::events::{BytesDecl, BytesEnd, BytesStart, BytesText, Event};
use quick_xml::reader::Reader;
use quick_xml::Writer;
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

use crate::grid::{
    format_legacy_password_hash, format_sqref_str, normalize_custom_view_guid, AlignmentStyle,
    AutoFilterState, BorderEdge, BorderLineStyle, BorderWeight, BordersStyle, CalcMode, CellCoord,
    CellRecord, CfIconSetType, CfRuleKind, CfTextOperator, CfTimePeriod, Cfvo,
    ChartDisplayBlanksAs, ChartSpec, ConditionalFormatRule, CustomFilterOp, CustomSheetViewSpec,
    DefinedName, DrawingKind, DxfBorderEdge, DxfStyle, ExcelTable, FileSharingSpec, FillPattern,
    FillStyle, FilterColumnRule, FontStyle, GridError, HeaderFooterSpec, HorizontalAlign,
    MediaAsset, PageMarginsSpec, PageSetupSpec, PaperSize, PasswordVerifier, PersonRecord,
    PivotCache, PivotSlicer, PivotTable, PivotTimeline, PrintCommentsMode, PrintErrorsMode,
    PrintOrder, ProtectedRange, ProtectionStyle, RichTextRun, SheetProtection, SheetVisibility,
    SortOn, SortOrder, SortSpec, SparklineGroup, SparklineScale, SparklineType, StoredValue,
    TotalsCalculation, UnderlineStyle, ValidationAlertStyle, ValidationRule, ValidationType,
    VerticalAlign, WindowViewMode, Workbook, WorkbookProtection, Worksheet, DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT,
};
use crate::grid::{
    resolve_drawing_rect, AnchorKind, CfOperator, ExcelError, FormControlKind, EMU_PER_PX,
};
use crate::{MAX_COLS, MAX_ROWS};

use super::chartex_xml::{
    chartex_xml_for_save, is_saved_as_chartex, required_namespace, CT_CHARTEX, CT_CHART_COLORS,
    CT_CHART_STYLE, REL_CHART_COLORS, REL_CHART_STYLE,
};
use super::charts_xml::write_chart_xml;
use super::drawings_xml::{write_drawing_rels_xml, write_drawing_xml};
use super::pivot_xml::{
    write_pivot_cache_def_xml, write_pivot_cache_records_xml, write_pivot_table_xml,
    write_slicer_cache_xml, write_slicers_xml, write_timeline_cache_xml, write_timelines_xml,
    NS_X14, NS_X15, X14_SLICER_CACHES_EXT_URI, X14_SLICER_LIST_EXT_URI,
    X15_TIMELINE_CACHE_REFS_EXT_URI, X15_TIMELINE_REFS_EXT_URI,
};
use super::reader::parse_relationships;
use super::{
    decode_xml_to_utf8, escape_ooxml_text, escape_xml_text, get_attr, needs_xml_space_preserve,
    normalize_zip_path, px_to_ooxml_col_width, relative_rel_target, rels_path_for_part,
    reverse_builtin_num_fmt, row_height_px_to_pt, OoxmlArchiveCache, OoxmlSheetMeta,
};

const NS_MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

const REL_OFFICE_DOC: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const REL_WORKSHEET: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const REL_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const REL_SHARED_STRINGS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
const REL_THEME: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
const REL_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const REL_COMMENTS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const REL_TABLE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
const REL_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
const REL_VML_DRAWING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const REL_PIVOT_CACHE_DEF: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition";
const REL_PIVOT_CACHE_REC: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords";
const REL_PIVOT_TABLE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable";
const REL_SLICER_CACHE: &str = "http://schemas.microsoft.com/office/2007/relationships/slicerCache";
const REL_SLICER: &str = "http://schemas.microsoft.com/office/2007/relationships/slicer";
const REL_TIMELINE_CACHE: &str =
    "http://schemas.microsoft.com/office/2011/relationships/timelineCache";
const REL_TIMELINE: &str = "http://schemas.microsoft.com/office/2011/relationships/timeline";
const REL_VBA: &str = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const REL_EXTERNAL_LINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";
const REL_EXTERNAL_LINK_PATH: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
const REL_CORE_PROPS: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const REL_EXT_PROPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
const REL_CUSTOM_PROPS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
const REL_SHEET_CUSTOM_PROP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty";
const REL_SHEET_METADATA: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";
const REL_CALC_CHAIN: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain";
const REL_CTRL_PROP: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp";
const REL_IMAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const X14_DATA_VALIDATIONS_EXT_URI: &str = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
const NS_XDA: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const NS_X14_CTRL: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const NS_XDR_DRAW: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const NS_MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

const CT_XLSX_MAIN: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const CT_XLSM_MAIN: &str = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
const CT_XLTX_MAIN: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml";
const CT_XLTM_MAIN: &str = "application/vnd.ms-excel.template.macroEnabled.main+xml";
const CT_WORKSHEET: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const CT_STYLES: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
const CT_SST: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
const CT_COMMENTS: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const CT_TABLE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
const CT_DRAWING: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CT_VML_DRAWING: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";
const CT_CHART: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const CT_PIVOT_CACHE_DEF: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
const CT_PIVOT_CACHE_REC: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
const CT_PIVOT_TABLE: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
const CT_SLICER_CACHE: &str = "application/vnd.ms-excel.slicerCache+xml";
const CT_SLICER: &str = "application/vnd.ms-excel.slicer+xml";
const CT_TIMELINE_CACHE: &str = "application/vnd.ms-excel.timelineCache+xml";
const CT_TIMELINE: &str = "application/vnd.ms-excel.timeline+xml";
const CT_THEME: &str = "application/vnd.openxmlformats-officedocument.theme+xml";
const CT_RELS: &str = "application/vnd.openxmlformats-package.relationships+xml";
const CT_XML: &str = "application/xml";
const CT_VBA: &str = "application/vnd.ms-office.vbaProject";
const REL_PERSON: &str = "http://schemas.microsoft.com/office/2017/10/relationships/person";
const REL_THREADED_COMMENT: &str =
    "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const CT_PERSON: &str = "application/vnd.ms-excel.person+xml";
const CT_THREADED_COMMENTS: &str = "application/vnd.ms-excel.threadedcomments+xml";
const CT_DSIG_ORIGIN: &str = "application/vnd.openxmlformats-package.digital-signature-origin";
const CT_DSIG_XML: &str =
    "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
const CT_EXTERNAL_LINK: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
const CT_CORE_PROPS: &str = "application/vnd.openxmlformats-package.core-properties+xml";
const CT_EXT_PROPS: &str = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const CT_CUSTOM_PROPS: &str = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
const CT_SHEET_CUSTOM_PROP: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty";
const CT_SHEET_METADATA: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";
const CT_CALC_CHAIN: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml";
const CT_CTRL_PROP: &str = "application/vnd.ms-excel.controlproperties+xml";

/// Writes an unencrypted `Workbook` into an in-memory `.xlsx`/`.xlsm` ZIP archive byte buffer.
pub fn write_xlsx_bytes(wb: &Workbook) -> Result<Vec<u8>, GridError> {
    write_xlsx_bytes_impl(wb, false)
}

/// Writes a `Workbook` into memory, optionally encrypting into an MS-OFFCRYPTO Agile AES-256-CBC
/// OLE2 compound document when `password` is `Some(non_empty)`.
pub fn write_xlsx_bytes_with_password(
    wb: &Workbook,
    password: Option<&str>,
) -> Result<Vec<u8>, GridError> {
    let plain = write_xlsx_bytes_impl(wb, false)?;
    match password {
        Some(pw) if !pw.is_empty() => crate::crypto::encrypt_offcrypto_agile_xlsx(&plain, pw),
        _ => Ok(plain),
    }
}

/// Writes an unencrypted `Workbook` to disk as `.xlsx` or `.xlsm` (detected from path suffix or VBA cache).
pub fn write_xlsx_path(wb: &Workbook, path: &Path) -> Result<(), GridError> {
    write_xlsx_path_with_password(wb, path, None)
}

/// Writes a `Workbook` to disk as `.xlsx`, `.xlsm`, `.xltx`, or `.xltm`, optionally encrypting
/// when `password` is `Some(non_empty)`.
pub fn write_xlsx_path_with_password(
    wb: &Workbook,
    path: &Path,
    password: Option<&str>,
) -> Result<(), GridError> {
    let ext = path.extension().and_then(|e| e.to_str());
    let is_xlsm_hint =
        ext.is_some_and(|e| e.eq_ignore_ascii_case("xlsm") || e.eq_ignore_ascii_case("xltm"));
    let is_template_hint =
        ext.map(|e| e.eq_ignore_ascii_case("xltx") || e.eq_ignore_ascii_case("xltm"));
    let plain = write_xlsx_bytes_with_options(wb, is_xlsm_hint, is_template_hint)?;
    let out = match password {
        Some(pw) if !pw.is_empty() => crate::crypto::encrypt_offcrypto_agile_xlsx(&plain, pw)?,
        _ => plain,
    };
    crate::safe_write::write_file(path, &out)?;
    Ok(())
}

enum VmlOutput {
    Generated(String),
    Prebuilt { path: String, bytes: Vec<u8> },
}

impl VmlOutput {
    fn path(&self) -> &str {
        match self {
            Self::Generated(p) | Self::Prebuilt { path: p, .. } => p,
        }
    }
}

struct SheetPlan<'a> {
    index: usize,
    ws: &'a Worksheet,
    meta: Option<&'a OoxmlSheetMeta>,
    sheet_id: u32,
    rid: String,
    part_path: String,
    rels_path: String,
    comments_path: Option<String>,
    threaded_comments_path: Option<String>,
    vml_outputs: Vec<VmlOutput>,
    needs_new_vml: bool,
    drawing_path: Option<String>,
    drawing_rels_path: Option<String>,
    table_files: Vec<(&'a ExcelTable, String)>,
    pivot_table_files: Vec<(&'a PivotTable, String, String)>,
    slicer_file: Option<(Vec<&'a PivotSlicer>, String)>,
    timeline_file: Option<(Vec<&'a PivotTimeline>, String)>,
    custom_prop_files: Vec<(String, String, String)>,
    ctrl_prop_files: Vec<(&'a crate::grid::DrawingObject, usize, String)>,
    background_media_path: Option<String>,
    hf_vml_path: Option<String>,
    hf_vml_rels_path: Option<String>,
    hf_media_paths: Vec<(String, String, String, f64, f64)>,
}

struct PivotCachePlan<'a> {
    cache: &'a PivotCache,
    ooxml_cache_id: u32,
    def_path: String,
    def_rels_path: String,
    rec_path: String,
}

struct SlicerCachePlan<'a> {
    cache_name: String,
    primary: &'a PivotSlicer,
    slicers: Vec<&'a PivotSlicer>,
    path: String,
}

struct TimelineCachePlan<'a> {
    cache_name: String,
    primary: &'a PivotTimeline,
    timelines: Vec<&'a PivotTimeline>,
    path: String,
}

struct ExternalLinkPlan<'a> {
    link: &'a crate::grid::ExternalWorkbookLink,
    xml_path: String,
    rels_path: String,
}

struct PackagePlan<'a> {
    cache: Option<&'a OoxmlArchiveCache>,
    workbook_path: String,
    workbook_rels_path: String,
    styles_path: String,
    shared_strings_path: String,
    theme_path: Option<String>,
    emit_default_theme: bool,
    emit_default_core_props: bool,
    emit_default_app_props: bool,
    emit_custom_props: bool,
    vba_path: Option<String>,
    persons_path: Option<String>,
    metadata_path: Option<String>,
    file_formulas: FileFormulas,
    calc_chain_path: Option<String>,
    calc_chain_entries: Vec<crate::grid::CalcChainEntry>,
    is_macro_enabled: bool,
    is_template: bool,
    sheets: Vec<SheetPlan<'a>>,
    media_files: Vec<(&'a MediaAsset, String)>,
    media_path_by_id: HashMap<u32, (&'a MediaAsset, String)>,
    chart_files: Vec<(&'a ChartSpec, String)>,
    chart_path_by_id: HashMap<u32, String>,
    pivot_cache_files: Vec<PivotCachePlan<'a>>,
    pivot_cache_path_by_id: HashMap<u32, (String, u32)>,
    slicer_cache_files: Vec<SlicerCachePlan<'a>>,
    slicer_cache_name_by_id: HashMap<u32, String>,
    timeline_cache_files: Vec<TimelineCachePlan<'a>>,
    timeline_cache_name_by_id: HashMap<u32, String>,
    external_links: Vec<ExternalLinkPlan<'a>>,
    passthrough_parts: Vec<(&'a str, &'a [u8])>,
    existing_output_lower: HashSet<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum SstEntry {
    Plain(String),
    PlainWithPhonetic(String, String),
    Rich(Vec<RichTextRun>),
}

#[derive(Default)]
struct SstBuilder {
    entries: Vec<SstEntry>,
    index: HashMap<SstEntry, u32>,
    total_count: usize,
    /// Goes with the strings to every cell being written.
    file_formulas: FileFormulas,
}

/// A formula that an `.xlsx` file holds in another way than the workbook does.
struct FileFormula {
    /// Text for the file, when `@` or `#` have to be written as calls.
    text: Option<String>,
    is_array: bool,
}

/// By sheet name and cell; ordinary formulas are not listed.
type FileFormulas = HashMap<String, HashMap<CellCoord, FileFormula>>;

fn collect_file_formulas(wb: &Workbook) -> FileFormulas {
    let names = crate::formula::array_class::range_names(wb);
    let mut found = FileFormulas::new();
    for ws in wb.sheets() {
        let mut cells = HashMap::new();
        for (coord, rec) in ws.iter_records() {
            let Some(formula) = rec.formula.as_deref() else {
                continue;
            };
            if let Some((text, is_array)) = crate::formula::array_class::ooxml_text(formula, &names)
            {
                if text.is_some() || is_array {
                    cells.insert(coord, FileFormula { text, is_array });
                }
            }
        }
        if !cells.is_empty() {
            found.insert(ws.name().to_string(), cells);
        }
    }
    found
}

impl SstBuilder {
    fn intern(&mut self, s: &str) -> u32 {
        self.total_count += 1;
        let key = SstEntry::Plain(s.to_owned());
        if let Some(&id) = self.index.get(&key) {
            return id;
        }
        let id = self.entries.len() as u32;
        self.entries.push(key.clone());
        self.index.insert(key, id);
        id
    }

    fn intern_with_phonetic(&mut self, s: &str, phonetic: &str) -> u32 {
        self.total_count += 1;
        let key = SstEntry::PlainWithPhonetic(s.to_owned(), phonetic.to_owned());
        if let Some(&id) = self.index.get(&key) {
            return id;
        }
        let id = self.entries.len() as u32;
        self.entries.push(key.clone());
        self.index.insert(key, id);
        id
    }

    fn intern_rich(&mut self, runs: &[RichTextRun]) -> u32 {
        self.total_count += 1;
        let key = SstEntry::Rich(runs.to_vec());
        if let Some(&id) = self.index.get(&key) {
            return id;
        }
        let id = self.entries.len() as u32;
        self.entries.push(key.clone());
        self.index.insert(key, id);
        id
    }

    fn is_empty(&self) -> bool {
        self.entries.is_empty()
    }
}

/// Error text for a file. Excel refuses a workbook that has `#SPILL!` or `#CALC!` as a value.
pub(super) fn file_error_text(err: ExcelError) -> &'static str {
    match err {
        ExcelError::Spill | ExcelError::Calc => ExcelError::Value.as_str(),
        _ => err.as_str(),
    }
}

/// Style and colour parts beside `chartEx{n}.xml`: link type, content type, path and XML.
fn chartex_looks<'a>(
    chart: &'a ChartSpec,
    chart_path: &str,
) -> Vec<(&'static str, &'static str, String, &'a str)> {
    let Some(src) = chart
        .chartex
        .as_ref()
        .filter(|_| is_saved_as_chartex(chart))
    else {
        return Vec::new();
    };
    [
        (REL_CHART_STYLE, CT_CHART_STYLE, "styleEx", &src.style),
        (REL_CHART_COLORS, CT_CHART_COLORS, "colorsEx", &src.colors),
    ]
    .into_iter()
    .filter_map(|(rel, ct, name, xml)| {
        let path = chart_path.replacen("charts/chartEx", &format!("charts/{name}"), 1);
        Some((rel, ct, path, xml.as_deref()?))
    })
    .collect()
}

struct OutRel {
    id: String,
    rel_type: String,
    target: String,
    is_external: bool,
}

#[derive(Default)]
struct DxfRegistry {
    entries: Vec<DxfStyle>,
    index: HashMap<DxfStyle, u32>,
    wb_dxf_map: Vec<u32>,
    color_index: HashMap<(bool, u32), u32>,
}

impl DxfRegistry {
    fn intern_style(&mut self, mut style: DxfStyle) -> u32 {
        style.canonicalize();
        if let Some(&id) = self.index.get(&style) {
            return id;
        }
        let id = self.entries.len() as u32;
        if style.font.is_none() && style.borders.is_none() && style.num_fmt.is_none() {
            if let Some(ref fl) = style.fill {
                let single_solid = fl.pattern.is_none() || fl.pattern == Some(FillPattern::Solid);
                if single_solid {
                    let single_rgb = match (fl.fg_rgb, fl.bg_rgb) {
                        (Some(rgb), None) | (None, Some(rgb)) => Some(rgb),
                        (Some(fg), Some(bg)) if fg == bg => Some(fg),
                        _ => None,
                    };
                    if let Some(rgb) = single_rgb {
                        self.color_index.entry((false, rgb)).or_insert(id);
                    }
                }
            }
        }
        if style.fill.is_none() && style.borders.is_none() && style.num_fmt.is_none() {
            if let Some(ref f) = style.font {
                if f.name.is_none()
                    && f.bold.is_none()
                    && f.italic.is_none()
                    && f.underline.is_none()
                    && f.strikethrough.is_none()
                {
                    if let Some(rgb) = f.color_rgb {
                        self.color_index.entry((true, rgb)).or_insert(id);
                    }
                }
            }
        }
        self.entries.push(style.clone());
        self.index.insert(style, id);
        id
    }

    fn intern_color(&mut self, is_font: bool, rgb: u32) -> u32 {
        if let Some(&id) = self.color_index.get(&(is_font, rgb)) {
            return id;
        }
        let style = if is_font {
            DxfStyle {
                font: Some(crate::grid::DxfFont {
                    color_rgb: Some(rgb),
                    ..Default::default()
                }),
                ..Default::default()
            }
        } else {
            DxfStyle {
                fill: Some(crate::grid::DxfFill {
                    pattern: Some(FillPattern::Solid),
                    fg_rgb: Some(rgb),
                    bg_rgb: None,
                }),
                ..Default::default()
            }
        };
        let id = self.intern_style(style);
        self.color_index.entry((is_font, rgb)).or_insert(id);
        id
    }

    fn get_color(&self, is_font: bool, rgb: u32) -> Option<u32> {
        self.color_index.get(&(is_font, rgb)).copied()
    }

    fn try_map_wb_dxf(&self, id: Option<u32>) -> Option<u32> {
        id.and_then(|raw| self.wb_dxf_map.get(raw as usize).copied())
    }

    fn collect_from_af(&mut self, af: &AutoFilterState) {
        let mut cols: Vec<u16> = af.columns.keys().copied().collect();
        cols.sort_unstable();
        for cid in cols {
            if let FilterColumnRule::Color {
                target_rgb: Some(rgb),
                is_font,
            } = &af.columns[&cid]
            {
                self.intern_color(*is_font, *rgb);
            }
        }
        if let Some(ss) = &af.sort_state {
            self.collect_from_sort(ss);
        }
    }

    fn collect_from_sort(&mut self, ss: &SortSpec) {
        for k in &ss.keys {
            if let Some(rgb) = k.target_rgb {
                match k.sort_on {
                    SortOn::CellColor => {
                        self.intern_color(false, rgb);
                    }
                    SortOn::FontColor => {
                        self.intern_color(true, rgb);
                    }
                    SortOn::Values | SortOn::Icon => {}
                }
            }
        }
    }

    fn build(wb: &Workbook) -> Self {
        let mut reg = Self::default();
        for dxf in wb.dxfs().entries() {
            let mapped = reg.intern_style(dxf.clone());
            reg.wb_dxf_map.push(mapped);
        }
        for i in 0..wb.sheet_count() {
            let ws = wb.sheet_by_index(i);
            if let Some(af) = ws.auto_filter() {
                reg.collect_from_af(af);
            }
            if let Some(ss) = ws.sort_state() {
                reg.collect_from_sort(ss);
            }
            for tbl in ws.tables() {
                if let Some(af) = &tbl.auto_filter {
                    reg.collect_from_af(af);
                }
            }
        }
        reg
    }
}

fn write_xlsx_bytes_impl(wb: &Workbook, is_xlsm_hint: bool) -> Result<Vec<u8>, GridError> {
    write_xlsx_bytes_with_options(wb, is_xlsm_hint, None)
}

fn write_xlsx_bytes_with_options(
    wb: &Workbook,
    is_xlsm_hint: bool,
    is_template_hint: Option<bool>,
) -> Result<Vec<u8>, GridError> {
    let mut plan = build_package_plan_with_options(wb, is_xlsm_hint, is_template_hint);
    let dxf_reg = DxfRegistry::build(wb);
    let mut buf = Cursor::new(Vec::new());
    {
        let mut zw = ZipWriter::new(&mut buf);
        let opts =
            SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        let mut written_lower: HashSet<String> = HashSet::new();

        // 1. Styles
        start_unique_file(&mut zw, &plan.styles_path, opts, &mut written_lower)?;
        let custom_fmt_map = write_styles_xml(&mut zw, wb, &dxf_reg)?;

        // 2. Stream worksheets (populating SST) + per-sheet comments + per-sheet rels
        let mut sst = SstBuilder {
            file_formulas: std::mem::take(&mut plan.file_formulas),
            ..SstBuilder::default()
        };
        let active_tab = plan
            .cache
            .and_then(|c| c.active_tab)
            .filter(|&t| (t as usize) < plan.sheets.len())
            .unwrap_or(0) as usize;

        let chartex_by_id: HashMap<u32, (&'static str, &'static str)> = plan
            .chart_files
            .iter()
            .filter(|(chart, _)| is_saved_as_chartex(chart))
            .map(|(chart, _)| (chart.id, required_namespace(chart)))
            .collect();
        for sp in &plan.sheets {
            let sheet_rels = build_sheet_rels(plan.cache, sp, &plan.existing_output_lower)?;

            start_unique_file(&mut zw, &sp.part_path, opts, &mut written_lower)?;
            write_worksheet_xml(
                &mut zw,
                wb,
                sp,
                sp.index == active_tab,
                &sheet_rels,
                &mut sst,
                &dxf_reg,
            )?;

            if let Some(c_path) = sp.comments_path.as_deref() {
                start_unique_file(&mut zw, c_path, opts, &mut written_lower)?;
                write_comments_xml(&mut zw, sp.ws)?;
            }
            if let Some(tc_path) = sp.threaded_comments_path.as_deref() {
                start_unique_file(&mut zw, tc_path, opts, &mut written_lower)?;
                write_threaded_comments_xml(&mut zw, wb, sp.ws)?;
            }
            for vo in &sp.vml_outputs {
                start_unique_file(&mut zw, vo.path(), opts, &mut written_lower)?;
                match vo {
                    VmlOutput::Generated(_) => write_comments_vml(&mut zw, sp.ws)?,
                    VmlOutput::Prebuilt { bytes, .. } => {
                        zw.write_all(bytes)
                            .map_err(|e| GridError::Io(e.to_string()))?;
                    }
                }
            }
            if let (Some(hf_vml), Some(hf_rels)) =
                (sp.hf_vml_path.as_deref(), sp.hf_vml_rels_path.as_deref())
            {
                start_unique_file(&mut zw, hf_vml, opts, &mut written_lower)?;
                write_header_footer_vml(&mut zw, &sp.hf_media_paths)?;
                let mut rels_out = Vec::with_capacity(sp.hf_media_paths.len());
                for (i, (_, m_path, _, _, _)) in sp.hf_media_paths.iter().enumerate() {
                    rels_out.push(OutRel {
                        id: format!("rId{}", i + 1),
                        rel_type: REL_IMAGE.to_string(),
                        target: relative_rel_target(hf_vml, m_path),
                        is_external: false,
                    });
                }
                start_unique_file(&mut zw, hf_rels, opts, &mut written_lower)?;
                write_relationships_xml(&mut zw, &rels_out)?;
            }

            for (tbl, t_path) in &sp.table_files {
                start_unique_file(&mut zw, t_path, opts, &mut written_lower)?;
                write_table_xml(&mut zw, tbl, &dxf_reg)?;
            }

            if let Some(d_path) = sp.drawing_path.as_deref() {
                start_unique_file(&mut zw, d_path, opts, &mut written_lower)?;
                let sheet_slicers: &[&PivotSlicer] = sp
                    .slicer_file
                    .as_ref()
                    .map(|(sls, _)| sls.as_slice())
                    .unwrap_or(&[]);
                let sheet_timelines: &[&PivotTimeline] = sp
                    .timeline_file
                    .as_ref()
                    .map(|(tls, _)| tls.as_slice())
                    .unwrap_or(&[]);
                let d_rels = write_drawing_xml(
                    &mut zw,
                    sp.ws,
                    d_path,
                    &plan.media_path_by_id,
                    &plan.chart_path_by_id,
                    &chartex_by_id,
                    plan.cache.map(|c| &c.unmanaged_chart_targets),
                    sheet_slicers,
                    sheet_timelines,
                )?;
                if !d_rels.is_empty() {
                    if let Some(dr_path) = sp.drawing_rels_path.as_deref() {
                        start_unique_file(&mut zw, dr_path, opts, &mut written_lower)?;
                        write_drawing_rels_xml(&mut zw, &d_rels)?;
                    }
                }
            }

            for (pt, pt_path, pt_rels_path) in &sp.pivot_table_files {
                if let (Some(cache), Some((def_path, ooxml_cid))) = (
                    wb.get_pivot_cache(pt.cache_id),
                    plan.pivot_cache_path_by_id.get(&pt.cache_id),
                ) {
                    start_unique_file(&mut zw, pt_path, opts, &mut written_lower)?;
                    write_pivot_table_xml(
                        &mut zw,
                        wb,
                        pt,
                        cache,
                        *ooxml_cid,
                        Some(&custom_fmt_map),
                    )?;
                    start_unique_file(&mut zw, pt_rels_path, opts, &mut written_lower)?;
                    write_relationships_xml(
                        &mut zw,
                        &[OutRel {
                            id: "rId1".to_string(),
                            rel_type: REL_PIVOT_CACHE_DEF.to_string(),
                            target: relative_rel_target(pt_path, def_path),
                            is_external: false,
                        }],
                    )?;
                }
            }

            if let Some((ref slicers, ref s_path)) = sp.slicer_file {
                let pivot_name_by_id: HashMap<u32, String> = wb
                    .pivot_tables()
                    .iter()
                    .map(|p| (p.id, p.name.clone()))
                    .collect();
                start_unique_file(&mut zw, s_path, opts, &mut written_lower)?;
                write_slicers_xml(
                    &mut zw,
                    slicers,
                    &pivot_name_by_id,
                    &plan.slicer_cache_name_by_id,
                )?;
            }

            if let Some((ref timelines, ref t_path)) = sp.timeline_file {
                start_unique_file(&mut zw, t_path, opts, &mut written_lower)?;
                write_timelines_xml(&mut zw, timelines, &plan.timeline_cache_name_by_id)?;
            }

            for (_cp_name, cp_val, cp_path) in &sp.custom_prop_files {
                start_unique_file(&mut zw, cp_path, opts, &mut written_lower)?;
                let mut utf16le = Vec::with_capacity(cp_val.len() * 2);
                for u in cp_val.encode_utf16() {
                    utf16le.extend_from_slice(&u.to_le_bytes());
                }
                zw.write_all(&utf16le).map_err(xml_io_err)?;
            }

            for (ctrl_obj, _sid, ctrl_path) in &sp.ctrl_prop_files {
                start_unique_file(&mut zw, ctrl_path, opts, &mut written_lower)?;
                write_ctrl_prop_xml(&mut zw, ctrl_obj)?;
            }

            if !sheet_rels.rels.is_empty() {
                start_unique_file(&mut zw, &sp.rels_path, opts, &mut written_lower)?;
                write_relationships_xml(&mut zw, &sheet_rels.rels)?;
            }
        }

        for pc in &plan.pivot_cache_files {
            start_unique_file(&mut zw, &pc.def_path, opts, &mut written_lower)?;
            write_pivot_cache_def_xml(&mut zw, wb, pc.cache, "rId1", pc.ooxml_cache_id)?;
            start_unique_file(&mut zw, &pc.def_rels_path, opts, &mut written_lower)?;
            write_relationships_xml(
                &mut zw,
                &[OutRel {
                    id: "rId1".to_string(),
                    rel_type: REL_PIVOT_CACHE_REC.to_string(),
                    target: relative_rel_target(&pc.def_path, &pc.rec_path),
                    is_external: false,
                }],
            )?;
            start_unique_file(&mut zw, &pc.rec_path, opts, &mut written_lower)?;
            write_pivot_cache_records_xml(&mut zw, wb, pc.cache)?;
        }

        let sheet_id_by_name: HashMap<String, u32> = plan
            .sheets
            .iter()
            .map(|sp| (sp.ws.name().to_ascii_lowercase(), sp.sheet_id))
            .collect();
        for sc in &plan.slicer_cache_files {
            if let Some((_, ooxml_cid)) =
                plan.pivot_cache_path_by_id.get(&sc.primary.pivot_cache_id)
            {
                let target_pivots: Vec<&PivotTable> = wb
                    .pivot_tables()
                    .iter()
                    .filter(|p| sc.slicers.iter().any(|sl| sl.targets_pivot(p)))
                    .collect();
                start_unique_file(&mut zw, &sc.path, opts, &mut written_lower)?;
                write_slicer_cache_xml(
                    &mut zw,
                    wb,
                    sc.primary,
                    &sc.cache_name,
                    &target_pivots,
                    *ooxml_cid,
                    &sheet_id_by_name,
                )?;
            }
        }
        for tc in &plan.timeline_cache_files {
            if let Some((_, ooxml_cid)) =
                plan.pivot_cache_path_by_id.get(&tc.primary.pivot_cache_id)
            {
                let target_pivots: Vec<&PivotTable> = wb
                    .pivot_tables()
                    .iter()
                    .filter(|p| tc.timelines.iter().any(|tl| tl.targets_pivot(p)))
                    .collect();
                start_unique_file(&mut zw, &tc.path, opts, &mut written_lower)?;
                write_timeline_cache_xml(
                    &mut zw,
                    tc.primary,
                    &tc.cache_name,
                    wb.get_pivot_cache(tc.primary.pivot_cache_id),
                    *ooxml_cid,
                    &target_pivots,
                    &sheet_id_by_name,
                    wb.date_1904(),
                )?;
            }
        }

        for (chart, c_path) in &plan.chart_files {
            start_unique_file(&mut zw, c_path, opts, &mut written_lower)?;
            if !is_saved_as_chartex(chart) {
                write_chart_xml(&mut zw, wb, chart)?;
                continue;
            }
            zw.write_all(chartex_xml_for_save(wb, chart).as_bytes())?;
            let looks = chartex_looks(chart, c_path);
            for (_, _, path, xml) in &looks {
                start_unique_file(&mut zw, path, opts, &mut written_lower)?;
                zw.write_all(xml.as_bytes())?;
            }
            if !looks.is_empty() {
                let rels: Vec<OutRel> = looks
                    .iter()
                    .enumerate()
                    .map(|(i, (rel_type, _, path, _))| OutRel {
                        id: format!("rId{}", i + 1),
                        rel_type: rel_type.to_string(),
                        target: relative_rel_target(c_path, path),
                        is_external: false,
                    })
                    .collect();
                let rels_path = rels_path_for_part(c_path);
                start_unique_file(&mut zw, &rels_path, opts, &mut written_lower)?;
                write_relationships_xml(&mut zw, &rels)?;
            }
        }

        for (asset, m_path) in &plan.media_files {
            start_unique_file(&mut zw, m_path, opts, &mut written_lower)?;
            zw.write_all(&asset.bytes)?;
        }

        if !wb.data_model().is_empty() {
            let dm_bytes = wb.data_model().to_xml_bytes()?;
            start_unique_file(
                &mut zw,
                crate::grid::HMS_DATA_MODEL_PART,
                opts,
                &mut written_lower,
            )?;
            zw.write_all(&dm_bytes)?;
        } else {
            written_lower.insert(crate::grid::HMS_DATA_MODEL_PART.to_ascii_lowercase());
        }

        if let Some(vba) = wb.vba_project_info().filter(|p| p.has_custom_overlay()) {
            let vm_bytes = vba.to_custom_modules_xml_bytes()?;
            start_unique_file(
                &mut zw,
                crate::vba::HMS_VBA_MODULES_PART,
                opts,
                &mut written_lower,
            )?;
            zw.write_all(&vm_bytes)?;
        } else {
            written_lower.insert(crate::vba::HMS_VBA_MODULES_PART.to_ascii_lowercase());
        }

        if let Some(ref p_path) = plan.persons_path {
            start_unique_file(&mut zw, p_path, opts, &mut written_lower)?;
            write_persons_xml(&mut zw, wb)?;
        }

        if wb.has_any_ink_strokes() {
            let ink_bytes = wb.ink_annotations_to_xml_bytes()?;
            start_unique_file(
                &mut zw,
                crate::grid::HMS_INK_ANNOTATIONS_PART,
                opts,
                &mut written_lower,
            )?;
            zw.write_all(&ink_bytes)?;
        } else {
            written_lower.insert(crate::grid::HMS_INK_ANNOTATIONS_PART.to_ascii_lowercase());
        }

        if wb.is_change_tracking_enabled() || !wb.change_log().is_empty() {
            let tc_bytes = wb.track_changes_to_xml_bytes()?;
            start_unique_file(
                &mut zw,
                crate::grid::HMS_TRACK_CHANGES_PART,
                opts,
                &mut written_lower,
            )?;
            zw.write_all(&tc_bytes)?;
        } else {
            written_lower.insert(crate::grid::HMS_TRACK_CHANGES_PART.to_ascii_lowercase());
        }

        if !wb.custom_views().is_empty() {
            let cv_bytes = wb.custom_views_to_xml_bytes()?;
            start_unique_file(
                &mut zw,
                crate::grid::HMS_CUSTOM_VIEWS_PART,
                opts,
                &mut written_lower,
            )?;
            zw.write_all(&cv_bytes)?;
        } else {
            written_lower.insert(crate::grid::HMS_CUSTOM_VIEWS_PART.to_ascii_lowercase());
        }

        if let Some(ref mp) = plan.metadata_path {
            start_unique_file(&mut zw, mp, opts, &mut written_lower)?;
            write_dynamic_array_metadata_xml(&mut zw)?;
        }

        if let Some(ref ccp) = plan.calc_chain_path {
            start_unique_file(&mut zw, ccp, opts, &mut written_lower)?;
            write_calc_chain_xml(&mut zw, &plan.calc_chain_entries)?;
        }

        // 3. SharedStrings (emit when populated or cached package originally declared it)
        let emit_sst = !sst.is_empty()
            || plan
                .cache
                .and_then(|c| c.shared_strings_path.as_ref())
                .is_some();
        if emit_sst {
            start_unique_file(&mut zw, &plan.shared_strings_path, opts, &mut written_lower)?;
            write_shared_strings_xml(&mut zw, &sst)?;
        }

        for el in &plan.external_links {
            start_unique_file(&mut zw, &el.xml_path, opts, &mut written_lower)?;
            write_external_link_xml(&mut zw, el.link)?;
            let target = if el.link.target.is_empty() {
                el.link.name.as_str()
            } else {
                el.link.target.as_str()
            };
            let el_rels = vec![OutRel {
                id: "rId1".to_string(),
                rel_type: REL_EXTERNAL_LINK_PATH.to_string(),
                target: target.to_string(),
                is_external: true,
            }];
            start_unique_file(&mut zw, &el.rels_path, opts, &mut written_lower)?;
            write_relationships_xml(&mut zw, &el_rels)?;
        }

        // 4. Default theme & Office 16 docProps (when absent from cached source archive)
        if plan.emit_default_theme {
            if let Some(tp) = plan.theme_path.as_deref() {
                start_unique_file(&mut zw, tp, opts, &mut written_lower)?;
                write_default_theme_xml(&mut zw)?;
            }
        }
        if plan.emit_default_core_props {
            start_unique_file(&mut zw, "docProps/core.xml", opts, &mut written_lower)?;
            write_default_core_props_xml(&mut zw, wb)?;
        }
        if plan.emit_default_app_props {
            start_unique_file(&mut zw, "docProps/app.xml", opts, &mut written_lower)?;
            write_default_app_props_xml(&mut zw, wb, &plan)?;
        }
        if plan.emit_custom_props {
            start_unique_file(&mut zw, "docProps/custom.xml", opts, &mut written_lower)?;
            write_custom_props_xml(&mut zw, wb)?;
        }

        // 5. Workbook + workbook.xml.rels + _rels/.rels + [Content_Types].xml
        let wb_rels = build_workbook_rels(&plan, emit_sst)?;
        start_unique_file(&mut zw, &plan.workbook_path, opts, &mut written_lower)?;
        write_workbook_xml(&mut zw, wb, &plan, &wb_rels)?;

        start_unique_file(&mut zw, &plan.workbook_rels_path, opts, &mut written_lower)?;
        write_relationships_xml(&mut zw, &wb_rels.rels)?;

        let root_rels = build_root_rels(&plan)?;
        start_unique_file(&mut zw, "_rels/.rels", opts, &mut written_lower)?;
        write_relationships_xml(&mut zw, &root_rels)?;

        start_unique_file(&mut zw, "[Content_Types].xml", opts, &mut written_lower)?;
        write_content_types_xml(&mut zw, &plan, emit_sst)?;

        // 5. Untouched pass-through parts in original archive order
        for &(part_name, bytes) in &plan.passthrough_parts {
            let norm = normalize_zip_path(part_name);
            if norm.is_empty() || !written_lower.insert(norm.to_ascii_lowercase()) {
                continue;
            }
            zw.start_file(&norm, opts).map_err(zip_err)?;
            zw.write_all(bytes)?;
        }

        zw.finish().map_err(zip_err)?;
    }
    Ok(buf.into_inner())
}

fn start_unique_file<W: Write + Seek>(
    zw: &mut ZipWriter<W>,
    path: &str,
    opts: SimpleFileOptions,
    written_lower: &mut HashSet<String>,
) -> Result<(), GridError> {
    let norm = normalize_zip_path(path);
    let key = norm.to_ascii_lowercase();
    if !written_lower.insert(key) {
        return Err(GridError::Ooxml(format!(
            "duplicate archive part path '{norm}'"
        )));
    }
    zw.start_file(&norm, opts).map_err(zip_err)
}

fn build_package_plan_with_options<'a>(
    wb: &'a Workbook,
    is_xlsm_hint: bool,
    is_template_hint: Option<bool>,
) -> PackagePlan<'a> {
    let cache = wb.ooxml_cache();
    let workbook_path = cache
        .map(|c| normalize_zip_path(&c.workbook_path))
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| "xl/workbook.xml".to_string());
    let workbook_rels_path = rels_path_for_part(&workbook_path);
    let wb_dir = parent_dir(&workbook_path);

    let join_wb = |rel: &str| -> String {
        if wb_dir.is_empty() {
            rel.to_string()
        } else {
            format!("{wb_dir}/{rel}")
        }
    };

    let styles_path = cache
        .and_then(|c| c.styles_path.as_deref())
        .map(normalize_zip_path)
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| join_wb("styles.xml"));
    let shared_strings_path = cache
        .and_then(|c| c.shared_strings_path.as_deref())
        .map(normalize_zip_path)
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| join_wb("sharedStrings.xml"));
    let cached_theme_path = cache
        .and_then(|c| c.theme_path.as_deref())
        .map(normalize_zip_path)
        .filter(|p| !p.is_empty() && cache.is_some_and(|c| c.get_part(p).is_some()));
    let emit_default_theme = cached_theme_path.is_none();
    let theme_path = Some(cached_theme_path.unwrap_or_else(|| join_wb("theme/theme1.xml")));

    let vba_path = cache.and_then(|c| {
        c.part_names()
            .find(|p| p.eq_ignore_ascii_case("xl/vbaProject.bin"))
            .map(normalize_zip_path)
    });

    let is_template = is_template_hint.unwrap_or_else(|| {
        cache.is_some_and(|c| {
            c.content_types.overrides.iter().any(|(_, ct)| {
                ct.contains("spreadsheetml.template.main")
                    || ct.contains("ms-excel.template.macroEnabled")
            })
        })
    });
    let is_macro_enabled = is_xlsm_hint
        || (is_template_hint != Some(true)
            && (vba_path.is_some()
                || cache.is_some_and(|c| {
                    c.content_types
                        .overrides
                        .iter()
                        .any(|(_, ct)| ct.contains("macroEnabled"))
                })))
        || (is_template_hint == Some(true) && is_xlsm_hint && vba_path.is_some());
    let vba_path = if is_macro_enabled { vba_path } else { None };

    let mut replaced_lower: HashSet<String> = HashSet::new();
    if !is_macro_enabled {
        replaced_lower.insert("xl/vbaproject.bin".to_string());
    }
    for fixed in [
        "[Content_Types].xml",
        "_rels/.rels",
        &workbook_path,
        &workbook_rels_path,
        &styles_path,
        &shared_strings_path,
        "xl/calcChain.xml",
    ] {
        replaced_lower.insert(normalize_zip_path(fixed).to_ascii_lowercase());
    }
    if !wb_dir.is_empty() {
        replaced_lower.insert(format!("{wb_dir}/calcChain.xml").to_ascii_lowercase());
    }

    if let Some(c) = cache {
        for p in &c.managed_drawing_paths {
            replaced_lower.insert(p.clone());
        }
        for p in &c.managed_media_paths {
            replaced_lower.insert(p.clone());
        }
        for p in &c.managed_chart_paths {
            replaced_lower.insert(p.clone());
            replaced_lower.insert(rels_path_for_part(p).to_ascii_lowercase());
        }
        for p in &c.managed_pivot_cache_paths {
            replaced_lower.insert(p.clone());
            replaced_lower.insert(rels_path_for_part(p).to_ascii_lowercase());
        }
        for p in &c.managed_pivot_table_paths {
            replaced_lower.insert(p.clone());
            replaced_lower.insert(rels_path_for_part(p).to_ascii_lowercase());
        }
        for p in &c.managed_slicer_paths {
            replaced_lower.insert(p.clone());
            replaced_lower.insert(rels_path_for_part(p).to_ascii_lowercase());
        }
        for p in &c.managed_timeline_paths {
            replaced_lower.insert(p.clone());
            replaced_lower.insert(rels_path_for_part(p).to_ascii_lowercase());
        }
        if let Some(ref p) = c.managed_person_path {
            replaced_lower.insert(p.clone());
        }
        for p in &c.managed_threaded_comment_paths {
            replaced_lower.insert(p.clone());
        }
        let mut active_unmanaged_chart_paths: HashSet<String> = HashSet::new();
        for idx in 0..wb.sheet_count() {
            for d in wb.sheet_by_index(idx).drawings() {
                if let DrawingKind::ChartRef { chart_id } = d.kind {
                    if wb.get_chart(chart_id).is_none() {
                        if let Some(target) = c.unmanaged_chart_targets.get(&chart_id) {
                            active_unmanaged_chart_paths
                                .insert(normalize_zip_path(target).to_ascii_lowercase());
                        }
                    }
                }
            }
        }
        for target in c.unmanaged_chart_targets.values() {
            let low = normalize_zip_path(target).to_ascii_lowercase();
            if !active_unmanaged_chart_paths.contains(&low) {
                replaced_lower.insert(low.clone());
                replaced_lower.insert(rels_path_for_part(&low).to_ascii_lowercase());
            }
        }
        for meta in &c.sheet_metas {
            replaced_lower.insert(normalize_zip_path(&meta.part_path).to_ascii_lowercase());
            if let Some(rp) = &meta.rels_path {
                replaced_lower.insert(normalize_zip_path(rp).to_ascii_lowercase());
            }
            if let Some(cp) = &meta.comments_path {
                replaced_lower.insert(normalize_zip_path(cp).to_ascii_lowercase());
            }
            for tp in &meta.table_targets {
                replaced_lower.insert(normalize_zip_path(tp).to_ascii_lowercase());
            }
            for dp in &meta.drawing_targets {
                let norm_dp = normalize_zip_path(dp);
                replaced_lower.insert(norm_dp.to_ascii_lowercase());
                replaced_lower.insert(rels_path_for_part(&norm_dp).to_ascii_lowercase());
            }
            for ptp in &meta.pivot_table_targets {
                let norm_pt = normalize_zip_path(ptp);
                replaced_lower.insert(norm_pt.to_ascii_lowercase());
                replaced_lower.insert(rels_path_for_part(&norm_pt).to_ascii_lowercase());
            }
            for sp in &meta.slicer_targets {
                let norm_sp = normalize_zip_path(sp);
                replaced_lower.insert(norm_sp.to_ascii_lowercase());
                replaced_lower.insert(rels_path_for_part(&norm_sp).to_ascii_lowercase());
            }
            for tp in &meta.timeline_targets {
                let norm_tp = normalize_zip_path(tp);
                replaced_lower.insert(norm_tp.to_ascii_lowercase());
                replaced_lower.insert(rels_path_for_part(&norm_tp).to_ascii_lowercase());
            }
            for vp in &meta.legacy_drawing_targets {
                replaced_lower.insert(normalize_zip_path(vp).to_ascii_lowercase());
            }
        }
        let sheet_prefix = format!("{}/worksheets/", wb_dir).to_ascii_lowercase();
        let table_prefix = format!("{}/tables/", wb_dir).to_ascii_lowercase();
        let pcache_prefix = format!("{}/pivotcache/", wb_dir).to_ascii_lowercase();
        let ptable_prefix = format!("{}/pivottables/", wb_dir).to_ascii_lowercase();
        let scache_prefix = format!("{}/slicercaches/", wb_dir).to_ascii_lowercase();
        let slicer_prefix = format!("{}/slicers/", wb_dir).to_ascii_lowercase();
        let tcache_prefix = format!("{}/timelinecaches/", wb_dir).to_ascii_lowercase();
        let timeline_prefix = format!("{}/timelines/", wb_dir).to_ascii_lowercase();
        let person_prefix = format!("{}/persons/", wb_dir).to_ascii_lowercase();
        let tc_prefix = format!("{}/threadedcomments/", wb_dir).to_ascii_lowercase();
        let ext_prefix = format!("{}/externallinks/", wb_dir).to_ascii_lowercase();
        for p in c.part_names() {
            let low = normalize_zip_path(p).to_ascii_lowercase();
            if low.starts_with("xl/worksheets/")
                || low.starts_with("xl/tables/")
                || low.starts_with("xl/pivotcache/")
                || low.starts_with("xl/pivottables/")
                || low.starts_with("xl/slicercaches/")
                || low.starts_with("xl/slicers/")
                || low.starts_with("xl/timelinecaches/")
                || low.starts_with("xl/timelines/")
                || low.starts_with("xl/persons/")
                || low.starts_with("xl/threadedcomments/")
                || low.starts_with("xl/externallinks/")
                || (low.starts_with("xl/customproperty") && low.ends_with(".bin"))
                || (!wb_dir.is_empty()
                    && (low.starts_with(&sheet_prefix)
                        || low.starts_with(&table_prefix)
                        || low.starts_with(&pcache_prefix)
                        || low.starts_with(&ptable_prefix)
                        || low.starts_with(&scache_prefix)
                        || low.starts_with(&slicer_prefix)
                        || low.starts_with(&tcache_prefix)
                        || low.starts_with(&timeline_prefix)
                        || low.starts_with(&person_prefix)
                        || low.starts_with(&tc_prefix)
                        || low.starts_with(&ext_prefix)))
            {
                replaced_lower.insert(low);
            }
        }
    }
    replaced_lower.insert(crate::grid::HMS_INK_ANNOTATIONS_PART.to_ascii_lowercase());
    replaced_lower.insert(crate::grid::HMS_TRACK_CHANGES_PART.to_ascii_lowercase());
    replaced_lower.insert(crate::grid::HMS_CUSTOM_VIEWS_PART.to_ascii_lowercase());
    if wb.doc_properties().dirty {
        replaced_lower.insert("docprops/core.xml".to_string());
        replaced_lower.insert("docprops/app.xml".to_string());
        replaced_lower.insert("docprops/custom.xml".to_string());
    }

    let unmanaged_cache_lower: HashSet<String> = cache
        .map(|c| {
            c.part_names()
                .map(|p| normalize_zip_path(p).to_ascii_lowercase())
                .filter(|low| !replaced_lower.contains(low))
                .collect()
        })
        .unwrap_or_default();

    let mut used_meta = vec![false; cache.map_or(0, |c| c.sheet_metas.len())];
    let mut used_sheet_ids: HashSet<u32> = HashSet::new();
    let mut used_comments_lower: HashSet<String> = HashSet::new();
    let mut used_threaded_comments_lower: HashSet<String> = HashSet::new();
    let mut used_tables_lower: HashSet<String> = HashSet::new();
    let mut used_drawings_lower: HashSet<String> = HashSet::new();
    let mut used_vml_lower: HashSet<String> = HashSet::new();
    let mut next_threaded_comment_num = 1usize;
    let mut next_table_file_num = 1usize;
    let mut next_drawing_file_num = 1usize;
    let mut next_vml_file_num = 1usize;
    let mut next_pivot_table_num = 1usize;
    let mut next_slicer_file_num = 1usize;
    let mut next_timeline_file_num = 1usize;
    let mut next_custom_prop_file_num = 1usize;
    let mut next_ctrl_prop_file_num = 1usize;
    let mut next_sheet_id = 1u32;
    if let Some(c) = cache {
        for p in c.part_names() {
            let low = normalize_zip_path(p).to_ascii_lowercase();
            if low.contains("/ctrlprops/ctrlprop") || low.starts_with("ctrlprops/ctrlprop") {
                replaced_lower.insert(low);
            }
        }
    }

    let mut sheets = Vec::with_capacity(wb.sheet_count());
    for idx in 0..wb.sheet_count() {
        let ws = wb.sheet_by_index(idx);
        let meta = cache.and_then(|c| {
            c.sheet_metas
                .iter()
                .enumerate()
                .find(|(m_idx, m)| !used_meta[*m_idx] && m.name.eq_ignore_ascii_case(ws.name()))
                .map(|(m_idx, m)| {
                    used_meta[m_idx] = true;
                    m
                })
        });

        let sheet_id = match meta.map(|m| m.sheet_id) {
            Some(id) if id > 0 && used_sheet_ids.insert(id) => id,
            _ => {
                while used_sheet_ids.contains(&next_sheet_id) {
                    next_sheet_id += 1;
                }
                let id = next_sheet_id;
                used_sheet_ids.insert(id);
                next_sheet_id += 1;
                id
            }
        };

        let part_path = join_wb(&format!("worksheets/sheet{}.xml", idx + 1));
        let rels_path = rels_path_for_part(&part_path);
        replaced_lower.insert(part_path.to_ascii_lowercase());
        replaced_lower.insert(rels_path.to_ascii_lowercase());

        let comments_path = if ws.comments().is_empty() {
            None
        } else {
            let candidate = meta
                .and_then(|m| m.comments_path.as_deref())
                .map(normalize_zip_path)
                .filter(|p| {
                    !p.is_empty()
                        && !used_comments_lower.contains(&p.to_ascii_lowercase())
                        && !p.eq_ignore_ascii_case(&workbook_path)
                        && !p.eq_ignore_ascii_case(&styles_path)
                        && !p.eq_ignore_ascii_case(&shared_strings_path)
                })
                .unwrap_or_else(|| {
                    let mut n = 1usize;
                    loop {
                        let cand = join_wb(&format!("comments{n}.xml"));
                        let cand_low = cand.to_ascii_lowercase();
                        if !used_comments_lower.contains(&cand_low)
                            && !cand.eq_ignore_ascii_case(&workbook_path)
                            && !cand.eq_ignore_ascii_case(&styles_path)
                            && !cand.eq_ignore_ascii_case(&shared_strings_path)
                        {
                            break cand;
                        }
                        n += 1;
                    }
                });
            used_comments_lower.insert(candidate.to_ascii_lowercase());
            replaced_lower.insert(candidate.to_ascii_lowercase());
            Some(candidate)
        };

        let threaded_comments_path = if ws.threaded_comments().is_empty() {
            None
        } else {
            let cand = loop {
                let p = join_wb(&format!(
                    "threadedComments/threadedComment{next_threaded_comment_num}.xml"
                ));
                next_threaded_comment_num += 1;
                let low = p.to_ascii_lowercase();
                if used_threaded_comments_lower.insert(low.clone()) {
                    break p;
                }
            };
            replaced_lower.insert(cand.to_ascii_lowercase());
            Some(cand)
        };

        let form_controls_count = ws
            .drawings()
            .iter()
            .filter(|d| matches!(d.kind, DrawingKind::FormControl { .. }))
            .count();
        let has_form_controls = form_controls_count > 0;
        let needs_vml = comments_path.is_some() || has_form_controls;

        let mut vml_outputs: Vec<VmlOutput> = Vec::new();
        let mut has_note_capable_vml = false;
        if let (Some(c), Some(m)) = (cache, meta) {
            for vp in &m.legacy_drawing_targets {
                let norm_vp = normalize_zip_path(vp);
                if norm_vp.is_empty() {
                    continue;
                }
                let Some(orig_bytes) = c.get_part(&norm_vp) else {
                    continue;
                };
                let info = inspect_vml(orig_bytes);
                let forms_match =
                    !ws.form_controls_dirty() && info.form_shapes == form_controls_count;
                let notes_match = !ws.comments_dirty() && info.note_shapes == ws.comments().len();
                match info.kind {
                    VmlContentKind::ManagedOnly => {
                        if needs_vml && used_vml_lower.insert(norm_vp.to_ascii_lowercase()) {
                            replaced_lower.insert(norm_vp.to_ascii_lowercase());
                            has_note_capable_vml = true;
                            if notes_match && forms_match {
                                vml_outputs.push(VmlOutput::Prebuilt {
                                    path: norm_vp,
                                    bytes: orig_bytes.to_vec(),
                                });
                            } else {
                                vml_outputs.push(VmlOutput::Generated(norm_vp));
                            }
                        }
                    }
                    VmlContentKind::OtherOnly => {
                        if used_vml_lower.insert(norm_vp.to_ascii_lowercase()) {
                            replaced_lower.insert(norm_vp.to_ascii_lowercase());
                            if needs_vml
                                && !has_note_capable_vml
                                && (ws.comments_dirty() || ws.form_controls_dirty())
                            {
                                if info.other_shapes > 0 {
                                    let bytes = patch_vml_notes(orig_bytes, ws);
                                    has_note_capable_vml = true;
                                    vml_outputs.push(VmlOutput::Prebuilt {
                                        path: norm_vp,
                                        bytes,
                                    });
                                } else {
                                    has_note_capable_vml = true;
                                    vml_outputs.push(VmlOutput::Generated(norm_vp));
                                }
                            } else {
                                vml_outputs.push(VmlOutput::Prebuilt {
                                    path: norm_vp,
                                    bytes: orig_bytes.to_vec(),
                                });
                            }
                        }
                    }
                    VmlContentKind::Mixed => {
                        if used_vml_lower.insert(norm_vp.to_ascii_lowercase()) {
                            replaced_lower.insert(norm_vp.to_ascii_lowercase());
                            if needs_vml && !has_note_capable_vml {
                                has_note_capable_vml = true;
                                if notes_match && forms_match {
                                    vml_outputs.push(VmlOutput::Prebuilt {
                                        path: norm_vp,
                                        bytes: orig_bytes.to_vec(),
                                    });
                                } else {
                                    let bytes = patch_vml_notes(orig_bytes, ws);
                                    vml_outputs.push(VmlOutput::Prebuilt {
                                        path: norm_vp,
                                        bytes,
                                    });
                                }
                            } else {
                                let bytes = patch_vml_strip_managed(orig_bytes);
                                vml_outputs.push(VmlOutput::Prebuilt {
                                    path: norm_vp,
                                    bytes,
                                });
                            }
                        }
                    }
                }
            }
        }
        let needs_new_vml = needs_vml && !has_note_capable_vml;

        let mut sheet_slicers: Vec<&'a PivotSlicer> = wb
            .pivot_slicers()
            .iter()
            .filter(|s| {
                s.sheet.eq_ignore_ascii_case(ws.name())
                    && wb.get_pivot_cache(s.pivot_cache_id).is_some()
            })
            .collect();
        sheet_slicers.sort_by_key(|s| s.id);

        let mut sheet_timelines: Vec<&'a PivotTimeline> = wb
            .pivot_timelines()
            .iter()
            .filter(|t| {
                t.sheet.eq_ignore_ascii_case(ws.name())
                    && wb.get_pivot_cache(t.pivot_cache_id).is_some()
            })
            .collect();
        sheet_timelines.sort_by_key(|t| t.id);

        let has_drawingml_objects = !sheet_slicers.is_empty()
            || !sheet_timelines.is_empty()
            || ws
                .drawings()
                .iter()
                .any(|d| !matches!(d.kind, DrawingKind::FormControl { .. }));
        let (drawing_path, drawing_rels_path) = if !has_drawingml_objects {
            (None, None)
        } else {
            let d_path = loop {
                let cand = join_wb(&format!("drawings/drawing{next_drawing_file_num}.xml"));
                next_drawing_file_num += 1;
                let low = cand.to_ascii_lowercase();
                if !unmanaged_cache_lower.contains(&low) && used_drawings_lower.insert(low) {
                    break cand;
                }
            };
            let dr_path = rels_path_for_part(&d_path);
            replaced_lower.insert(d_path.to_ascii_lowercase());
            replaced_lower.insert(dr_path.to_ascii_lowercase());
            (Some(d_path), Some(dr_path))
        };

        let mut table_files = Vec::with_capacity(ws.tables().len());
        for tbl in ws.tables() {
            let cand = loop {
                let path = join_wb(&format!("tables/table{next_table_file_num}.xml"));
                next_table_file_num += 1;
                let low = path.to_ascii_lowercase();
                if used_tables_lower.insert(low) {
                    break path;
                }
            };
            replaced_lower.insert(cand.to_ascii_lowercase());
            table_files.push((tbl, cand));
        }

        let mut sheet_pivots: Vec<&'a PivotTable> = wb
            .pivot_tables()
            .iter()
            .filter(|pt| {
                pt.sheet.eq_ignore_ascii_case(ws.name())
                    && wb.get_pivot_cache(pt.cache_id).is_some()
            })
            .collect();
        sheet_pivots.sort_by_key(|pt| pt.id);
        let mut pivot_table_files = Vec::with_capacity(sheet_pivots.len());
        for pt in sheet_pivots {
            let pt_path = join_wb(&format!("pivotTables/pivotTable{next_pivot_table_num}.xml"));
            let pt_rels = rels_path_for_part(&pt_path);
            next_pivot_table_num += 1;
            replaced_lower.insert(pt_path.to_ascii_lowercase());
            replaced_lower.insert(pt_rels.to_ascii_lowercase());
            pivot_table_files.push((pt, pt_path, pt_rels));
        }

        let slicer_file = if sheet_slicers.is_empty() {
            None
        } else {
            let s_path = join_wb(&format!("slicers/slicer{next_slicer_file_num}.xml"));
            next_slicer_file_num += 1;
            replaced_lower.insert(s_path.to_ascii_lowercase());
            Some((sheet_slicers, s_path))
        };

        let timeline_file = if sheet_timelines.is_empty() {
            None
        } else {
            let t_path = join_wb(&format!("timelines/timeline{next_timeline_file_num}.xml"));
            next_timeline_file_num += 1;
            replaced_lower.insert(t_path.to_ascii_lowercase());
            Some((sheet_timelines, t_path))
        };

        let mut custom_prop_files = Vec::with_capacity(ws.custom_properties().len());
        for (cp_name, cp_val) in ws.custom_properties() {
            if cp_name.is_empty() {
                continue;
            }
            let cp_path = join_wb(&format!("customProperty{next_custom_prop_file_num}.bin"));
            next_custom_prop_file_num += 1;
            replaced_lower.insert(cp_path.to_ascii_lowercase());
            custom_prop_files.push((cp_name.clone(), cp_val.clone(), cp_path));
        }

        let ordered_forms = ordered_form_controls(ws);
        let mut ctrl_prop_files = Vec::with_capacity(ordered_forms.len());
        if !ordered_forms.is_empty() {
            let vml_sids: Vec<usize> = vml_outputs
                .iter()
                .find_map(|vo| match vo {
                    VmlOutput::Prebuilt { bytes, .. } => {
                        let ids = extract_vml_form_shape_ids(bytes);
                        if ids.len() == ordered_forms.len() {
                            Some(ids)
                        } else {
                            None
                        }
                    }
                    VmlOutput::Generated(_) => None,
                })
                .unwrap_or_else(|| {
                    let base = 1025usize + ws.comments().len();
                    (0..ordered_forms.len()).map(|i| base + i).collect()
                });
            for (i, d) in ordered_forms.into_iter().enumerate() {
                let sid = vml_sids
                    .get(i)
                    .copied()
                    .unwrap_or(1025 + ws.comments().len() + i);
                let cp_path = join_wb(&format!("ctrlProps/ctrlProp{next_ctrl_prop_file_num}.xml"));
                next_ctrl_prop_file_num += 1;
                replaced_lower.insert(cp_path.to_ascii_lowercase());
                ctrl_prop_files.push((d, sid, cp_path));
            }
        }

        sheets.push(SheetPlan {
            index: idx,
            ws,
            meta,
            sheet_id,
            rid: format!("rId{}", idx + 1),
            part_path,
            rels_path,
            comments_path,
            threaded_comments_path,
            vml_outputs,
            needs_new_vml,
            drawing_path,
            drawing_rels_path,
            table_files,
            pivot_table_files,
            slicer_file,
            timeline_file,
            custom_prop_files,
            ctrl_prop_files,
            background_media_path: None,
            hf_vml_path: None,
            hf_vml_rels_path: None,
            hf_media_paths: Vec::new(),
        });
    }

    for sp in &mut sheets {
        if sp.needs_new_vml {
            let v_path = loop {
                let cand = join_wb(&format!("drawings/vmlDrawing{next_vml_file_num}.vml"));
                next_vml_file_num += 1;
                let low = cand.to_ascii_lowercase();
                if !unmanaged_cache_lower.contains(&low) && used_vml_lower.insert(low) {
                    break cand;
                }
            };
            replaced_lower.insert(v_path.to_ascii_lowercase());
            sp.vml_outputs.push(VmlOutput::Generated(v_path));
        }
    }

    let mut active_media_ids: BTreeSet<u32> = BTreeSet::new();
    for sp in &sheets {
        if let Some(bg_mid) = sp.ws.background_image_media_id() {
            active_media_ids.insert(bg_mid);
        }
        for hf_pic in sp.ws.header_footer_pictures().values() {
            active_media_ids.insert(hf_pic.media_id);
        }
        for d in sp.ws.drawings() {
            if let DrawingKind::Picture { media_id, .. }
            | DrawingKind::CameraPicture { media_id, .. } = d.kind
            {
                active_media_ids.insert(media_id);
            }
        }
    }
    let mut media_files: Vec<(&'a MediaAsset, String)> = Vec::new();
    let mut media_path_by_id: HashMap<u32, (&'a MediaAsset, String)> = HashMap::new();
    let mut used_media_lower: HashSet<String> = HashSet::new();
    let mut next_media_num = 1usize;
    for mid in active_media_ids {
        if let Some(asset) = wb.get_media(mid) {
            let m_path = loop {
                let cand = join_wb(&format!("media/image{next_media_num}.{}", asset.extension));
                next_media_num += 1;
                let low = cand.to_ascii_lowercase();
                if !unmanaged_cache_lower.contains(&low) && used_media_lower.insert(low) {
                    break cand;
                }
            };
            replaced_lower.insert(m_path.to_ascii_lowercase());
            media_files.push((asset, m_path.clone()));
            media_path_by_id.insert(mid, (asset, m_path));
        }
    }
    for sp in &mut sheets {
        if let Some(bg_mid) = sp.ws.background_image_media_id() {
            if let Some((_, m_path)) = media_path_by_id.get(&bg_mid) {
                sp.background_media_path = Some(m_path.clone());
            }
        }
        if !sp.ws.header_footer_pictures().is_empty() {
            for (slot, spec) in sp.ws.header_footer_pictures() {
                if let Some((_, m_path)) = media_path_by_id.get(&spec.media_id) {
                    sp.hf_media_paths.push((
                        slot.clone(),
                        m_path.clone(),
                        spec.title.clone(),
                        spec.width_pt,
                        spec.height_pt,
                    ));
                }
            }
            if !sp.hf_media_paths.is_empty() {
                let v_path = loop {
                    let cand = join_wb(&format!("drawings/vmlDrawing{next_vml_file_num}.vml"));
                    next_vml_file_num += 1;
                    let low = cand.to_ascii_lowercase();
                    if !unmanaged_cache_lower.contains(&low) && used_vml_lower.insert(low) {
                        break cand;
                    }
                };
                let v_rels = rels_path_for_part(&v_path);
                replaced_lower.insert(v_path.to_ascii_lowercase());
                replaced_lower.insert(v_rels.to_ascii_lowercase());
                sp.hf_vml_path = Some(v_path);
                sp.hf_vml_rels_path = Some(v_rels);
            }
        }
    }

    let mut active_chart_ids: Vec<u32> = Vec::new();
    let mut seen_chart_ids: HashSet<u32> = HashSet::new();
    for sp in &sheets {
        for d in sp.ws.drawings() {
            if let DrawingKind::ChartRef { chart_id } = d.kind {
                if wb.get_chart(chart_id).is_some() && seen_chart_ids.insert(chart_id) {
                    active_chart_ids.push(chart_id);
                }
            }
        }
    }
    let mut chart_files: Vec<(&'a ChartSpec, String)> = Vec::new();
    let mut chart_path_by_id: HashMap<u32, String> = HashMap::new();
    let mut used_charts_lower: HashSet<String> = HashSet::new();
    let mut next_chart_num = 1usize;
    for cid in active_chart_ids {
        if let Some(chart) = wb.get_chart(cid) {
            let c_path = loop {
                let kind = if is_saved_as_chartex(chart) {
                    "chartEx"
                } else {
                    "chart"
                };
                let cand = join_wb(&format!("charts/{kind}{next_chart_num}.xml"));
                next_chart_num += 1;
                let low = cand.to_ascii_lowercase();
                if !unmanaged_cache_lower.contains(&low) && used_charts_lower.insert(low) {
                    break cand;
                }
            };
            replaced_lower.insert(c_path.to_ascii_lowercase());
            for (_, _, path, _) in chartex_looks(chart, &c_path) {
                replaced_lower.insert(path.to_ascii_lowercase());
            }
            chart_files.push((chart, c_path.clone()));
            chart_path_by_id.insert(cid, c_path);
        }
    }

    let mut active_cache_ids: BTreeSet<u32> = BTreeSet::new();
    for sp in &sheets {
        for (pt, _, _) in &sp.pivot_table_files {
            active_cache_ids.insert(pt.cache_id);
        }
        if let Some((ref sls, _)) = sp.slicer_file {
            for sl in sls {
                active_cache_ids.insert(sl.pivot_cache_id);
            }
        }
        if let Some((ref tls, _)) = sp.timeline_file {
            for tl in tls {
                active_cache_ids.insert(tl.pivot_cache_id);
            }
        }
    }
    let mut pivot_cache_files: Vec<PivotCachePlan<'a>> = Vec::new();
    let mut pivot_cache_path_by_id: HashMap<u32, (String, u32)> = HashMap::new();
    for (idx_c, cid) in active_cache_ids.into_iter().enumerate() {
        if let Some(pc) = wb.get_pivot_cache(cid) {
            let num = idx_c + 1;
            let ooxml_cid = num as u32;
            let def_path = join_wb(&format!("pivotCache/pivotCacheDefinition{num}.xml"));
            let def_rels_path = rels_path_for_part(&def_path);
            let rec_path = join_wb(&format!("pivotCache/pivotCacheRecords{num}.xml"));
            replaced_lower.insert(def_path.to_ascii_lowercase());
            replaced_lower.insert(def_rels_path.to_ascii_lowercase());
            replaced_lower.insert(rec_path.to_ascii_lowercase());
            pivot_cache_path_by_id.insert(cid, (def_path.clone(), ooxml_cid));
            pivot_cache_files.push(PivotCachePlan {
                cache: pc,
                ooxml_cache_id: ooxml_cid,
                def_path,
                def_rels_path,
                rec_path,
            });
        }
    }

    let mut active_slicers: Vec<&'a PivotSlicer> = sheets
        .iter()
        .filter_map(|sp| sp.slicer_file.as_ref())
        .flat_map(|(sls, _)| sls.iter().copied())
        .filter(|sl| pivot_cache_path_by_id.contains_key(&sl.pivot_cache_id))
        .collect();
    active_slicers.sort_by_key(|sl| sl.id);

    let selection_sets_match = |a: &Option<HashSet<String>>, b: &Option<HashSet<String>>| -> bool {
        match (a, b) {
            (None, None) => true,
            (Some(sa), Some(sb)) => {
                sa.iter()
                    .all(|ia| sb.iter().any(|ib| ia.eq_ignore_ascii_case(ib)))
                    && sb
                        .iter()
                        .all(|ib| sa.iter().any(|ia| ib.eq_ignore_ascii_case(ia)))
            }
            _ => false,
        }
    };
    let slicers_share_cache_schema = |a: &PivotSlicer, b: &PivotSlicer| -> bool {
        a.pivot_cache_id == b.pivot_cache_id
            && a.field_name.eq_ignore_ascii_case(&b.field_name)
            && a.cross_filter == b.cross_filter
            && a.sort_order == b.sort_order
            && selection_sets_match(&a.selected_items, &b.selected_items)
    };
    let reserved_cache_names: HashSet<String> = active_slicers
        .iter()
        .map(|s| s.cache_name.trim().to_ascii_lowercase())
        .filter(|s| !s.is_empty())
        .chain(
            wb.defined_names()
                .iter()
                .filter(|dn| dn.scope.is_none())
                .map(|dn| dn.name.to_ascii_lowercase()),
        )
        .collect();

    let mut slicer_cache_files: Vec<SlicerCachePlan<'a>> = Vec::new();
    let mut slicer_cache_idx_by_name: HashMap<String, usize> = HashMap::new();
    let mut slicer_cache_name_by_id: HashMap<u32, String> = HashMap::new();
    for sl in active_slicers {
        let base_name = if sl.cache_name.trim().is_empty() {
            let sanitized: String = sl
                .field_name
                .chars()
                .map(|c| if c.is_ascii_alphanumeric() { c } else { '_' })
                .collect();
            format!("Slicer_{sanitized}_{}", sl.id)
        } else {
            sl.cache_name.trim().to_string()
        };
        let base_low = base_name.to_ascii_lowercase();
        let chosen_name = if let Some(&existing_idx) = slicer_cache_idx_by_name.get(&base_low) {
            if slicers_share_cache_schema(slicer_cache_files[existing_idx].primary, sl) {
                slicer_cache_files[existing_idx].slicers.push(sl);
                slicer_cache_name_by_id
                    .insert(sl.id, slicer_cache_files[existing_idx].cache_name.clone());
                continue;
            }
            let mut suffix = 2usize;
            loop {
                let cand = format!("{base_name}_{suffix}");
                let cand_low = cand.to_ascii_lowercase();
                if !slicer_cache_idx_by_name.contains_key(&cand_low)
                    && !reserved_cache_names.contains(&cand_low)
                {
                    break cand;
                }
                suffix += 1;
            }
        } else {
            base_name
        };

        let num = slicer_cache_files.len() + 1;
        let sc_path = join_wb(&format!("slicerCaches/slicerCache{num}.xml"));
        replaced_lower.insert(sc_path.to_ascii_lowercase());
        slicer_cache_idx_by_name.insert(chosen_name.to_ascii_lowercase(), slicer_cache_files.len());
        slicer_cache_name_by_id.insert(sl.id, chosen_name.clone());
        slicer_cache_files.push(SlicerCachePlan {
            cache_name: chosen_name,
            primary: sl,
            slicers: vec![sl],
            path: sc_path,
        });
    }

    let mut active_timelines: Vec<&'a PivotTimeline> = sheets
        .iter()
        .filter_map(|sp| sp.timeline_file.as_ref())
        .flat_map(|(tls, _)| tls.iter().copied())
        .filter(|tl| pivot_cache_path_by_id.contains_key(&tl.pivot_cache_id))
        .collect();
    active_timelines.sort_by_key(|tl| tl.id);

    let timelines_share_cache_schema = |a: &PivotTimeline, b: &PivotTimeline| -> bool {
        a.pivot_cache_id == b.pivot_cache_id
            && a.field_name.eq_ignore_ascii_case(&b.field_name)
            && a.start_date == b.start_date
            && a.end_date == b.end_date
    };
    let reserved_tl_cache_names: HashSet<String> = reserved_cache_names
        .iter()
        .cloned()
        .chain(slicer_cache_idx_by_name.keys().cloned())
        .chain(
            active_timelines
                .iter()
                .map(|t| t.cache_name.trim().to_ascii_lowercase())
                .filter(|s| !s.is_empty()),
        )
        .collect();

    let mut timeline_cache_files: Vec<TimelineCachePlan<'a>> = Vec::new();
    let mut timeline_cache_idx_by_name: HashMap<String, usize> = HashMap::new();
    let mut timeline_cache_name_by_id: HashMap<u32, String> = HashMap::new();
    for tl in active_timelines {
        let base_name = if tl.cache_name.trim().is_empty() {
            let sanitized: String = tl
                .field_name
                .chars()
                .map(|c| if c.is_ascii_alphanumeric() { c } else { '_' })
                .collect();
            format!("NativeTimeline_{sanitized}_{}", tl.id)
        } else {
            tl.cache_name.trim().to_string()
        };
        let base_low = base_name.to_ascii_lowercase();
        let chosen_name = if let Some(&existing_idx) = timeline_cache_idx_by_name.get(&base_low) {
            if timelines_share_cache_schema(timeline_cache_files[existing_idx].primary, tl) {
                timeline_cache_files[existing_idx].timelines.push(tl);
                timeline_cache_name_by_id
                    .insert(tl.id, timeline_cache_files[existing_idx].cache_name.clone());
                continue;
            }
            let mut suffix = 2usize;
            loop {
                let cand = format!("{base_name}_{suffix}");
                let cand_low = cand.to_ascii_lowercase();
                if !timeline_cache_idx_by_name.contains_key(&cand_low)
                    && !reserved_tl_cache_names.contains(&cand_low)
                {
                    break cand;
                }
                suffix += 1;
            }
        } else if slicer_cache_idx_by_name.contains_key(&base_low) {
            let mut suffix = 2usize;
            loop {
                let cand = format!("{base_name}_{suffix}");
                let cand_low = cand.to_ascii_lowercase();
                if !timeline_cache_idx_by_name.contains_key(&cand_low)
                    && !reserved_tl_cache_names.contains(&cand_low)
                {
                    break cand;
                }
                suffix += 1;
            }
        } else {
            base_name
        };

        let num = timeline_cache_files.len() + 1;
        let tc_path = join_wb(&format!("timelineCaches/timelineCache{num}.xml"));
        replaced_lower.insert(tc_path.to_ascii_lowercase());
        timeline_cache_idx_by_name
            .insert(chosen_name.to_ascii_lowercase(), timeline_cache_files.len());
        timeline_cache_name_by_id.insert(tl.id, chosen_name.clone());
        timeline_cache_files.push(TimelineCachePlan {
            cache_name: chosen_name,
            primary: tl,
            timelines: vec![tl],
            path: tc_path,
        });
    }

    let has_any_threaded_comments = sheets.iter().any(|s| s.threaded_comments_path.is_some());
    let persons_path = if !wb.persons().is_empty() || has_any_threaded_comments {
        let p = join_wb("persons/person.xml");
        replaced_lower.insert(p.to_ascii_lowercase());
        Some(p)
    } else {
        None
    };

    let file_formulas = collect_file_formulas(wb);
    let has_arrays = file_formulas
        .values()
        .any(|sheet| sheet.values().any(|f| f.is_array));
    let metadata_path = if has_arrays || wb.has_any_dynamic_array_spills() {
        let p = join_wb("metadata.xml");
        replaced_lower.insert(p.to_ascii_lowercase());
        Some(p)
    } else {
        None
    };

    let sheet_ids_for_cc: Vec<u32> = sheets.iter().map(|s| s.sheet_id).collect();
    let calc_chain_entries = wb.collect_formula_calc_chain(&sheet_ids_for_cc);
    let calc_chain_path = if !calc_chain_entries.is_empty() {
        let p = join_wb("calcChain.xml");
        replaced_lower.insert(p.to_ascii_lowercase());
        Some(p)
    } else {
        None
    };

    let mut passthrough_parts = Vec::new();
    let mut existing_output_lower: HashSet<String> = HashSet::new();
    existing_output_lower.insert(workbook_path.to_ascii_lowercase());
    existing_output_lower.insert(styles_path.to_ascii_lowercase());
    existing_output_lower.insert(shared_strings_path.to_ascii_lowercase());
    if let Some(ref pp) = persons_path {
        existing_output_lower.insert(pp.to_ascii_lowercase());
    }
    if let Some(ref mp) = metadata_path {
        existing_output_lower.insert(mp.to_ascii_lowercase());
    }
    if let Some(ref ccp) = calc_chain_path {
        existing_output_lower.insert(ccp.to_ascii_lowercase());
    }
    for sp in &sheets {
        existing_output_lower.insert(sp.part_path.to_ascii_lowercase());
        if let Some(cp) = &sp.comments_path {
            existing_output_lower.insert(cp.to_ascii_lowercase());
        }
        if let Some(tcp) = &sp.threaded_comments_path {
            existing_output_lower.insert(tcp.to_ascii_lowercase());
        }
        for vo in &sp.vml_outputs {
            existing_output_lower.insert(vo.path().to_ascii_lowercase());
        }
        if let Some(ref hf_vml) = sp.hf_vml_path {
            existing_output_lower.insert(hf_vml.to_ascii_lowercase());
        }
        if let Some(ref hf_rels) = sp.hf_vml_rels_path {
            existing_output_lower.insert(hf_rels.to_ascii_lowercase());
        }
        if let Some(dp) = &sp.drawing_path {
            existing_output_lower.insert(dp.to_ascii_lowercase());
        }
        for (_, tp) in &sp.table_files {
            existing_output_lower.insert(tp.to_ascii_lowercase());
        }
        for (_, ptp, ptrp) in &sp.pivot_table_files {
            existing_output_lower.insert(ptp.to_ascii_lowercase());
            existing_output_lower.insert(ptrp.to_ascii_lowercase());
        }
        if let Some((_, ref s_path)) = sp.slicer_file {
            existing_output_lower.insert(s_path.to_ascii_lowercase());
        }
        if let Some((_, ref t_path)) = sp.timeline_file {
            existing_output_lower.insert(t_path.to_ascii_lowercase());
        }
        for (_, _, cp_path) in &sp.custom_prop_files {
            existing_output_lower.insert(cp_path.to_ascii_lowercase());
        }
        for (_, _, ctrl_path) in &sp.ctrl_prop_files {
            existing_output_lower.insert(ctrl_path.to_ascii_lowercase());
        }
    }
    for pc in &pivot_cache_files {
        existing_output_lower.insert(pc.def_path.to_ascii_lowercase());
        existing_output_lower.insert(pc.def_rels_path.to_ascii_lowercase());
        existing_output_lower.insert(pc.rec_path.to_ascii_lowercase());
    }
    for sc in &slicer_cache_files {
        existing_output_lower.insert(sc.path.to_ascii_lowercase());
    }
    for tc in &timeline_cache_files {
        existing_output_lower.insert(tc.path.to_ascii_lowercase());
    }
    for (chart, cp) in &chart_files {
        existing_output_lower.insert(cp.to_ascii_lowercase());
        for (_, _, path, _) in chartex_looks(chart, cp) {
            existing_output_lower.insert(path.to_ascii_lowercase());
        }
    }
    for (_, mp) in &media_files {
        existing_output_lower.insert(mp.to_ascii_lowercase());
    }

    let mut external_links = Vec::with_capacity(wb.external_links().len());
    for (idx, link) in wb.external_links().iter().enumerate() {
        let xml_path = join_wb(&format!("externalLinks/externalLink{}.xml", idx + 1));
        let rels_path = rels_path_for_part(&xml_path);
        replaced_lower.insert(xml_path.to_ascii_lowercase());
        replaced_lower.insert(rels_path.to_ascii_lowercase());
        existing_output_lower.insert(xml_path.to_ascii_lowercase());
        existing_output_lower.insert(rels_path.to_ascii_lowercase());
        external_links.push(ExternalLinkPlan {
            link,
            xml_path,
            rels_path,
        });
    }

    if let Some(c) = cache {
        let mut seen_pt = HashSet::new();
        for name in c.part_names() {
            let norm = normalize_zip_path(name);
            let low = norm.to_ascii_lowercase();
            if replaced_lower.contains(&low) || !seen_pt.insert(low.clone()) {
                continue;
            }
            if let Some(bytes) = c.get_part(name) {
                existing_output_lower.insert(low);
                passthrough_parts.push((name, bytes));
            }
        }
    }

    // Only synthesize default Office 16 docProps for brand-new workbooks (no existing OOXML cache)
    // or when workbook document properties were explicitly edited (`wb.doc_properties().dirty`).
    // Loaded archives preserve their original docProps via passthrough, and workbooks with explicit
    // custom parts or Document Inspector scrubbing must never have removed docProps re-injected.
    let emit_default_doc_props = cache.is_none() || wb.doc_properties().dirty;
    let emit_default_core_props =
        emit_default_doc_props && !existing_output_lower.contains("docprops/core.xml");
    let emit_default_app_props =
        emit_default_doc_props && !existing_output_lower.contains("docprops/app.xml");
    let emit_custom_props = !wb.doc_properties().custom.is_empty()
        && !existing_output_lower.contains("docprops/custom.xml");
    if emit_default_theme {
        if let Some(ref tp) = theme_path {
            existing_output_lower.insert(tp.to_ascii_lowercase());
        }
    }
    if emit_default_core_props {
        existing_output_lower.insert("docprops/core.xml".to_string());
    }
    if emit_default_app_props {
        existing_output_lower.insert("docprops/app.xml".to_string());
    }
    if emit_custom_props {
        existing_output_lower.insert("docprops/custom.xml".to_string());
    }

    PackagePlan {
        cache,
        workbook_path,
        workbook_rels_path,
        styles_path,
        shared_strings_path,
        theme_path,
        emit_default_theme,
        emit_default_core_props,
        emit_default_app_props,
        emit_custom_props,
        vba_path,
        persons_path,
        metadata_path,
        file_formulas,
        calc_chain_path,
        calc_chain_entries,
        is_macro_enabled,
        is_template,
        sheets,
        media_files,
        media_path_by_id,
        chart_files,
        chart_path_by_id,
        pivot_cache_files,
        pivot_cache_path_by_id,
        slicer_cache_files,
        slicer_cache_name_by_id,
        timeline_cache_files,
        timeline_cache_name_by_id,
        external_links,
        passthrough_parts,
        existing_output_lower,
    }
}

fn parent_dir(path: &str) -> &str {
    match path.rfind('/') {
        Some(idx) => &path[..idx],
        None => "",
    }
}

// ============================================================================
// xl/styles.xml
// ============================================================================

fn write_styles_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    dxf_reg: &DxfRegistry,
) -> Result<HashMap<String, u32>, GridError> {
    let styles = wb.styles();

    let mut custom_num_fmts: Vec<(u32, String)> = Vec::new();
    let mut custom_fmt_map: HashMap<String, u32> = HashMap::new();
    let mut next_custom_fmt_id = 164u32;

    let normal_font = styles.get(0).font.clone();
    let mut fonts: Vec<FontStyle> = vec![normal_font.clone()];
    let mut font_map: HashMap<FontStyle, u32> = HashMap::new();
    font_map.insert(normal_font, 0);

    // Mandatory Excel invariant: fills[0]=none, fills[1]=gray125; user fills >= 2.
    let mut user_fills: Vec<FillStyle> = Vec::new();
    let mut fill_map: HashMap<FillStyle, u32> = HashMap::new();

    // Mandatory Excel invariant: borders[0]=empty.
    let mut borders: Vec<BordersStyle> = vec![BordersStyle::default()];
    let mut border_map: HashMap<BordersStyle, u32> = HashMap::new();
    border_map.insert(BordersStyle::default(), 0);

    struct XfEntry {
        num_fmt_id: u32,
        font_id: u32,
        fill_id: u32,
        border_id: u32,
        xf_id: u32,
        alignment: AlignmentStyle,
        protection: ProtectionStyle,
        quote_prefix: bool,
    }

    let mut intern_style_parts = |cs: &crate::grid::CellStyle| -> (u32, u32, u32, u32) {
        let num_fmt_id = match reverse_builtin_num_fmt(&cs.num_format) {
            Some(id) => id,
            None => {
                if let Some(&id) = custom_fmt_map.get(&cs.num_format) {
                    id
                } else {
                    let id = next_custom_fmt_id;
                    next_custom_fmt_id += 1;
                    custom_fmt_map.insert(cs.num_format.clone(), id);
                    custom_num_fmts.push((id, cs.num_format.clone()));
                    id
                }
            }
        };

        let font_id = if let Some(&id) = font_map.get(&cs.font) {
            id
        } else {
            let id = fonts.len() as u32;
            fonts.push(cs.font.clone());
            font_map.insert(cs.font.clone(), id);
            id
        };

        let fill_id = if cs.fill.pattern == FillPattern::None {
            0
        } else if let Some(&id) = fill_map.get(&cs.fill) {
            id
        } else {
            let id = (user_fills.len() + 2) as u32;
            user_fills.push(cs.fill.clone());
            fill_map.insert(cs.fill.clone(), id);
            id
        };

        let border_id = if let Some(&id) = border_map.get(&cs.borders) {
            id
        } else {
            let id = borders.len() as u32;
            borders.push(cs.borders);
            border_map.insert(cs.borders, id);
            id
        };

        (num_fmt_id, font_id, fill_id, border_id)
    };

    let mut cell_style_xfs: Vec<XfEntry> = vec![XfEntry {
        num_fmt_id: 0,
        font_id: 0,
        fill_id: 0,
        border_id: 0,
        xf_id: 0,
        alignment: AlignmentStyle::default(),
        protection: ProtectionStyle::default(),
        quote_prefix: false,
    }];
    let mut named_style_xf_id: HashMap<String, u32> = HashMap::new();
    let mut emitted_named_styles: Vec<(&crate::grid::NamedCellStyleSpec, u32)> = Vec::new();
    for ns in wb.named_cell_styles() {
        let trimmed = ns.name.trim();
        if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("Normal") {
            continue;
        }
        let low = trimmed.to_ascii_lowercase();
        if named_style_xf_id.contains_key(&low) {
            continue;
        }
        let (num_fmt_id, font_id, fill_id, border_id) = intern_style_parts(&ns.style);
        let style_xf_idx = cell_style_xfs.len() as u32;
        cell_style_xfs.push(XfEntry {
            num_fmt_id,
            font_id,
            fill_id,
            border_id,
            xf_id: 0,
            alignment: ns.style.alignment,
            protection: ns.style.protection,
            quote_prefix: ns.style.quote_prefix,
        });
        named_style_xf_id.insert(low, style_xf_idx);
        emitted_named_styles.push((ns, style_xf_idx));
    }

    let mut cell_xfs = Vec::with_capacity(styles.len());
    for sid in 0..styles.len() {
        let cs = styles.get(sid as u32);
        let (num_fmt_id, font_id, fill_id, border_id) = intern_style_parts(cs);
        let xf_id = cs
            .named_style
            .as_deref()
            .and_then(|n| {
                named_style_xf_id
                    .get(&n.trim().to_ascii_lowercase())
                    .copied()
            })
            .unwrap_or(0);

        cell_xfs.push(XfEntry {
            num_fmt_id,
            font_id,
            fill_id,
            border_id,
            xf_id,
            alignment: cs.alignment,
            protection: cs.protection,
            quote_prefix: cs.quote_prefix,
        });
    }

    for pt in wb.pivot_tables() {
        for df in &pt.data_fields {
            if let Some(ref fmt) = df.num_format {
                if reverse_builtin_num_fmt(fmt).is_none() && !custom_fmt_map.contains_key(fmt) {
                    let id = next_custom_fmt_id;
                    next_custom_fmt_id += 1;
                    custom_fmt_map.insert(fmt.clone(), id);
                    custom_num_fmts.push((id, fmt.clone()));
                }
            }
        }
    }

    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    w.create_element("styleSheet")
        .with_attribute(("xmlns", NS_MAIN))
        .write_inner_content(|w| {
            if !custom_num_fmts.is_empty() {
                let cnt = custom_num_fmts.len().to_string();
                w.create_element("numFmts")
                    .with_attribute(("count", cnt.as_str()))
                    .write_inner_content(|w| {
                        for (id, code) in &custom_num_fmts {
                            let id_s = id.to_string();
                            w.create_element("numFmt")
                                .with_attribute(("numFmtId", id_s.as_str()))
                                .with_attribute(("formatCode", code.as_str()))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            let font_cnt = fonts.len().to_string();
            w.create_element("fonts")
                .with_attribute(("count", font_cnt.as_str()))
                .write_inner_content(|w| {
                    for f in &fonts {
                        write_font_elem(w, f)?;
                    }
                    Ok(())
                })?;

            let fill_cnt = (user_fills.len() + 2).to_string();
            w.create_element("fills")
                .with_attribute(("count", fill_cnt.as_str()))
                .write_inner_content(|w| {
                    w.create_element("fill").write_inner_content(|w| {
                        w.create_element("patternFill")
                            .with_attribute(("patternType", "none"))
                            .write_empty()?;
                        Ok(())
                    })?;
                    w.create_element("fill").write_inner_content(|w| {
                        w.create_element("patternFill")
                            .with_attribute(("patternType", "gray125"))
                            .write_empty()?;
                        Ok(())
                    })?;
                    for fill in &user_fills {
                        write_fill_elem(w, fill)?;
                    }
                    Ok(())
                })?;

            let border_cnt = borders.len().to_string();
            w.create_element("borders")
                .with_attribute(("count", border_cnt.as_str()))
                .write_inner_content(|w| {
                    for b in &borders {
                        write_border_elem(w, b)?;
                    }
                    Ok(())
                })?;

            let cstyle_xf_cnt = cell_style_xfs.len().to_string();
            w.create_element("cellStyleXfs")
                .with_attribute(("count", cstyle_xf_cnt.as_str()))
                .write_inner_content(|w| {
                    let default_align = AlignmentStyle::default();
                    let default_prot = ProtectionStyle::default();
                    for (idx, sxf) in cell_style_xfs.iter().enumerate() {
                        let nf = sxf.num_fmt_id.to_string();
                        let fn_s = sxf.font_id.to_string();
                        let fl_s = sxf.fill_id.to_string();
                        let bd_s = sxf.border_id.to_string();
                        let has_align = sxf.alignment != default_align;
                        let has_prot = sxf.protection != default_prot;
                        let mut elem = w
                            .create_element("xf")
                            .with_attribute(("numFmtId", nf.as_str()))
                            .with_attribute(("fontId", fn_s.as_str()))
                            .with_attribute(("fillId", fl_s.as_str()))
                            .with_attribute(("borderId", bd_s.as_str()));
                        if idx > 0 {
                            if sxf.num_fmt_id != 0 {
                                elem = elem.with_attribute(("applyNumberFormat", "1"));
                            }
                            if sxf.font_id != 0 {
                                elem = elem.with_attribute(("applyFont", "1"));
                            }
                            if sxf.fill_id != 0 {
                                elem = elem.with_attribute(("applyFill", "1"));
                            }
                            if sxf.border_id != 0 {
                                elem = elem.with_attribute(("applyBorder", "1"));
                            }
                            if has_align {
                                elem = elem.with_attribute(("applyAlignment", "1"));
                            }
                            if has_prot {
                                elem = elem.with_attribute(("applyProtection", "1"));
                            }
                        }
                        if has_align || has_prot {
                            elem.write_inner_content(|w| {
                                if has_align {
                                    write_alignment_elem(w, &sxf.alignment)?;
                                }
                                if has_prot {
                                    write_protection_elem(w, &sxf.protection)?;
                                }
                                Ok(())
                            })?;
                        } else {
                            elem.write_empty()?;
                        }
                    }
                    Ok(())
                })?;

            let xf_cnt = cell_xfs.len().to_string();
            w.create_element("cellXfs")
                .with_attribute(("count", xf_cnt.as_str()))
                .write_inner_content(|w| {
                    let default_align = AlignmentStyle::default();
                    let default_prot = ProtectionStyle::default();
                    for xf in &cell_xfs {
                        let nf = xf.num_fmt_id.to_string();
                        let fn_s = xf.font_id.to_string();
                        let fl_s = xf.fill_id.to_string();
                        let bd_s = xf.border_id.to_string();
                        let xf_id_s = xf.xf_id.to_string();
                        let has_align = xf.alignment != default_align;
                        let has_prot = xf.protection != default_prot;

                        let mut elem = w
                            .create_element("xf")
                            .with_attribute(("numFmtId", nf.as_str()))
                            .with_attribute(("fontId", fn_s.as_str()))
                            .with_attribute(("fillId", fl_s.as_str()))
                            .with_attribute(("borderId", bd_s.as_str()))
                            .with_attribute(("xfId", xf_id_s.as_str()));

                        if xf.num_fmt_id != 0 {
                            elem = elem.with_attribute(("applyNumberFormat", "1"));
                        }
                        if xf.font_id != 0 {
                            elem = elem.with_attribute(("applyFont", "1"));
                        }
                        if xf.fill_id != 0 {
                            elem = elem.with_attribute(("applyFill", "1"));
                        }
                        if xf.border_id != 0 {
                            elem = elem.with_attribute(("applyBorder", "1"));
                        }
                        if has_align {
                            elem = elem.with_attribute(("applyAlignment", "1"));
                        }
                        if has_prot {
                            elem = elem.with_attribute(("applyProtection", "1"));
                        }
                        if xf.quote_prefix {
                            elem = elem.with_attribute(("quotePrefix", "1"));
                        }
                        if has_align || has_prot {
                            elem.write_inner_content(|w| {
                                if has_align {
                                    write_alignment_elem(w, &xf.alignment)?;
                                }
                                if has_prot {
                                    write_protection_elem(w, &xf.protection)?;
                                }
                                Ok(())
                            })?;
                        } else {
                            elem.write_empty()?;
                        }
                    }
                    Ok(())
                })?;

            let cs_cnt = (1 + emitted_named_styles.len()).to_string();
            w.create_element("cellStyles")
                .with_attribute(("count", cs_cnt.as_str()))
                .write_inner_content(|w| {
                    w.create_element("cellStyle")
                        .with_attribute(("name", "Normal"))
                        .with_attribute(("xfId", "0"))
                        .with_attribute(("builtinId", "0"))
                        .write_empty()?;
                    for (ns, style_xf_id) in &emitted_named_styles {
                        let xid_s = style_xf_id.to_string();
                        let bid_s = ns.builtin_id.map(|b| b.to_string());
                        let mut el = w
                            .create_element("cellStyle")
                            .with_attribute(("name", ns.name.as_str()))
                            .with_attribute(("xfId", xid_s.as_str()));
                        if let Some(ref b) = bid_s {
                            el = el.with_attribute(("builtinId", b.as_str()));
                        }
                        if ns.custom_builtin {
                            el = el.with_attribute(("customBuiltin", "1"));
                        }
                        if ns.hidden {
                            el = el.with_attribute(("hidden", "1"));
                        }
                        el.write_empty()?;
                    }
                    Ok(())
                })?;

            let dxf_cnt = dxf_reg.entries.len().to_string();
            let dxfs_el = w
                .create_element("dxfs")
                .with_attribute(("count", dxf_cnt.as_str()));
            if dxf_reg.entries.is_empty() {
                dxfs_el.write_empty()?;
            } else {
                dxfs_el.write_inner_content(|w| {
                    for dxf in &dxf_reg.entries {
                        write_dxf_elem(w, dxf)?;
                    }
                    Ok(())
                })?;
            }

            if wb.default_table_style().is_some() || wb.default_pivot_style().is_some() {
                let mut ts = w
                    .create_element("tableStyles")
                    .with_attribute(("count", "0"));
                if let Some(dts) = wb.default_table_style() {
                    ts = ts.with_attribute(("defaultTableStyle", dts));
                }
                if let Some(dps) = wb.default_pivot_style() {
                    ts = ts.with_attribute(("defaultPivotStyle", dps));
                }
                ts.write_empty()?;
            }

            if !wb.indexed_palette_overrides().is_empty() || !wb.mru_colors().is_empty() {
                w.create_element("colors").write_inner_content(|w| {
                    if !wb.indexed_palette_overrides().is_empty() {
                        w.create_element("indexedColors").write_inner_content(|w| {
                            for (idx, &default_rgb) in
                                super::theme::DEFAULT_INDEXED_COLORS.iter().enumerate()
                            {
                                let rgb = wb
                                    .indexed_palette_overrides()
                                    .get(&(idx as u8))
                                    .copied()
                                    .unwrap_or(default_rgb);
                                let hex = format!("00{:06X}", rgb & 0x00FF_FFFF);
                                w.create_element("rgbColor")
                                    .with_attribute(("rgb", hex.as_str()))
                                    .write_empty()?;
                            }
                            Ok(())
                        })?;
                    }
                    if !wb.mru_colors().is_empty() {
                        w.create_element("mruColors").write_inner_content(|w| {
                            for &rgb in wb.mru_colors() {
                                let argb = argb_hex(rgb);
                                w.create_element("color")
                                    .with_attribute(("rgb", argb.as_str()))
                                    .write_empty()?;
                            }
                            Ok(())
                        })?;
                    }
                    Ok(())
                })?;
            }

            Ok(())
        })
        .map_err(xml_io_err)?;

    Ok(custom_fmt_map)
}

fn write_dxf_elem<W: Write>(w: &mut Writer<W>, dxf: &DxfStyle) -> std::io::Result<()> {
    if dxf.is_empty() {
        w.create_element("dxf").write_empty()?;
        return Ok(());
    }
    w.create_element("dxf").write_inner_content(|w| {
        if let Some(ref f) = dxf.font {
            w.create_element("font").write_inner_content(|w| {
                if let Some(b) = f.bold {
                    let mut el = w.create_element("b");
                    if !b {
                        el = el.with_attribute(("val", "0"));
                    }
                    el.write_empty()?;
                }
                if let Some(i) = f.italic {
                    let mut el = w.create_element("i");
                    if !i {
                        el = el.with_attribute(("val", "0"));
                    }
                    el.write_empty()?;
                }
                if let Some(s) = f.strikethrough {
                    let mut el = w.create_element("strike");
                    if !s {
                        el = el.with_attribute(("val", "0"));
                    }
                    el.write_empty()?;
                }
                if let Some(u) = f.underline {
                    match u {
                        UnderlineStyle::None => {
                            w.create_element("u")
                                .with_attribute(("val", "none"))
                                .write_empty()?;
                        }
                        UnderlineStyle::Single => {
                            w.create_element("u").write_empty()?;
                        }
                        UnderlineStyle::Double => {
                            w.create_element("u")
                                .with_attribute(("val", "double"))
                                .write_empty()?;
                        }
                        UnderlineStyle::SingleAccounting => {
                            w.create_element("u")
                                .with_attribute(("val", "singleAccounting"))
                                .write_empty()?;
                        }
                        UnderlineStyle::DoubleAccounting => {
                            w.create_element("u")
                                .with_attribute(("val", "doubleAccounting"))
                                .write_empty()?;
                        }
                    }
                }
                if let Some(rgb) = f.color_rgb {
                    let argb = argb_hex(rgb);
                    w.create_element("color")
                        .with_attribute(("rgb", argb.as_str()))
                        .write_empty()?;
                }
                if let Some(ref name) = f.name {
                    w.create_element("name")
                        .with_attribute(("val", name.as_str()))
                        .write_empty()?;
                }
                Ok(())
            })?;
        }

        if let Some(ref fmt) = dxf.num_fmt {
            let nfid = reverse_builtin_num_fmt(fmt).unwrap_or(164);
            let nfid_s = nfid.to_string();
            let esc = escape_ooxml_text(fmt);
            w.create_element("numFmt")
                .with_attribute(("numFmtId", nfid_s.as_str()))
                .with_attribute(("formatCode", esc.as_str()))
                .write_empty()?;
        }

        if let Some(ref fl) = dxf.fill {
            w.create_element("fill").write_inner_content(|w| {
                let mut pf = w.create_element("patternFill");
                if let Some(pat) = fl.pattern {
                    pf = pf.with_attribute(("patternType", fill_pattern_ooxml_str(pat)));
                } else if fl.fg_rgb.is_some() {
                    pf = pf.with_attribute(("patternType", "solid"));
                }
                if fl.fg_rgb.is_none() && fl.bg_rgb.is_none() {
                    pf.write_empty()?;
                } else {
                    pf.write_inner_content(|w| {
                        if let Some(fg) = fl.fg_rgb {
                            let argb = argb_hex(fg);
                            w.create_element("fgColor")
                                .with_attribute(("rgb", argb.as_str()))
                                .write_empty()?;
                        }
                        if let Some(bg) = fl.bg_rgb {
                            let argb = argb_hex(bg);
                            w.create_element("bgColor")
                                .with_attribute(("rgb", argb.as_str()))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
                }
                Ok(())
            })?;
        }

        if let Some(ref bd) = dxf.borders {
            let mut elem = w.create_element("border");
            if bd.diagonal_up.is_some() {
                elem = elem.with_attribute(("diagonalUp", "1"));
            }
            if bd.diagonal_down.is_some() {
                elem = elem.with_attribute(("diagonalDown", "1"));
            }
            elem.write_inner_content(|w| {
                if let Some(ref edge) = bd.left {
                    write_dxf_border_side(w, "left", edge)?;
                }
                if let Some(ref edge) = bd.right {
                    write_dxf_border_side(w, "right", edge)?;
                }
                if let Some(ref edge) = bd.top {
                    write_dxf_border_side(w, "top", edge)?;
                }
                if let Some(ref edge) = bd.bottom {
                    write_dxf_border_side(w, "bottom", edge)?;
                }
                if let Some(ref edge) = bd.diagonal_up.or(bd.diagonal_down) {
                    write_dxf_border_side(w, "diagonal", edge)?;
                }
                Ok(())
            })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn write_dxf_border_side<W: Write>(
    w: &mut Writer<W>,
    tag: &str,
    edge: &DxfBorderEdge,
) -> std::io::Result<()> {
    let mut elem = w.create_element(tag);
    if edge.line_style == Some(BorderLineStyle::None) {
        elem.with_attribute(("style", "none")).write_empty()?;
        return Ok(());
    }
    let style_str = if let Some(ls) = edge.line_style {
        border_style_ooxml_str(&BorderEdge {
            line_style: ls,
            weight: edge.weight.unwrap_or(BorderWeight::Thin),
            color_rgb: edge.color_rgb,
        })
    } else if edge.color_rgb.is_some() {
        Some("thin")
    } else {
        None
    };
    if let Some(st) = style_str {
        elem = elem.with_attribute(("style", st));
    }
    if let Some(rgb) = edge.color_rgb {
        let argb = argb_hex(rgb);
        elem.write_inner_content(|w| {
            w.create_element("color")
                .with_attribute(("rgb", argb.as_str()))
                .write_empty()?;
            Ok(())
        })?;
    } else {
        elem.write_empty()?;
    }
    Ok(())
}

fn write_font_elem<W: Write>(w: &mut Writer<W>, f: &FontStyle) -> std::io::Result<()> {
    w.create_element("font").write_inner_content(|w| {
        if f.bold {
            w.create_element("b").write_empty()?;
        }
        if f.italic {
            w.create_element("i").write_empty()?;
        }
        if f.strikethrough {
            w.create_element("strike").write_empty()?;
        }
        if f.outline {
            w.create_element("outline").write_empty()?;
        }
        if f.shadow {
            w.create_element("shadow").write_empty()?;
        }
        match f.vert_align {
            crate::grid::FontVertAlign::None => {}
            crate::grid::FontVertAlign::Superscript => {
                w.create_element("vertAlign")
                    .with_attribute(("val", "superscript"))
                    .write_empty()?;
            }
            crate::grid::FontVertAlign::Subscript => {
                w.create_element("vertAlign")
                    .with_attribute(("val", "subscript"))
                    .write_empty()?;
            }
        }
        match f.underline {
            UnderlineStyle::None => {}
            UnderlineStyle::Single => {
                w.create_element("u").write_empty()?;
            }
            UnderlineStyle::Double => {
                w.create_element("u")
                    .with_attribute(("val", "double"))
                    .write_empty()?;
            }
            UnderlineStyle::SingleAccounting => {
                w.create_element("u")
                    .with_attribute(("val", "singleAccounting"))
                    .write_empty()?;
            }
            UnderlineStyle::DoubleAccounting => {
                w.create_element("u")
                    .with_attribute(("val", "doubleAccounting"))
                    .write_empty()?;
            }
        }
        let sz_s = fmt_num(f.size);
        w.create_element("sz")
            .with_attribute(("val", sz_s.as_str()))
            .write_empty()?;
        if let Some(rgb) = f.color_rgb {
            let argb = argb_hex(rgb);
            w.create_element("color")
                .with_attribute(("rgb", argb.as_str()))
                .write_empty()?;
        }
        w.create_element("name")
            .with_attribute(("val", f.name.as_str()))
            .write_empty()?;
        if let Some(fam) = f.family {
            let fam_s = fam.to_string();
            w.create_element("family")
                .with_attribute(("val", fam_s.as_str()))
                .write_empty()?;
        }
        if let Some(cs) = f.charset {
            let cs_s = cs.to_string();
            w.create_element("charset")
                .with_attribute(("val", cs_s.as_str()))
                .write_empty()?;
        }
        if let Some(sch) = f.scheme {
            w.create_element("scheme")
                .with_attribute(("val", sch.as_ooxml_str()))
                .write_empty()?;
        }
        Ok(())
    })?;
    Ok(())
}

fn fill_pattern_ooxml_str(p: FillPattern) -> &'static str {
    match p {
        FillPattern::None => "none",
        FillPattern::Solid | FillPattern::Automatic => "solid",
        FillPattern::Gray75 => "darkGray",
        FillPattern::Gray50 => "mediumGray",
        FillPattern::Gray25 => "lightGray",
        FillPattern::Gray16 => "gray125",
        FillPattern::Gray8 => "gray0625",
        FillPattern::Horizontal => "darkHorizontal",
        FillPattern::Vertical => "darkVertical",
        FillPattern::Down => "darkDown",
        FillPattern::Up => "darkUp",
        FillPattern::Checker => "darkGrid",
        FillPattern::SemiGray75 => "darkTrellis",
        FillPattern::LightHorizontal => "lightHorizontal",
        FillPattern::LightVertical => "lightVertical",
        FillPattern::LightDown => "lightDown",
        FillPattern::LightUp => "lightUp",
        FillPattern::Grid => "lightGrid",
        FillPattern::CrissCross => "lightTrellis",
        FillPattern::LinearGradient | FillPattern::RectangularGradient => "solid",
    }
}

fn write_fill_elem<W: Write>(w: &mut Writer<W>, fill: &FillStyle) -> std::io::Result<()> {
    w.create_element("fill").write_inner_content(|w| {
        if matches!(
            fill.pattern,
            FillPattern::LinearGradient | FillPattern::RectangularGradient
        ) {
            let mut gf = w.create_element("gradientFill");
            let deg_s = fill.gradient_degree.to_string();
            if fill.pattern == FillPattern::RectangularGradient {
                gf = gf
                    .with_attribute(("type", "path"))
                    .with_attribute(("left", "0.5"))
                    .with_attribute(("right", "0.5"))
                    .with_attribute(("top", "0.5"))
                    .with_attribute(("bottom", "0.5"));
            } else if fill.gradient_degree != 0 {
                gf = gf.with_attribute(("degree", deg_s.as_str()));
            }
            gf.write_inner_content(|w| {
                let c0 = argb_hex(fill.fg_rgb.unwrap_or(0xFFFFFF));
                let c1 = argb_hex(fill.bg_rgb.unwrap_or(0x000000));
                w.create_element("stop")
                    .with_attribute(("position", "0"))
                    .write_inner_content(|w| {
                        w.create_element("color")
                            .with_attribute(("rgb", c0.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                w.create_element("stop")
                    .with_attribute(("position", "1"))
                    .write_inner_content(|w| {
                        w.create_element("color")
                            .with_attribute(("rgb", c1.as_str()))
                            .write_empty()?;
                        Ok(())
                    })?;
                Ok(())
            })?;
            return Ok(());
        }

        let pat_str = if fill.pattern == FillPattern::Automatic && fill.fg_rgb.is_none() {
            "none"
        } else {
            fill_pattern_ooxml_str(fill.pattern)
        };
        let pf = w
            .create_element("patternFill")
            .with_attribute(("patternType", pat_str));
        if fill.fg_rgb.is_none() && fill.bg_rgb.is_none() {
            pf.write_empty()?;
        } else {
            pf.write_inner_content(|w| {
                if let Some(fg) = fill.fg_rgb {
                    let argb = argb_hex(fg);
                    w.create_element("fgColor")
                        .with_attribute(("rgb", argb.as_str()))
                        .write_empty()?;
                }
                if let Some(bg) = fill.bg_rgb {
                    let argb = argb_hex(bg);
                    w.create_element("bgColor")
                        .with_attribute(("rgb", argb.as_str()))
                        .write_empty()?;
                }
                Ok(())
            })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn border_style_ooxml_str(edge: &BorderEdge) -> Option<&'static str> {
    match (edge.line_style, edge.weight) {
        (BorderLineStyle::None, _) => None,
        (BorderLineStyle::Continuous, BorderWeight::Hairline) => Some("hair"),
        (BorderLineStyle::Continuous, BorderWeight::Thin) => Some("thin"),
        (BorderLineStyle::Continuous, BorderWeight::Medium) => Some("medium"),
        (BorderLineStyle::Continuous, BorderWeight::Thick) => Some("thick"),
        (BorderLineStyle::Dot, _) => Some("dotted"),
        (BorderLineStyle::Dash, BorderWeight::Medium | BorderWeight::Thick) => Some("mediumDashed"),
        (BorderLineStyle::Dash, _) => Some("dashed"),
        (BorderLineStyle::DashDot, BorderWeight::Medium | BorderWeight::Thick) => {
            Some("mediumDashDot")
        }
        (BorderLineStyle::DashDot, _) => Some("dashDot"),
        (BorderLineStyle::DashDotDot, BorderWeight::Medium | BorderWeight::Thick) => {
            Some("mediumDashDotDot")
        }
        (BorderLineStyle::DashDotDot, _) => Some("dashDotDot"),
        (BorderLineStyle::SlantDashDot, _) => Some("slantDashDot"),
        (BorderLineStyle::Double, _) => Some("double"),
    }
}

fn write_border_side<W: Write>(
    w: &mut Writer<W>,
    tag: &str,
    edge: &BorderEdge,
) -> std::io::Result<()> {
    match border_style_ooxml_str(edge) {
        None => {
            w.create_element(tag).write_empty()?;
        }
        Some(style_str) => {
            let elem = w.create_element(tag).with_attribute(("style", style_str));
            if let Some(rgb) = edge.color_rgb {
                let argb = argb_hex(rgb);
                elem.write_inner_content(|w| {
                    w.create_element("color")
                        .with_attribute(("rgb", argb.as_str()))
                        .write_empty()?;
                    Ok(())
                })?;
            } else {
                elem.write_empty()?;
            }
        }
    }
    Ok(())
}

fn write_border_elem<W: Write>(w: &mut Writer<W>, b: &BordersStyle) -> std::io::Result<()> {
    let mut elem = w.create_element("border");
    let diag_up = b.diagonal_up.line_style != BorderLineStyle::None;
    let diag_down = b.diagonal_down.line_style != BorderLineStyle::None;
    if diag_up {
        elem = elem.with_attribute(("diagonalUp", "1"));
    }
    if diag_down {
        elem = elem.with_attribute(("diagonalDown", "1"));
    }
    let diag_edge = if diag_up {
        &b.diagonal_up
    } else {
        &b.diagonal_down
    };
    elem.write_inner_content(|w| {
        write_border_side(w, "left", &b.left)?;
        write_border_side(w, "right", &b.right)?;
        write_border_side(w, "top", &b.top)?;
        write_border_side(w, "bottom", &b.bottom)?;
        write_border_side(w, "diagonal", diag_edge)?;
        Ok(())
    })?;
    Ok(())
}

fn write_alignment_elem<W: Write>(
    w: &mut Writer<W>,
    align: &AlignmentStyle,
) -> std::io::Result<()> {
    let mut elem = w.create_element("alignment");
    let h_str = match align.horizontal {
        HorizontalAlign::General => None,
        HorizontalAlign::Left => Some("left"),
        HorizontalAlign::Center => Some("center"),
        HorizontalAlign::Right => Some("right"),
        HorizontalAlign::Fill => Some("fill"),
        HorizontalAlign::Justify => Some("justify"),
        HorizontalAlign::CenterAcrossSelection => Some("centerContinuous"),
        HorizontalAlign::Distributed => Some("distributed"),
    };
    if let Some(h) = h_str {
        elem = elem.with_attribute(("horizontal", h));
    }

    let v_str = match align.vertical {
        VerticalAlign::Bottom => None,
        VerticalAlign::Top => Some("top"),
        VerticalAlign::Center => Some("center"),
        VerticalAlign::Justify => Some("justify"),
        VerticalAlign::Distributed => Some("distributed"),
    };
    if let Some(v) = v_str {
        elem = elem.with_attribute(("vertical", v));
    }

    if align.wrap_text {
        elem = elem.with_attribute(("wrapText", "1"));
    }
    if align.shrink_to_fit {
        elem = elem.with_attribute(("shrinkToFit", "1"));
    }
    let indent_s;
    if align.indent > 0 {
        indent_s = align.indent.to_string();
        elem = elem.with_attribute(("indent", indent_s.as_str()));
    }
    let rot_s;
    if align.text_rotation != 0 {
        let raw_rot = if align.text_rotation == 255 {
            255
        } else if align.text_rotation < 0 {
            90 - align.text_rotation
        } else {
            align.text_rotation
        };
        rot_s = raw_rot.to_string();
        elem = elem.with_attribute(("textRotation", rot_s.as_str()));
    }
    if align.justify_last_line {
        elem = elem.with_attribute(("justifyLastLine", "1"));
    }
    let ro_s;
    if align.reading_order == 1 || align.reading_order == 2 {
        ro_s = align.reading_order.to_string();
        elem = elem.with_attribute(("readingOrder", ro_s.as_str()));
    }
    elem.write_empty()?;
    Ok(())
}

fn write_protection_elem<W: Write>(
    w: &mut Writer<W>,
    prot: &ProtectionStyle,
) -> std::io::Result<()> {
    let mut elem = w.create_element("protection");
    if !prot.locked {
        elem = elem.with_attribute(("locked", "0"));
    }
    if prot.hidden {
        elem = elem.with_attribute(("hidden", "1"));
    }
    elem.write_empty()?;
    Ok(())
}

// ============================================================================
// xl/sharedStrings.xml
// ============================================================================

fn write_shared_strings_xml<W: Write>(dest: &mut W, sst: &SstBuilder) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let total_s = sst.total_count.to_string();
    let unique_s = sst.entries.len().to_string();
    w.create_element("sst")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("count", total_s.as_str()))
        .with_attribute(("uniqueCount", unique_s.as_str()))
        .write_inner_content(|w| {
            for entry in &sst.entries {
                match entry {
                    SstEntry::Plain(s) => {
                        let escaped = escape_ooxml_text(s);
                        let preserve = needs_xml_space_preserve(s);
                        w.create_element("si").write_inner_content(|w| {
                            let mut t = w.create_element("t");
                            if preserve {
                                t = t.with_attribute(("xml:space", "preserve"));
                            }
                            t.write_text_content(BytesText::new(&escaped))?;
                            Ok(())
                        })?;
                    }
                    SstEntry::PlainWithPhonetic(s, ph) => {
                        let escaped = escape_ooxml_text(s);
                        let preserve = needs_xml_space_preserve(s);
                        let ph_esc = escape_ooxml_text(ph);
                        let eb_s = s.chars().count().max(1).to_string();
                        w.create_element("si").write_inner_content(|w| {
                            let mut t = w.create_element("t");
                            if preserve {
                                t = t.with_attribute(("xml:space", "preserve"));
                            }
                            t.write_text_content(BytesText::new(&escaped))?;
                            w.create_element("rPh")
                                .with_attribute(("sb", "0"))
                                .with_attribute(("eb", eb_s.as_str()))
                                .write_inner_content(|w| {
                                    w.create_element("t")
                                        .write_text_content(BytesText::new(&ph_esc))?;
                                    Ok(())
                                })?;
                            w.create_element("phoneticPr")
                                .with_attribute(("fontId", "0"))
                                .write_empty()?;
                            Ok(())
                        })?;
                    }
                    SstEntry::Rich(runs) => {
                        w.create_element("si").write_inner_content(|w| {
                            for run in runs {
                                let escaped = escape_ooxml_text(&run.text);
                                let preserve = needs_xml_space_preserve(&run.text);
                                w.create_element("r").write_inner_content(|w| {
                                    if run.has_formatting() {
                                        w.create_element("rPr").write_inner_content(|w| {
                                            if run.bold {
                                                w.create_element("b").write_empty()?;
                                            }
                                            if run.italic {
                                                w.create_element("i").write_empty()?;
                                            }
                                            if run.strike {
                                                w.create_element("strike").write_empty()?;
                                            }
                                            if run.underline {
                                                w.create_element("u").write_empty()?;
                                            }
                                            if run.vert_align != crate::grid::FontVertAlign::None {
                                                w.create_element("vertAlign")
                                                    .with_attribute((
                                                        "val",
                                                        run.vert_align.as_str(),
                                                    ))
                                                    .write_empty()?;
                                            }
                                            if let Some(sz_tenth) = run.font_size_tenth_pt {
                                                let sz_s = if sz_tenth % 10 == 0 {
                                                    (sz_tenth / 10).to_string()
                                                } else {
                                                    format!("{:.1}", f64::from(sz_tenth) / 10.0)
                                                };
                                                w.create_element("sz")
                                                    .with_attribute(("val", sz_s.as_str()))
                                                    .write_empty()?;
                                            }
                                            if let Some(ref argb) = run.color_argb {
                                                if !argb.is_empty() {
                                                    w.create_element("color")
                                                        .with_attribute(("rgb", argb.as_str()))
                                                        .write_empty()?;
                                                }
                                            }
                                            if let Some(ref fname) = run.font_name {
                                                if !fname.is_empty() {
                                                    w.create_element("rFont")
                                                        .with_attribute(("val", fname.as_str()))
                                                        .write_empty()?;
                                                }
                                            }
                                            Ok(())
                                        })?;
                                    }
                                    let mut t = w.create_element("t");
                                    if preserve {
                                        t = t.with_attribute(("xml:space", "preserve"));
                                    }
                                    t.write_text_content(BytesText::new(&escaped))?;
                                    Ok(())
                                })?;
                            }
                            Ok(())
                        })?;
                    }
                }
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

// ============================================================================
// xl/worksheets/sheet{i}.xml & comments & rels
// ============================================================================

struct BuiltSheetRels {
    rels: Vec<OutRel>,
    hyperlink_rids: HashMap<CellCoord, String>,
    drawing_rids: Vec<String>,
    legacy_drawing_rids: Vec<String>,
    table_rids: Vec<String>,
    slicer_rids: Vec<String>,
    timeline_rids: Vec<String>,
    custom_prop_rids: Vec<(String, String)>,
    ctrl_prop_rids: Vec<String>,
    background_image_rid: Option<String>,
    legacy_drawing_hf_rid: Option<String>,
}

fn build_sheet_rels(
    cache: Option<&OoxmlArchiveCache>,
    sp: &SheetPlan<'_>,
    existing_output_lower: &HashSet<String>,
) -> Result<BuiltSheetRels, GridError> {
    let mut rels = Vec::new();
    let mut hyperlink_rids = HashMap::new();
    let mut drawing_rids = Vec::new();
    let mut legacy_drawing_rids = Vec::new();
    let mut table_rids = Vec::new();
    let mut slicer_rids = Vec::new();
    let mut timeline_rids = Vec::new();
    let mut custom_prop_rids = Vec::new();
    let mut target_to_rid: HashMap<String, String> = HashMap::new();
    let mut seen_rel_targets: HashSet<(String, String)> = HashSet::new();
    let mut next_rid = 1u32;

    let mut links: Vec<(CellCoord, &str)> = sp
        .ws
        .hyperlinks()
        .iter()
        .filter(|(_, l)| !l.target.is_empty())
        .map(|(&c, l)| (c, l.target.as_str()))
        .collect();
    links.sort_by_key(|&(c, _)| (c.row, c.col));

    for (coord, target) in links {
        let rid = if let Some(existing) = target_to_rid.get(target) {
            existing.clone()
        } else {
            let rid = format!("rId{next_rid}");
            next_rid += 1;
            target_to_rid.insert(target.to_string(), rid.clone());
            seen_rel_targets.insert((REL_HYPERLINK.to_string(), target.to_string()));
            rels.push(OutRel {
                id: rid.clone(),
                rel_type: REL_HYPERLINK.to_string(),
                target: target.to_string(),
                is_external: true,
            });
            rid
        };
        hyperlink_rids.insert(coord, rid);
    }

    if let Some(c_path) = sp.comments_path.as_deref() {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, c_path);
        seen_rel_targets.insert((REL_COMMENTS.to_string(), target.to_ascii_lowercase()));
        rels.push(OutRel {
            id: rid,
            rel_type: REL_COMMENTS.to_string(),
            target,
            is_external: false,
        });
    }

    if let Some(tc_path) = sp.threaded_comments_path.as_deref() {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, tc_path);
        seen_rel_targets.insert((
            REL_THREADED_COMMENT.to_string(),
            target.to_ascii_lowercase(),
        ));
        rels.push(OutRel {
            id: rid,
            rel_type: REL_THREADED_COMMENT.to_string(),
            target,
            is_external: false,
        });
    }

    for (_, t_path) in &sp.table_files {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, t_path);
        seen_rel_targets.insert((REL_TABLE.to_string(), target.to_ascii_lowercase()));
        table_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_TABLE.to_string(),
            target,
            is_external: false,
        });
    }

    if let Some(d_path) = sp.drawing_path.as_deref() {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, d_path);
        seen_rel_targets.insert((REL_DRAWING.to_string(), target.to_ascii_lowercase()));
        drawing_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_DRAWING.to_string(),
            target,
            is_external: false,
        });
    }

    for vo in &sp.vml_outputs {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, vo.path());
        seen_rel_targets.insert((REL_VML_DRAWING.to_string(), target.to_ascii_lowercase()));
        legacy_drawing_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_VML_DRAWING.to_string(),
            target,
            is_external: false,
        });
    }

    for (_, pt_path, _) in &sp.pivot_table_files {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, pt_path);
        seen_rel_targets.insert((REL_PIVOT_TABLE.to_string(), target.to_ascii_lowercase()));
        rels.push(OutRel {
            id: rid,
            rel_type: REL_PIVOT_TABLE.to_string(),
            target,
            is_external: false,
        });
    }

    if let Some((_, ref s_path)) = sp.slicer_file {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, s_path);
        seen_rel_targets.insert((REL_SLICER.to_string(), target.to_ascii_lowercase()));
        slicer_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_SLICER.to_string(),
            target,
            is_external: false,
        });
    }

    if let Some((_, ref t_path)) = sp.timeline_file {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, t_path);
        seen_rel_targets.insert((REL_TIMELINE.to_string(), target.to_ascii_lowercase()));
        timeline_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_TIMELINE.to_string(),
            target,
            is_external: false,
        });
    }

    for (cp_name, _, cp_path) in &sp.custom_prop_files {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, cp_path);
        seen_rel_targets.insert((
            REL_SHEET_CUSTOM_PROP.to_string(),
            target.to_ascii_lowercase(),
        ));
        custom_prop_rids.push((cp_name.clone(), rid.clone()));
        rels.push(OutRel {
            id: rid,
            rel_type: REL_SHEET_CUSTOM_PROP.to_string(),
            target,
            is_external: false,
        });
    }

    let mut ctrl_prop_rids = Vec::with_capacity(sp.ctrl_prop_files.len());
    for (_, _, ctrl_path) in &sp.ctrl_prop_files {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, ctrl_path);
        seen_rel_targets.insert((REL_CTRL_PROP.to_string(), target.to_ascii_lowercase()));
        ctrl_prop_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_CTRL_PROP.to_string(),
            target,
            is_external: false,
        });
    }

    let mut background_image_rid = None;
    if let Some(ref bg_path) = sp.background_media_path {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, bg_path);
        seen_rel_targets.insert((REL_IMAGE.to_string(), target.to_ascii_lowercase()));
        background_image_rid = Some(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_IMAGE.to_string(),
            target,
            is_external: false,
        });
    }

    let mut legacy_drawing_hf_rid = None;
    if let Some(ref hf_vml) = sp.hf_vml_path {
        let rid = format!("rId{next_rid}");
        next_rid += 1;
        let target = relative_rel_target(&sp.part_path, hf_vml);
        seen_rel_targets.insert((REL_VML_DRAWING.to_string(), target.to_ascii_lowercase()));
        legacy_drawing_hf_rid = Some(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_VML_DRAWING.to_string(),
            target,
            is_external: false,
        });
    }

    // Preserve unknown non-hyperlink/non-comments/non-table/non-drawing/non-pivot/non-slicer sheet relationships whose targets remain
    if let (Some(c), Some(meta)) = (cache, sp.meta) {
        if let Some(orig_rels_path) = meta.rels_path.as_deref() {
            if let Some(raw_rels) = c.get_part(orig_rels_path) {
                for rel in parse_relationships(&meta.part_path, raw_rels)? {
                    if rel.rel_type.ends_with("/hyperlink")
                        || rel.rel_type.ends_with("/comments")
                        || rel.rel_type.ends_with("/threadedComment")
                        || rel.rel_type.ends_with("/table")
                        || rel.rel_type.ends_with("/drawing")
                        || rel.rel_type.ends_with("/vmlDrawing")
                        || rel.rel_type.ends_with("/pivotTable")
                        || rel.rel_type.ends_with("/slicer")
                        || rel.rel_type.ends_with("/timeline")
                        || rel.rel_type.ends_with("/customProperty")
                        || rel.rel_type.ends_with("/ctrlProp")
                        || (sp.background_media_path.is_some() && rel.rel_type.ends_with("/image"))
                    {
                        continue;
                    }
                    let abs_target = normalize_zip_path(&rel.target);
                    if !rel.is_external
                        && !existing_output_lower.contains(&abs_target.to_ascii_lowercase())
                    {
                        continue;
                    }
                    let target = if rel.is_external {
                        rel.target
                    } else {
                        relative_rel_target(&sp.part_path, &abs_target)
                    };
                    let dedup_key = (rel.rel_type.clone(), target.to_ascii_lowercase());
                    if !seen_rel_targets.insert(dedup_key) {
                        continue;
                    }
                    let rid = format!("rId{next_rid}");
                    next_rid += 1;
                    if !rel.is_external
                        && meta
                            .drawing_targets
                            .iter()
                            .any(|t| t.eq_ignore_ascii_case(&abs_target))
                    {
                        drawing_rids.push(rid.clone());
                    }
                    rels.push(OutRel {
                        id: rid,
                        rel_type: rel.rel_type,
                        target,
                        is_external: rel.is_external,
                    });
                }
            }
        }
    }

    Ok(BuiltSheetRels {
        rels,
        hyperlink_rids,
        drawing_rids,
        legacy_drawing_rids,
        table_rids,
        slicer_rids,
        timeline_rids,
        custom_prop_rids,
        ctrl_prop_rids,
        background_image_rid,
        legacy_drawing_hf_rid,
    })
}

fn compute_sheet_dimension(ws: &Worksheet) -> String {
    let mut bounds = ws.used_range();
    let mut expand = |coord: CellCoord| match &mut bounds {
        Some(((r0, c0), (r1, c1))) => {
            *r0 = (*r0).min(coord.row);
            *c0 = (*c0).min(coord.col);
            *r1 = (*r1).max(coord.row);
            *c1 = (*c1).max(coord.col);
        }
        None => bounds = Some(((coord.row, coord.col), (coord.row, coord.col))),
    };

    for &(tl, br) in ws.merged_ranges() {
        expand(tl);
        expand(br);
    }
    for tbl in ws.tables() {
        expand(tbl.range.0);
        expand(tbl.range.1);
    }
    for &coord in ws.default_style_overrides() {
        expand(coord);
    }
    for &coord in ws.comments().keys() {
        expand(coord);
    }
    for &coord in ws.hyperlinks().keys() {
        expand(coord);
    }

    match bounds {
        None => "A1".to_string(),
        Some(((r0, c0), (r1, c1))) => {
            let tl = CellCoord { row: r0, col: c0 }.to_a1();
            if r0 == r1 && c0 == c1 {
                tl
            } else {
                let br = CellCoord { row: r1, col: c1 }.to_a1();
                format!("{tl}:{br}")
            }
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
struct ColProps {
    width_bits: Option<u64>,
    hidden: bool,
    style_id: u32,
    outline_level: u8,
    collapsed: bool,
}

#[derive(Default)]
struct SparseRowMeta {
    height_px: Option<f64>,
    hidden_attr: Option<bool>,
    style_id: Option<u32>,
    outline_level: u8,
    collapsed: bool,
    default_override_cols: Vec<u16>,
}

const HALF_SHEET_ROWS_THRESHOLD: u32 = MAX_ROWS / 2 + 1;

fn detect_sheet_band_defaults(ws: &Worksheet) -> (Option<f64>, bool, Option<f64>) {
    let bg_row_px = ws
        .row_height_bands()
        .iter()
        .find(|&&(a, b, _)| (b - a + 1) >= HALF_SHEET_ROWS_THRESHOLD)
        .map(|&(_, _, h)| h);
    let bg_row_hidden = ws
        .manual_hidden_row_bands()
        .iter()
        .any(|&(a, b)| (b - a + 1) >= HALF_SHEET_ROWS_THRESHOLD);
    let bg_col_px = ws
        .col_width_bands()
        .iter()
        .find(|&&(a, b, _)| (b - a + 1) >= 8_000)
        .map(|&(_, _, w)| w);
    (bg_row_px, bg_row_hidden, bg_col_px)
}

fn write_worksheet_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    sp: &SheetPlan<'_>,
    is_active_sheet: bool,
    sheet_rels: &BuiltSheetRels,
    sst: &mut SstBuilder,
    dxf_reg: &DxfRegistry,
) -> Result<(), GridError> {
    let ws = sp.ws;
    let dimension = compute_sheet_dimension(ws);

    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let mut inner_err: Option<GridError> = None;

    let mut ws_el = w
        .create_element("worksheet")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("xmlns:r", NS_REL));
    if !sp.ctrl_prop_files.is_empty() {
        ws_el = ws_el
            .with_attribute(("xmlns:xdr", NS_XDR_DRAW))
            .with_attribute(("xmlns:x14", NS_X14_CTRL))
            .with_attribute(("xmlns:mc", NS_MC));
    }
    ws_el.write_inner_content(|w| {
            // 1. sheetPr (codeName, enableFormatConditionsCalculation, transitionEvaluation, transitionEntry, tabColor, outlinePr, pageSetUpPr)
            let ps = ws.page_setup();
            let has_non_default_outline = !ws.outline_summary_below()
                || !ws.outline_summary_right()
                || !ws.show_outline_symbols()
                || ws.outline_apply_styles();
            let has_non_default_page_setup_pr = ps.fit_to_page || !ws.auto_page_breaks();
            let has_sheet_pr_children = ws.tab_color_rgb().is_some()
                || has_non_default_outline
                || has_non_default_page_setup_pr;
            let has_sheet_pr_attrs = ws.code_name().is_some()
                || !ws.enable_format_conditions_calc()
                || ws.transition_evaluation()
                || ws.transition_entry()
                || !ws.published()
                || ws.sync_horizontal()
                || ws.sync_vertical()
                || ws.sync_ref().is_some()
                || ws.filter_mode();
            if has_sheet_pr_children || has_sheet_pr_attrs {
                let mut sp_el = w.create_element("sheetPr");
                if let Some(cn) = ws.code_name() {
                    sp_el = sp_el.with_attribute(("codeName", cn));
                }
                if !ws.published() {
                    sp_el = sp_el.with_attribute(("published", "0"));
                }
                if ws.sync_horizontal() {
                    sp_el = sp_el.with_attribute(("syncHorizontal", "1"));
                }
                if ws.sync_vertical() {
                    sp_el = sp_el.with_attribute(("syncVertical", "1"));
                }
                if let Some(sref) = ws.sync_ref() {
                    sp_el = sp_el.with_attribute(("syncRef", sref));
                }
                if ws.filter_mode() {
                    sp_el = sp_el.with_attribute(("filterMode", "1"));
                }
                if !ws.enable_format_conditions_calc() {
                    sp_el = sp_el.with_attribute(("enableFormatConditionsCalculation", "0"));
                }
                if ws.transition_evaluation() {
                    sp_el = sp_el.with_attribute(("transitionEvaluation", "1"));
                }
                if ws.transition_entry() {
                    sp_el = sp_el.with_attribute(("transitionEntry", "1"));
                }
                if has_sheet_pr_children {
                    sp_el.write_inner_content(|w| {
                        if let Some(tab_rgb) = ws.tab_color_rgb() {
                            let argb = argb_hex(tab_rgb);
                            w.create_element("tabColor")
                                .with_attribute(("rgb", argb.as_str()))
                                .write_empty()?;
                        }
                        if has_non_default_outline {
                            let mut opr = w.create_element("outlinePr");
                            if ws.outline_apply_styles() {
                                opr = opr.with_attribute(("applyStyles", "1"));
                            }
                            if !ws.outline_summary_below() {
                                opr = opr.with_attribute(("summaryBelow", "0"));
                            }
                            if !ws.outline_summary_right() {
                                opr = opr.with_attribute(("summaryRight", "0"));
                            }
                            if !ws.show_outline_symbols() {
                                opr = opr.with_attribute(("showOutlineSymbols", "0"));
                            }
                            opr.write_empty()?;
                        }
                        if has_non_default_page_setup_pr {
                            let mut psp = w.create_element("pageSetUpPr");
                            if !ws.auto_page_breaks() {
                                psp = psp.with_attribute(("autoPageBreaks", "0"));
                            }
                            if ps.fit_to_page {
                                psp = psp.with_attribute(("fitToPage", "1"));
                            }
                            psp.write_empty()?;
                        }
                        Ok(())
                    })?;
                } else {
                    sp_el.write_empty()?;
                }
            }

            // 2. dimension
            w.create_element("dimension")
                .with_attribute(("ref", dimension.as_str()))
                .write_empty()?;

            // 3. sheetViews (freeze panes, gridlines, headings, formulas, zeros, zoom, view mode, tabSelected)
            let zoom_s = ws.zoom_scale().map(|z| z.to_string());
            let zoom_norm_s = ws.zoom_scale_normal().map(|z| z.to_string());
            let zoom_pl_s = ws.zoom_scale_page_layout().map(|z| z.to_string());
            let zoom_pb_s = ws.zoom_scale_page_break().map(|z| z.to_string());
            let grid_cid_s = ws.gridline_color_id().map(|c| c.to_string());
            w.create_element("sheetViews").write_inner_content(|w| {
                let mut sv = w
                    .create_element("sheetView")
                    .with_attribute(("workbookViewId", "0"));
                if is_active_sheet {
                    sv = sv.with_attribute(("tabSelected", "1"));
                }
                if ws.right_to_left() {
                    sv = sv.with_attribute(("rightToLeft", "1"));
                }
                if !ws.show_gridlines() {
                    sv = sv.with_attribute(("showGridLines", "0"));
                }
                if let Some(ref cid) = grid_cid_s {
                    sv = sv
                        .with_attribute(("defaultGridColor", "0"))
                        .with_attribute(("colorId", cid.as_str()));
                }
                if !ws.show_headings() {
                    sv = sv.with_attribute(("showRowColHeaders", "0"));
                }
                if !ws.show_outline_symbols() {
                    sv = sv.with_attribute(("showOutlineSymbols", "0"));
                }
                if ws.show_formulas() {
                    sv = sv.with_attribute(("showFormulas", "1"));
                }
                if !ws.show_zeros() {
                    sv = sv.with_attribute(("showZeros", "0"));
                }
                if !ws.show_white_space() {
                    sv = sv.with_attribute(("showWhiteSpace", "0"));
                }
                if !ws.show_ruler() {
                    sv = sv.with_attribute(("showRuler", "0"));
                }
                if ws.window_protection() {
                    sv = sv.with_attribute(("windowProtection", "1"));
                }
                if let Some(tl) = ws.top_left_cell() {
                    sv = sv.with_attribute(("topLeftCell", tl));
                }
                if ws.window_view() != WindowViewMode::Normal {
                    sv = sv.with_attribute(("view", ws.window_view().as_ooxml_str()));
                }
                if let Some(ref z) = zoom_s {
                    sv = sv.with_attribute(("zoomScale", z.as_str()));
                }
                if let Some(ref z) = zoom_norm_s {
                    sv = sv.with_attribute(("zoomScaleNormal", z.as_str()));
                }
                if let Some(ref z) = zoom_pl_s {
                    sv = sv.with_attribute(("zoomScalePageLayoutView", z.as_str()));
                }
                if let Some(ref z) = zoom_pb_s {
                    sv = sv.with_attribute(("zoomScaleSheetLayoutView", z.as_str()));
                }

                let (fr, fc) = ws.freeze_panes();
                let (sr, sc) = ws.split_panes();
                let has_explicit_sel =
                    ws.active_cell().is_some() || ws.selection_sqref().is_some();
                if fr > 0 || fc > 0 || sr > 0 || sc > 0 {
                    sv.write_inner_content(|w| {
                        let explicit_rc = ws
                            .active_cell()
                            .and_then(|a1| CellCoord::from_a1(a1).ok())
                            .map(|c| (c.row, c.col));
                        write_view_pane_and_selection(
                            w,
                            ws,
                            (fr, fc),
                            (sr, sc),
                            ws.split_active_pane(),
                            explicit_rc,
                            true,
                        )
                    })?;
                } else if has_explicit_sel {
                    let active = ws
                        .active_cell()
                        .or_else(|| ws.selection_sqref().and_then(|s| s.split(':').next()))
                        .unwrap_or("A1");
                    let sqref = ws.selection_sqref().unwrap_or(active);
                    sv.write_inner_content(|w| {
                        w.create_element("selection")
                            .with_attribute(("activeCell", active))
                            .with_attribute(("sqref", sqref))
                            .write_empty()?;
                        Ok(())
                    })?;
                } else {
                    sv.write_empty()?;
                }
                Ok(())
            })?;

            // 4. sheetFormatPr
            let (bg_row_px, bg_row_hidden, bg_col_px) = detect_sheet_band_defaults(ws);
            let def_ht = bg_row_px
                .map(row_height_px_to_pt)
                .or_else(|| sp.meta.and_then(|m| m.default_row_height_pt))
                .unwrap_or_else(|| row_height_px_to_pt(ws.default_row_px()));
            let def_ht_s = fmt_num(def_ht);
            let mut sfp = w
                .create_element("sheetFormatPr")
                .with_attribute(("defaultRowHeight", def_ht_s.as_str()));
            let base_cw_s;
            if let Some(bcw) = ws.base_col_width() {
                base_cw_s = bcw.to_string();
                sfp = sfp.with_attribute(("baseColWidth", base_cw_s.as_str()));
            }
            let def_cw_s;
            if let Some(cw) = bg_col_px
                .map(px_to_ooxml_col_width)
                .or_else(|| sp.meta.and_then(|m| m.default_col_width_chars))
            {
                def_cw_s = fmt_num(cw);
                sfp = sfp.with_attribute(("defaultColWidth", def_cw_s.as_str()));
            }
            if bg_row_px.is_some() || (def_ht - 15.0).abs() > 1e-6 {
                sfp = sfp.with_attribute(("customHeight", "1"));
            }
            if bg_row_hidden {
                sfp = sfp.with_attribute(("zeroHeight", "1"));
            }
            let ol_row_s;
            let ol_col_s;
            if ws.max_row_outline_level() > 0 {
                ol_row_s = ws.max_row_outline_level().to_string();
                sfp = sfp.with_attribute(("outlineLevelRow", ol_row_s.as_str()));
            }
            if ws.max_col_outline_level() > 0 {
                ol_col_s = ws.max_col_outline_level().to_string();
                sfp = sfp.with_attribute(("outlineLevelCol", ol_col_s.as_str()));
            }
            if ws.sheet_format_thick_top() {
                sfp = sfp.with_attribute(("thickTop", "1"));
            }
            if ws.sheet_format_thick_bottom() {
                sfp = sfp.with_attribute(("thickBottom", "1"));
            }
            sfp.write_empty()?;

            // 5. cols (sparse column widths / hidden / styles)
            write_cols_section(w, ws)?;

            // 6. sheetData (sparse streaming)
            w.create_element("sheetData").write_inner_content(|w| {
                if let Err(err) = write_sheet_data(w, wb, ws, sst) {
                    inner_err = Some(err);
                    return Err(std::io::Error::other("sheetData write error"));
                }
                Ok(())
            })?;

            // 6a. sheetCalcPr (strictly after sheetData and before sheetProtection per ECMA-376)
            if ws.sheet_calc_full_on_load() {
                w.create_element("sheetCalcPr")
                    .with_attribute(("fullCalcOnLoad", "1"))
                    .write_empty()?;
            }

            // 6b. sheetProtection & protectedRanges (strictly after sheetData and before autoFilter/mergeCells per ECMA-376 / Excel 16)
            if let Some(sp) = ws.sheet_protection() {
                if sp.is_active() {
                    write_sheet_protection_elem(w, sp)?;
                }
            }
            if !ws.protected_ranges().is_empty() {
                write_protected_ranges_elem(w, ws.protected_ranges())?;
            }
            if !ws.scenarios().is_empty() {
                write_scenarios_elem(w, ws)?;
            }

            // 7. autoFilter / sortState (strictly after sheetData and before mergeCells per ECMA-376)
            if let Some(af) = ws.auto_filter() {
                write_auto_filter_elem(w, af, dxf_reg, true)?;
                if af.sort_state.is_none() {
                    if let Some(ss) = ws.sort_state() {
                        write_sort_state_elem(w, ss, ss.range.0.col, dxf_reg)?;
                    }
                }
            } else if let Some(ss) = ws.sort_state() {
                write_sort_state_elem(w, ss, ss.range.0.col, dxf_reg)?;
            }

            // 7b. dataConsolidate (strictly AFTER autoFilter/sortState and BEFORE customSheetViews/mergeCells per ECMA-376)
            if let Some(dc) = ws.data_consolidate() {
                let mut dce = w.create_element("dataConsolidate");
                if !dc.function.is_empty() && !dc.function.eq_ignore_ascii_case("sum") {
                    dce = dce.with_attribute(("function", dc.function.as_str()));
                }
                if dc.start_labels {
                    dce = dce.with_attribute(("startLabels", "1"));
                }
                if dc.left_labels {
                    dce = dce.with_attribute(("leftLabels", "1"));
                }
                if dc.top_labels {
                    dce = dce.with_attribute(("topLabels", "1"));
                }
                if dc.link {
                    dce = dce.with_attribute(("link", "1"));
                }
                if dc.refs.is_empty() {
                    dce.write_empty()?;
                } else {
                    dce.write_inner_content(|w| {
                        let cnt = dc.refs.len().to_string();
                        w.create_element("dataRefs")
                            .with_attribute(("count", cnt.as_str()))
                            .write_inner_content(|w| {
                                for r in &dc.refs {
                                    let mut dre = w.create_element("dataRef");
                                    if !r.ref_range.is_empty() {
                                        dre = dre.with_attribute(("ref", r.ref_range.as_str()));
                                    }
                                    if let Some(ref name) = r.name {
                                        if !name.is_empty() {
                                            dre = dre.with_attribute(("name", name.as_str()));
                                        }
                                    }
                                    if let Some(ref sheet) = r.sheet {
                                        if !sheet.is_empty() {
                                            dre = dre.with_attribute(("sheet", sheet.as_str()));
                                        }
                                    }
                                    if let Some(ref rid) = r.rid {
                                        if !rid.is_empty() {
                                            dre = dre.with_attribute(("r:id", rid.as_str()));
                                        }
                                    }
                                    dre.write_empty()?;
                                }
                                Ok(())
                            })?;
                        Ok(())
                    })?;
                }
            }

            write_custom_sheet_views_elem(w, wb, ws)?;

            // 8. mergeCells
            if !ws.merged_ranges().is_empty() {
                let cnt = ws.merged_ranges().len().to_string();
                w.create_element("mergeCells")
                    .with_attribute(("count", cnt.as_str()))
                    .write_inner_content(|w| {
                        for &(tl, br) in ws.merged_ranges() {
                            let r = format!("{}:{}", tl.to_a1(), br.to_a1());
                            w.create_element("mergeCell")
                                .with_attribute(("ref", r.as_str()))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            // 8b. phoneticPr (strictly after mergeCells and before conditionalFormatting per ECMA-376)
            if ws.phonetic_type().is_some() || ws.phonetic_alignment().is_some() {
                let mut pp = w
                    .create_element("phoneticPr")
                    .with_attribute(("fontId", "0"));
                if let Some(pt) = ws.phonetic_type() {
                    pp = pp.with_attribute(("type", pt));
                }
                if let Some(pa) = ws.phonetic_alignment() {
                    pp = pp.with_attribute(("alignment", pa));
                }
                pp.write_empty()?;
            }

            // 9. conditionalFormatting (strictly after mergeCells and before dataValidations/hyperlinks/drawing/tableParts)
            let (x14_databars, x14_iconsets) = write_conditional_formattings(w, sp, dxf_reg)?;

            // 10. dataValidations (strictly AFTER conditionalFormatting and BEFORE hyperlinks)
            let x14_dv_rules = write_data_validations(w, ws)?;

            // 11. hyperlinks
            if !ws.hyperlinks().is_empty() {
                let mut sorted_links: Vec<(CellCoord, &_)> =
                    ws.hyperlinks().iter().map(|(&c, l)| (c, l)).collect();
                sorted_links.sort_by_key(|&(c, _)| (c.row, c.col));

                w.create_element("hyperlinks").write_inner_content(|w| {
                    for (coord, link) in sorted_links {
                        let ref_a1 = coord.to_a1();
                        let mut hl = w
                            .create_element("hyperlink")
                            .with_attribute(("ref", ref_a1.as_str()));
                        if let Some(rid) = sheet_rels.hyperlink_rids.get(&coord) {
                            hl = hl.with_attribute(("r:id", rid.as_str()));
                        }
                        if let Some(loc) = link.location.as_deref().filter(|s| !s.is_empty()) {
                            let esc = escape_ooxml_text(loc);
                            hl = hl.with_attribute(("location", esc.as_str()));
                        }
                        if let Some(disp) = link.display.as_deref().filter(|s| !s.is_empty()) {
                            let esc = escape_ooxml_text(disp);
                            hl = hl.with_attribute(("display", esc.as_str()));
                        }
                        if let Some(tip) = link.tooltip.as_deref().filter(|s| !s.is_empty()) {
                            let esc = escape_ooxml_text(tip);
                            hl = hl.with_attribute(("tooltip", esc.as_str()));
                        }
                        hl.write_empty()?;
                    }
                    Ok(())
                })?;
            }

            // 12. printOptions, pageMargins, pageSetup, headerFooter, rowBreaks, colBreaks
            // (strictly AFTER hyperlinks and BEFORE customProperties / cellWatches / ignoredErrors / drawing / legacyDrawing / tableParts / extLst)
            write_page_setup_sections(w, ws)?;

            // 12-pre. customProperties (Excel 16 worksheet.CustomProperties, strictly after colBreaks and before cellWatches per ECMA-376)
            if !sheet_rels.custom_prop_rids.is_empty() {
                w.create_element("customProperties").write_inner_content(|w| {
                    for (cp_name, rid) in &sheet_rels.custom_prop_rids {
                        w.create_element("customPr")
                            .with_attribute(("name", cp_name.as_str()))
                            .with_attribute(("r:id", rid.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }

            // 12a. cellWatches (Excel 16 Watch Window, strictly after customProperties and before ignoredErrors per ECMA-376)
            if !ws.cell_watches().is_empty() {
                w.create_element("cellWatches").write_inner_content(|w| {
                    for r in ws.cell_watches() {
                        w.create_element("cellWatch")
                            .with_attribute(("r", r.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }

            // 12b. ignoredErrors (strictly AFTER colBreaks and BEFORE drawing per ECMA-376)
            if !ws.ignored_errors().is_empty() {
                w.create_element("ignoredErrors").write_inner_content(|w| {
                    for ie in ws.ignored_errors() {
                        if ie.sqref.trim().is_empty() || !ie.has_any_flag() {
                            continue;
                        }
                        let mut el = w
                            .create_element("ignoredError")
                            .with_attribute(("sqref", ie.sqref.trim()));
                        if ie.eval_error {
                            el = el.with_attribute(("evalError", "1"));
                        }
                        if ie.two_digit_text_year {
                            el = el.with_attribute(("twoDigitTextYear", "1"));
                        }
                        if ie.number_stored_as_text {
                            el = el.with_attribute(("numberStoredAsText", "1"));
                        }
                        if ie.formula {
                            el = el.with_attribute(("formula", "1"));
                        }
                        if ie.formula_range {
                            el = el.with_attribute(("formulaRange", "1"));
                        }
                        if ie.unlocked_formula {
                            el = el.with_attribute(("unlockedFormula", "1"));
                        }
                        if ie.empty_cell_reference {
                            el = el.with_attribute(("emptyCellReference", "1"));
                        }
                        if ie.list_data_validation {
                            el = el.with_attribute(("listDataValidation", "1"));
                        }
                        if ie.calculated_column {
                            el = el.with_attribute(("calculatedColumn", "1"));
                        }
                        el.write_empty()?;
                    }
                    Ok(())
                })?;
            }

            // 13. drawing / legacyDrawing (VML comments & drawing shapes)
            for rid in &sheet_rels.drawing_rids {
                w.create_element("drawing")
                    .with_attribute(("r:id", rid.as_str()))
                    .write_empty()?;
            }
            for rid in &sheet_rels.legacy_drawing_rids {
                w.create_element("legacyDrawing")
                    .with_attribute(("r:id", rid.as_str()))
                    .write_empty()?;
            }
            if let Some(ref hf_rid) = sheet_rels.legacy_drawing_hf_rid {
                w.create_element("legacyDrawingHF")
                    .with_attribute(("r:id", hf_rid.as_str()))
                    .write_empty()?;
            }

            // 13a. controls (Excel 16 x14 form controls, strictly after legacyDrawing and before webPublishItems/tableParts)
            if !sp.ctrl_prop_files.is_empty() && sp.ctrl_prop_files.len() == sheet_rels.ctrl_prop_rids.len() {
                w.create_element("mc:AlternateContent")
                    .with_attribute(("xmlns:mc", NS_MC))
                    .write_inner_content(|w| {
                        w.create_element("mc:Choice")
                            .with_attribute(("Requires", "x14"))
                            .write_inner_content(|w| {
                                w.create_element("controls").write_inner_content(|w| {
                                    for ((d, sid, _), rid) in sp.ctrl_prop_files.iter().zip(sheet_rels.ctrl_prop_rids.iter()) {
                                        let sid_s = sid.to_string();
                                        let (x_px, y_px, w_px, h_px) = resolve_drawing_rect(
                                            ws,
                                            d,
                                            DEFAULT_COL_WIDTH,
                                            DEFAULT_ROW_HEIGHT,
                                        );
                                        let (from_pt, to_pt) = match &d.anchor {
                                            AnchorKind::TwoCell { from, to, .. } => (*from, *to),
                                            _ => (
                                                crate::grid::px_to_anchor_point(
                                                    ws,
                                                    x_px,
                                                    y_px,
                                                    DEFAULT_COL_WIDTH,
                                                    DEFAULT_ROW_HEIGHT,
                                                ),
                                                crate::grid::px_to_anchor_point(
                                                    ws,
                                                    x_px + w_px,
                                                    y_px + h_px,
                                                    DEFAULT_COL_WIDTH,
                                                    DEFAULT_ROW_HEIGHT,
                                                ),
                                            ),
                                        };
                                        let cname = if d.name.trim().is_empty() {
                                            format!("Control {sid}")
                                        } else {
                                            d.name.clone()
                                        };
                                        w.create_element("mc:AlternateContent")
                                            .with_attribute(("xmlns:mc", NS_MC))
                                            .write_inner_content(|w| {
                                                w.create_element("mc:Choice")
                                                    .with_attribute(("Requires", "x14"))
                                                    .write_inner_content(|w| {
                                                        w.create_element("control")
                                                            .with_attribute(("shapeId", sid_s.as_str()))
                                                            .with_attribute(("r:id", rid.as_str()))
                                                            .with_attribute(("name", cname.as_str()))
                                                            .write_inner_content(|w| {
                                                                w.create_element("controlPr")
                                                                    .with_attribute(("defaultSize", "0"))
                                                                    .with_attribute(("autoPict", "0"))
                                                                    .write_inner_content(|w| {
                                                                        w.create_element("anchor")
                                                                            .with_attribute(("moveWithCells", "1"))
                                                                            .with_attribute(("sizeWithCells", "1"))
                                                                            .write_inner_content(|w| {
                                                                                let fc = from_pt.col.to_string();
                                                                                let fco = from_pt.col_off_emu.to_string();
                                                                                let fr = from_pt.row.to_string();
                                                                                let fro = from_pt.row_off_emu.to_string();
                                                                                let tc = to_pt.col.to_string();
                                                                                let tco = to_pt.col_off_emu.to_string();
                                                                                let tr = to_pt.row.to_string();
                                                                                let tro = to_pt.row_off_emu.to_string();
                                                                                w.create_element("from").write_inner_content(|w| {
                                                                                    w.create_element("xdr:col").write_text_content(BytesText::new(&fc))?;
                                                                                    w.create_element("xdr:colOff").write_text_content(BytesText::new(&fco))?;
                                                                                    w.create_element("xdr:row").write_text_content(BytesText::new(&fr))?;
                                                                                    w.create_element("xdr:rowOff").write_text_content(BytesText::new(&fro))?;
                                                                                    Ok(())
                                                                                })?;
                                                                                w.create_element("to").write_inner_content(|w| {
                                                                                    w.create_element("xdr:col").write_text_content(BytesText::new(&tc))?;
                                                                                    w.create_element("xdr:colOff").write_text_content(BytesText::new(&tco))?;
                                                                                    w.create_element("xdr:row").write_text_content(BytesText::new(&tr))?;
                                                                                    w.create_element("xdr:rowOff").write_text_content(BytesText::new(&tro))?;
                                                                                    Ok(())
                                                                                })?;
                                                                                Ok(())
                                                                            })?;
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
                                Ok(())
                            })?;
                        Ok(())
                    })?;
            }

            // 13a-bg. picture (Excel 16 Worksheet Background Image, strictly after legacyDrawing/controls and before webPublishItems/tableParts/extLst)
            if let Some(ref bg_rid) = sheet_rels.background_image_rid {
                w.create_element("picture")
                    .with_attribute(("r:id", bg_rid.as_str()))
                    .write_empty()?;
            }

            // 13b. webPublishItems (strictly after legacyDrawing and before tableParts per ECMA-376)
            if !ws.web_publish_items().is_empty() {
                let cnt = ws.web_publish_items().len().to_string();
                w.create_element("webPublishItems")
                    .with_attribute(("count", cnt.as_str()))
                    .write_inner_content(|w| {
                        for item in ws.web_publish_items() {
                            let id_s = item.id.to_string();
                            let mut el = w
                                .create_element("webPublishItem")
                                .with_attribute(("id", id_s.as_str()))
                                .with_attribute(("divId", item.div_id.as_str()))
                                .with_attribute(("sourceType", item.source_type.as_str()));
                            if let Some(ref sr) = item.source_ref {
                                if !sr.is_empty() {
                                    el = el.with_attribute(("sourceRef", sr.as_str()));
                                }
                            }
                            if let Some(ref so) = item.source_object {
                                if !so.is_empty() {
                                    el = el.with_attribute(("sourceObject", so.as_str()));
                                }
                            }
                            el = el.with_attribute(("destinationFile", item.destination_file.as_str()));
                            if let Some(ref t) = item.title {
                                if !t.is_empty() {
                                    el = el.with_attribute(("title", t.as_str()));
                                }
                            }
                            if item.auto_republish {
                                el = el.with_attribute(("autoRepublish", "1"));
                            }
                            el.write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            // 12. tableParts (strictly after drawing/legacyDrawing/webPublishItems per ECMA-376)
            if !sheet_rels.table_rids.is_empty() {
                let cnt = sheet_rels.table_rids.len().to_string();
                w.create_element("tableParts")
                    .with_attribute(("count", cnt.as_str()))
                    .write_inner_content(|w| {
                        for rid in &sheet_rels.table_rids {
                            w.create_element("tablePart")
                                .with_attribute(("r:id", rid.as_str()))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            // 13. extLst (x14:conditionalFormattings, x14:dataValidations, x14:sparklineGroups, x14:slicerList, x15:timelineRefs)
            if !x14_databars.is_empty()
                || !x14_iconsets.is_empty()
                || !x14_dv_rules.is_empty()
                || !ws.sparkline_groups().is_empty()
                || !sheet_rels.slicer_rids.is_empty()
                || !sheet_rels.timeline_rids.is_empty()
            {
                write_sheet_ext_lst(
                    w,
                    ws.name(),
                    &x14_databars,
                    &x14_iconsets,
                    &x14_dv_rules,
                    ws.sparkline_groups(),
                    &sheet_rels.slicer_rids,
                    &sheet_rels.timeline_rids,
                )?;
            }

            Ok(())
        })
        .map_err(|e| inner_err.take().unwrap_or_else(|| xml_io_err(e)))?;

    Ok(())
}

fn write_view_pane_and_selection<W: Write>(
    w: &mut Writer<W>,
    ws: &Worksheet,
    freeze_panes: (u32, u16),
    split_panes: (u32, u16),
    split_active_pane: Option<&str>,
    explicit_selection: Option<(u32, u16)>,
    always_emit_selection: bool,
) -> std::io::Result<()> {
    let (fr, fc) = freeze_panes;
    let (sr, sc) = split_panes;
    let mut pane_name = None;
    let mut default_cell = "A1".to_string();

    if fr > 0 || fc > 0 {
        let top_left = CellCoord::new(fr, fc).map_or_else(|_| "A1".to_string(), |c| c.to_a1());
        let active_pane = match (fr > 0, fc > 0) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            (false, true) => "topRight",
            (false, false) => "bottomRight",
        };
        let mut pane = w.create_element("pane");
        let xs;
        let ys;
        if fc > 0 {
            xs = fc.to_string();
            pane = pane.with_attribute(("xSplit", xs.as_str()));
        }
        if fr > 0 {
            ys = fr.to_string();
            pane = pane.with_attribute(("ySplit", ys.as_str()));
        }
        pane.with_attribute(("topLeftCell", top_left.as_str()))
            .with_attribute(("activePane", active_pane))
            .with_attribute(("state", "frozen"))
            .write_empty()?;
        pane_name = Some(active_pane.to_string());
        default_cell = top_left;
    } else if sr > 0 || sc > 0 {
        let top_left = CellCoord::new(sr, sc).map_or_else(|_| "A1".to_string(), |c| c.to_a1());
        let default_active_pane = match (sr > 0, sc > 0) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            (false, true) => "topRight",
            (false, false) => "bottomRight",
        };
        let active_pane = split_active_pane.unwrap_or(default_active_pane);
        let x_twips = if sc > 0 {
            Some((crate::grid::col_x_px(ws, sc, DEFAULT_COL_WIDTH) * 15.0 + 390.0).round() as u32)
        } else {
            None
        };
        let y_twips = if sr > 0 {
            Some((crate::grid::row_y_px(ws, sr, DEFAULT_ROW_HEIGHT) * 15.0 + 300.0).round() as u32)
        } else {
            None
        };
        let mut pane = w.create_element("pane");
        let xs;
        let ys;
        if let Some(xt) = x_twips {
            xs = xt.to_string();
            pane = pane.with_attribute(("xSplit", xs.as_str()));
        }
        if let Some(yt) = y_twips {
            ys = yt.to_string();
            pane = pane.with_attribute(("ySplit", ys.as_str()));
        }
        pane.with_attribute(("topLeftCell", top_left.as_str()))
            .with_attribute(("activePane", active_pane))
            .write_empty()?;
        pane_name = Some(active_pane.to_string());
        default_cell = top_left;
    }

    if let Some((sel_r, sel_c)) = explicit_selection {
        let sel_a1 =
            CellCoord::new(sel_r, sel_c).map_or_else(|_| default_cell.clone(), |c| c.to_a1());
        let mut sel_el = w.create_element("selection");
        if let Some(ref pn) = pane_name {
            sel_el = sel_el.with_attribute(("pane", pn.as_str()));
        }
        sel_el
            .with_attribute(("activeCell", sel_a1.as_str()))
            .with_attribute(("sqref", sel_a1.as_str()))
            .write_empty()?;
    } else if always_emit_selection {
        if let Some(ref pn) = pane_name {
            w.create_element("selection")
                .with_attribute(("pane", pn.as_str()))
                .with_attribute(("activeCell", default_cell.as_str()))
                .with_attribute(("sqref", default_cell.as_str()))
                .write_empty()?;
        }
    }
    Ok(())
}

fn write_custom_sheet_views_elem<W: Write>(
    w: &mut Writer<W>,
    wb: &Workbook,
    ws: &Worksheet,
) -> std::io::Result<()> {
    let items: Vec<(String, &CustomSheetViewSpec)> = wb
        .custom_views()
        .iter()
        .filter_map(|cv| {
            cv.sheet_view_ci(ws.name())
                .map(|sv| (normalize_custom_view_guid(&cv.guid), sv))
        })
        .collect();
    if items.is_empty() {
        return Ok(());
    }
    w.create_element("customSheetViews")
        .write_inner_content(|w| {
            for (guid, sv) in &items {
                let scale_s = sv.scale.to_string();
                let top_left_s = sv
                    .top_left_cell
                    .and_then(|(r, c)| CellCoord::new(r, c).ok().map(|cc| cc.to_a1()));
                let mut el = w
                    .create_element("customSheetView")
                    .with_attribute(("guid", guid.as_str()));
                if sv.scale != 100 {
                    el = el.with_attribute(("scale", scale_s.as_str()));
                }
                if !sv.show_gridlines {
                    el = el.with_attribute(("showGridLines", "0"));
                }
                if !sv.show_headings {
                    el = el.with_attribute(("showRowCol", "0"));
                }
                if !sv.show_outline_symbols {
                    el = el.with_attribute(("outlineSymbols", "0"));
                }
                if sv.window_view != WindowViewMode::Normal {
                    el = el.with_attribute(("view", sv.window_view.as_ooxml_str()));
                }
                if let Some(ref tl) = top_left_s {
                    el = el.with_attribute(("topLeftCell", tl.as_str()));
                }
                if sv.hidden_state.has_hidden_rows() {
                    el = el.with_attribute(("hiddenRows", "1"));
                }
                if sv.hidden_state.has_hidden_cols() {
                    el = el.with_attribute(("hiddenColumns", "1"));
                }
                let has_pane =
                    sv.freeze_panes != (0, 0) || sv.split_panes != (0, 0) || sv.selection.is_some();
                let has_breaks =
                    !sv.manual_row_breaks.is_empty() || !sv.manual_col_breaks.is_empty();
                if has_pane || has_breaks || sv.page_setup.is_some() {
                    el.write_inner_content(|w| {
                        if has_pane {
                            write_view_pane_and_selection(
                                w,
                                ws,
                                sv.freeze_panes,
                                sv.split_panes,
                                sv.split_active_pane.as_deref(),
                                sv.selection,
                                sv.freeze_panes != (0, 0) || sv.split_panes != (0, 0),
                            )?;
                        }
                        if !sv.manual_row_breaks.is_empty() {
                            write_breaks_elem(
                                w,
                                "rowBreaks",
                                MAX_COLS as u32 - 1,
                                sv.manual_row_breaks.iter().copied(),
                            )?;
                        }
                        if !sv.manual_col_breaks.is_empty() {
                            write_breaks_elem(
                                w,
                                "colBreaks",
                                MAX_ROWS - 1,
                                sv.manual_col_breaks.iter().copied().map(u32::from),
                            )?;
                        }
                        if let Some(ref ps) = sv.page_setup {
                            write_page_margins_elem(w, &ps.margins)?;
                            write_cs_page_setup_elem(w, ps)?;
                            write_header_footer_elem(w, &ps.header_footer)?;
                        }
                        Ok(())
                    })?;
                } else {
                    el.write_empty()?;
                }
            }
            Ok(())
        })?;
    Ok(())
}

fn write_page_margins_elem<W: Write>(
    w: &mut Writer<W>,
    m: &PageMarginsSpec,
) -> std::io::Result<()> {
    let m_left = fmt_num(m.left);
    let m_right = fmt_num(m.right);
    let m_top = fmt_num(m.top);
    let m_bottom = fmt_num(m.bottom);
    let m_header = fmt_num(m.header);
    let m_footer = fmt_num(m.footer);
    w.create_element("pageMargins")
        .with_attribute(("left", m_left.as_str()))
        .with_attribute(("right", m_right.as_str()))
        .with_attribute(("top", m_top.as_str()))
        .with_attribute(("bottom", m_bottom.as_str()))
        .with_attribute(("header", m_header.as_str()))
        .with_attribute(("footer", m_footer.as_str()))
        .write_empty()?;
    Ok(())
}

fn write_page_setup_elem_inner<W: Write>(
    w: &mut Writer<W>,
    ps: &PageSetupSpec,
    is_custom_sheet_view: bool,
) -> std::io::Result<()> {
    let paper_s = ps.paper_size.to_typelib_i32().to_string();
    let scale_s = ps.scale.to_string();
    let first_page_s = ps.first_page_number.unwrap_or(1).to_string();
    let fit_w_s = ps.fit_to_width.to_string();
    let fit_h_s = ps.fit_to_height.to_string();
    let h_dpi_s = ps.horizontal_dpi.unwrap_or(0).to_string();
    let v_dpi_s = ps.vertical_dpi.unwrap_or(0).to_string();
    let copies_s = ps.copies.unwrap_or(1).to_string();
    let pw_s = ps
        .paper_width_mm
        .filter(|v| v.is_finite() && *v > 0.0)
        .map(|v| format!("{}mm", fmt_num(v)));
    let ph_s = ps
        .paper_height_mm
        .filter(|v| v.is_finite() && *v > 0.0)
        .map(|v| format!("{}mm", fmt_num(v)));
    let mut setup_el = w.create_element("pageSetup");
    if ps.paper_size != PaperSize::Letter {
        setup_el = setup_el.with_attribute(("paperSize", paper_s.as_str()));
    }
    if let Some(ref s) = ph_s {
        setup_el = setup_el.with_attribute(("paperHeight", s.as_str()));
    }
    if let Some(ref s) = pw_s {
        setup_el = setup_el.with_attribute(("paperWidth", s.as_str()));
    }
    if !is_custom_sheet_view && ps.scale != 100 {
        setup_el = setup_el.with_attribute(("scale", scale_s.as_str()));
    }
    if ps.first_page_number.is_some() {
        setup_el = setup_el.with_attribute(("firstPageNumber", first_page_s.as_str()));
    }
    if !is_custom_sheet_view && (ps.fit_to_page || ps.fit_to_width != 1 || ps.fit_to_height != 1) {
        setup_el = setup_el
            .with_attribute(("fitToWidth", fit_w_s.as_str()))
            .with_attribute(("fitToHeight", fit_h_s.as_str()));
    }
    if !is_custom_sheet_view && ps.page_order != PrintOrder::DownThenOver {
        setup_el = setup_el.with_attribute(("pageOrder", ps.page_order.as_ooxml_str()));
    }
    setup_el = setup_el.with_attribute(("orientation", ps.orientation.as_ooxml_str()));
    if ps.black_and_white {
        setup_el = setup_el.with_attribute(("blackAndWhite", "1"));
    }
    if ps.draft {
        setup_el = setup_el.with_attribute(("draft", "1"));
    }
    if !is_custom_sheet_view && ps.print_comments != PrintCommentsMode::None {
        setup_el = setup_el.with_attribute(("cellComments", ps.print_comments.as_ooxml_str()));
    }
    if ps.first_page_number.is_some() {
        setup_el = setup_el.with_attribute(("useFirstPageNumber", "1"));
    }
    if let Some(upd) = ps.use_printer_defaults {
        setup_el = setup_el.with_attribute(("usePrinterDefaults", if upd { "1" } else { "0" }));
    }
    if !is_custom_sheet_view && ps.print_errors != PrintErrorsMode::Displayed {
        setup_el = setup_el.with_attribute(("errors", ps.print_errors.as_ooxml_str()));
    }
    if ps.horizontal_dpi.is_some() {
        setup_el = setup_el.with_attribute(("horizontalDpi", h_dpi_s.as_str()));
    }
    if ps.vertical_dpi.is_some() {
        setup_el = setup_el.with_attribute(("verticalDpi", v_dpi_s.as_str()));
    }
    if let Some(c) = ps.copies {
        if c > 1 {
            setup_el = setup_el.with_attribute(("copies", copies_s.as_str()));
        }
    }
    setup_el.write_empty()?;
    Ok(())
}

fn write_page_setup_elem<W: Write>(w: &mut Writer<W>, ps: &PageSetupSpec) -> std::io::Result<()> {
    write_page_setup_elem_inner(w, ps, false)
}

fn write_cs_page_setup_elem<W: Write>(
    w: &mut Writer<W>,
    ps: &PageSetupSpec,
) -> std::io::Result<()> {
    write_page_setup_elem_inner(w, ps, true)
}

fn write_header_footer_elem<W: Write>(
    w: &mut Writer<W>,
    hf: &HeaderFooterSpec,
) -> std::io::Result<()> {
    if hf.is_default() {
        return Ok(());
    }
    let mut hf_el = w.create_element("headerFooter");
    if hf.different_odd_even {
        hf_el = hf_el.with_attribute(("differentOddEven", "1"));
    }
    if hf.different_first {
        hf_el = hf_el.with_attribute(("differentFirst", "1"));
    }
    if !hf.scale_with_doc {
        hf_el = hf_el.with_attribute(("scaleWithDoc", "0"));
    }
    if !hf.align_with_margins {
        hf_el = hf_el.with_attribute(("alignWithMargins", "0"));
    }
    let has_children = !hf.odd_header.is_empty()
        || !hf.odd_footer.is_empty()
        || !hf.even_header.is_empty()
        || !hf.even_footer.is_empty()
        || !hf.first_header.is_empty()
        || !hf.first_footer.is_empty();
    if has_children {
        hf_el.write_inner_content(|w| {
            for (tag, val) in [
                ("oddHeader", hf.odd_header.as_str()),
                ("oddFooter", hf.odd_footer.as_str()),
                ("evenHeader", hf.even_header.as_str()),
                ("evenFooter", hf.even_footer.as_str()),
                ("firstHeader", hf.first_header.as_str()),
                ("firstFooter", hf.first_footer.as_str()),
            ] {
                if !val.is_empty() {
                    let esc = escape_ooxml_text(val);
                    w.create_element(tag)
                        .write_text_content(BytesText::new(&esc))?;
                }
            }
            Ok(())
        })?;
    } else {
        hf_el.write_empty()?;
    }
    Ok(())
}

fn write_breaks_elem<W: Write, I: ExactSizeIterator<Item = u32>>(
    w: &mut Writer<W>,
    tag: &str,
    max_attr: u32,
    breaks: I,
) -> std::io::Result<()> {
    if breaks.len() == 0 {
        return Ok(());
    }
    let cnt = breaks.len().to_string();
    let max_s = max_attr.to_string();
    w.create_element(tag)
        .with_attribute(("count", cnt.as_str()))
        .with_attribute(("manualBreakCount", cnt.as_str()))
        .write_inner_content(|w| {
            for id in breaks {
                let id_s = id.to_string();
                w.create_element("brk")
                    .with_attribute(("id", id_s.as_str()))
                    .with_attribute(("max", max_s.as_str()))
                    .with_attribute(("man", "1"))
                    .write_empty()?;
            }
            Ok(())
        })?;
    Ok(())
}

fn write_page_setup_sections<W: Write>(w: &mut Writer<W>, ws: &Worksheet) -> std::io::Result<()> {
    let ps = ws.page_setup();

    // 1. printOptions
    let opt = &ps.options;
    if opt.horizontal_centered || opt.vertical_centered || opt.headings || opt.gridlines {
        let mut el = w.create_element("printOptions");
        if opt.horizontal_centered {
            el = el.with_attribute(("horizontalCentered", "1"));
        }
        if opt.vertical_centered {
            el = el.with_attribute(("verticalCentered", "1"));
        }
        if opt.headings {
            el = el.with_attribute(("headings", "1"));
        }
        if opt.gridlines {
            el = el.with_attribute(("gridLines", "1"));
        }
        el.write_empty()?;
    }

    // 2. pageMargins
    write_page_margins_elem(w, &ps.margins)?;

    // 3. pageSetup
    write_page_setup_elem(w, ps)?;

    // 4. headerFooter
    write_header_footer_elem(w, &ps.header_footer)?;

    // 5. rowBreaks
    write_breaks_elem(
        w,
        "rowBreaks",
        MAX_COLS as u32 - 1,
        ws.manual_row_breaks().iter().copied(),
    )?;

    // 6. colBreaks
    write_breaks_elem(
        w,
        "colBreaks",
        MAX_ROWS - 1,
        ws.manual_col_breaks().iter().copied().map(u32::from),
    )?;

    Ok(())
}

fn push_col_range(ranges: &mut Vec<(u16, u16, ColProps)>, c0: u16, c1: u16, p: ColProps) {
    if let Some(last) = ranges.last_mut() {
        if last.1 + 1 == c0 && last.2 == p {
            last.1 = c1;
            return;
        }
    }
    ranges.push((c0, c1, p));
}

fn write_cols_section<W: Write>(w: &mut Writer<W>, ws: &Worksheet) -> std::io::Result<()> {
    let def_sid = ws.default_style_id();
    let has_bands = !ws.col_width_bands().is_empty() || !ws.manual_hidden_col_bands().is_empty();
    let mut col_indices = BTreeSet::new();
    col_indices.extend(ws.col_widths().keys().copied());
    col_indices.extend(ws.hidden_cols().iter().copied());
    col_indices.extend(ws.col_outline_levels().keys().copied());
    col_indices.extend(ws.collapsed_outline_cols().iter().copied());
    for (&c, &s) in ws.col_styles() {
        if s != def_sid {
            col_indices.insert(c);
        }
    }

    if def_sid == 0 && col_indices.is_empty() && !has_bands {
        return Ok(());
    }

    let props_for = |c: u16| -> ColProps {
        let width_bits = ws.get_col_width_override(c).ok().flatten().map(|px| {
            let norm = if px == 0.0 { 0.0 } else { px };
            norm.to_bits()
        });
        let hidden = ws.is_col_hidden(c).unwrap_or(false);
        let style_id = ws.col_styles().get(&c).copied().unwrap_or(def_sid);
        let outline_level = ws.get_col_outline_level(c);
        let collapsed = ws.collapsed_outline_cols().contains(&c);
        ColProps {
            width_bits,
            hidden,
            style_id,
            outline_level,
            collapsed,
        }
    };

    let mut ranges: Vec<(u16, u16, ColProps)> = Vec::new();
    if has_bands {
        let mut bounds: BTreeSet<u32> = BTreeSet::new();
        bounds.insert(0);
        bounds.insert(MAX_COLS as u32);
        for &(a, b, _) in ws.col_width_bands() {
            bounds.insert(a);
            bounds.insert((b + 1).min(MAX_COLS as u32));
        }
        for &(a, b) in ws.manual_hidden_col_bands() {
            bounds.insert(a);
            bounds.insert((b + 1).min(MAX_COLS as u32));
        }
        for c in col_indices {
            bounds.insert(c as u32);
            bounds.insert((c as u32 + 1).min(MAX_COLS as u32));
        }
        let pts: Vec<u32> = bounds.into_iter().collect();
        for pair in pts.windows(2) {
            let c0 = pair[0] as u16;
            let c1 = (pair[1] - 1) as u16;
            let p = props_for(c0);
            if def_sid == 0
                && p.width_bits.is_none()
                && !p.hidden
                && p.style_id == 0
                && p.outline_level == 0
                && !p.collapsed
            {
                continue;
            }
            push_col_range(&mut ranges, c0, c1, p);
        }
    } else if def_sid == 0 {
        for c in col_indices {
            let p = props_for(c);
            if p.width_bits.is_none()
                && !p.hidden
                && p.style_id == 0
                && p.outline_level == 0
                && !p.collapsed
            {
                continue;
            }
            push_col_range(&mut ranges, c, c, p);
        }
    } else {
        let default_props = ColProps {
            width_bits: None,
            hidden: false,
            style_id: def_sid,
            outline_level: 0,
            collapsed: false,
        };
        let mut cursor: u16 = 0;
        for c in col_indices {
            if c > cursor {
                push_col_range(&mut ranges, cursor, c - 1, default_props);
            }
            push_col_range(&mut ranges, c, c, props_for(c));
            cursor = if c == MAX_COLS - 1 { MAX_COLS } else { c + 1 };
        }
        if cursor < MAX_COLS {
            push_col_range(&mut ranges, cursor, MAX_COLS - 1, default_props);
        }
    }

    if ranges.is_empty() {
        return Ok(());
    }

    let default_chars = fmt_num(px_to_ooxml_col_width(ws.default_col_px()));
    w.create_element("cols").write_inner_content(|w| {
        for (c0, c1, p) in ranges {
            let min_s = (c0 as u32 + 1).to_string();
            let max_s = (c1 as u32 + 1).to_string();
            let mut elem = w
                .create_element("col")
                .with_attribute(("min", min_s.as_str()))
                .with_attribute(("max", max_s.as_str()));

            let w_s;
            if let Some(bits) = p.width_bits {
                w_s = fmt_num(px_to_ooxml_col_width(f64::from_bits(bits)));
                elem = elem
                    .with_attribute(("width", w_s.as_str()))
                    .with_attribute(("customWidth", "1"));
            } else {
                elem = elem.with_attribute(("width", default_chars.as_str()));
            }
            if p.hidden {
                elem = elem.with_attribute(("hidden", "1"));
            }
            let st_s;
            if p.style_id != 0 || def_sid != 0 {
                st_s = p.style_id.to_string();
                elem = elem.with_attribute(("style", st_s.as_str()));
            }
            let ol_s;
            if p.outline_level > 0 {
                ol_s = p.outline_level.to_string();
                elem = elem.with_attribute(("outlineLevel", ol_s.as_str()));
            }
            if p.collapsed {
                elem = elem.with_attribute(("collapsed", "1"));
            }
            elem.write_empty()?;
        }
        Ok(())
    })?;
    Ok(())
}

fn write_sheet_data<W: Write>(
    w: &mut Writer<W>,
    wb: &Workbook,
    ws: &Worksheet,
    sst: &mut SstBuilder,
) -> Result<(), GridError> {
    let (bg_row_px, bg_row_hidden, _) = detect_sheet_band_defaults(ws);
    let mut row_metas: BTreeMap<u32, SparseRowMeta> = BTreeMap::new();
    for (&r, &px) in ws.row_heights() {
        row_metas.entry(r).or_default().height_px = Some(px);
    }
    if let Some(bg_px) = bg_row_px {
        let mut cursor = 0u32;
        for &(a, b, px) in ws.row_height_bands() {
            if a > cursor && (a - cursor) < HALF_SHEET_ROWS_THRESHOLD {
                for r in cursor..a {
                    if !ws.row_heights().contains_key(&r) {
                        row_metas.entry(r).or_default().height_px = Some(DEFAULT_ROW_HEIGHT);
                    }
                }
            }
            if (b - a + 1) < HALF_SHEET_ROWS_THRESHOLD && (px - bg_px).abs() > 1e-6 {
                for r in a..=b {
                    row_metas.entry(r).or_default().height_px = Some(px);
                }
            }
            cursor = b.saturating_add(1);
        }
        if cursor < MAX_ROWS && (MAX_ROWS - cursor) < HALF_SHEET_ROWS_THRESHOLD {
            for r in cursor..MAX_ROWS {
                if !ws.row_heights().contains_key(&r) {
                    row_metas.entry(r).or_default().height_px = Some(DEFAULT_ROW_HEIGHT);
                }
            }
        }
    } else {
        for &(a, b, px) in ws.row_height_bands() {
            if (b - a + 1) < HALF_SHEET_ROWS_THRESHOLD {
                for r in a..=b {
                    row_metas.entry(r).or_default().height_px = Some(px);
                }
            }
        }
    }

    for &r in ws.hidden_rows() {
        row_metas.entry(r).or_default().hidden_attr = Some(true);
    }
    if bg_row_hidden {
        let mut cursor = 0u32;
        for &(a, b) in ws.manual_hidden_row_bands() {
            if a > cursor && (a - cursor) < HALF_SHEET_ROWS_THRESHOLD {
                for r in cursor..a {
                    if !ws.is_row_hidden(r).unwrap_or(false) {
                        row_metas.entry(r).or_default().hidden_attr = Some(false);
                    }
                }
            }
            cursor = b.saturating_add(1);
        }
        if cursor < MAX_ROWS && (MAX_ROWS - cursor) < HALF_SHEET_ROWS_THRESHOLD {
            for r in cursor..MAX_ROWS {
                if !ws.is_row_hidden(r).unwrap_or(false) {
                    row_metas.entry(r).or_default().hidden_attr = Some(false);
                }
            }
        }
    } else {
        for &(a, b) in ws.manual_hidden_row_bands() {
            if (b - a + 1) < HALF_SHEET_ROWS_THRESHOLD {
                for r in a..=b {
                    row_metas.entry(r).or_default().hidden_attr = Some(true);
                }
            }
        }
    }
    for (&r, &lvl) in ws.row_outline_levels() {
        if lvl > 0 {
            row_metas.entry(r).or_default().outline_level = lvl;
        }
    }
    for &r in ws.collapsed_outline_rows() {
        row_metas.entry(r).or_default().collapsed = true;
    }
    let def_sid = ws.default_style_id();
    for (&r, &sid) in ws.row_styles() {
        if sid != def_sid {
            row_metas.entry(r).or_default().style_id = Some(sid);
        }
    }
    for &coord in ws.default_style_overrides() {
        row_metas
            .entry(coord.row)
            .or_default()
            .default_override_cols
            .push(coord.col);
    }
    for (&r, meta) in row_metas.iter_mut() {
        if meta.default_override_cols.len() > 1 {
            meta.default_override_cols.sort_unstable();
            meta.default_override_cols.dedup();
        }
        if bg_row_hidden && meta.hidden_attr.is_none() && !ws.is_row_hidden(r).unwrap_or(false) {
            meta.hidden_attr = Some(false);
        }
    }

    let mut meta_iter = row_metas.into_iter().peekable();
    let mut missing_dt_vec: Vec<CellCoord> = ws
        .data_tables()
        .iter()
        .map(|d| d.result_tl)
        .filter(|&c| ws.get_record(c).is_none())
        .collect();
    missing_dt_vec.sort_by_key(|c| (c.row, c.col));
    missing_dt_vec.dedup();
    let mut missing_dts = std::collections::VecDeque::from(missing_dt_vec);
    let mut active_row: Option<(u32, Vec<u16>, usize)> = None;
    let mut loop_err: Option<GridError> = None;

    let _ = ws.visit_range_records(0, MAX_ROWS - 1, 0, MAX_COLS - 1, |coord, rec| {
        if active_row.as_ref().map(|(r, _, _)| *r) != Some(coord.row) {
            if let Err(err) = close_active_row(w, wb, ws, sst, &mut active_row, &mut missing_dts) {
                loop_err = Some(err);
                return ControlFlow::Break(());
            }
            if let Err(err) = flush_extra_rows_before(
                w,
                wb,
                ws,
                sst,
                Some(coord.row),
                &mut meta_iter,
                &mut missing_dts,
            ) {
                loop_err = Some(err);
                return ControlFlow::Break(());
            }
            let mut meta = if meta_iter.peek().is_some_and(|&(r, _)| r == coord.row) {
                meta_iter.next().map(|(_, m)| m).unwrap_or_default()
            } else {
                SparseRowMeta::default()
            };
            if bg_row_hidden
                && meta.hidden_attr.is_none()
                && !ws.is_row_hidden(coord.row).unwrap_or(false)
            {
                meta.hidden_attr = Some(false);
            }
            if let Err(err) = open_row_elem(w, coord.row, &meta) {
                loop_err = Some(err);
                return ControlFlow::Break(());
            }
            active_row = Some((coord.row, meta.default_override_cols, 0));
        }

        let (_, ov_cols, ov_idx) = active_row.as_mut().expect("active row opened");
        if let Err(err) = emit_pending_dt_in_row(
            w,
            wb,
            ws,
            sst,
            coord.row,
            Some(coord.col),
            ov_cols,
            ov_idx,
            &mut missing_dts,
        ) {
            loop_err = Some(err);
            return ControlFlow::Break(());
        }
        while *ov_idx < ov_cols.len() && ov_cols[*ov_idx] < coord.col {
            if let Err(err) = emit_default_override_cell(w, coord.row, ov_cols[*ov_idx]) {
                loop_err = Some(err);
                return ControlFlow::Break(());
            }
            *ov_idx += 1;
        }
        let has_override = *ov_idx < ov_cols.len() && ov_cols[*ov_idx] == coord.col;
        if has_override {
            *ov_idx += 1;
        }

        if let Err(err) = emit_cell_elem(w, wb, ws, coord, rec, has_override, sst) {
            loop_err = Some(err);
            return ControlFlow::Break(());
        }
        ControlFlow::Continue(())
    });

    if let Some(err) = loop_err {
        return Err(err);
    }

    close_active_row(w, wb, ws, sst, &mut active_row, &mut missing_dts)?;
    flush_extra_rows_before(w, wb, ws, sst, None, &mut meta_iter, &mut missing_dts)?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn emit_pending_dt_in_row<W: Write>(
    w: &mut Writer<W>,
    wb: &Workbook,
    ws: &Worksheet,
    sst: &mut SstBuilder,
    row: u32,
    max_col: Option<u16>,
    ov_cols: &[u16],
    ov_idx: &mut usize,
    missing_dts: &mut std::collections::VecDeque<CellCoord>,
) -> Result<(), GridError> {
    let empty_dt_rec = CellRecord::empty_with_style(0);
    while let Some(&dt_c) = missing_dts.front() {
        if dt_c.row != row || max_col.is_some_and(|lim| dt_c.col >= lim) {
            break;
        }
        missing_dts.pop_front();
        while *ov_idx < ov_cols.len() && ov_cols[*ov_idx] < dt_c.col {
            emit_default_override_cell(w, row, ov_cols[*ov_idx])?;
            *ov_idx += 1;
        }
        let has_ov = *ov_idx < ov_cols.len() && ov_cols[*ov_idx] == dt_c.col;
        if has_ov {
            *ov_idx += 1;
        }
        emit_cell_elem(w, wb, ws, dt_c, &empty_dt_rec, has_ov, sst)?;
    }
    Ok(())
}

fn close_active_row<W: Write>(
    w: &mut Writer<W>,
    wb: &Workbook,
    ws: &Worksheet,
    sst: &mut SstBuilder,
    active: &mut Option<(u32, Vec<u16>, usize)>,
    missing_dts: &mut std::collections::VecDeque<CellCoord>,
) -> Result<(), GridError> {
    if let Some((row, ov_cols, mut ov_idx)) = active.take() {
        emit_pending_dt_in_row(
            w,
            wb,
            ws,
            sst,
            row,
            None,
            &ov_cols,
            &mut ov_idx,
            missing_dts,
        )?;
        while ov_idx < ov_cols.len() {
            emit_default_override_cell(w, row, ov_cols[ov_idx])?;
            ov_idx += 1;
        }
        w.write_event(Event::End(BytesEnd::new("row")))
            .map_err(xml_io_err)?;
    }
    Ok(())
}

fn flush_extra_rows_before<W: Write>(
    w: &mut Writer<W>,
    wb: &Workbook,
    ws: &Worksheet,
    sst: &mut SstBuilder,
    limit_row: Option<u32>,
    meta_iter: &mut std::iter::Peekable<std::collections::btree_map::IntoIter<u32, SparseRowMeta>>,
    missing_dts: &mut std::collections::VecDeque<CellCoord>,
) -> Result<(), GridError> {
    loop {
        let next_meta_r = meta_iter.peek().map(|&(r, _)| r);
        let next_dt_r = missing_dts.front().map(|c| c.row);
        let r = match (next_meta_r, next_dt_r) {
            (Some(a), Some(b)) => a.min(b),
            (Some(a), None) => a,
            (None, Some(b)) => b,
            (None, None) => break,
        };
        if limit_row.is_some_and(|lim| r >= lim) {
            break;
        }
        let meta = if meta_iter.peek().is_some_and(|&(mr, _)| mr == r) {
            meta_iter.next().map(|(_, m)| m).unwrap_or_default()
        } else {
            SparseRowMeta::default()
        };
        open_row_elem(w, r, &meta)?;
        let mut ov_idx = 0usize;
        emit_pending_dt_in_row(
            w,
            wb,
            ws,
            sst,
            r,
            None,
            &meta.default_override_cols,
            &mut ov_idx,
            missing_dts,
        )?;
        while ov_idx < meta.default_override_cols.len() {
            emit_default_override_cell(w, r, meta.default_override_cols[ov_idx])?;
            ov_idx += 1;
        }
        w.write_event(Event::End(BytesEnd::new("row")))
            .map_err(xml_io_err)?;
    }
    Ok(())
}

fn open_row_elem<W: Write>(
    w: &mut Writer<W>,
    row: u32,
    meta: &SparseRowMeta,
) -> Result<(), GridError> {
    let r_s = (row + 1).to_string();
    let mut elem = BytesStart::new("row");
    elem.push_attribute(("r", r_s.as_str()));

    let ht_s;
    if let Some(px) = meta.height_px {
        ht_s = fmt_num(row_height_px_to_pt(px));
        elem.push_attribute(("ht", ht_s.as_str()));
        elem.push_attribute(("customHeight", "1"));
    }
    match meta.hidden_attr {
        Some(true) => elem.push_attribute(("hidden", "1")),
        Some(false) => elem.push_attribute(("hidden", "0")),
        None => {}
    }
    let st_s;
    if let Some(sid) = meta.style_id {
        st_s = sid.to_string();
        elem.push_attribute(("s", st_s.as_str()));
        elem.push_attribute(("customFormat", "1"));
    }
    let ol_s;
    if meta.outline_level > 0 {
        ol_s = meta.outline_level.to_string();
        elem.push_attribute(("outlineLevel", ol_s.as_str()));
    }
    if meta.collapsed {
        elem.push_attribute(("collapsed", "1"));
    }

    w.write_event(Event::Start(elem)).map_err(xml_io_err)?;
    Ok(())
}

fn emit_default_override_cell<W: Write>(
    w: &mut Writer<W>,
    row: u32,
    col: u16,
) -> Result<(), GridError> {
    let a1 = CellCoord { row, col }.to_a1();
    w.create_element("c")
        .with_attribute(("r", a1.as_str()))
        .with_attribute(("s", "0"))
        .write_empty()
        .map_err(xml_io_err)?;
    Ok(())
}

fn emit_cell_elem<W: Write>(
    w: &mut Writer<W>,
    wb: &Workbook,
    ws: &Worksheet,
    coord: CellCoord,
    rec: &CellRecord,
    has_default_override: bool,
    sst: &mut SstBuilder,
) -> Result<(), GridError> {
    let a1 = coord.to_a1();
    let mut c_elem = w.create_element("c").with_attribute(("r", a1.as_str()));
    let eff_sid = if rec.style_id != 0 {
        rec.style_id
    } else if has_default_override {
        0
    } else {
        ws.effective_style_id(coord)
    };
    let s_str;
    if eff_sid != 0 {
        s_str = eff_sid.to_string();
        c_elem = c_elem.with_attribute(("s", s_str.as_str()));
    } else if has_default_override {
        c_elem = c_elem.with_attribute(("s", "0"));
    }

    if let Some(formula_own) = rec.formula.as_deref() {
        let in_file = sst
            .file_formulas
            .get(ws.name())
            .and_then(|sheet| sheet.get(&coord));
        let formula_raw = in_file
            .and_then(|f| f.text.as_deref())
            .unwrap_or(formula_own);
        let is_array = in_file.is_some_and(|f| f.is_array);
        let context_table = ws
            .tables()
            .iter()
            .find(|t| t.contains_coord(coord))
            .map(|t| t.name.as_str());
        let raw_body = formula_raw.strip_prefix('=').unwrap_or(formula_raw);
        let qualified_sr =
            crate::formula::qualify_structured_refs_for_ooxml(raw_body, context_table);
        let qualified = crate::formula::qualify_ooxml_future_functions(&qualified_sr);
        let f_body = if wb.external_links().is_empty() {
            qualified
        } else {
            crate::formula::rewrite_external_workbook_refs(&qualified, |book| {
                wb.match_external_link_idx(book)
                    .map(|i| (i + 1).to_string())
            })
        };
        let (t_attr, v_text): (Option<&'static str>, Option<String>) = match &rec.value {
            StoredValue::Empty => (None, None),
            StoredValue::Number(n) if n.is_finite() => (None, Some(fmt_num(*n))),
            StoredValue::Number(_) => (Some("e"), Some("#NUM!".to_string())),
            StoredValue::Bool(b) => (Some("b"), Some(if *b { "1" } else { "0" }.to_string())),
            StoredValue::Error(e) => (Some("e"), Some(file_error_text(*e).to_string())),
            StoredValue::InlineText(s) => (Some("str"), Some(escape_ooxml_text(s))),
            StoredValue::SharedText(id) => {
                let s = wb.shared_strings().get(*id).unwrap_or_default();
                (Some("str"), Some(escape_ooxml_text(s)))
            }
        };
        if let Some(t) = t_attr {
            c_elem = c_elem.with_attribute(("t", t));
        }
        let own_cell = is_array.then_some((coord.row, coord.col, coord.row, coord.col));
        let spill_ref = ws.spill_bounds(coord).or(own_cell).map(|(r0, c0, r1, c1)| {
            if r1 > r0 || c1 > c0 {
                format!(
                    "{}:{}",
                    CellCoord { row: r0, col: c0 }.to_a1(),
                    CellCoord { row: r1, col: c1 }.to_a1()
                )
            } else {
                CellCoord { row: r0, col: c0 }.to_a1()
            }
        });
        if spill_ref.is_some() {
            c_elem = c_elem.with_attribute(("cm", "1"));
        }
        let is_new_error = matches!(
            &rec.value,
            StoredValue::Error(e) if file_error_text(*e) != e.as_str()
        );
        c_elem
            .write_inner_content(|w| {
                let mut f_elem = w.create_element("f");
                if let Some(ref_attr) = spill_ref.as_deref() {
                    f_elem = f_elem
                        .with_attribute(("t", "array"))
                        .with_attribute(("ref", ref_attr));
                }
                if is_new_error {
                    f_elem = f_elem.with_attribute(("ca", "1")); // Excel works it out on opening
                }
                f_elem.write_text_content(BytesText::new(&f_body))?;
                if let Some(v) = v_text.as_deref() {
                    w.create_element("v")
                        .write_text_content(BytesText::new(v))?;
                }
                Ok(())
            })
            .map_err(xml_io_err)?;
        return Ok(());
    }

    if let Some(dt) = ws.data_tables().iter().find(|d| d.result_tl == coord) {
        let ref_s = dt.result_ref_str();
        let (dt2d_s, dtr_s, r1_s, r2_s, has_ca) = match (dt.row_input, dt.col_input) {
            (Some(ri), Some(ci)) => ("1", "1", Some(ri.to_a1()), Some(ci.to_a1()), true),
            (Some(ri), None) => ("0", "1", Some(ri.to_a1()), None, true),
            (None, Some(ci)) => ("0", "0", Some(ci.to_a1()), None, false),
            (None, None) => ("0", "0", None, None, false),
        };
        let (t_attr, v_text): (Option<&'static str>, Option<String>) = match &rec.value {
            StoredValue::Empty => (None, None),
            StoredValue::Number(n) if n.is_finite() => (None, Some(fmt_num(*n))),
            StoredValue::Number(_) => (Some("e"), Some("#NUM!".to_string())),
            StoredValue::Bool(b) => (Some("b"), Some(if *b { "1" } else { "0" }.to_string())),
            StoredValue::Error(e) => (Some("e"), Some(file_error_text(*e).to_string())),
            StoredValue::InlineText(s) => (Some("str"), Some(escape_ooxml_text(s))),
            StoredValue::SharedText(id) => {
                let s = wb.shared_strings().get(*id).unwrap_or_default();
                (Some("str"), Some(escape_ooxml_text(s)))
            }
        };
        if let Some(t) = t_attr {
            c_elem = c_elem.with_attribute(("t", t));
        }
        c_elem
            .write_inner_content(|w| {
                let mut f_elem = w
                    .create_element("f")
                    .with_attribute(("t", "dataTable"))
                    .with_attribute(("ref", ref_s.as_str()))
                    .with_attribute(("dt2D", dt2d_s))
                    .with_attribute(("dtr", dtr_s));
                if let Some(ref r1) = r1_s {
                    f_elem = f_elem.with_attribute(("r1", r1.as_str()));
                }
                if let Some(ref r2) = r2_s {
                    f_elem = f_elem.with_attribute(("r2", r2.as_str()));
                }
                if has_ca {
                    f_elem = f_elem.with_attribute(("ca", "1"));
                }
                f_elem.write_empty()?;
                if let Some(v) = v_text.as_deref() {
                    w.create_element("v")
                        .write_text_content(BytesText::new(v))?;
                }
                Ok(())
            })
            .map_err(xml_io_err)?;
        return Ok(());
    }

    match &rec.value {
        StoredValue::Empty => {
            c_elem.write_empty().map_err(xml_io_err)?;
        }
        StoredValue::Number(n) if n.is_finite() => {
            let v = fmt_num(*n);
            c_elem
                .write_inner_content(|w| {
                    w.create_element("v")
                        .write_text_content(BytesText::new(&v))?;
                    Ok(())
                })
                .map_err(xml_io_err)?;
        }
        StoredValue::Number(_) => {
            c_elem
                .with_attribute(("t", "e"))
                .write_inner_content(|w| {
                    w.create_element("v")
                        .write_text_content(BytesText::new("#NUM!"))?;
                    Ok(())
                })
                .map_err(xml_io_err)?;
        }
        StoredValue::Bool(b) => {
            let v = if *b { "1" } else { "0" };
            c_elem
                .with_attribute(("t", "b"))
                .write_inner_content(|w| {
                    w.create_element("v")
                        .write_text_content(BytesText::new(v))?;
                    Ok(())
                })
                .map_err(xml_io_err)?;
        }
        StoredValue::Error(err) => {
            c_elem
                .with_attribute(("t", "e"))
                .write_inner_content(|w| {
                    w.create_element("v")
                        .write_text_content(BytesText::new(file_error_text(*err)))?;
                    Ok(())
                })
                .map_err(xml_io_err)?;
        }
        StoredValue::SharedText(id) => {
            let s = wb.shared_strings().get(*id).unwrap_or_default();
            let sst_idx = if let Some(runs) = ws.cell_rich_text(coord) {
                let joined: String = runs.iter().map(|r| r.text.as_str()).collect();
                if joined == s {
                    sst.intern_rich(runs).to_string()
                } else if let Some(ph) = ws.cell_phonetic(coord) {
                    sst.intern_with_phonetic(s, ph).to_string()
                } else {
                    sst.intern(s).to_string()
                }
            } else if let Some(ph) = ws.cell_phonetic(coord) {
                sst.intern_with_phonetic(s, ph).to_string()
            } else {
                sst.intern(s).to_string()
            };
            c_elem
                .with_attribute(("t", "s"))
                .write_inner_content(|w| {
                    w.create_element("v")
                        .write_text_content(BytesText::new(&sst_idx))?;
                    Ok(())
                })
                .map_err(xml_io_err)?;
        }
        StoredValue::InlineText(s) => {
            let sst_idx = if let Some(runs) = ws.cell_rich_text(coord) {
                let joined: String = runs.iter().map(|r| r.text.as_str()).collect();
                if joined == s.as_str() {
                    sst.intern_rich(runs).to_string()
                } else if let Some(ph) = ws.cell_phonetic(coord) {
                    sst.intern_with_phonetic(s, ph).to_string()
                } else {
                    sst.intern(s).to_string()
                }
            } else if let Some(ph) = ws.cell_phonetic(coord) {
                sst.intern_with_phonetic(s, ph).to_string()
            } else {
                sst.intern(s).to_string()
            };
            c_elem
                .with_attribute(("t", "s"))
                .write_inner_content(|w| {
                    w.create_element("v")
                        .write_text_content(BytesText::new(&sst_idx))?;
                    Ok(())
                })
                .map_err(xml_io_err)?;
        }
    }

    Ok(())
}

fn write_persons_xml<W: Write>(dest: &mut W, wb: &Workbook) -> Result<(), GridError> {
    let mut persons: Vec<PersonRecord> = wb.persons().to_vec();
    let mut seen: HashSet<String> = persons.iter().map(|p| p.id.clone()).collect();
    for idx in 0..wb.sheet_count() {
        for tc in wb.sheet_by_index(idx).threaded_comments() {
            if seen.insert(tc.person_id.clone()) {
                persons.push(PersonRecord {
                    id: tc.person_id.clone(),
                    display_name: "User".to_string(),
                    user_id: Some("user".to_string()),
                    provider_id: Some("None".to_string()),
                });
            }
        }
    }

    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    w.create_element("personList")
        .with_attribute((
            "xmlns",
            "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
        ))
        .with_attribute(("xmlns:x", NS_MAIN))
        .write_inner_content(|w| {
            for p in &persons {
                let esc_name = escape_ooxml_text(&p.display_name);
                let mut el = w
                    .create_element("person")
                    .with_attribute(("displayName", esc_name.as_str()))
                    .with_attribute(("id", p.id.as_str()));
                if let Some(ref uid) = p.user_id {
                    let esc_uid = escape_ooxml_text(uid);
                    el = el.with_attribute(("userId", esc_uid.as_str()));
                }
                if let Some(ref pid) = p.provider_id {
                    let esc_pid = escape_ooxml_text(pid);
                    el = el.with_attribute(("providerId", esc_pid.as_str()));
                }
                el.write_empty()?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

fn write_threaded_comments_xml<W: Write>(
    dest: &mut W,
    _wb: &Workbook,
    ws: &Worksheet,
) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    w.create_element("ThreadedComments")
        .with_attribute((
            "xmlns",
            "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
        ))
        .with_attribute(("xmlns:x", NS_MAIN))
        .write_inner_content(|w| {
            for tc in ws.threaded_comments() {
                let ref_a1 = tc.coord.to_a1();
                let mut el = w
                    .create_element("threadedComment")
                    .with_attribute(("ref", ref_a1.as_str()))
                    .with_attribute(("dT", tc.d_t.as_str()))
                    .with_attribute(("personId", tc.person_id.as_str()))
                    .with_attribute(("id", tc.id.as_str()));
                if let Some(ref pid) = tc.parent_id {
                    el = el.with_attribute(("parentId", pid.as_str()));
                }
                if tc.done {
                    el = el.with_attribute(("done", "1"));
                }
                el.write_inner_content(|w| {
                    let mut text_el = w.create_element("text");
                    if needs_xml_space_preserve(&tc.text) {
                        text_el = text_el.with_attribute(("xml:space", "preserve"));
                    }
                    text_el.write_text_content(BytesText::new(&escape_ooxml_text(&tc.text)))?;
                    if !tc.mentions.is_empty() {
                        w.create_element("mentions").write_inner_content(|w| {
                            for m in &tc.mentions {
                                let start_s = m.start_index.to_string();
                                let len_s = m.length.to_string();
                                w.create_element("mention")
                                    .with_attribute((
                                        "mentionpersonId",
                                        m.mention_person_id.as_str(),
                                    ))
                                    .with_attribute(("mentionId", m.mention_id.as_str()))
                                    .with_attribute(("startIndex", start_s.as_str()))
                                    .with_attribute(("length", len_s.as_str()))
                                    .write_empty()?;
                            }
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

fn write_comments_xml<W: Write>(dest: &mut W, ws: &Worksheet) -> Result<(), GridError> {
    let mut entries: Vec<(CellCoord, &str, &str)> = ws
        .comments()
        .iter()
        .map(|(&c, cmt)| (c, cmt.author.as_deref().unwrap_or(""), cmt.text.as_str()))
        .collect();
    entries.sort_by_key(|&(c, _, _)| (c.row, c.col));

    let mut authors: Vec<&str> = Vec::new();
    let mut author_idx: HashMap<&str, u32> = HashMap::new();
    for &(_, author, _) in &entries {
        if !author_idx.contains_key(author) {
            let id = authors.len() as u32;
            authors.push(author);
            author_idx.insert(author, id);
        }
    }

    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    w.create_element("comments")
        .with_attribute(("xmlns", NS_MAIN))
        .write_inner_content(|w| {
            w.create_element("authors").write_inner_content(|w| {
                for &author in &authors {
                    w.create_element("author")
                        .write_text_content(BytesText::new(&escape_ooxml_text(author)))?;
                }
                Ok(())
            })?;
            w.create_element("commentList").write_inner_content(|w| {
                for &(coord, author, text) in &entries {
                    let ref_a1 = coord.to_a1();
                    let aid = author_idx[author].to_string();
                    let escaped = escape_ooxml_text(text);
                    let preserve = needs_xml_space_preserve(text);
                    w.create_element("comment")
                        .with_attribute(("ref", ref_a1.as_str()))
                        .with_attribute(("authorId", aid.as_str()))
                        .write_inner_content(|w| {
                            w.create_element("text").write_inner_content(|w| {
                                let mut t = w.create_element("t");
                                if preserve {
                                    t = t.with_attribute(("xml:space", "preserve"));
                                }
                                t.write_text_content(BytesText::new(&escaped))?;
                                Ok(())
                            })?;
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

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum VmlContentKind {
    ManagedOnly,
    OtherOnly,
    Mixed,
}

struct VmlInspection {
    kind: VmlContentKind,
    note_shapes: usize,
    form_shapes: usize,
    other_shapes: usize,
}

fn parse_vml_shape_id_num(id: &str) -> Option<usize> {
    let digits_start = id
        .as_bytes()
        .iter()
        .rposition(|b| !b.is_ascii_digit())
        .map_or(0, |i| i + 1);
    let tail = &id[digits_start..];
    if tail.is_empty() {
        None
    } else {
        tail.parse::<usize>().ok()
    }
}

struct VmlScan {
    managed_spans: Vec<(usize, usize)>,
    note_shapes: usize,
    form_shapes: usize,
    other_shapes: usize,
    has_note_shapetype: bool,
    has_form_shapetype: bool,
    max_shape_num: usize,
    close_xml_pos: Option<usize>,
}

fn scan_vml_str(s: &str) -> Option<VmlScan> {
    let mut r = Reader::from_str(s);
    r.config_mut().trim_text(false);
    r.config_mut().check_end_names = false;

    let mut managed_spans: Vec<(usize, usize)> = Vec::new();
    let mut note_shapes = 0usize;
    let mut form_shapes = 0usize;
    let mut other_shapes = 0usize;
    let mut has_note_shapetype = false;
    let mut has_form_shapetype = false;
    let mut max_shape_num = 1024usize;
    let mut close_xml_pos: Option<usize> = None;

    let mut shape_depth = 0usize;
    let mut top_shape_start = 0usize;
    let mut top_shape_is_note = false;
    let mut top_shape_is_form = false;
    let mut top_shape_has_other_client = false;

    loop {
        let ev_start = r.buffer_position() as usize;
        match r.read_event() {
            Ok(Event::Start(e)) => {
                let tag_start = s[ev_start..].find('<').map_or(ev_start, |d| ev_start + d);
                match e.local_name().as_ref() {
                    "shapetype" => {
                        let sid = get_attr(&e, "id");
                        let spt = get_attr(&e, "spt");
                        if sid.as_deref() == Some("_x0000_t202") || spt.as_deref() == Some("202") {
                            has_note_shapetype = true;
                        }
                        if sid.as_deref() == Some("_x0000_t201") || spt.as_deref() == Some("201") {
                            has_form_shapetype = true;
                        }
                    }
                    "shape" => {
                        if shape_depth == 0 {
                            top_shape_start = tag_start;
                            top_shape_is_note = false;
                            top_shape_is_form = false;
                            top_shape_has_other_client = false;
                        }
                        if let Some(id) = get_attr(&e, "id") {
                            if let Some(n) = parse_vml_shape_id_num(&id) {
                                max_shape_num = max_shape_num.max(n);
                            }
                        }
                        shape_depth += 1;
                    }
                    "group" | "rect" | "roundrect" | "oval" | "line" | "polyline" | "curve"
                    | "arc" => {
                        if shape_depth == 0 {
                            other_shapes += 1;
                        }
                        if let Some(id) = get_attr(&e, "id") {
                            if let Some(n) = parse_vml_shape_id_num(&id) {
                                max_shape_num = max_shape_num.max(n);
                            }
                        }
                        shape_depth += 1;
                    }
                    "ClientData" if shape_depth > 0 => {
                        if let Some(ot) = get_attr(&e, "ObjectType") {
                            if ot.eq_ignore_ascii_case("Note") {
                                top_shape_is_note = true;
                            } else if FormControlKind::from_vml_object_type(&ot).is_some() {
                                top_shape_is_form = true;
                            } else {
                                top_shape_has_other_client = true;
                            }
                        } else {
                            top_shape_has_other_client = true;
                        }
                    }
                    _ => {}
                }
            }
            Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                "shapetype" => {
                    let sid = get_attr(&e, "id");
                    let spt = get_attr(&e, "spt");
                    if sid.as_deref() == Some("_x0000_t202") || spt.as_deref() == Some("202") {
                        has_note_shapetype = true;
                    }
                    if sid.as_deref() == Some("_x0000_t201") || spt.as_deref() == Some("201") {
                        has_form_shapetype = true;
                    }
                }
                "shape" | "group" | "rect" | "roundrect" | "oval" | "line" | "polyline"
                | "curve" | "arc" => {
                    if shape_depth == 0 {
                        other_shapes += 1;
                    }
                    if let Some(id) = get_attr(&e, "id") {
                        if let Some(n) = parse_vml_shape_id_num(&id) {
                            max_shape_num = max_shape_num.max(n);
                        }
                    }
                }
                "ClientData" if shape_depth > 0 => {
                    if let Some(ot) = get_attr(&e, "ObjectType") {
                        if ot.eq_ignore_ascii_case("Note") {
                            top_shape_is_note = true;
                        } else if FormControlKind::from_vml_object_type(&ot).is_some() {
                            top_shape_is_form = true;
                        } else {
                            top_shape_has_other_client = true;
                        }
                    } else {
                        top_shape_has_other_client = true;
                    }
                }
                _ => {}
            },
            Ok(Event::End(e)) => {
                let ev_end = r.buffer_position() as usize;
                match e.local_name().as_ref() {
                    "shape" if shape_depth > 0 => {
                        shape_depth -= 1;
                        if shape_depth == 0 {
                            if !top_shape_has_other_client
                                && (top_shape_is_note || top_shape_is_form)
                            {
                                if top_shape_is_note {
                                    note_shapes += 1;
                                } else {
                                    form_shapes += 1;
                                }
                                managed_spans.push((top_shape_start, ev_end));
                            } else {
                                other_shapes += 1;
                            }
                        }
                    }
                    "group" | "rect" | "roundrect" | "oval" | "line" | "polyline" | "curve"
                    | "arc"
                        if shape_depth > 0 =>
                    {
                        shape_depth -= 1;
                    }
                    "xml" if close_xml_pos.is_none() => {
                        let tag_start = s[ev_start..].find('<').map_or(ev_start, |d| ev_start + d);
                        close_xml_pos = Some(tag_start);
                    }
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(_) => return None,
            _ => {}
        }
    }

    Some(VmlScan {
        managed_spans,
        note_shapes,
        form_shapes,
        other_shapes,
        has_note_shapetype,
        has_form_shapetype,
        max_shape_num,
        close_xml_pos,
    })
}

fn inspect_vml(bytes: &[u8]) -> VmlInspection {
    let Some(text) = decode_xml_to_utf8(bytes) else {
        return VmlInspection {
            kind: VmlContentKind::OtherOnly,
            note_shapes: 0,
            form_shapes: 0,
            other_shapes: 0,
        };
    };
    let Some(scan) = scan_vml_str(&text) else {
        return VmlInspection {
            kind: VmlContentKind::OtherOnly,
            note_shapes: 0,
            form_shapes: 0,
            other_shapes: 0,
        };
    };
    let has_managed = scan.note_shapes > 0
        || scan.form_shapes > 0
        || scan.has_note_shapetype
        || scan.has_form_shapetype;
    let kind = if has_managed && scan.other_shapes > 0 {
        VmlContentKind::Mixed
    } else if scan.other_shapes == 0 && has_managed {
        VmlContentKind::ManagedOnly
    } else {
        VmlContentKind::OtherOnly
    };
    VmlInspection {
        kind,
        note_shapes: scan.note_shapes,
        form_shapes: scan.form_shapes,
        other_shapes: scan.other_shapes,
    }
}

fn write_vml_note_shapetype<W: Write>(dest: &mut W) -> Result<(), GridError> {
    dest.write_all(
        b"<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\"\r\n  path=\"m,l,21600r21600,l21600,xe\">\r\n  <v:stroke joinstyle=\"miter\"/>\r\n  <v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/>\r\n </v:shapetype>",
    )
    .map_err(|e| GridError::Io(e.to_string()))
}

fn write_vml_form_shapetype<W: Write>(dest: &mut W) -> Result<(), GridError> {
    dest.write_all(
        b"<v:shapetype id=\"_x0000_t201\" coordsize=\"21600,21600\" o:spt=\"201\"\r\n  path=\"m,l,21600r21600,l21600,xe\">\r\n  <v:stroke joinstyle=\"miter\"/>\r\n  <v:path shadowok=\"f\" o:extrusionok=\"f\" strokeok=\"f\" fillok=\"f\" o:connecttype=\"rect\"/>\r\n  <o:lock v:ext=\"edit\" shapetype=\"t\"/>\r\n </v:shapetype>",
    )
    .map_err(|e| GridError::Io(e.to_string()))
}

fn write_vml_note_shapes<W: Write>(
    dest: &mut W,
    ws: &Worksheet,
    first_shape_num: usize,
) -> Result<usize, GridError> {
    let mut coords: Vec<CellCoord> = ws.comments().keys().copied().collect();
    coords.sort_by_key(|c| (c.row, c.col));

    let mut used = 0usize;
    for (idx, c) in coords.iter().enumerate() {
        let sid = first_shape_num + idx;
        let z = idx + 1;
        let anchor = format!(
            "{}, 15, {}, 2, {}, 15, {}, 8",
            c.col.saturating_add(1),
            c.row,
            c.col.saturating_add(3),
            c.row.saturating_add(4)
        );
        write!(
            dest,
            "<v:shape id=\"_x0000_s{sid}\" type=\"#_x0000_t202\" style='position:absolute;\r\n  margin-left:59.25pt;margin-top:1.5pt;width:96pt;height:64.5pt;z-index:{z};\r\n  visibility:hidden' fillcolor=\"infoBackground [80]\" strokecolor=\"none [81]\"\r\n  o:insetmode=\"auto\">\r\n  <v:fill color2=\"infoBackground [80]\"/>\r\n  <v:shadow color=\"none [81]\" obscured=\"t\"/>\r\n  <v:path o:connecttype=\"none\"/>\r\n  <v:textbox style='mso-direction-alt:auto'>\r\n   <div style='text-align:left'></div>\r\n  </v:textbox>\r\n  <x:ClientData ObjectType=\"Note\">\r\n   <x:MoveWithCells/>\r\n   <x:SizeWithCells/>\r\n   <x:Anchor>\r\n    {anchor}</x:Anchor>\r\n   <x:AutoFill>False</x:AutoFill>\r\n   <x:Row>{}</x:Row>\r\n   <x:Column>{}</x:Column>\r\n  </x:ClientData>\r\n </v:shape>",
            c.row,
            c.col
        )
        .map_err(|e| GridError::Io(e.to_string()))?;
        used += 1;
    }
    Ok(used)
}

fn vml_radio_group_key(sheet_name: &str, raw: Option<&str>) -> String {
    let trimmed = raw.unwrap_or("").trim().trim_start_matches('=').trim();
    if trimmed.is_empty() {
        return format!("{}!", sheet_name.to_ascii_lowercase());
    }
    if let Some(bang) = trimmed.rfind('!') {
        let sh = trimmed[..bang]
            .trim()
            .trim_matches('\'')
            .replace("''", "'")
            .to_ascii_lowercase();
        let addr = trimmed[bang + 1..]
            .trim()
            .replace('$', "")
            .to_ascii_uppercase();
        format!("{sh}!{addr}")
    } else {
        let sh = sheet_name.to_ascii_lowercase();
        let addr = trimmed.replace('$', "").to_ascii_uppercase();
        format!("{sh}!{addr}")
    }
}

fn ordered_form_controls(ws: &Worksheet) -> Vec<&crate::grid::DrawingObject> {
    let mut forms: Vec<&crate::grid::DrawingObject> = ws
        .drawings()
        .iter()
        .filter(|d| matches!(d.kind, DrawingKind::FormControl { .. }))
        .collect();
    forms.sort_by_key(|d| (d.z_order, d.id));
    let mut group_first_pos: HashMap<String, usize> = HashMap::new();
    for (pos, d) in forms.iter().enumerate() {
        if let DrawingKind::FormControl {
            control_kind: FormControlKind::OptionButton,
            linked_cell,
            ..
        } = &d.kind
        {
            let key = vml_radio_group_key(ws.name(), linked_cell.as_deref());
            group_first_pos.entry(key).or_insert(pos);
        }
    }
    let mut order: Vec<(usize, usize)> = forms
        .iter()
        .enumerate()
        .map(|(pos, d)| {
            let group_pos = match &d.kind {
                DrawingKind::FormControl {
                    control_kind: FormControlKind::OptionButton,
                    linked_cell,
                    ..
                } => {
                    let key = vml_radio_group_key(ws.name(), linked_cell.as_deref());
                    *group_first_pos.get(&key).unwrap_or(&pos)
                }
                _ => pos,
            };
            (group_pos, pos)
        })
        .collect();
    order.sort_unstable();
    order.into_iter().map(|(_, pos)| forms[pos]).collect()
}

fn extract_vml_form_shape_ids(bytes: &[u8]) -> Vec<usize> {
    let Some(text) = decode_xml_to_utf8(bytes) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    for seg in text.split("<v:shape").skip(1) {
        let Some(end_idx) = seg.find("</v:shape>") else {
            continue;
        };
        let body = &seg[..end_idx];
        let is_form = body.contains("ObjectType=\"Button\"")
            || body.contains("ObjectType=\"Checkbox\"")
            || body.contains("ObjectType=\"Radio\"")
            || body.contains("ObjectType=\"Spin\"")
            || body.contains("ObjectType=\"List\"")
            || body.contains("ObjectType=\"Drop\"");
        if !is_form {
            continue;
        }
        if let Some(pos) = body.find("_x0000_s") {
            let digits: String = body[pos + 8..]
                .chars()
                .take_while(|c| c.is_ascii_digit())
                .collect();
            if let Ok(sid) = digits.parse::<usize>() {
                out.push(sid);
            }
        }
    }
    out
}

fn write_vml_form_controls<W: Write>(
    dest: &mut W,
    ws: &Worksheet,
    first_shape_num: usize,
) -> Result<(), GridError> {
    let ordered_forms = ordered_form_controls(ws);
    let mut active_radio_group: Option<String> = None;

    for (idx, d) in ordered_forms.iter().enumerate() {
        let DrawingKind::FormControl {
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
        } = &d.kind
        else {
            continue;
        };
        let sid = first_shape_num + idx;
        let z = idx + 1;
        let (x_px, y_px, w_px, h_px) =
            resolve_drawing_rect(ws, d, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
        let x_pt = x_px * 72.0 / 96.0;
        let y_pt = y_px * 72.0 / 96.0;
        let w_pt = w_px.max(12.0) * 72.0 / 96.0;
        let h_pt = h_px.max(12.0) * 72.0 / 96.0;
        let (from_pt, to_pt) = match &d.anchor {
            AnchorKind::TwoCell { from, to, .. } => (*from, *to),
            _ => (
                crate::grid::px_to_anchor_point(
                    ws,
                    x_px,
                    y_px,
                    DEFAULT_COL_WIDTH,
                    DEFAULT_ROW_HEIGHT,
                ),
                crate::grid::px_to_anchor_point(
                    ws,
                    x_px + w_px,
                    y_px + h_px,
                    DEFAULT_COL_WIDTH,
                    DEFAULT_ROW_HEIGHT,
                ),
            ),
        };
        let anchor_str = format!(
            "{}, {}, {}, {}, {}, {}, {}, {}",
            from_pt.col,
            (from_pt.col_off_emu as f64 / EMU_PER_PX).round() as i64,
            from_pt.row,
            (from_pt.row_off_emu as f64 / EMU_PER_PX).round() as i64,
            to_pt.col,
            (to_pt.col_off_emu as f64 / EMU_PER_PX).round() as i64,
            to_pt.row,
            (to_pt.row_off_emu as f64 / EMU_PER_PX).round() as i64
        );
        let vis = if d.hidden { ";visibility:hidden" } else { "" };
        let alt = escape_xml_text(&d.name);
        let esc_label = escape_xml_text(label);
        let obj_type = control_kind.to_vml_object_type();

        let shape_fill_attr = if matches!(
            control_kind,
            FormControlKind::ListBox | FormControlKind::ComboBox
        ) {
            "fillcolor=\"window [65]\""
        } else {
            "o:button=\"t\" fillcolor=\"buttonFace [67]\""
        };
        let fill_color2 = if matches!(
            control_kind,
            FormControlKind::ListBox | FormControlKind::ComboBox
        ) {
            "window [65]"
        } else {
            "buttonFace [67]"
        };
        write!(
            dest,
            "<v:shape id=\"_x0000_s{sid}\" type=\"#_x0000_t201\" alt=\"{alt}\" style='position:absolute;\r\n  margin-left:{x_pt:.2}pt;margin-top:{y_pt:.2}pt;width:{w_pt:.2}pt;height:{h_pt:.2}pt;\r\n  z-index:{z};mso-wrap-style:tight{vis}' {shape_fill_attr}\r\n  strokecolor=\"windowText [64]\" o:insetmode=\"auto\">\r\n  <v:fill color2=\"{fill_color2}\" o:detectmouseclick=\"t\"/>\r\n  <o:lock v:ext=\"edit\" rotation=\"t\"/>\r\n"
        )
        .map_err(|e| GridError::Io(e.to_string()))?;

        if !matches!(
            control_kind,
            FormControlKind::SpinButton | FormControlKind::ListBox | FormControlKind::ComboBox
        ) {
            let halign = if *control_kind == FormControlKind::Button {
                "center"
            } else {
                "left"
            };
            write!(
                dest,
                "  <v:textbox style='mso-direction-alt:auto'>\r\n   <div style='text-align:{halign}'><font face=\"Calibri\" size=\"220\" color=\"#000000\">{esc_label}</font></div>\r\n  </v:textbox>\r\n"
            )
            .map_err(|e| GridError::Io(e.to_string()))?;
        }

        write!(
            dest,
            "  <x:ClientData ObjectType=\"{obj_type}\">\r\n   <x:MoveWithCells/>\r\n   <x:SizeWithCells/>\r\n   <x:Anchor>\r\n    {anchor_str}</x:Anchor>\r\n   <x:AutoFill>False</x:AutoFill>\r\n"
        )
        .map_err(|e| GridError::Io(e.to_string()))?;

        if let Some(m) = macro_name.as_deref().filter(|s| !s.trim().is_empty()) {
            write!(
                dest,
                "   <x:FmlaMacro>{}</x:FmlaMacro>\r\n",
                escape_xml_text(m.trim())
            )
            .map_err(|e| GridError::Io(e.to_string()))?;
        }
        if let Some(lc) = linked_cell.as_deref().filter(|s| !s.trim().is_empty()) {
            write!(
                dest,
                "   <x:FmlaLink>{}</x:FmlaLink>\r\n",
                escape_xml_text(lc.trim())
            )
            .map_err(|e| GridError::Io(e.to_string()))?;
        }
        if let Some(ir) = input_range.as_deref().filter(|s| !s.trim().is_empty()) {
            write!(
                dest,
                "   <x:FmlaRange>{}</x:FmlaRange>\r\n",
                escape_xml_text(ir.trim())
            )
            .map_err(|e| GridError::Io(e.to_string()))?;
        }

        if !matches!(control_kind, FormControlKind::OptionButton) {
            active_radio_group = None;
        }
        match control_kind {
            FormControlKind::Button => {
                dest.write_all(b"   <x:PrintObject>False</x:PrintObject>\r\n   <x:TextHAlign>Center</x:TextHAlign>\r\n   <x:TextVAlign>Center</x:TextVAlign>\r\n")
                    .map_err(|e| GridError::Io(e.to_string()))?;
            }
            FormControlKind::CheckBox => {
                if *checked {
                    dest.write_all(b"   <x:Checked>1</x:Checked>\r\n")
                        .map_err(|e| GridError::Io(e.to_string()))?;
                }
                dest.write_all(b"   <x:NoThreeD/>\r\n")
                    .map_err(|e| GridError::Io(e.to_string()))?;
            }
            FormControlKind::OptionButton => {
                let link_key = vml_radio_group_key(ws.name(), linked_cell.as_deref());
                let is_first = active_radio_group.as_deref() != Some(link_key.as_str());
                active_radio_group = Some(link_key);
                if *checked {
                    dest.write_all(b"   <x:Checked>1</x:Checked>\r\n")
                        .map_err(|e| GridError::Io(e.to_string()))?;
                }
                dest.write_all(b"   <x:NoThreeD/>\r\n")
                    .map_err(|e| GridError::Io(e.to_string()))?;
                if is_first {
                    dest.write_all(b"   <x:FirstButton/>\r\n")
                        .map_err(|e| GridError::Io(e.to_string()))?;
                }
            }
            FormControlKind::SpinButton => {
                write!(
                    dest,
                    "   <x:Val>{value}</x:Val>\r\n   <x:Min>{min}</x:Min>\r\n   <x:Max>{max}</x:Max>\r\n   <x:Inc>{step}</x:Inc>\r\n   <x:Page>10</x:Page>\r\n   <x:Dx>16</x:Dx>\r\n"
                )
                .map_err(|e| GridError::Io(e.to_string()))?;
            }
            FormControlKind::ListBox => {
                let sel = (*value).max(0);
                write!(
                    dest,
                    "   <x:Val>0</x:Val>\r\n   <x:Min>0</x:Min>\r\n   <x:Max>0</x:Max>\r\n   <x:Inc>1</x:Inc>\r\n   <x:Page>8</x:Page>\r\n   <x:Dx>22</x:Dx>\r\n   <x:Sel>{sel}</x:Sel>\r\n   <x:NoThreeD2/>\r\n   <x:SelType>Single</x:SelType>\r\n   <x:LCT>Normal</x:LCT>\r\n"
                )
                .map_err(|e| GridError::Io(e.to_string()))?;
            }
            FormControlKind::ComboBox => {
                let sel = (*value).max(0);
                write!(
                    dest,
                    "   <x:Val>0</x:Val>\r\n   <x:Min>0</x:Min>\r\n   <x:Max>0</x:Max>\r\n   <x:Inc>1</x:Inc>\r\n   <x:Page>10</x:Page>\r\n   <x:Dx>22</x:Dx>\r\n   <x:Sel>{sel}</x:Sel>\r\n   <x:NoThreeD2/>\r\n   <x:SelType>Single</x:SelType>\r\n   <x:LCT>Normal</x:LCT>\r\n   <x:DropStyle>Combo</x:DropStyle>\r\n   <x:DropLines>8</x:DropLines>\r\n"
                )
                .map_err(|e| GridError::Io(e.to_string()))?;
            }
        }
        dest.write_all(b"  </x:ClientData>\r\n </v:shape>")
            .map_err(|e| GridError::Io(e.to_string()))?;
    }
    Ok(())
}

fn patch_vml_inner(orig_bytes: &[u8], ws_opt: Option<&Worksheet>) -> Vec<u8> {
    let Some(text) = decode_xml_to_utf8(orig_bytes) else {
        return orig_bytes.to_vec();
    };
    let Some(scan) = scan_vml_str(&text) else {
        return orig_bytes.to_vec();
    };
    let Some(close_pos) = scan.close_xml_pos else {
        return orig_bytes.to_vec();
    };

    let raw = text.as_bytes();
    let extra = ws_opt.map_or(0, |ws| ws.comments().len() * 512);
    let mut out = Vec::with_capacity(raw.len() + extra);
    let mut cursor = 0usize;
    for (st, en) in scan.managed_spans {
        let clamped_st = st.min(close_pos);
        if clamped_st > cursor {
            out.extend_from_slice(&raw[cursor..clamped_st]);
        }
        cursor = en.min(close_pos);
    }
    if cursor < close_pos {
        out.extend_from_slice(&raw[cursor..close_pos]);
    }
    if let Some(ws) = ws_opt {
        let has_forms = ws
            .drawings()
            .iter()
            .any(|d| matches!(d.kind, DrawingKind::FormControl { .. }));
        let mut next_sid = scan.max_shape_num + 1;
        if !ws.comments().is_empty() {
            if !scan.has_note_shapetype {
                let _ = write_vml_note_shapetype(&mut out);
            }
            if let Ok(used) = write_vml_note_shapes(&mut out, ws, next_sid) {
                next_sid += used;
            }
        }
        if has_forms {
            if !scan.has_form_shapetype {
                let _ = write_vml_form_shapetype(&mut out);
            }
            let _ = write_vml_form_controls(&mut out, ws, next_sid);
        }
    }
    out.extend_from_slice(&raw[close_pos..]);
    out
}

fn patch_vml_notes(orig_bytes: &[u8], ws: &Worksheet) -> Vec<u8> {
    patch_vml_inner(orig_bytes, Some(ws))
}

fn patch_vml_strip_managed(orig_bytes: &[u8]) -> Vec<u8> {
    patch_vml_inner(orig_bytes, None)
}

fn write_comments_vml<W: Write>(dest: &mut W, ws: &Worksheet) -> Result<(), GridError> {
    dest.write_all(
        b"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"\r\n xmlns:o=\"urn:schemas-microsoft-com:office:office\"\r\n xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\r\n <o:shapelayout v:ext=\"edit\">\r\n  <o:idmap v:ext=\"edit\" data=\"1\"/>\r\n </o:shapelayout>",
    )
    .map_err(|e| GridError::Io(e.to_string()))?;
    let mut next_sid = 1025usize;
    if !ws.comments().is_empty() {
        write_vml_note_shapetype(dest)?;
        next_sid += write_vml_note_shapes(dest, ws, next_sid)?;
    }
    if ws
        .drawings()
        .iter()
        .any(|d| matches!(d.kind, DrawingKind::FormControl { .. }))
    {
        write_vml_form_shapetype(dest)?;
        write_vml_form_controls(dest, ws, next_sid)?;
    }
    dest.write_all(b"</xml>\r\n")
        .map_err(|e| GridError::Io(e.to_string()))?;
    Ok(())
}

fn write_header_footer_vml<W: Write>(
    dest: &mut W,
    hf_media_paths: &[(String, String, String, f64, f64)],
) -> Result<(), GridError> {
    let header = concat!(
        "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" ",
        "xmlns:o=\"urn:schemas-microsoft-com:office:office\" ",
        "xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\r\n",
        " <o:shapelayout v:ext=\"edit\">\r\n",
        "  <o:idmap v:ext=\"edit\" data=\"1\"/>\r\n",
        " </o:shapelayout>",
        "<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\" ",
        "o:preferrelative=\"t\" path=\"m@4@5l@4@11@9@11@9@5xe\" filled=\"f\" stroked=\"f\">\r\n",
        "  <v:stroke joinstyle=\"miter\"/>\r\n",
        "  <v:formulas>\r\n",
        "   <v:f eqn=\"if lineDrawn pixelLineWidth 0\"/>\r\n",
        "   <v:f eqn=\"sum @0 1 0\"/>\r\n",
        "   <v:f eqn=\"sum 0 0 @1\"/>\r\n",
        "   <v:f eqn=\"prod @2 1 2\"/>\r\n",
        "   <v:f eqn=\"prod @3 21600 pixelWidth\"/>\r\n",
        "   <v:f eqn=\"prod @3 21600 pixelHeight\"/>\r\n",
        "   <v:f eqn=\"sum @0 0 1\"/>\r\n",
        "   <v:f eqn=\"prod @6 1 2\"/>\r\n",
        "   <v:f eqn=\"prod @7 21600 pixelWidth\"/>\r\n",
        "   <v:f eqn=\"sum @8 21600 0\"/>\r\n",
        "   <v:f eqn=\"prod @7 21600 pixelHeight\"/>\r\n",
        "   <v:f eqn=\"sum @10 21600 0\"/>\r\n",
        "  </v:formulas>\r\n",
        "  <v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/>\r\n",
        "  <o:lock v:ext=\"edit\" aspectratio=\"t\"/>\r\n",
        " </v:shapetype>"
    );
    dest.write_all(header.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))?;
    for (idx, (slot, _, title, w_pt, h_pt)) in hf_media_paths.iter().enumerate() {
        let spid = 1025 + idx;
        let rid = format!("rId{}", idx + 1);
        let z = idx + 1;
        let w = if *w_pt > 0.0 { *w_pt } else { 24.0 };
        let h = if *h_pt > 0.0 { *h_pt } else { 12.0 };
        let esc_title = title
            .replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;")
            .replace('"', "&quot;");
        let shape = format!(
            "<v:shape id=\"{slot}\" o:spid=\"_x0000_s{spid}\" type=\"#_x0000_t75\" \
style='position:absolute;margin-left:0;margin-top:0;width:{w:.2}pt;height:{h:.2}pt;z-index:{z}'>\r\n\
  <v:imagedata o:relid=\"{rid}\" o:title=\"{esc_title}\"/>\r\n\
  <o:lock v:ext=\"edit\" rotation=\"t\"/>\r\n\
 </v:shape>"
        );
        dest.write_all(shape.as_bytes())
            .map_err(|e| GridError::Io(e.to_string()))?;
    }
    dest.write_all(b"</xml>\r\n")
        .map_err(|e| GridError::Io(e.to_string()))?;
    Ok(())
}

fn format_range_ref(tl: CellCoord, br: CellCoord) -> String {
    if tl == br {
        tl.to_a1()
    } else {
        format!("{}:{}", tl.to_a1(), br.to_a1())
    }
}

fn write_auto_filter_elem<W: Write>(
    w: &mut Writer<W>,
    af: &AutoFilterState,
    dxf_reg: &DxfRegistry,
    include_nested_sort: bool,
) -> std::io::Result<()> {
    let af_ref = format_range_ref(af.range.0, af.range.1);
    let has_nested_sort = include_nested_sort && af.sort_state.is_some();
    let el = w
        .create_element("autoFilter")
        .with_attribute(("ref", af_ref.as_str()));
    if af.columns.is_empty() && !has_nested_sort {
        el.write_empty()?;
        return Ok(());
    }

    el.write_inner_content(|w| {
        let mut col_ids: Vec<u16> = af.columns.keys().copied().collect();
        col_ids.sort_unstable();
        for cid in col_ids {
            let rule = &af.columns[&cid];
            let cid_s = cid.to_string();
            w.create_element("filterColumn")
                .with_attribute(("colId", cid_s.as_str()))
                .write_inner_content(|w| {
                    match rule {
                        FilterColumnRule::Values {
                            values,
                            include_blank,
                            date_groups,
                        } => {
                            let mut fel = w.create_element("filters");
                            if *include_blank {
                                fel = fel.with_attribute(("blank", "1"));
                            }
                            if values.is_empty() && date_groups.is_empty() {
                                fel.write_empty()?;
                            } else {
                                fel.write_inner_content(|w| {
                                    for v in values {
                                        let esc = escape_ooxml_text(v);
                                        w.create_element("filter")
                                            .with_attribute(("val", esc.as_str()))
                                            .write_empty()?;
                                    }
                                    for dg in date_groups {
                                        let y_s = dg.year.to_string();
                                        let mut dgel = w
                                            .create_element("dateGroupItem")
                                            .with_attribute(("year", y_s.as_str()));
                                        let m_s;
                                        if let Some(m) = dg.month {
                                            m_s = m.to_string();
                                            dgel = dgel.with_attribute(("month", m_s.as_str()));
                                        }
                                        let d_s;
                                        if let Some(d) = dg.day {
                                            d_s = d.to_string();
                                            dgel = dgel.with_attribute(("day", d_s.as_str()));
                                        }
                                        let h_s;
                                        if let Some(h) = dg.hour {
                                            h_s = h.to_string();
                                            dgel = dgel.with_attribute(("hour", h_s.as_str()));
                                        }
                                        let min_s;
                                        if let Some(mi) = dg.minute {
                                            min_s = mi.to_string();
                                            dgel = dgel.with_attribute(("minute", min_s.as_str()));
                                        }
                                        let sec_s;
                                        if let Some(se) = dg.second {
                                            sec_s = se.to_string();
                                            dgel = dgel.with_attribute(("second", sec_s.as_str()));
                                        }
                                        dgel = dgel.with_attribute((
                                            "dateTimeGrouping",
                                            dg.grouping.as_ooxml_str(),
                                        ));
                                        dgel.write_empty()?;
                                    }
                                    Ok(())
                                })?;
                            }
                        }
                        FilterColumnRule::Custom { criteria, and_mode } => {
                            let mut cfel = w.create_element("customFilters");
                            if *and_mode && criteria.len() > 1 {
                                cfel = cfel.with_attribute(("and", "1"));
                            }
                            if criteria.is_empty() {
                                cfel.write_empty()?;
                            } else {
                                cfel.write_inner_content(|w| {
                                    for c in criteria.iter().take(2) {
                                        let esc = escape_ooxml_text(&c.val);
                                        let mut item = w.create_element("customFilter");
                                        if c.op != CustomFilterOp::Equals {
                                            item = item
                                                .with_attribute(("operator", c.op.as_ooxml_str()));
                                        }
                                        item.with_attribute(("val", esc.as_str())).write_empty()?;
                                    }
                                    Ok(())
                                })?;
                            }
                        }
                        FilterColumnRule::Top10 {
                            top,
                            percent,
                            val,
                            filter_val,
                        } => {
                            let val_s = fmt_num(*val);
                            let mut t10 = w.create_element("top10");
                            if !*top {
                                t10 = t10.with_attribute(("top", "0"));
                            }
                            if *percent {
                                t10 = t10.with_attribute(("percent", "1"));
                            }
                            t10 = t10.with_attribute(("val", val_s.as_str()));
                            let fv_s;
                            if let Some(fv) = filter_val {
                                fv_s = fmt_num(*fv);
                                t10 = t10.with_attribute(("filterVal", fv_s.as_str()));
                            }
                            t10.write_empty()?;
                        }
                        FilterColumnRule::Dynamic {
                            criteria,
                            val,
                            max_val,
                        } => {
                            let mut dyn_el = w
                                .create_element("dynamicFilter")
                                .with_attribute(("type", criteria.as_ooxml_str()));
                            let val_s;
                            if let Some(v) = val {
                                val_s = fmt_num(*v);
                                dyn_el = dyn_el.with_attribute(("val", val_s.as_str()));
                            }
                            let max_s;
                            if let Some(mv) = max_val {
                                max_s = fmt_num(*mv);
                                dyn_el = dyn_el.with_attribute(("maxVal", max_s.as_str()));
                            }
                            dyn_el.write_empty()?;
                        }
                        FilterColumnRule::Color {
                            target_rgb,
                            is_font,
                        } => {
                            let mut col_el = w.create_element("colorFilter");
                            let dxf_s;
                            if let Some(rgb) = target_rgb {
                                if let Some(dxf_id) = dxf_reg.get_color(*is_font, *rgb) {
                                    dxf_s = dxf_id.to_string();
                                    col_el = col_el.with_attribute(("dxfId", dxf_s.as_str()));
                                }
                            }
                            if *is_font {
                                col_el = col_el.with_attribute(("cellColor", "0"));
                            }
                            col_el.write_empty()?;
                        }
                    }
                    Ok(())
                })?;
        }
        if include_nested_sort {
            if let Some(ss) = &af.sort_state {
                write_sort_state_elem(w, ss, ss.range.0.col, dxf_reg)?;
            }
        }
        Ok(())
    })?;
    Ok(())
}

fn write_sort_state_elem<W: Write>(
    w: &mut Writer<W>,
    ss: &SortSpec,
    base_col: u16,
    dxf_reg: &DxfRegistry,
) -> std::io::Result<()> {
    let ss_ref = format_range_ref(ss.range.0, ss.range.1);
    let mut el = w
        .create_element("sortState")
        .with_attribute(("ref", ss_ref.as_str()));
    if ss.case_sensitive {
        el = el.with_attribute(("caseSensitive", "1"));
    }
    if ss.keys.is_empty() {
        el.write_empty()?;
        return Ok(());
    }
    el.write_inner_content(|w| {
        for k in &ss.keys {
            let abs_col = base_col.saturating_add(k.col_offset);
            let cond_ref = format_range_ref(
                CellCoord {
                    row: ss.range.0.row,
                    col: abs_col,
                },
                CellCoord {
                    row: ss.range.1.row,
                    col: abs_col,
                },
            );
            let mut cond = w.create_element("sortCondition");
            if k.order == SortOrder::Descending {
                cond = cond.with_attribute(("descending", "1"));
            }
            if k.sort_on != SortOn::Values {
                cond = cond.with_attribute(("sortBy", k.sort_on.as_ooxml_str()));
            }
            let dxf_s;
            if let Some(rgb) = k.target_rgb {
                let is_font = k.sort_on == SortOn::FontColor;
                if matches!(k.sort_on, SortOn::CellColor | SortOn::FontColor) {
                    if let Some(dxf_id) = dxf_reg.get_color(is_font, rgb) {
                        dxf_s = dxf_id.to_string();
                        cond = cond.with_attribute(("dxfId", dxf_s.as_str()));
                    }
                }
            }
            let cl_esc;
            if let Some(list) = &k.custom_list {
                if !list.is_empty() {
                    cl_esc = escape_ooxml_text(&list.join(","));
                    cond = cond.with_attribute(("customList", cl_esc.as_str()));
                }
            }
            cond.with_attribute(("ref", cond_ref.as_str()))
                .write_empty()?;
        }
        Ok(())
    })?;
    Ok(())
}

struct X14DataBarEntry<'a> {
    sqref: String,
    guid: String,
    min_cfvo: &'a Cfvo,
    max_cfvo: &'a Cfvo,
    gradient: bool,
    negative_color_rgb: Option<u32>,
    border_color_rgb: Option<u32>,
}

struct X14IconSetEntry<'a> {
    sqref: String,
    guid: String,
    priority: u32,
    icon_set: CfIconSetType,
    thresholds: &'a [Cfvo],
    reverse: bool,
    show_value: bool,
}

fn write_conditional_formattings<'a, W: Write>(
    w: &mut Writer<W>,
    sp: &SheetPlan<'a>,
    dxf_reg: &DxfRegistry,
) -> std::io::Result<(Vec<X14DataBarEntry<'a>>, Vec<X14IconSetEntry<'a>>)> {
    let mut x14_databars: Vec<X14DataBarEntry<'a>> = Vec::new();
    let mut x14_iconsets: Vec<X14IconSetEntry<'a>> = Vec::new();
    let rules = sp.ws.cf_rules();
    if rules.is_empty() {
        return Ok((x14_databars, x14_iconsets));
    }

    // Group rules with identical normalized sqref string while preserving ascending priority order.
    let mut sorted_rules: Vec<&ConditionalFormatRule> = rules.iter().collect();
    sorted_rules.sort_by_key(|r| (r.priority, r.id));

    let mut groups: Vec<(String, Vec<&ConditionalFormatRule>)> = Vec::new();
    let mut group_idx: HashMap<String, usize> = HashMap::new();
    for rule in sorted_rules {
        let sqref_s = format_sqref_str(&rule.sqref);
        if let CfRuleKind::IconSet {
            icon_set,
            thresholds,
            reverse,
            show_value,
        } = &rule.kind
        {
            if icon_set.is_x14_only() {
                let hash_v: u64 = ((sp.sheet_id as u64) << 32)
                    | ((rule.priority as u64) << 16)
                    | ((x14_iconsets.len() as u64) + 1);
                let guid = format!(
                    "{{5384D38D-C691-48D7-93C2-{:012X}}}",
                    hash_v & 0xFFFF_FFFF_FFFF
                );
                x14_iconsets.push(X14IconSetEntry {
                    sqref: sqref_s,
                    guid,
                    priority: rule.priority,
                    icon_set: *icon_set,
                    thresholds: thresholds.as_slice(),
                    reverse: *reverse,
                    show_value: *show_value,
                });
                continue;
            }
        }
        if let Some(&idx) = group_idx.get(&sqref_s) {
            groups[idx].1.push(rule);
        } else {
            let idx = groups.len();
            group_idx.insert(sqref_s.clone(), idx);
            groups.push((sqref_s, vec![rule]));
        }
    }

    for (sqref_s, group_rules) in groups {
        w.create_element("conditionalFormatting")
            .with_attribute(("sqref", sqref_s.as_str()))
            .write_inner_content(|w| {
                for rule in group_rules {
                    write_cf_rule_elem(w, sp.sheet_id, &sqref_s, rule, dxf_reg, &mut x14_databars)?;
                }
                Ok(())
            })?;
    }

    Ok((x14_databars, x14_iconsets))
}

fn write_cfvo_elem<W: Write>(
    w: &mut Writer<W>,
    tag: &str,
    cfvo: &Cfvo,
    legacy_type: bool,
) -> std::io::Result<()> {
    let t_str = if legacy_type {
        cfvo.cfvo_type.as_legacy_ooxml_str()
    } else {
        cfvo.cfvo_type.as_ooxml_str()
    };
    let mut el = w.create_element(tag).with_attribute(("type", t_str));
    let val_esc;
    if let Some(ref v) = cfvo.val {
        let body = v.strip_prefix('=').unwrap_or(v);
        if !body.is_empty() {
            val_esc = escape_ooxml_text(body);
            el = el.with_attribute(("val", val_esc.as_str()));
        }
    }
    if !cfvo.gte {
        el = el.with_attribute(("gte", "0"));
    }
    el.write_empty()?;
    Ok(())
}

fn quote_excel_formula_str(s: &str) -> String {
    format!("\"{}\"", s.replace('"', "\"\""))
}

fn time_period_formula(period: CfTimePeriod, anchor_a1: &str) -> String {
    match period {
        CfTimePeriod::Today => format!("FLOOR({anchor_a1},1)=TODAY()"),
        CfTimePeriod::Yesterday => format!("FLOOR({anchor_a1},1)=TODAY()-1"),
        CfTimePeriod::Tomorrow => format!("FLOOR({anchor_a1},1)=TODAY()+1"),
        CfTimePeriod::Last7Days => {
            format!("AND(TODAY()-FLOOR({anchor_a1},1)<=6,FLOOR({anchor_a1},1)<=TODAY())")
        }
        CfTimePeriod::ThisWeek => format!(
            "AND(TODAY()-ROUNDDOWN({anchor_a1},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({anchor_a1},0)-TODAY()<=7-WEEKDAY(TODAY()))"
        ),
        CfTimePeriod::LastWeek => format!(
            "AND(TODAY()-ROUNDDOWN({anchor_a1},0)>=WEEKDAY(TODAY()),TODAY()-ROUNDDOWN({anchor_a1},0)<=WEEKDAY(TODAY())+6)"
        ),
        CfTimePeriod::NextWeek => format!(
            "AND(ROUNDDOWN({anchor_a1},0)-TODAY()>7-WEEKDAY(TODAY()),ROUNDDOWN({anchor_a1},0)-TODAY()<=14-WEEKDAY(TODAY()))"
        ),
        CfTimePeriod::ThisMonth => {
            format!("AND(MONTH({anchor_a1})=MONTH(TODAY()),YEAR({anchor_a1})=YEAR(TODAY()))")
        }
        CfTimePeriod::LastMonth => format!(
            "AND(MONTH({anchor_a1})=MONTH(EDATE(TODAY(),-1)),YEAR({anchor_a1})=YEAR(EDATE(TODAY(),-1)))"
        ),
        CfTimePeriod::NextMonth => format!(
            "AND(MONTH({anchor_a1})=MONTH(EDATE(TODAY(),1)),YEAR({anchor_a1})=YEAR(EDATE(TODAY(),1)))"
        ),
    }
}

fn write_cf_rule_elem<'a, W: Write>(
    w: &mut Writer<W>,
    sheet_id: u32,
    sqref_s: &str,
    rule: &'a ConditionalFormatRule,
    dxf_reg: &DxfRegistry,
    x14_databars: &mut Vec<X14DataBarEntry<'a>>,
) -> std::io::Result<()> {
    let prio_s = rule.priority.to_string();
    let anchor_a1 = rule.anchor().to_a1();
    let dxf_s = dxf_reg
        .try_map_wb_dxf(rule.kind.dxf_id())
        .map(|mapped| mapped.to_string());
    let rank_s;
    let sd_s;
    let text_esc;

    let type_str = match &rule.kind {
        CfRuleKind::CellIs { .. } => "cellIs",
        CfRuleKind::Expression { .. } => "expression",
        CfRuleKind::TextRule { op, .. } => op.as_ooxml_type_str(),
        CfRuleKind::Blanks { invert: false, .. } => "containsBlanks",
        CfRuleKind::Blanks { invert: true, .. } => "notContainsBlanks",
        CfRuleKind::Errors { invert: false, .. } => "containsErrors",
        CfRuleKind::Errors { invert: true, .. } => "notContainsErrors",
        CfRuleKind::TimePeriod { .. } => "timePeriod",
        CfRuleKind::TopBottom { .. } => "top10",
        CfRuleKind::AboveAverage { .. } => "aboveAverage",
        CfRuleKind::UniqueDuplicate { unique: true, .. } => "uniqueValues",
        CfRuleKind::UniqueDuplicate { unique: false, .. } => "duplicateValues",
        CfRuleKind::DataBar { .. } => "dataBar",
        CfRuleKind::ColorScale { .. } => "colorScale",
        CfRuleKind::IconSet { .. } => "iconSet",
    };

    let mut el = w
        .create_element("cfRule")
        .with_attribute(("type", type_str));
    if let Some(ref ds) = dxf_s {
        el = el.with_attribute(("dxfId", ds.as_str()));
    }
    el = el.with_attribute(("priority", prio_s.as_str()));
    if rule.stop_if_true {
        el = el.with_attribute(("stopIfTrue", "1"));
    }

    match &rule.kind {
        CfRuleKind::CellIs { operator, .. } => {
            el = el.with_attribute(("operator", operator.as_ooxml_str()));
        }
        CfRuleKind::TextRule { op, text, .. } => {
            text_esc = escape_ooxml_text(text);
            el = el
                .with_attribute(("operator", op.as_ooxml_operator_str()))
                .with_attribute(("text", text_esc.as_str()));
        }
        CfRuleKind::TimePeriod { period, .. } => {
            el = el.with_attribute(("timePeriod", period.as_ooxml_str()));
        }
        CfRuleKind::TopBottom {
            bottom,
            percent,
            rank,
            ..
        } => {
            rank_s = (*rank).to_string();
            if *bottom {
                el = el.with_attribute(("bottom", "1"));
            }
            if *percent {
                el = el.with_attribute(("percent", "1"));
            }
            el.with_attribute(("rank", rank_s.as_str())).write_empty()?;
            return Ok(());
        }
        CfRuleKind::AboveAverage {
            above,
            equal_average,
            std_dev,
            ..
        } => {
            if !*above {
                el = el.with_attribute(("aboveAverage", "0"));
            }
            if *equal_average {
                el = el.with_attribute(("equalAverage", "1"));
            }
            if let Some(sd) = std_dev {
                if *sd > 0 {
                    sd_s = sd.to_string();
                    el = el.with_attribute(("stdDev", sd_s.as_str()));
                }
            }
            el.write_empty()?;
            return Ok(());
        }
        CfRuleKind::UniqueDuplicate { .. } => {
            el.write_empty()?;
            return Ok(());
        }
        CfRuleKind::Expression { .. }
        | CfRuleKind::Blanks { .. }
        | CfRuleKind::Errors { .. }
        | CfRuleKind::DataBar { .. }
        | CfRuleKind::ColorScale { .. }
        | CfRuleKind::IconSet { .. } => {}
    }

    el.write_inner_content(|w| {
        match &rule.kind {
            CfRuleKind::CellIs {
                operator,
                formula1,
                formula2,
                ..
            } => {
                let formula1 = &*crate::formula::array_class::signs_as_calls(formula1);
                let f1 = escape_ooxml_text(formula1.strip_prefix('=').unwrap_or(formula1));
                w.create_element("formula")
                    .write_text_content(BytesText::new(&f1))?;
                if operator.needs_two_formulas() {
                    if let Some(ref raw2) = formula2 {
                        let raw2 = &*crate::formula::array_class::signs_as_calls(raw2);
                        let f2 = escape_ooxml_text(raw2.strip_prefix('=').unwrap_or(raw2));
                        w.create_element("formula")
                            .write_text_content(BytesText::new(&f2))?;
                    }
                }
            }
            CfRuleKind::Expression { formula, .. } => {
                let formula = &*crate::formula::array_class::signs_as_calls(formula);
                let f = escape_ooxml_text(formula.strip_prefix('=').unwrap_or(formula));
                w.create_element("formula")
                    .write_text_content(BytesText::new(&f))?;
            }
            CfRuleKind::TextRule { op, text, .. } => {
                let q = quote_excel_formula_str(text);
                let f = match op {
                    CfTextOperator::ContainsText => {
                        format!("NOT(ISERROR(SEARCH({q},{anchor_a1})))")
                    }
                    CfTextOperator::NotContains => format!("ISERROR(SEARCH({q},{anchor_a1}))"),
                    CfTextOperator::BeginsWith => format!("LEFT({anchor_a1},LEN({q}))={q}"),
                    CfTextOperator::EndsWith => format!("RIGHT({anchor_a1},LEN({q}))={q}"),
                };
                w.create_element("formula")
                    .write_text_content(BytesText::new(&escape_ooxml_text(&f)))?;
            }
            CfRuleKind::Blanks { invert, .. } => {
                let f = if *invert {
                    format!("LEN(TRIM({anchor_a1}))>0")
                } else {
                    format!("LEN(TRIM({anchor_a1}))=0")
                };
                w.create_element("formula")
                    .write_text_content(BytesText::new(&f))?;
            }
            CfRuleKind::Errors { invert, .. } => {
                let f = if *invert {
                    format!("NOT(ISERROR({anchor_a1}))")
                } else {
                    format!("ISERROR({anchor_a1})")
                };
                w.create_element("formula")
                    .write_text_content(BytesText::new(&f))?;
            }
            CfRuleKind::TimePeriod { period, .. } => {
                let f = time_period_formula(*period, &anchor_a1);
                w.create_element("formula")
                    .write_text_content(BytesText::new(&f))?;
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
                let mut db = w.create_element("dataBar");
                if !*show_value {
                    db = db.with_attribute(("showValue", "0"));
                }
                db.write_inner_content(|w| {
                    write_cfvo_elem(w, "cfvo", min_cfvo, true)?;
                    write_cfvo_elem(w, "cfvo", max_cfvo, true)?;
                    let argb = argb_hex(*color_rgb);
                    w.create_element("color")
                        .with_attribute(("rgb", argb.as_str()))
                        .write_empty()?;
                    Ok(())
                })?;

                let needs_x14 = !*gradient
                    || negative_color_rgb.is_some()
                    || border_color_rgb.is_some()
                    || min_cfvo.cfvo_type == crate::grid::CfvoType::AutoMin
                    || max_cfvo.cfvo_type == crate::grid::CfvoType::AutoMax;
                if needs_x14 {
                    let guid = format!(
                        "{{{:08X}-{:04X}-4000-8000-{:012X}}}",
                        sheet_id,
                        rule.id & 0xFFFF,
                        ((rule.priority as u64) << 16) | (x14_databars.len() as u64)
                    );
                    w.create_element("extLst").write_inner_content(|w| {
                        w.create_element("ext")
                            .with_attribute(("uri", "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"))
                            .with_attribute((
                                "xmlns:x14",
                                "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
                            ))
                            .write_inner_content(|w| {
                                w.create_element("x14:id")
                                    .write_text_content(BytesText::new(&guid))?;
                                Ok(())
                            })?;
                        Ok(())
                    })?;
                    x14_databars.push(X14DataBarEntry {
                        sqref: sqref_s.to_string(),
                        guid,
                        min_cfvo,
                        max_cfvo,
                        gradient: *gradient,
                        negative_color_rgb: *negative_color_rgb,
                        border_color_rgb: *border_color_rgb,
                    });
                }
            }
            CfRuleKind::ColorScale { points } => {
                w.create_element("colorScale").write_inner_content(|w| {
                    for (cfvo, _) in points {
                        write_cfvo_elem(w, "cfvo", cfvo, true)?;
                    }
                    for &(_, rgb) in points {
                        let argb = argb_hex(rgb);
                        w.create_element("color")
                            .with_attribute(("rgb", argb.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }
            CfRuleKind::IconSet {
                icon_set,
                thresholds,
                reverse,
                show_value,
            } => {
                let mut is_el = w.create_element("iconSet");
                if *icon_set != CfIconSetType::CustomSet {
                    is_el = is_el.with_attribute(("iconSet", icon_set.as_ooxml_str()));
                }
                if !*show_value {
                    is_el = is_el.with_attribute(("showValue", "0"));
                }
                if *reverse {
                    is_el = is_el.with_attribute(("reverse", "1"));
                }
                is_el.write_inner_content(|w| {
                    for cfvo in thresholds {
                        write_cfvo_elem(w, "cfvo", cfvo, true)?;
                    }
                    Ok(())
                })?;
            }
            CfRuleKind::TopBottom { .. }
            | CfRuleKind::AboveAverage { .. }
            | CfRuleKind::UniqueDuplicate { .. } => {}
        }
        Ok(())
    })?;
    Ok(())
}

const NS_XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
const X14_SPARKLINES_EXT_URI: &str = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

fn qualify_sparkline_formula(sheet_name: &str, raw: &str) -> String {
    let trimmed = raw.trim().strip_prefix('=').unwrap_or(raw.trim());
    if trimmed.contains('!') || trimmed.is_empty() {
        trimmed.to_string()
    } else {
        let needs_quotes = sheet_name.is_empty()
            || !sheet_name
                .chars()
                .all(|c| c.is_ascii_alphanumeric() || c == '_');
        if needs_quotes {
            format!("'{}'!{trimmed}", sheet_name.replace('\'', "''"))
        } else {
            format!("{sheet_name}!{trimmed}")
        }
    }
}

fn write_sparkline_color<W: Write>(w: &mut Writer<W>, tag: &str, rgb: u32) -> std::io::Result<()> {
    let hex = argb_hex(rgb);
    w.create_element(tag)
        .with_attribute(("rgb", hex.as_str()))
        .write_empty()?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn write_sheet_ext_lst<W: Write>(
    w: &mut Writer<W>,
    sheet_name: &str,
    entries: &[X14DataBarEntry<'_>],
    x14_iconsets: &[X14IconSetEntry<'_>],
    x14_dv_rules: &[&ValidationRule],
    sparkline_groups: &[SparklineGroup],
    slicer_rids: &[String],
    timeline_rids: &[String],
) -> std::io::Result<()> {
    w.create_element("extLst").write_inner_content(|w| {
        if !entries.is_empty() || !x14_iconsets.is_empty() {
            w.create_element("ext")
                .with_attribute(("uri", "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"))
                .with_attribute(("xmlns:x14", NS_X14))
                .write_inner_content(|w| {
                    w.create_element("x14:conditionalFormattings")
                        .write_inner_content(|w| {
                            for entry in entries {
                                w.create_element("x14:conditionalFormatting")
                                    .with_attribute((
                                        "xmlns:xm",
                                        "http://schemas.microsoft.com/office/excel/2006/main",
                                    ))
                                    .write_inner_content(|w| {
                                        w.create_element("x14:cfRule")
                                            .with_attribute(("type", "dataBar"))
                                            .with_attribute(("id", entry.guid.as_str()))
                                            .write_inner_content(|w| {
                                                let mut db = w
                                                    .create_element("x14:dataBar")
                                                    .with_attribute(("minLength", "0"))
                                                    .with_attribute(("maxLength", "100"));
                                                if entry.border_color_rgb.is_some() {
                                                    db = db.with_attribute(("border", "1"));
                                                }
                                                if !entry.gradient {
                                                    db = db.with_attribute(("gradient", "0"));
                                                }
                                                if entry.negative_color_rgb.is_none() {
                                                    db = db.with_attribute((
                                                        "negativeBarColorSameAsPositive",
                                                        "0",
                                                    ));
                                                }
                                                db.write_inner_content(|w| {
                                                    for cfvo in [entry.min_cfvo, entry.max_cfvo] {
                                                        let t_str = cfvo.cfvo_type.as_ooxml_str();
                                                        let el = w
                                                            .create_element("x14:cfvo")
                                                            .with_attribute(("type", t_str));
                                                        if let Some(body) = cfvo
                                                            .val
                                                            .as_deref()
                                                            .map(|v| {
                                                                v.strip_prefix('=').unwrap_or(v)
                                                            })
                                                            .filter(|s| !s.is_empty())
                                                        {
                                                            let esc = escape_ooxml_text(body);
                                                            el.write_inner_content(|w| {
                                                                w.create_element("xm:f")
                                                                    .write_text_content(
                                                                        BytesText::new(&esc),
                                                                    )?;
                                                                Ok(())
                                                            })?;
                                                        } else {
                                                            el.write_empty()?;
                                                        }
                                                    }
                                                    if let Some(brgb) = entry.border_color_rgb {
                                                        let argb = argb_hex(brgb);
                                                        w.create_element("x14:borderColor")
                                                            .with_attribute(("rgb", argb.as_str()))
                                                            .write_empty()?;
                                                    }
                                                    if let Some(nrgb) = entry.negative_color_rgb {
                                                        let argb = argb_hex(nrgb);
                                                        w.create_element("x14:negativeFillColor")
                                                            .with_attribute(("rgb", argb.as_str()))
                                                            .write_empty()?;
                                                    }
                                                    Ok(())
                                                })?;
                                                Ok(())
                                            })?;
                                        w.create_element("xm:sqref")
                                            .write_text_content(BytesText::new(&entry.sqref))?;
                                        Ok(())
                                    })?;
                            }
                            for is_entry in x14_iconsets {
                                let prio_s = is_entry.priority.to_string();
                                w.create_element("x14:conditionalFormatting")
                                    .with_attribute((
                                        "xmlns:xm",
                                        "http://schemas.microsoft.com/office/excel/2006/main",
                                    ))
                                    .write_inner_content(|w| {
                                        w.create_element("x14:cfRule")
                                            .with_attribute(("type", "iconSet"))
                                            .with_attribute(("priority", prio_s.as_str()))
                                            .with_attribute(("id", is_entry.guid.as_str()))
                                            .write_inner_content(|w| {
                                                let mut is_el = w
                                                    .create_element("x14:iconSet")
                                                    .with_attribute((
                                                        "iconSet",
                                                        is_entry.icon_set.as_ooxml_str(),
                                                    ));
                                                if !is_entry.show_value {
                                                    is_el =
                                                        is_el.with_attribute(("showValue", "0"));
                                                }
                                                if is_entry.reverse {
                                                    is_el = is_el.with_attribute(("reverse", "1"));
                                                }
                                                is_el.write_inner_content(|w| {
                                                    for cfvo in is_entry.thresholds {
                                                        let t_str = cfvo.cfvo_type.as_ooxml_str();
                                                        let mut cel = w
                                                            .create_element("x14:cfvo")
                                                            .with_attribute(("type", t_str));
                                                        if !cfvo.gte {
                                                            cel = cel.with_attribute(("gte", "0"));
                                                        }
                                                        if let Some(body) = cfvo
                                                            .val
                                                            .as_deref()
                                                            .map(|v| {
                                                                v.strip_prefix('=').unwrap_or(v)
                                                            })
                                                            .filter(|s| !s.is_empty())
                                                        {
                                                            let esc = escape_ooxml_text(body);
                                                            cel.write_inner_content(|w| {
                                                                w.create_element("xm:f")
                                                                    .write_text_content(
                                                                        BytesText::new(&esc),
                                                                    )?;
                                                                Ok(())
                                                            })?;
                                                        } else {
                                                            cel.write_empty()?;
                                                        }
                                                    }
                                                    Ok(())
                                                })?;
                                                Ok(())
                                            })?;
                                        w.create_element("xm:sqref")
                                            .write_text_content(BytesText::new(&is_entry.sqref))?;
                                        Ok(())
                                    })?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
        }
        if !x14_dv_rules.is_empty() {
            let dv_cnt_s = x14_dv_rules.len().to_string();
            w.create_element("ext")
                .with_attribute(("uri", X14_DATA_VALIDATIONS_EXT_URI))
                .with_attribute(("xmlns:x14", NS_X14))
                .write_inner_content(|w| {
                    w.create_element("x14:dataValidations")
                        .with_attribute(("count", dv_cnt_s.as_str()))
                        .with_attribute(("xmlns:xm", NS_XM))
                        .write_inner_content(|w| {
                            for rule in x14_dv_rules {
                                let mut el = w.create_element("x14:dataValidation");
                                let type_s = match rule.dv_type {
                                    ValidationType::Any => None,
                                    ValidationType::Whole => Some("whole"),
                                    ValidationType::Decimal => Some("decimal"),
                                    ValidationType::List => Some("list"),
                                    ValidationType::Date => Some("date"),
                                    ValidationType::Time => Some("time"),
                                    ValidationType::TextLength => Some("textLength"),
                                    ValidationType::Custom => Some("custom"),
                                };
                                if let Some(ts) = type_s {
                                    el = el.with_attribute(("type", ts));
                                }
                                let uses_operator = matches!(
                                    rule.dv_type,
                                    ValidationType::Whole
                                        | ValidationType::Decimal
                                        | ValidationType::Date
                                        | ValidationType::Time
                                        | ValidationType::TextLength
                                );
                                if uses_operator && rule.operator != CfOperator::Between {
                                    el = el
                                        .with_attribute(("operator", rule.operator.as_ooxml_str()));
                                }
                                match rule.alert_style {
                                    ValidationAlertStyle::Stop => {}
                                    ValidationAlertStyle::Warning => {
                                        el = el.with_attribute(("errorStyle", "warning"));
                                    }
                                    ValidationAlertStyle::Information => {
                                        el = el.with_attribute(("errorStyle", "information"));
                                    }
                                }
                                if rule.allow_blank {
                                    el = el.with_attribute(("allowBlank", "1"));
                                }
                                if rule.dv_type == ValidationType::List && !rule.show_dropdown {
                                    el = el.with_attribute(("showDropDown", "1"));
                                }
                                if rule.show_input {
                                    el = el.with_attribute(("showInputMessage", "1"));
                                }
                                if rule.show_error {
                                    el = el.with_attribute(("showErrorMessage", "1"));
                                }
                                let pt_esc;
                                if !rule.input_title.is_empty() {
                                    pt_esc = escape_ooxml_text(&rule.input_title);
                                    el = el.with_attribute(("promptTitle", pt_esc.as_str()));
                                }
                                let p_esc;
                                if !rule.input_message.is_empty() {
                                    p_esc = escape_ooxml_text(&rule.input_message);
                                    el = el.with_attribute(("prompt", p_esc.as_str()));
                                }
                                let et_esc;
                                if !rule.error_title.is_empty() {
                                    et_esc = escape_ooxml_text(&rule.error_title);
                                    el = el.with_attribute(("errorTitle", et_esc.as_str()));
                                }
                                let e_esc;
                                if !rule.error_message.is_empty() {
                                    e_esc = escape_ooxml_text(&rule.error_message);
                                    el = el.with_attribute(("error", e_esc.as_str()));
                                }
                                let f1 = rule
                                    .formula1
                                    .as_deref()
                                    .map(str::trim)
                                    .filter(|s| !s.is_empty());
                                let f2 = rule
                                    .formula2
                                    .as_deref()
                                    .map(str::trim)
                                    .filter(|s| !s.is_empty())
                                    .filter(|_| {
                                        matches!(
                                            rule.operator,
                                            CfOperator::Between | CfOperator::NotBetween
                                        )
                                    });
                                let sqref_s = format_sqref_str(&rule.sqref);
                                el.write_inner_content(|w| {
                                    if let Some(raw1) = f1 {
                                        let s1 = format_dv_formula_for_xml(rule, raw1);
                                        w.create_element("x14:formula1").write_inner_content(
                                            |w| {
                                                w.create_element("xm:f")
                                                    .write_text_content(BytesText::new(&s1))?;
                                                Ok(())
                                            },
                                        )?;
                                    }
                                    if let Some(raw2) = f2 {
                                        let s2 = format_dv_formula_for_xml(rule, raw2);
                                        w.create_element("x14:formula2").write_inner_content(
                                            |w| {
                                                w.create_element("xm:f")
                                                    .write_text_content(BytesText::new(&s2))?;
                                                Ok(())
                                            },
                                        )?;
                                    }
                                    w.create_element("xm:sqref")
                                        .write_text_content(BytesText::new(&sqref_s))?;
                                    Ok(())
                                })?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
        }
        if !sparkline_groups.is_empty() {
            w.create_element("ext")
                .with_attribute(("uri", X14_SPARKLINES_EXT_URI))
                .with_attribute(("xmlns:x14", NS_X14))
                .write_inner_content(|w| {
                    w.create_element("x14:sparklineGroups")
                        .with_attribute(("xmlns:xm", NS_XM))
                        .write_inner_content(|w| {
                            for grp in sparkline_groups {
                                let mut el = w.create_element("x14:sparklineGroup");
                                let manual_max_s = grp
                                    .manual_max
                                    .filter(|_| grp.max_axis_type == SparklineScale::Custom)
                                    .map(|v| v.to_string());
                                let manual_min_s = grp
                                    .manual_min
                                    .filter(|_| grp.min_axis_type == SparklineScale::Custom)
                                    .map(|v| v.to_string());
                                let lw_s = ((grp.line_weight_pt - 0.75).abs() > 1e-6)
                                    .then(|| grp.line_weight_pt.to_string());
                                if let Some(ref s) = manual_max_s {
                                    el = el.with_attribute(("manualMax", s.as_str()));
                                }
                                if let Some(ref s) = manual_min_s {
                                    el = el.with_attribute(("manualMin", s.as_str()));
                                }
                                if let Some(ref s) = lw_s {
                                    el = el.with_attribute(("lineWeight", s.as_str()));
                                }
                                if grp.spark_type != SparklineType::Line {
                                    el = el.with_attribute(("type", grp.spark_type.as_ooxml_str()));
                                }
                                if grp.date_axis {
                                    el = el.with_attribute(("dateAxis", "1"));
                                }
                                match grp.display_blanks_as {
                                    ChartDisplayBlanksAs::NotPlotted => {
                                        el = el.with_attribute(("displayEmptyCellsAs", "gap"));
                                    }
                                    ChartDisplayBlanksAs::Interpolated => {
                                        el = el.with_attribute(("displayEmptyCellsAs", "span"));
                                    }
                                    ChartDisplayBlanksAs::Zero => {}
                                }
                                if grp.show_markers {
                                    el = el.with_attribute(("markers", "1"));
                                }
                                if grp.show_high {
                                    el = el.with_attribute(("high", "1"));
                                }
                                if grp.show_low {
                                    el = el.with_attribute(("low", "1"));
                                }
                                if grp.show_first {
                                    el = el.with_attribute(("first", "1"));
                                }
                                if grp.show_last {
                                    el = el.with_attribute(("last", "1"));
                                }
                                if grp.show_negative {
                                    el = el.with_attribute(("negative", "1"));
                                }
                                if grp.display_x_axis {
                                    el = el.with_attribute(("displayXAxis", "1"));
                                }
                                if grp.display_hidden {
                                    el = el.with_attribute(("displayHidden", "1"));
                                }
                                if grp.min_axis_type != SparklineScale::Individual {
                                    el = el.with_attribute((
                                        "minAxisType",
                                        grp.min_axis_type.as_ooxml_str(),
                                    ));
                                }
                                if grp.max_axis_type != SparklineScale::Individual {
                                    el = el.with_attribute((
                                        "maxAxisType",
                                        grp.max_axis_type.as_ooxml_str(),
                                    ));
                                }
                                if grp.right_to_left {
                                    el = el.with_attribute(("rightToLeft", "1"));
                                }
                                el.write_inner_content(|w| {
                                    write_sparkline_color(
                                        w,
                                        "x14:colorSeries",
                                        grp.colors.series_rgb,
                                    )?;
                                    write_sparkline_color(
                                        w,
                                        "x14:colorNegative",
                                        grp.colors.negative_rgb,
                                    )?;
                                    write_sparkline_color(w, "x14:colorAxis", grp.colors.axis_rgb)?;
                                    write_sparkline_color(
                                        w,
                                        "x14:colorMarkers",
                                        grp.colors.markers_rgb,
                                    )?;
                                    write_sparkline_color(
                                        w,
                                        "x14:colorFirst",
                                        grp.colors.first_rgb,
                                    )?;
                                    write_sparkline_color(w, "x14:colorLast", grp.colors.last_rgb)?;
                                    write_sparkline_color(w, "x14:colorHigh", grp.colors.high_rgb)?;
                                    write_sparkline_color(w, "x14:colorLow", grp.colors.low_rgb)?;
                                    if grp.date_axis {
                                        if let Some(ref df) = grp.date_formula {
                                            let qdf = qualify_sparkline_formula(sheet_name, df);
                                            if !qdf.is_empty() {
                                                w.create_element("xm:f")
                                                    .write_text_content(BytesText::new(&qdf))?;
                                            }
                                        }
                                    }
                                    w.create_element("x14:sparklines").write_inner_content(
                                        |w| {
                                            for item in &grp.items {
                                                let qf = qualify_sparkline_formula(
                                                    sheet_name,
                                                    &item.data_formula,
                                                );
                                                let sq = item.location.to_a1();
                                                w.create_element("x14:sparkline")
                                                    .write_inner_content(|w| {
                                                        w.create_element("xm:f")
                                                            .write_text_content(BytesText::new(
                                                                &qf,
                                                            ))?;
                                                        w.create_element("xm:sqref")
                                                            .write_text_content(BytesText::new(
                                                                &sq,
                                                            ))?;
                                                        Ok(())
                                                    })?;
                                            }
                                            Ok(())
                                        },
                                    )?;
                                    Ok(())
                                })?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
        }
        if !slicer_rids.is_empty() {
            w.create_element("ext")
                .with_attribute(("uri", X14_SLICER_LIST_EXT_URI))
                .with_attribute(("xmlns:x14", NS_X14))
                .write_inner_content(|w| {
                    w.create_element("x14:slicerList")
                        .write_inner_content(|w| {
                            for rid in slicer_rids {
                                w.create_element("x14:slicer")
                                    .with_attribute(("r:id", rid.as_str()))
                                    .write_empty()?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
        }
        if !timeline_rids.is_empty() {
            w.create_element("ext")
                .with_attribute(("uri", X15_TIMELINE_REFS_EXT_URI))
                .with_attribute(("xmlns:x15", NS_X15))
                .write_inner_content(|w| {
                    w.create_element("x15:timelineRefs")
                        .write_inner_content(|w| {
                            for rid in timeline_rids {
                                w.create_element("x15:timelineRef")
                                    .with_attribute(("r:id", rid.as_str()))
                                    .write_empty()?;
                            }
                            Ok(())
                        })?;
                    Ok(())
                })?;
        }
        Ok(())
    })?;
    Ok(())
}

fn format_dv_formula_for_xml(rule: &ValidationRule, raw: &str) -> String {
    let raw = &*crate::formula::array_class::signs_as_calls(raw);
    let trimmed = raw.trim();
    if rule.dv_type == ValidationType::List {
        if let Some(stripped) = trimmed.strip_prefix('=') {
            return escape_ooxml_text(stripped);
        }
        if trimmed.starts_with('"') {
            return escape_ooxml_text(trimmed);
        }
        return escape_ooxml_text(&format!("\"{trimmed}\""));
    }
    let stripped = trimmed.strip_prefix('=').unwrap_or(trimmed);
    escape_ooxml_text(stripped)
}

fn is_x14_cross_sheet_dv(rule: &ValidationRule) -> bool {
    let has_cross_ref = |f: Option<&str>| -> bool {
        let Some(raw) = f.map(str::trim).filter(|s| !s.is_empty()) else {
            return false;
        };
        if raw.starts_with('"') && raw.ends_with('"') {
            return false;
        }
        raw.contains('!')
    };
    has_cross_ref(rule.formula1.as_deref()) || has_cross_ref(rule.formula2.as_deref())
}

fn write_data_validations<'a, W: Write>(
    w: &mut Writer<W>,
    ws: &'a Worksheet,
) -> std::io::Result<Vec<&'a ValidationRule>> {
    let all_rules = ws.validation_rules();
    if all_rules.is_empty() {
        return Ok(Vec::new());
    }
    let mut std_rules: Vec<&'a ValidationRule> = Vec::new();
    let mut x14_rules: Vec<&'a ValidationRule> = Vec::new();
    for rule in all_rules {
        if is_x14_cross_sheet_dv(rule) {
            x14_rules.push(rule);
        } else {
            std_rules.push(rule);
        }
    }
    if std_rules.is_empty() {
        return Ok(x14_rules);
    }
    let count_s = std_rules.len().to_string();
    w.create_element("dataValidations")
        .with_attribute(("count", count_s.as_str()))
        .write_inner_content(|w| {
            for rule in &std_rules {
                let mut el = w.create_element("dataValidation");
                let type_s = match rule.dv_type {
                    ValidationType::Any => None,
                    ValidationType::Whole => Some("whole"),
                    ValidationType::Decimal => Some("decimal"),
                    ValidationType::List => Some("list"),
                    ValidationType::Date => Some("date"),
                    ValidationType::Time => Some("time"),
                    ValidationType::TextLength => Some("textLength"),
                    ValidationType::Custom => Some("custom"),
                };
                if let Some(ts) = type_s {
                    el = el.with_attribute(("type", ts));
                }
                let uses_operator = matches!(
                    rule.dv_type,
                    ValidationType::Whole
                        | ValidationType::Decimal
                        | ValidationType::Date
                        | ValidationType::Time
                        | ValidationType::TextLength
                );
                if uses_operator && rule.operator != CfOperator::Between {
                    el = el.with_attribute(("operator", rule.operator.as_ooxml_str()));
                }
                match rule.alert_style {
                    ValidationAlertStyle::Stop => {}
                    ValidationAlertStyle::Warning => {
                        el = el.with_attribute(("errorStyle", "warning"));
                    }
                    ValidationAlertStyle::Information => {
                        el = el.with_attribute(("errorStyle", "information"));
                    }
                }
                if let Some(ref ime) = rule.ime_mode {
                    if !ime.trim().is_empty() {
                        el = el.with_attribute(("imeMode", ime.trim()));
                    }
                }
                if rule.allow_blank {
                    el = el.with_attribute(("allowBlank", "1"));
                }
                // Inverted OOXML polarity: showDropDown="1" hides the List dropdown arrow.
                if rule.dv_type == ValidationType::List && !rule.show_dropdown {
                    el = el.with_attribute(("showDropDown", "1"));
                }
                if rule.show_input {
                    el = el.with_attribute(("showInputMessage", "1"));
                }
                if rule.show_error {
                    el = el.with_attribute(("showErrorMessage", "1"));
                }
                let pt_esc;
                if !rule.input_title.is_empty() {
                    pt_esc = escape_ooxml_text(&rule.input_title);
                    el = el.with_attribute(("promptTitle", pt_esc.as_str()));
                }
                let p_esc;
                if !rule.input_message.is_empty() {
                    p_esc = escape_ooxml_text(&rule.input_message);
                    el = el.with_attribute(("prompt", p_esc.as_str()));
                }
                let et_esc;
                if !rule.error_title.is_empty() {
                    et_esc = escape_ooxml_text(&rule.error_title);
                    el = el.with_attribute(("errorTitle", et_esc.as_str()));
                }
                let e_esc;
                if !rule.error_message.is_empty() {
                    e_esc = escape_ooxml_text(&rule.error_message);
                    el = el.with_attribute(("error", e_esc.as_str()));
                }
                let sqref_s = format_sqref_str(&rule.sqref);
                el = el.with_attribute(("sqref", sqref_s.as_str()));

                let f1 = rule
                    .formula1
                    .as_deref()
                    .map(str::trim)
                    .filter(|s| !s.is_empty());
                let f2 = rule
                    .formula2
                    .as_deref()
                    .map(str::trim)
                    .filter(|s| !s.is_empty())
                    .filter(|_| {
                        matches!(rule.operator, CfOperator::Between | CfOperator::NotBetween)
                    });

                if f1.is_none() && f2.is_none() {
                    el.write_empty()?;
                } else {
                    el.write_inner_content(|w| {
                        if let Some(raw1) = f1 {
                            let s1 = format_dv_formula_for_xml(rule, raw1);
                            w.create_element("formula1")
                                .write_text_content(BytesText::new(&s1))?;
                        }
                        if let Some(raw2) = f2 {
                            let s2 = format_dv_formula_for_xml(rule, raw2);
                            w.create_element("formula2")
                                .write_text_content(BytesText::new(&s2))?;
                        }
                        Ok(())
                    })?;
                }
            }
            Ok(())
        })?;
    Ok(x14_rules)
}

fn write_table_xml<W: Write>(
    dest: &mut W,
    tbl: &ExcelTable,
    dxf_reg: &DxfRegistry,
) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let id_s = tbl.id.to_string();
    let name_esc = escape_ooxml_text(&tbl.name);
    let disp_esc = escape_ooxml_text(&tbl.display_name);
    let ref_s = format_range_ref(tbl.range.0, tbl.range.1);
    let hdr_cnt_s = tbl.header_row_count.to_string();
    let tot_cnt_s = tbl.totals_row_count.to_string();

    let mut elem = w
        .create_element("table")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("id", id_s.as_str()))
        .with_attribute(("name", name_esc.as_str()))
        .with_attribute(("displayName", disp_esc.as_str()))
        .with_attribute(("ref", ref_s.as_str()));

    if tbl.header_row_count != 1 {
        elem = elem.with_attribute(("headerRowCount", hdr_cnt_s.as_str()));
    }
    if tbl.totals_row_count > 0 {
        elem = elem.with_attribute(("totalsRowCount", tot_cnt_s.as_str()));
    }

    elem.write_inner_content(|w| {
        if tbl.header_row_count > 0 {
            if let Some(af) = &tbl.auto_filter {
                write_auto_filter_elem(w, af, dxf_reg, false)?;
                if let Some(ss) = &af.sort_state {
                    write_sort_state_elem(w, ss, ss.range.0.col, dxf_reg)?;
                }
            }
        }

        let col_cnt_s = tbl.columns.len().to_string();
        w.create_element("tableColumns")
            .with_attribute(("count", col_cnt_s.as_str()))
            .write_inner_content(|w| {
                for col in &tbl.columns {
                    let cid_s = col.id.to_string();
                    let cname_esc = escape_ooxml_text(&col.name);
                    let mut col_el = w
                        .create_element("tableColumn")
                        .with_attribute(("id", cid_s.as_str()))
                        .with_attribute(("name", cname_esc.as_str()));
                    let lbl_esc;
                    if let Some(ref lbl) = col.totals_label {
                        lbl_esc = escape_ooxml_text(lbl);
                        col_el = col_el.with_attribute(("totalsRowLabel", lbl_esc.as_str()));
                    }
                    if col.totals_calculation != TotalsCalculation::None {
                        col_el = col_el.with_attribute((
                            "totalsRowFunction",
                            col.totals_calculation.as_ooxml_str(),
                        ));
                    }

                    let calc_f = col
                        .calculated_column_formula
                        .as_deref()
                        .map(|s| s.strip_prefix('=').unwrap_or(s))
                        .filter(|s| !s.is_empty())
                        .map(|s| {
                            crate::formula::qualify_structured_refs_for_ooxml(
                                s,
                                Some(tbl.name.as_str()),
                            )
                        });
                    let tot_f = col
                        .totals_formula
                        .as_deref()
                        .map(|s| s.strip_prefix('=').unwrap_or(s))
                        .filter(|s| !s.is_empty())
                        .map(|s| {
                            crate::formula::qualify_structured_refs_for_ooxml(
                                s,
                                Some(tbl.name.as_str()),
                            )
                        });

                    if calc_f.is_none() && tot_f.is_none() {
                        col_el.write_empty()?;
                    } else {
                        col_el.write_inner_content(|w| {
                            if let Some(ref cf) = calc_f {
                                let esc = escape_ooxml_text(cf);
                                let mut el = w.create_element("calculatedColumnFormula");
                                if needs_xml_space_preserve(cf) {
                                    el = el.with_attribute(("xml:space", "preserve"));
                                }
                                el.write_text_content(BytesText::new(&esc))?;
                            }
                            if let Some(ref tf) = tot_f {
                                let esc = escape_ooxml_text(tf);
                                let mut el = w.create_element("totalsRowFormula");
                                if needs_xml_space_preserve(tf) {
                                    el = el.with_attribute(("xml:space", "preserve"));
                                }
                                el.write_text_content(BytesText::new(&esc))?;
                            }
                            Ok(())
                        })?;
                    }
                }
                Ok(())
            })?;

        w.create_element("tableStyleInfo")
            .with_attribute(("name", tbl.style_name.as_str()))
            .with_attribute((
                "showFirstColumn",
                if tbl.show_first_column { "1" } else { "0" },
            ))
            .with_attribute((
                "showLastColumn",
                if tbl.show_last_column { "1" } else { "0" },
            ))
            .with_attribute((
                "showRowStripes",
                if tbl.show_row_stripes { "1" } else { "0" },
            ))
            .with_attribute((
                "showColumnStripes",
                if tbl.show_column_stripes { "1" } else { "0" },
            ))
            .write_empty()?;

        Ok(())
    })
    .map_err(xml_io_err)?;
    Ok(())
}

// ============================================================================
// workbook.xml, .rels, [Content_Types].xml
// ============================================================================

struct BuiltWorkbookRels {
    rels: Vec<OutRel>,
    pivot_cache_rids: Vec<(u32, String)>,
    slicer_cache_rids: Vec<String>,
    timeline_cache_rids: Vec<String>,
    external_link_rids: Vec<String>,
}

fn write_workbook_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    plan: &PackagePlan<'_>,
    wb_rels: &BuiltWorkbookRels,
) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let active_tab = plan
        .cache
        .and_then(|c| c.active_tab)
        .filter(|&t| (t as usize) < plan.sheets.len())
        .unwrap_or(0)
        .to_string();
    let calc_id = plan
        .cache
        .and_then(|c| c.calc_id.as_deref())
        .unwrap_or("191029");
    let mut out_names: Vec<(&DefinedName, Option<u32>)> = Vec::new();
    for dn in wb.defined_names() {
        let local_id = match dn.scope.as_deref() {
            Some(sc) => {
                let Some(pos) = plan
                    .sheets
                    .iter()
                    .position(|sp| sp.ws.name().eq_ignore_ascii_case(sc))
                else {
                    continue;
                };
                Some(pos as u32)
            }
            None => None,
        };
        out_names.push((dn, local_id));
    }

    w.create_element("workbook")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("xmlns:r", NS_REL))
        .write_inner_content(|w| {
            if let Some(fs_spec) = wb.file_sharing() {
                if fs_spec.is_active() {
                    write_file_sharing_elem(w, fs_spec)?;
                }
            }

            let mut wb_pr = w.create_element("workbookPr");
            if wb.date_1904() {
                wb_pr = wb_pr.with_attribute(("date1904", "1"));
            }
            if wb.show_objects() != crate::grid::ShowObjectsMode::All {
                wb_pr = wb_pr.with_attribute(("showObjects", wb.show_objects().as_ooxml_str()));
            }
            if wb.backup_file() {
                wb_pr = wb_pr.with_attribute(("backupFile", "1"));
            }
            if !wb.auto_compress_pictures() {
                wb_pr = wb_pr.with_attribute(("autoCompressPictures", "0"));
            }
            if wb.filter_privacy() {
                wb_pr = wb_pr.with_attribute(("filterPrivacy", "1"));
            }
            if wb.hide_pivot_field_list() {
                wb_pr = wb_pr.with_attribute(("hidePivotFieldList", "1"));
            }
            if !wb.save_external_link_values() {
                wb_pr = wb_pr.with_attribute(("saveExternalLinkValues", "0"));
            }
            if wb.check_compatibility() {
                wb_pr = wb_pr.with_attribute(("checkCompatibility", "1"));
            }
            if wb.refresh_all_connections() {
                wb_pr = wb_pr.with_attribute(("refreshAllConnections", "1"));
            }
            if wb.update_links() != crate::grid::UpdateLinksMode::UserSet {
                wb_pr = wb_pr.with_attribute(("updateLinks", wb.update_links().as_ooxml_str()));
            }
            if !wb.allow_refresh_query() {
                wb_pr = wb_pr.with_attribute(("allowRefreshQuery", "0"));
            }
            if !wb.show_border_unselected_tables() {
                wb_pr = wb_pr.with_attribute(("showBorderUnselectedTables", "0"));
            }
            if !wb.show_ink_annotation() {
                wb_pr = wb_pr.with_attribute(("showInkAnnotation", "0"));
            }
            if wb.show_pivot_chart_filter() {
                wb_pr = wb_pr.with_attribute(("showPivotChartFilter", "1"));
            }
            if wb.publish_items() {
                wb_pr = wb_pr.with_attribute(("publishItems", "1"));
            }
            if let Some(dc) = wb.date_compatibility() {
                wb_pr = wb_pr.with_attribute(("dateCompatibility", if dc { "1" } else { "0" }));
            }
            if wb.prompted_solutions() {
                wb_pr = wb_pr.with_attribute(("promptedSolutions", "1"));
            }
            let dtv_s = wb.default_theme_version().map(|v| v.to_string());
            if let Some(ref s) = dtv_s {
                wb_pr = wb_pr.with_attribute(("defaultThemeVersion", s.as_str()));
            }
            wb_pr.write_empty()?;

            if let Some(wp) = wb.workbook_protection() {
                if wp.is_active()
                    || wp.password_verifier.is_some()
                    || wp.revisions_password_verifier.is_some()
                {
                    write_workbook_protection_elem(w, wp)?;
                }
            }

            let tab_ratio_s = wb.tab_ratio().map(|r| r.to_string());
            let first_sheet_s = if wb.first_sheet() > 0 {
                Some(wb.first_sheet().to_string())
            } else {
                None
            };
            let (wx, wy, ww, wh) = wb.window_geometry();
            let wx_s = wx.map(|v| v.to_string());
            let wy_s = wy.map(|v| v.to_string());
            let ww_s = ww.map(|v| v.to_string());
            let wh_s = wh.map(|v| v.to_string());
            w.create_element("bookViews").write_inner_content(|w| {
                let mut wv = w
                    .create_element("workbookView")
                    .with_attribute(("activeTab", active_tab.as_str()));
                if wb.window_visibility() != crate::grid::WorkbookWindowVisibility::Visible {
                    wv = wv.with_attribute(("visibility", wb.window_visibility().as_ooxml_str()));
                }
                if wb.window_minimized() {
                    wv = wv.with_attribute(("minimized", "1"));
                }
                if let Some(ref s) = wx_s {
                    wv = wv.with_attribute(("xWindow", s.as_str()));
                }
                if let Some(ref s) = wy_s {
                    wv = wv.with_attribute(("yWindow", s.as_str()));
                }
                if let Some(ref s) = ww_s {
                    wv = wv.with_attribute(("windowWidth", s.as_str()));
                }
                if let Some(ref s) = wh_s {
                    wv = wv.with_attribute(("windowHeight", s.as_str()));
                }
                if let Some(ref fs) = first_sheet_s {
                    wv = wv.with_attribute(("firstSheet", fs.as_str()));
                }
                if !wb.show_horizontal_scroll() {
                    wv = wv.with_attribute(("showHorizontalScroll", "0"));
                }
                if !wb.show_vertical_scroll() {
                    wv = wv.with_attribute(("showVerticalScroll", "0"));
                }
                if !wb.show_sheet_tabs() {
                    wv = wv.with_attribute(("showSheetTabs", "0"));
                }
                if !wb.auto_filter_date_grouping() {
                    wv = wv.with_attribute(("autoFilterDateGrouping", "0"));
                }
                if let Some(ref tr) = tab_ratio_s {
                    wv = wv.with_attribute(("tabRatio", tr.as_str()));
                }
                wv.write_empty()?;
                Ok(())
            })?;

            w.create_element("sheets").write_inner_content(|w| {
                for sp in &plan.sheets {
                    let sid_s = sp.sheet_id.to_string();
                    let mut sh = w
                        .create_element("sheet")
                        .with_attribute(("name", sp.ws.name()))
                        .with_attribute(("sheetId", sid_s.as_str()));
                    if sp.ws.visibility() != SheetVisibility::Visible {
                        sh = sh.with_attribute(("state", sp.ws.visibility().as_ooxml_str()));
                    }
                    sh.with_attribute(("r:id", sp.rid.as_str())).write_empty()?;
                }
                Ok(())
            })?;

            if let Some(fgc) = wb.builtin_function_group_count() {
                let fgc_s = fgc.to_string();
                w.create_element("functionGroups")
                    .with_attribute(("builtInGroupCount", fgc_s.as_str()))
                    .write_empty()?;
            }

            if !wb_rels.external_link_rids.is_empty() {
                w.create_element("externalReferences")
                    .write_inner_content(|w| {
                        for rid in &wb_rels.external_link_rids {
                            w.create_element("externalReference")
                                .with_attribute(("r:id", rid.as_str()))
                                .write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            let mut seen_slicer_dnames: HashSet<String> = out_names
                .iter()
                .filter(|(_, local_id)| local_id.is_none())
                .map(|(dn, _)| dn.name.to_ascii_lowercase())
                .collect();
            let mut slicer_defined_names: Vec<&str> = Vec::new();
            for sc in &plan.slicer_cache_files {
                if !sc.cache_name.is_empty()
                    && seen_slicer_dnames.insert(sc.cache_name.to_ascii_lowercase())
                {
                    slicer_defined_names.push(sc.cache_name.as_str());
                }
            }
            for tc in &plan.timeline_cache_files {
                if !tc.cache_name.is_empty()
                    && seen_slicer_dnames.insert(tc.cache_name.to_ascii_lowercase())
                {
                    slicer_defined_names.push(tc.cache_name.as_str());
                }
            }

            if !out_names.is_empty() || !slicer_defined_names.is_empty() {
                w.create_element("definedNames").write_inner_content(|w| {
                    for (dn, local_id) in &out_names {
                        let mut el = w
                            .create_element("definedName")
                            .with_attribute(("name", dn.name.as_str()));
                        let lid_str;
                        if let Some(id) = local_id {
                            lid_str = id.to_string();
                            el = el.with_attribute(("localSheetId", lid_str.as_str()));
                        }
                        if dn.hidden {
                            el = el.with_attribute(("hidden", "1"));
                        }
                        let comment_escaped;
                        if !dn.comment.is_empty() {
                            comment_escaped = escape_ooxml_text(&dn.comment);
                            el = el.with_attribute(("comment", comment_escaped.as_str()));
                        }
                        let raw_dn = dn
                            .formula_or_ref
                            .strip_prefix('=')
                            .unwrap_or(&dn.formula_or_ref);
                        let dn_future = crate::formula::qualify_ooxml_future_functions(raw_dn);
                        let body = if wb.external_links().is_empty() {
                            dn_future
                        } else {
                            crate::formula::rewrite_external_workbook_refs(&dn_future, |book| {
                                wb.match_external_link_idx(book)
                                    .map(|i| (i + 1).to_string())
                            })
                        };
                        el.write_text_content(BytesText::new(&body))?;
                    }
                    for sname in slicer_defined_names {
                        let esc_name = escape_ooxml_text(sname);
                        w.create_element("definedName")
                            .with_attribute(("name", esc_name.as_str()))
                            .write_text_content(BytesText::new("#N/A"))?;
                    }
                    Ok(())
                })?;
            }

            let mut calc_pr = w
                .create_element("calcPr")
                .with_attribute(("calcId", calc_id));
            match wb.calc_mode() {
                CalcMode::Manual => {
                    calc_pr = calc_pr.with_attribute(("calcMode", "manual"));
                }
                CalcMode::AutoExceptTables => {
                    calc_pr = calc_pr.with_attribute(("calcMode", "autoNoTable"));
                }
                CalcMode::Auto => {
                    calc_pr = calc_pr.with_attribute(("calcMode", "auto"));
                }
            }
            if wb.r1c1_mode() {
                calc_pr = calc_pr.with_attribute(("refMode", "R1C1"));
            }
            let iter_cnt_str = wb.iterate_count().to_string();
            let iter_delta_str = wb.iterate_delta().to_string();
            if wb.iterate() {
                calc_pr = calc_pr.with_attribute(("iterate", "1"));
                calc_pr = calc_pr.with_attribute(("iterateCount", iter_cnt_str.as_str()));
                calc_pr = calc_pr.with_attribute(("iterateDelta", iter_delta_str.as_str()));
            } else {
                if wb.iterate_count() != 100 {
                    calc_pr = calc_pr.with_attribute(("iterateCount", iter_cnt_str.as_str()));
                }
                if (wb.iterate_delta() - 0.001).abs() > 1e-12 {
                    calc_pr = calc_pr.with_attribute(("iterateDelta", iter_delta_str.as_str()));
                }
            }
            if let Some(full) = plan.cache.and_then(|c| c.full_calc_on_load) {
                calc_pr = calc_pr.with_attribute(("fullCalcOnLoad", if full { "1" } else { "0" }));
            }
            if !wb.full_precision() {
                calc_pr = calc_pr.with_attribute(("fullPrecision", "0"));
            }
            if wb.force_full_calc() {
                calc_pr = calc_pr.with_attribute(("forceFullCalc", "1"));
            }
            if !wb.concurrent_calc() {
                calc_pr = calc_pr.with_attribute(("concurrentCalc", "0"));
            }
            let cmc_s = wb.concurrent_manual_count().map(|c| c.to_string());
            if let Some(ref s) = cmc_s {
                calc_pr = calc_pr.with_attribute(("concurrentManualCount", s.as_str()));
            }
            if !wb.calc_on_save() {
                calc_pr = calc_pr.with_attribute(("calcOnSave", "0"));
            }
            calc_pr.write_empty()?;

            if let Some(ole_ref) = wb.ole_size_ref() {
                w.create_element("oleSize")
                    .with_attribute(("ref", ole_ref))
                    .write_empty()?;
            }

            if !wb.custom_views().is_empty() {
                w.create_element("customWorkbookViews")
                    .write_inner_content(|w| {
                        for cv in wb.custom_views() {
                            let active_sheet_id = plan
                                .sheets
                                .iter()
                                .find(|sp| sp.ws.name().eq_ignore_ascii_case(&cv.active_sheet))
                                .map(|sp| sp.sheet_id)
                                .unwrap_or_else(|| {
                                    plan.sheets.first().map(|sp| sp.sheet_id).unwrap_or(1)
                                });
                            let active_id_s = active_sheet_id.to_string();
                            let guid = normalize_custom_view_guid(&cv.guid);
                            let esc_name = escape_ooxml_text(&cv.name);
                            let mut el = w
                                .create_element("customWorkbookView")
                                .with_attribute(("name", esc_name.as_str()))
                                .with_attribute(("guid", guid.as_str()))
                                .with_attribute(("xWindow", "0"))
                                .with_attribute(("yWindow", "0"))
                                .with_attribute(("windowWidth", "21600"))
                                .with_attribute(("windowHeight", "11295"))
                                .with_attribute(("activeSheetId", active_id_s.as_str()));
                            if !cv.include_print_settings {
                                el = el.with_attribute(("includePrintSettings", "0"));
                            }
                            if !cv.include_hidden_rows_cols_filter {
                                el = el.with_attribute(("includeHiddenRowCol", "0"));
                            }
                            if !cv.show_formula_bar {
                                el = el.with_attribute(("showFormulaBar", "0"));
                            }
                            if !cv.show_status_bar {
                                el = el.with_attribute(("showStatusbar", "0"));
                            }
                            if !cv.show_horizontal_scroll {
                                el = el.with_attribute(("showHorizontalScroll", "0"));
                            }
                            if !cv.show_vertical_scroll {
                                el = el.with_attribute(("showVerticalScroll", "0"));
                            }
                            if !cv.show_sheet_tabs {
                                el = el.with_attribute(("showSheetTabs", "0"));
                            }
                            el.write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            if !wb_rels.pivot_cache_rids.is_empty() {
                w.create_element("pivotCaches").write_inner_content(|w| {
                    for (ooxml_cid, rid) in &wb_rels.pivot_cache_rids {
                        let cids = ooxml_cid.to_string();
                        w.create_element("pivotCache")
                            .with_attribute(("cacheId", cids.as_str()))
                            .with_attribute(("r:id", rid.as_str()))
                            .write_empty()?;
                    }
                    Ok(())
                })?;
            }

            if wb.smart_tag_embed() || wb.smart_tag_show().is_some() {
                let mut st = w.create_element("smartTagPr");
                if wb.smart_tag_embed() {
                    st = st.with_attribute(("embed", "1"));
                }
                if let Some(show) = wb.smart_tag_show() {
                    st = st.with_attribute(("show", show));
                }
                st.write_empty()?;
            }

            if !wb.smart_tag_types().is_empty() {
                w.create_element("smartTagTypes").write_inner_content(|w| {
                    for stt in wb.smart_tag_types() {
                        let mut el = w
                            .create_element("smartTagType")
                            .with_attribute(("namespaceUri", stt.namespace_uri.as_str()))
                            .with_attribute(("name", stt.name.as_str()));
                        if let Some(ref url) = stt.url {
                            if !url.is_empty() {
                                el = el.with_attribute(("url", url.as_str()));
                            }
                        }
                        el.write_empty()?;
                    }
                    Ok(())
                })?;
            }

            if wb.web_pub_css().is_some()
                || wb.web_pub_thicket().is_some()
                || wb.web_pub_long_file_names().is_some()
                || wb.web_pub_vml().is_some()
                || wb.web_pub_allow_png().is_some()
                || wb.web_pub_target_screen_size().is_some()
                || wb.web_pub_dpi().is_some()
                || wb.web_pub_code_page().is_some()
            {
                let mut wp = w.create_element("webPublishing");
                if let Some(v) = wb.web_pub_css() {
                    wp = wp.with_attribute(("css", if v { "1" } else { "0" }));
                }
                if let Some(v) = wb.web_pub_thicket() {
                    wp = wp.with_attribute(("thicket", if v { "1" } else { "0" }));
                }
                if let Some(v) = wb.web_pub_long_file_names() {
                    wp = wp.with_attribute(("longFileNames", if v { "1" } else { "0" }));
                }
                if let Some(v) = wb.web_pub_vml() {
                    wp = wp.with_attribute(("vml", if v { "1" } else { "0" }));
                }
                if let Some(v) = wb.web_pub_allow_png() {
                    wp = wp.with_attribute(("allowPng", if v { "1" } else { "0" }));
                }
                if let Some(sz) = wb.web_pub_target_screen_size() {
                    wp = wp.with_attribute(("targetScreenSize", sz));
                }
                let dpi_s = wb.web_pub_dpi().map(|d| d.to_string());
                if let Some(ref s) = dpi_s {
                    wp = wp.with_attribute(("dpi", s.as_str()));
                }
                let cp_s = wb.web_pub_code_page().map(|c| c.to_string());
                if let Some(ref s) = cp_s {
                    wp = wp.with_attribute(("codePage", s.as_str()));
                }
                wp.write_empty()?;
            }

            if !wb.auto_recover() || wb.repair_load() || wb.crash_save() || wb.data_extract_load() {
                let mut fr = w.create_element("fileRecoveryPr");
                if !wb.auto_recover() {
                    fr = fr.with_attribute(("autoRecover", "0"));
                }
                if wb.crash_save() {
                    fr = fr.with_attribute(("crashSave", "1"));
                }
                if wb.data_extract_load() {
                    fr = fr.with_attribute(("dataExtractLoad", "1"));
                }
                if wb.repair_load() {
                    fr = fr.with_attribute(("repairLoad", "1"));
                }
                fr.write_empty()?;
            }

            if !wb.web_publish_objects().is_empty() {
                let cnt = wb.web_publish_objects().len().to_string();
                w.create_element("webPublishObjects")
                    .with_attribute(("count", cnt.as_str()))
                    .write_inner_content(|w| {
                        for obj in wb.web_publish_objects() {
                            let id_s = obj.id.to_string();
                            let mut el = w
                                .create_element("webPublishObject")
                                .with_attribute(("id", id_s.as_str()))
                                .with_attribute(("divId", obj.div_id.as_str()));
                            if let Some(ref so) = obj.source_object {
                                if !so.is_empty() {
                                    el = el.with_attribute(("sourceObject", so.as_str()));
                                }
                            }
                            el = el
                                .with_attribute(("destinationFile", obj.destination_file.as_str()));
                            if let Some(ref t) = obj.title {
                                if !t.is_empty() {
                                    el = el.with_attribute(("title", t.as_str()));
                                }
                            }
                            if obj.auto_republish {
                                el = el.with_attribute(("autoRepublish", "1"));
                            }
                            el.write_empty()?;
                        }
                        Ok(())
                    })?;
            }

            if !wb_rels.slicer_cache_rids.is_empty() || !wb_rels.timeline_cache_rids.is_empty() {
                w.create_element("extLst").write_inner_content(|w| {
                    if !wb_rels.slicer_cache_rids.is_empty() {
                        w.create_element("ext")
                            .with_attribute(("uri", X14_SLICER_CACHES_EXT_URI))
                            .with_attribute(("xmlns:x14", NS_X14))
                            .write_inner_content(|w| {
                                w.create_element("x14:slicerCaches")
                                    .write_inner_content(|w| {
                                        for rid in &wb_rels.slicer_cache_rids {
                                            w.create_element("x14:slicerCache")
                                                .with_attribute(("r:id", rid.as_str()))
                                                .write_empty()?;
                                        }
                                        Ok(())
                                    })?;
                                Ok(())
                            })?;
                    }
                    if !wb_rels.timeline_cache_rids.is_empty() {
                        w.create_element("ext")
                            .with_attribute(("uri", X15_TIMELINE_CACHE_REFS_EXT_URI))
                            .with_attribute(("xmlns:x15", NS_X15))
                            .write_inner_content(|w| {
                                w.create_element("x15:timelineCacheRefs")
                                    .write_inner_content(|w| {
                                        for rid in &wb_rels.timeline_cache_rids {
                                            w.create_element("x15:timelineCacheRef")
                                                .with_attribute(("r:id", rid.as_str()))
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

            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

fn build_workbook_rels(
    plan: &PackagePlan<'_>,
    emit_sst: bool,
) -> Result<BuiltWorkbookRels, GridError> {
    let mut rels = Vec::new();
    let mut pivot_cache_rids = Vec::new();
    let mut slicer_cache_rids = Vec::new();
    let mut timeline_cache_rids = Vec::new();
    let mut external_link_rids = Vec::new();
    let mut next_rid = (plan.sheets.len() + 1) as u32;

    for sp in &plan.sheets {
        rels.push(OutRel {
            id: sp.rid.clone(),
            rel_type: REL_WORKSHEET.to_string(),
            target: relative_rel_target(&plan.workbook_path, &sp.part_path),
            is_external: false,
        });
    }

    let mut alloc_rid = || -> String {
        let r = format!("rId{next_rid}");
        next_rid += 1;
        r
    };

    rels.push(OutRel {
        id: alloc_rid(),
        rel_type: REL_STYLES.to_string(),
        target: relative_rel_target(&plan.workbook_path, &plan.styles_path),
        is_external: false,
    });

    if emit_sst {
        rels.push(OutRel {
            id: alloc_rid(),
            rel_type: REL_SHARED_STRINGS.to_string(),
            target: relative_rel_target(&plan.workbook_path, &plan.shared_strings_path),
            is_external: false,
        });
    }

    if let Some(tp) = plan.theme_path.as_deref() {
        rels.push(OutRel {
            id: alloc_rid(),
            rel_type: REL_THEME.to_string(),
            target: relative_rel_target(&plan.workbook_path, tp),
            is_external: false,
        });
    }

    if let Some(pp) = plan.persons_path.as_deref() {
        rels.push(OutRel {
            id: alloc_rid(),
            rel_type: REL_PERSON.to_string(),
            target: relative_rel_target(&plan.workbook_path, pp),
            is_external: false,
        });
    }

    if let Some(mp) = plan.metadata_path.as_deref() {
        rels.push(OutRel {
            id: alloc_rid(),
            rel_type: REL_SHEET_METADATA.to_string(),
            target: relative_rel_target(&plan.workbook_path, mp),
            is_external: false,
        });
    }

    if let Some(ccp) = plan.calc_chain_path.as_deref() {
        rels.push(OutRel {
            id: alloc_rid(),
            rel_type: REL_CALC_CHAIN.to_string(),
            target: relative_rel_target(&plan.workbook_path, ccp),
            is_external: false,
        });
    }

    for pc in &plan.pivot_cache_files {
        let rid = alloc_rid();
        pivot_cache_rids.push((pc.ooxml_cache_id, rid.clone()));
        rels.push(OutRel {
            id: rid,
            rel_type: REL_PIVOT_CACHE_DEF.to_string(),
            target: relative_rel_target(&plan.workbook_path, &pc.def_path),
            is_external: false,
        });
    }

    for sc in &plan.slicer_cache_files {
        let rid = alloc_rid();
        slicer_cache_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_SLICER_CACHE.to_string(),
            target: relative_rel_target(&plan.workbook_path, &sc.path),
            is_external: false,
        });
    }

    for tc in &plan.timeline_cache_files {
        let rid = alloc_rid();
        timeline_cache_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_TIMELINE_CACHE.to_string(),
            target: relative_rel_target(&plan.workbook_path, &tc.path),
            is_external: false,
        });
    }

    for el in &plan.external_links {
        let rid = alloc_rid();
        external_link_rids.push(rid.clone());
        rels.push(OutRel {
            id: rid,
            rel_type: REL_EXTERNAL_LINK.to_string(),
            target: relative_rel_target(&plan.workbook_path, &el.xml_path),
            is_external: false,
        });
    }

    let mut has_vba_rel = false;
    if let Some(c) = plan.cache {
        if let Some(raw_wb_rels) = c.get_part(&c.workbook_rels_path) {
            let parsed = parse_relationships(&c.workbook_path, raw_wb_rels)?;
            for rel in parsed {
                let is_core = rel.rel_type.ends_with("/worksheet")
                    || rel.rel_type.ends_with("/styles")
                    || rel.rel_type.ends_with("/sharedStrings")
                    || rel.rel_type.ends_with("/theme")
                    || rel.rel_type.ends_with("/person")
                    || (plan.metadata_path.is_some() && rel.rel_type.ends_with("/sheetMetadata"))
                    || rel.rel_type.ends_with("/calcChain")
                    || rel.rel_type.ends_with("/pivotCacheDefinition")
                    || rel.rel_type.ends_with("/slicerCache")
                    || rel.rel_type.ends_with("/timelineCache")
                    || rel.rel_type.ends_with("/externalLink");
                if is_core {
                    continue;
                }
                if !rel.is_external
                    && !plan
                        .existing_output_lower
                        .contains(&normalize_zip_path(&rel.target).to_ascii_lowercase())
                {
                    continue;
                }
                if rel.rel_type.ends_with("/vbaProject") {
                    if !plan.is_macro_enabled || plan.vba_path.is_none() {
                        continue;
                    }
                    has_vba_rel = true;
                }
                let target = if rel.is_external {
                    rel.target
                } else {
                    relative_rel_target(&plan.workbook_path, &rel.target)
                };
                rels.push(OutRel {
                    id: alloc_rid(),
                    rel_type: rel.rel_type,
                    target,
                    is_external: rel.is_external,
                });
            }
        }
    }

    if !has_vba_rel {
        if let Some(vba) = plan.vba_path.as_deref() {
            rels.push(OutRel {
                id: alloc_rid(),
                rel_type: REL_VBA.to_string(),
                target: relative_rel_target(&plan.workbook_path, vba),
                is_external: false,
            });
        }
    }

    Ok(BuiltWorkbookRels {
        rels,
        pivot_cache_rids,
        slicer_cache_rids,
        timeline_cache_rids,
        external_link_rids,
    })
}

fn build_root_rels(plan: &PackagePlan<'_>) -> Result<Vec<OutRel>, GridError> {
    let mut rels = vec![OutRel {
        id: "rId1".to_string(),
        rel_type: REL_OFFICE_DOC.to_string(),
        target: normalize_zip_path(&plan.workbook_path),
        is_external: false,
    }];
    let mut next_rid = 2u32;

    if let Some(c) = plan.cache {
        if let Some(raw_root_rels) = c.get_part("_rels/.rels") {
            for rel in parse_relationships("", raw_root_rels)? {
                if rel.rel_type.ends_with("/officeDocument") {
                    continue;
                }
                if !rel.is_external
                    && !plan
                        .existing_output_lower
                        .contains(&normalize_zip_path(&rel.target).to_ascii_lowercase())
                {
                    continue;
                }
                let rid = format!("rId{next_rid}");
                next_rid += 1;
                rels.push(OutRel {
                    id: rid,
                    rel_type: rel.rel_type,
                    target: if rel.is_external {
                        rel.target
                    } else {
                        normalize_zip_path(&rel.target)
                    },
                    is_external: rel.is_external,
                });
            }
        }
    }
    if plan.existing_output_lower.contains("docprops/core.xml")
        && !rels
            .iter()
            .any(|r| r.rel_type.ends_with("/core-properties"))
    {
        rels.push(OutRel {
            id: format!("rId{next_rid}"),
            rel_type: REL_CORE_PROPS.to_string(),
            target: "docProps/core.xml".to_string(),
            is_external: false,
        });
        next_rid += 1;
    }
    if plan.existing_output_lower.contains("docprops/app.xml")
        && !rels
            .iter()
            .any(|r| r.rel_type.ends_with("/extended-properties"))
    {
        rels.push(OutRel {
            id: format!("rId{next_rid}"),
            rel_type: REL_EXT_PROPS.to_string(),
            target: "docProps/app.xml".to_string(),
            is_external: false,
        });
        next_rid += 1;
    }
    if plan.existing_output_lower.contains("docprops/custom.xml")
        && !rels
            .iter()
            .any(|r| r.rel_type.ends_with("/custom-properties"))
    {
        rels.push(OutRel {
            id: format!("rId{next_rid}"),
            rel_type: REL_CUSTOM_PROPS.to_string(),
            target: "docProps/custom.xml".to_string(),
            is_external: false,
        });
        next_rid += 1;
    }
    if plan
        .existing_output_lower
        .contains("_xmlsignatures/origin.sigs")
        && !rels
            .iter()
            .any(|r| r.rel_type.ends_with("/digital-signature/origin"))
    {
        rels.push(OutRel {
            id: format!("rId{next_rid}"),
            rel_type: "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin".to_string(),
            target: "_xmlsignatures/origin.sigs".to_string(),
            is_external: false,
        });
    }
    Ok(rels)
}

fn write_relationships_xml<W: Write>(dest: &mut W, rels: &[OutRel]) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    w.create_element("Relationships")
        .with_attribute(("xmlns", NS_PKG_REL))
        .write_inner_content(|w| {
            for rel in rels {
                let mut elem = w
                    .create_element("Relationship")
                    .with_attribute(("Id", rel.id.as_str()))
                    .with_attribute(("Type", rel.rel_type.as_str()))
                    .with_attribute(("Target", rel.target.as_str()));
                if rel.is_external {
                    elem = elem.with_attribute(("TargetMode", "External"));
                }
                elem.write_empty()?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

fn write_content_types_xml<W: Write>(
    dest: &mut W,
    plan: &PackagePlan<'_>,
    emit_sst: bool,
) -> Result<(), GridError> {
    let mut defaults: Vec<(String, String)> = Vec::new();
    let mut seen_ext: HashSet<String> = HashSet::new();
    let mut push_default = |ext: &str, ct: &str| {
        let low = ext.to_ascii_lowercase();
        if seen_ext.insert(low) {
            defaults.push((ext.to_string(), ct.to_string()));
        }
    };

    push_default("rels", CT_RELS);
    push_default("xml", CT_XML);
    for (asset, _) in &plan.media_files {
        push_default(&asset.extension, &asset.content_type);
    }
    let has_vml_parts = plan
        .existing_output_lower
        .iter()
        .any(|p| p.ends_with(".vml"));
    if let Some(c) = plan.cache {
        for (ext, ct) in &c.content_types.defaults {
            if ext.eq_ignore_ascii_case("vml") && !has_vml_parts {
                continue;
            }
            if ct == CT_VBA && (!plan.is_macro_enabled || plan.vba_path.is_none()) {
                continue;
            }
            push_default(ext, ct);
        }
    }
    if has_vml_parts {
        push_default("vml", CT_VML_DRAWING);
    }
    if plan.vba_path.is_some() {
        push_default("bin", CT_VBA);
    }
    if plan
        .existing_output_lower
        .iter()
        .any(|p| p.ends_with(".sigs"))
    {
        push_default("sigs", CT_DSIG_ORIGIN);
    }

    let mut overrides: Vec<(String, String)> = Vec::new();
    let mut seen_part: HashSet<String> = HashSet::new();
    let mut push_override = |part: &str, ct: &str| {
        let norm = normalize_zip_path(part);
        let low = norm.to_ascii_lowercase();
        if !norm.is_empty() && seen_part.insert(low) {
            overrides.push((format!("/{norm}"), ct.to_string()));
        }
    };

    let main_ct = match (plan.is_template, plan.is_macro_enabled) {
        (true, true) => CT_XLTM_MAIN,
        (true, false) => CT_XLTX_MAIN,
        (false, true) => CT_XLSM_MAIN,
        (false, false) => CT_XLSX_MAIN,
    };
    push_override(&plan.workbook_path, main_ct);
    for sp in &plan.sheets {
        push_override(&sp.part_path, CT_WORKSHEET);
        if let Some(cp) = sp.comments_path.as_deref() {
            push_override(cp, CT_COMMENTS);
        }
        if let Some(tcp) = sp.threaded_comments_path.as_deref() {
            push_override(tcp, CT_THREADED_COMMENTS);
        }
        if let Some(dp) = sp.drawing_path.as_deref() {
            push_override(dp, CT_DRAWING);
        }
        for (_, tp) in &sp.table_files {
            push_override(tp, CT_TABLE);
        }
        for (_, ptp, _) in &sp.pivot_table_files {
            push_override(ptp, CT_PIVOT_TABLE);
        }
        if let Some((_, ref s_path)) = sp.slicer_file {
            push_override(s_path, CT_SLICER);
        }
        if let Some((_, ref t_path)) = sp.timeline_file {
            push_override(t_path, CT_TIMELINE);
        }
        for (_, _, cp_path) in &sp.custom_prop_files {
            push_override(cp_path, CT_SHEET_CUSTOM_PROP);
        }
        for (_, _, ctrl_path) in &sp.ctrl_prop_files {
            push_override(ctrl_path, CT_CTRL_PROP);
        }
    }
    for pc in &plan.pivot_cache_files {
        push_override(&pc.def_path, CT_PIVOT_CACHE_DEF);
        push_override(&pc.rec_path, CT_PIVOT_CACHE_REC);
    }
    for sc in &plan.slicer_cache_files {
        push_override(&sc.path, CT_SLICER_CACHE);
    }
    for tc in &plan.timeline_cache_files {
        push_override(&tc.path, CT_TIMELINE_CACHE);
    }
    for (chart, cp) in &plan.chart_files {
        if is_saved_as_chartex(chart) {
            push_override(cp, CT_CHARTEX);
            for (_, content_type, path, _) in chartex_looks(chart, cp) {
                push_override(&path, content_type);
            }
        } else {
            push_override(cp, CT_CHART);
        }
    }
    for el in &plan.external_links {
        push_override(&el.xml_path, CT_EXTERNAL_LINK);
    }
    push_override(&plan.styles_path, CT_STYLES);
    if emit_sst {
        push_override(&plan.shared_strings_path, CT_SST);
    }
    if let Some(tp) = plan.theme_path.as_deref() {
        push_override(tp, CT_THEME);
    }
    if plan.emit_default_core_props {
        push_override("docProps/core.xml", CT_CORE_PROPS);
    }
    if plan.emit_default_app_props {
        push_override("docProps/app.xml", CT_EXT_PROPS);
    }
    if plan.emit_custom_props {
        push_override("docProps/custom.xml", CT_CUSTOM_PROPS);
    }
    if let Some(pp) = plan.persons_path.as_deref() {
        push_override(pp, CT_PERSON);
    }
    if let Some(mp) = plan.metadata_path.as_deref() {
        push_override(mp, CT_SHEET_METADATA);
    }
    if let Some(ccp) = plan.calc_chain_path.as_deref() {
        push_override(ccp, CT_CALC_CHAIN);
    }
    for sig_part in &plan.existing_output_lower {
        if sig_part.starts_with("_xmlsignatures/")
            && sig_part.ends_with(".xml")
            && !sig_part.contains("/_rels/")
        {
            push_override(sig_part, CT_DSIG_XML);
        }
    }

    if let Some(c) = plan.cache {
        for (part_name, ct) in &c.content_types.overrides {
            let norm = normalize_zip_path(part_name);
            let low = norm.to_ascii_lowercase();
            if plan.existing_output_lower.contains(&low) {
                push_override(&norm, ct);
            }
        }
    }

    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    w.create_element("Types")
        .with_attribute(("xmlns", NS_CT))
        .write_inner_content(|w| {
            for (ext, ct) in &defaults {
                w.create_element("Default")
                    .with_attribute(("Extension", ext.as_str()))
                    .with_attribute(("ContentType", ct.as_str()))
                    .write_empty()?;
            }
            for (part, ct) in &overrides {
                w.create_element("Override")
                    .with_attribute(("PartName", part.as_str()))
                    .with_attribute(("ContentType", ct.as_str()))
                    .write_empty()?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

fn write_calc_chain_xml<W: Write>(
    dest: &mut W,
    entries: &[crate::grid::CalcChainEntry],
) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    w.create_element("calcChain")
        .with_attribute(("xmlns", NS_MAIN))
        .write_inner_content(|w| {
            for e in entries {
                let sid_s = e.sheet_id.to_string();
                let mut el = w
                    .create_element("c")
                    .with_attribute(("r", e.cell_ref.as_str()))
                    .with_attribute(("i", sid_s.as_str()));
                if e.new_dep_level {
                    el = el.with_attribute(("l", "1"));
                }
                if e.is_array {
                    el = el.with_attribute(("a", "1"));
                }
                el.write_empty()?;
            }
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

fn write_ctrl_prop_xml<W: Write>(
    dest: &mut W,
    d: &crate::grid::DrawingObject,
) -> Result<(), GridError> {
    let DrawingKind::FormControl {
        control_kind,
        linked_cell,
        checked,
        value,
        min,
        max,
        step,
        input_range,
        ..
    } = &d.kind
    else {
        return Ok(());
    };
    let obj_type = match control_kind {
        FormControlKind::Button => "Button",
        FormControlKind::CheckBox => "CheckBox",
        FormControlKind::OptionButton => "Radio",
        FormControlKind::SpinButton => "Spin",
        FormControlKind::ListBox => "List",
        FormControlKind::ComboBox => "Drop",
    };
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    let mut el = w
        .create_element("formControlPr")
        .with_attribute(("xmlns", NS_X14_CTRL))
        .with_attribute(("objectType", obj_type));
    let val_s = value.to_string();
    let min_s = min.to_string();
    let max_s = max.to_string();
    let inc_s = (*step).max(1).to_string();
    match control_kind {
        FormControlKind::CheckBox | FormControlKind::OptionButton => {
            // Excel 16 rejects the whole workbook on an explicit `checked="Unchecked"`; the
            // unchecked state is expressed by omitting the attribute.
            if *checked {
                el = el.with_attribute(("checked", "Checked"));
            }
            el = el.with_attribute(("lockText", "1"));
            el = el.with_attribute(("noThreeD", "1"));
        }
        FormControlKind::SpinButton => {
            el = el
                .with_attribute(("dx", "22"))
                .with_attribute(("inc", inc_s.as_str()))
                .with_attribute(("min", min_s.as_str()))
                .with_attribute(("max", max_s.as_str()))
                .with_attribute(("page", "10"))
                .with_attribute(("val", val_s.as_str()));
        }
        FormControlKind::ListBox => {
            el = el
                .with_attribute(("dx", "22"))
                .with_attribute(("selType", "single"))
                .with_attribute(("val", val_s.as_str()));
        }
        FormControlKind::ComboBox => {
            el = el
                .with_attribute(("dx", "22"))
                .with_attribute(("dropStyle", "combo"))
                .with_attribute(("dropLines", "8"))
                .with_attribute(("val", val_s.as_str()));
        }
        FormControlKind::Button => {
            el = el.with_attribute(("lockText", "1"));
        }
    }
    if let Some(lc) = linked_cell.as_deref().filter(|s| !s.trim().is_empty()) {
        el = el.with_attribute(("fmlaLink", lc.trim()));
    }
    if let Some(ir) = input_range.as_deref().filter(|s| !s.trim().is_empty()) {
        el = el.with_attribute(("fmlaRange", ir.trim()));
    }
    el.write_empty().map_err(xml_io_err)?;
    Ok(())
}

fn write_dynamic_array_metadata_xml<W: Write>(dest: &mut W) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;
    w.create_element("metadata")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute(("xmlns:xda", NS_XDA))
        .write_inner_content(|w| {
            w.create_element("metadataTypes")
                .with_attribute(("count", "1"))
                .write_inner_content(|w| {
                    w.create_element("metadataType")
                        .with_attribute(("name", "XLDAPR"))
                        .with_attribute(("minSupportedVersion", "120000"))
                        .with_attribute(("copy", "1"))
                        .with_attribute(("pasteAll", "1"))
                        .with_attribute(("pasteValues", "1"))
                        .with_attribute(("merge", "1"))
                        .with_attribute(("splitFirst", "1"))
                        .with_attribute(("rowColShift", "1"))
                        .with_attribute(("clearFormats", "1"))
                        .with_attribute(("clearComments", "1"))
                        .with_attribute(("assign", "1"))
                        .with_attribute(("coerce", "1"))
                        .with_attribute(("cellMeta", "1"))
                        .write_empty()?;
                    Ok(())
                })?;
            w.create_element("futureMetadata")
                .with_attribute(("name", "XLDAPR"))
                .with_attribute(("count", "1"))
                .write_inner_content(|w| {
                    w.create_element("bk").write_inner_content(|w| {
                        w.create_element("extLst").write_inner_content(|w| {
                            w.create_element("ext")
                                .with_attribute(("uri", "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"))
                                .write_inner_content(|w| {
                                    w.create_element("xda:dynamicArrayProperties")
                                        .with_attribute(("fDynamic", "1"))
                                        .with_attribute(("fCollapsed", "0"))
                                        .write_empty()?;
                                    Ok(())
                                })?;
                            Ok(())
                        })?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
            w.create_element("cellMetadata")
                .with_attribute(("count", "1"))
                .write_inner_content(|w| {
                    w.create_element("bk").write_inner_content(|w| {
                        w.create_element("rc")
                            .with_attribute(("t", "1"))
                            .with_attribute(("v", "0"))
                            .write_empty()?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
            Ok(())
        })
        .map_err(xml_io_err)?;
    Ok(())
}

fn write_xml_decl<W: Write>(w: &mut Writer<W>) -> Result<(), GridError> {
    w.write_event(Event::Decl(BytesDecl::new(
        "1.0",
        Some("UTF-8"),
        Some("yes"),
    )))
    .map_err(xml_io_err)
}

fn argb_hex(rgb: u32) -> String {
    format!("FF{:06X}", rgb & 0x00FF_FFFF)
}

fn fmt_num(v: f64) -> String {
    let norm = if v == 0.0 { 0.0 } else { v };
    if norm != 0.0 && (norm.abs() < 1e-4 || norm.abs() >= 1e15) {
        format!("{norm:e}")
    } else {
        norm.to_string()
    }
}

fn zip_err(err: zip::result::ZipError) -> GridError {
    GridError::Ooxml(format!("ZIP write error: {err}"))
}

fn push_verifier_attrs(
    elem: &mut BytesStart<'_>,
    verifier: &PasswordVerifier,
    prefix: &str,
    legacy_attr: &str,
) {
    match verifier {
        PasswordVerifier::LegacyXor { hash } => {
            let h_s = format_legacy_password_hash(*hash);
            elem.push_attribute((legacy_attr, h_s.as_str()));
        }
        PasswordVerifier::SaltedHash {
            algorithm_name,
            salt_b64,
            hash_b64,
            spin_count,
        } => {
            let spin_s = spin_count.to_string();
            if prefix.is_empty() {
                elem.push_attribute(("algorithmName", algorithm_name.as_str()));
                elem.push_attribute(("hashValue", hash_b64.as_str()));
                elem.push_attribute(("saltValue", salt_b64.as_str()));
                elem.push_attribute(("spinCount", spin_s.as_str()));
            } else {
                let alg_k = format!("{prefix}AlgorithmName");
                let hash_k = format!("{prefix}HashValue");
                let salt_k = format!("{prefix}SaltValue");
                let spin_k = format!("{prefix}SpinCount");
                elem.push_attribute((alg_k.as_str(), algorithm_name.as_str()));
                elem.push_attribute((hash_k.as_str(), hash_b64.as_str()));
                elem.push_attribute((salt_k.as_str(), salt_b64.as_str()));
                elem.push_attribute((spin_k.as_str(), spin_s.as_str()));
            }
        }
    }
}

fn write_file_sharing_elem<W: Write>(
    w: &mut Writer<W>,
    fs_spec: &FileSharingSpec,
) -> std::io::Result<()> {
    let mut elem = BytesStart::new("fileSharing");
    if fs_spec.read_only_recommended {
        elem.push_attribute(("readOnlyRecommended", "1"));
    }
    if let Some(ref user) = fs_spec.user_name {
        if !user.is_empty() {
            elem.push_attribute(("userName", user.as_str()));
        }
    }
    if let Some(ref verifier) = fs_spec.password_verifier {
        push_verifier_attrs(&mut elem, verifier, "", "reservationPassword");
    }
    w.write_event(Event::Empty(elem))
}

fn write_workbook_protection_elem<W: Write>(
    w: &mut Writer<W>,
    wp: &WorkbookProtection,
) -> std::io::Result<()> {
    let mut elem = BytesStart::new("workbookProtection");
    if let Some(ref verifier) = wp.password_verifier {
        push_verifier_attrs(&mut elem, verifier, "workbook", "workbookPassword");
    }
    if let Some(ref rev_verifier) = wp.revisions_password_verifier {
        push_verifier_attrs(&mut elem, rev_verifier, "revisions", "revisionsPassword");
    }
    if wp.lock_structure {
        elem.push_attribute(("lockStructure", "1"));
    }
    if wp.lock_windows {
        elem.push_attribute(("lockWindows", "1"));
    }
    if wp.lock_revision {
        elem.push_attribute(("lockRevision", "1"));
    }
    w.write_event(Event::Empty(elem))
}

fn write_sheet_protection_elem<W: Write>(
    w: &mut Writer<W>,
    sp: &SheetProtection,
) -> std::io::Result<()> {
    let mut elem = BytesStart::new("sheetProtection");
    if let Some(ref verifier) = sp.password_verifier {
        push_verifier_attrs(&mut elem, verifier, "", "password");
    }
    if sp.sheet {
        elem.push_attribute(("sheet", "1"));
    }
    if sp.objects {
        elem.push_attribute(("objects", "1"));
    }
    if sp.scenarios {
        elem.push_attribute(("scenarios", "1"));
    }
    if !sp.allow_select_locked_cells {
        elem.push_attribute(("selectLockedCells", "1"));
    }
    if !sp.allow_select_unlocked_cells {
        elem.push_attribute(("selectUnlockedCells", "1"));
    }
    if sp.allow_format_cells {
        elem.push_attribute(("formatCells", "0"));
    }
    if sp.allow_format_columns {
        elem.push_attribute(("formatColumns", "0"));
    }
    if sp.allow_format_rows {
        elem.push_attribute(("formatRows", "0"));
    }
    if sp.allow_insert_columns {
        elem.push_attribute(("insertColumns", "0"));
    }
    if sp.allow_insert_rows {
        elem.push_attribute(("insertRows", "0"));
    }
    if sp.allow_insert_hyperlinks {
        elem.push_attribute(("insertHyperlinks", "0"));
    }
    if sp.allow_delete_columns {
        elem.push_attribute(("deleteColumns", "0"));
    }
    if sp.allow_delete_rows {
        elem.push_attribute(("deleteRows", "0"));
    }
    if sp.allow_sort {
        elem.push_attribute(("sort", "0"));
    }
    if sp.allow_auto_filter {
        elem.push_attribute(("autoFilter", "0"));
    }
    if sp.allow_pivot_tables {
        elem.push_attribute(("pivotTables", "0"));
    }
    w.write_event(Event::Empty(elem))
}

fn write_protected_ranges_elem<W: Write>(
    w: &mut Writer<W>,
    ranges: &[ProtectedRange],
) -> std::io::Result<()> {
    w.create_element("protectedRanges")
        .write_inner_content(|w| {
            for pr in ranges {
                let sq = pr.sqref_string();
                let mut elem = BytesStart::new("protectedRange");
                elem.push_attribute(("name", pr.title.as_str()));
                elem.push_attribute(("sqref", sq.as_str()));
                if let Some(ref sd) = pr.security_descriptor {
                    if !sd.is_empty() {
                        elem.push_attribute(("securityDescriptor", sd.as_str()));
                    }
                }
                if let Some(ref verifier) = pr.password_verifier {
                    push_verifier_attrs(&mut elem, verifier, "", "password");
                }
                w.write_event(Event::Empty(elem))?;
            }
            Ok(())
        })?;
    Ok(())
}

fn write_scenarios_elem<W: Write>(w: &mut Writer<W>, ws: &Worksheet) -> std::io::Result<()> {
    let mut outer = BytesStart::new("scenarios");
    let curr_s;
    if let Some(c) = ws.current_scenario() {
        curr_s = c.to_string();
        outer.push_attribute(("current", curr_s.as_str()));
    }
    let show_s;
    if let Some(s) = ws.show_scenario() {
        show_s = s.to_string();
        outer.push_attribute(("show", show_s.as_str()));
    }
    w.write_event(Event::Start(outer))?;
    for sc in ws.scenarios() {
        let count_s = sc.changing_cells.len().to_string();
        let esc_name = escape_ooxml_text(&sc.name);
        let mut s_elem = BytesStart::new("scenario");
        s_elem.push_attribute(("name", esc_name.as_str()));
        s_elem.push_attribute(("locked", if sc.locked { "1" } else { "0" }));
        s_elem.push_attribute(("count", count_s.as_str()));
        let esc_user;
        if !sc.user.is_empty() {
            esc_user = escape_ooxml_text(&sc.user);
            s_elem.push_attribute(("user", esc_user.as_str()));
        }
        let esc_comment;
        if !sc.comment.is_empty() {
            esc_comment = escape_ooxml_text(&sc.comment);
            s_elem.push_attribute(("comment", esc_comment.as_str()));
        }
        if sc.hidden {
            s_elem.push_attribute(("hidden", "1"));
        }
        w.write_event(Event::Start(s_elem))?;
        for ic in &sc.changing_cells {
            let a1 = ic.coord.to_a1();
            let esc_val = escape_ooxml_text(&ic.value);
            let mut ic_elem = BytesStart::new("inputCells");
            ic_elem.push_attribute(("r", a1.as_str()));
            ic_elem.push_attribute(("val", esc_val.as_str()));
            w.write_event(Event::Empty(ic_elem))?;
        }
        w.write_event(Event::End(BytesEnd::new("scenario")))?;
    }
    w.write_event(Event::End(BytesEnd::new("scenarios")))?;
    Ok(())
}

fn write_external_link_xml<W: Write>(
    dest: &mut W,
    link: &crate::grid::ExternalWorkbookLink,
) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    write_xml_decl(&mut w)?;

    let mut sheets_order: Vec<String> = link.sheet_names.clone();
    for s_low in link.cached_cells.keys() {
        if !sheets_order.iter().any(|s| s.eq_ignore_ascii_case(s_low)) {
            sheets_order.push(s_low.clone());
        }
    }

    w.create_element("externalLink")
        .with_attribute(("xmlns", NS_MAIN))
        .with_attribute((
            "xmlns:mc",
            "http://schemas.openxmlformats.org/markup-compatibility/2006",
        ))
        .write_inner_content(|w| {
            w.create_element("externalBook")
                .with_attribute(("xmlns:r", NS_REL))
                .with_attribute(("r:id", "rId1"))
                .write_inner_content(|w| {
                    if !sheets_order.is_empty() {
                        w.create_element("sheetNames").write_inner_content(|w| {
                            for sname in &sheets_order {
                                let esc_sname = escape_ooxml_text(sname);
                                w.create_element("sheetName")
                                    .with_attribute(("val", esc_sname.as_str()))
                                    .write_empty()?;
                            }
                            Ok(())
                        })?;
                    }
                    let has_any_cells = link.cached_cells.values().any(|m| !m.is_empty());
                    if has_any_cells {
                        w.create_element("sheetDataSet").write_inner_content(|w| {
                            for (sid, sname) in sheets_order.iter().enumerate() {
                                let Some(cells) = link.cached_cells.get(&sname.to_lowercase())
                                else {
                                    continue;
                                };
                                if cells.is_empty() {
                                    continue;
                                }
                                let sid_s = sid.to_string();
                                let mut by_row: BTreeMap<
                                    u32,
                                    Vec<(CellCoord, &crate::grid::CellValue)>,
                                > = BTreeMap::new();
                                for (&coord, cv) in cells {
                                    if !matches!(cv, crate::grid::CellValue::Empty) {
                                        by_row.entry(coord.row).or_default().push((coord, cv));
                                    }
                                }
                                w.create_element("sheetData")
                                    .with_attribute(("sheetId", sid_s.as_str()))
                                    .write_inner_content(|w| {
                                        for (row0, mut cols) in by_row {
                                            cols.sort_by_key(|(c, _)| c.col);
                                            let r1_s = (row0 + 1).to_string();
                                            w.create_element("row")
                                                .with_attribute(("r", r1_s.as_str()))
                                                .write_inner_content(|w| {
                                                    for (coord, cv) in cols {
                                                        let a1 = coord.to_a1();
                                                        let mut cell_el = w
                                                            .create_element("cell")
                                                            .with_attribute(("r", a1.as_str()));
                                                        let (t_opt, v_txt) = match cv {
                                                            crate::grid::CellValue::Empty => {
                                                                continue
                                                            }
                                                            crate::grid::CellValue::Number(n)
                                                                if n.is_finite() =>
                                                            {
                                                                (None, fmt_num(*n))
                                                            }
                                                            crate::grid::CellValue::Number(_) => {
                                                                (Some("e"), "#NUM!".to_string())
                                                            }
                                                            crate::grid::CellValue::Bool(b) => (
                                                                Some("b"),
                                                                if *b { "1" } else { "0" }
                                                                    .to_string(),
                                                            ),
                                                            crate::grid::CellValue::Error(e) => {
                                                                (Some("e"), file_error_text(*e).to_string())
                                                            }
                                                            crate::grid::CellValue::Text(s) => {
                                                                let plain = crate::formula::excel_formula_xll_calc::excel_unescape_to_utf8(s);
                                                                (Some("str"), escape_ooxml_text(&plain))
                                                            }
                                                        };
                                                        if let Some(t) = t_opt {
                                                            cell_el =
                                                                cell_el.with_attribute(("t", t));
                                                        }
                                                        cell_el.write_inner_content(|w| {
                                                            w.create_element("v")
                                                                .write_text_content(
                                                                    BytesText::new(&v_txt),
                                                                )?;
                                                            Ok(())
                                                        })?;
                                                    }
                                                    Ok(())
                                                })?;
                                        }
                                        Ok(())
                                    })?;
                            }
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

fn write_default_theme_xml<W: Write>(dest: &mut W) -> Result<(), GridError> {
    const OFFICE16_THEME_XML: &str = concat!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#,
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">"#,
        r#"<a:themeElements>"#,
        r#"<a:clrScheme name="Office">"#,
        r#"<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>"#,
        r#"<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>"#,
        r#"<a:dk2><a:srgbClr val="44546A"/></a:dk2>"#,
        r#"<a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>"#,
        r#"<a:accent1><a:srgbClr val="4472C4"/></a:accent1>"#,
        r#"<a:accent2><a:srgbClr val="ED7D31"/></a:accent2>"#,
        r#"<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>"#,
        r#"<a:accent4><a:srgbClr val="FFC000"/></a:accent4>"#,
        r#"<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>"#,
        r#"<a:accent6><a:srgbClr val="70AD47"/></a:accent6>"#,
        r#"<a:hlink><a:srgbClr val="0563C1"/></a:hlink>"#,
        r#"<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>"#,
        r#"</a:clrScheme>"#,
        r#"<a:fontScheme name="Office">"#,
        r#"<a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>"#,
        r#"<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>"#,
        r#"</a:fontScheme>"#,
        r#"<a:fmtScheme name="Office">"#,
        r#"<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>"#,
        r#"<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>"#,
        r#"<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"#,
        r#"<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>"#,
        r#"</a:fmtScheme>"#,
        r#"</a:themeElements>"#,
        r#"<a:objectDefaults/><a:extraClrSchemeLst/>"#,
        r#"</a:theme>"#,
    );
    dest.write_all(OFFICE16_THEME_XML.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

fn write_default_core_props_xml<W: Write>(dest: &mut W, wb: &Workbook) -> Result<(), GridError> {
    let props = wb.doc_properties();
    let creator = props.creator.as_deref().unwrap_or("HMS-ECELL");
    let modified_by = props.last_modified_by.as_deref().unwrap_or(creator);
    let mut xml = String::with_capacity(640);
    xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    xml.push_str(r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">"#);
    if let Some(ref title) = props.title {
        xml.push_str("<dc:title>");
        xml.push_str(&escape_xml_text(title));
        xml.push_str("</dc:title>");
    }
    if let Some(ref subject) = props.subject {
        xml.push_str("<dc:subject>");
        xml.push_str(&escape_xml_text(subject));
        xml.push_str("</dc:subject>");
    }
    xml.push_str("<dc:creator>");
    xml.push_str(&escape_xml_text(creator));
    xml.push_str("</dc:creator>");
    if let Some(ref keywords) = props.keywords {
        xml.push_str("<cp:keywords>");
        xml.push_str(&escape_xml_text(keywords));
        xml.push_str("</cp:keywords>");
    }
    if let Some(ref description) = props.description {
        xml.push_str("<dc:description>");
        xml.push_str(&escape_xml_text(description));
        xml.push_str("</dc:description>");
    }
    xml.push_str("<cp:lastModifiedBy>");
    xml.push_str(&escape_xml_text(modified_by));
    xml.push_str("</cp:lastModifiedBy>");
    if let Some(ref rev) = props.revision {
        xml.push_str("<cp:revision>");
        xml.push_str(&escape_xml_text(rev));
        xml.push_str("</cp:revision>");
    }
    let created = props
        .created_utc
        .as_deref()
        .unwrap_or("2026-01-01T00:00:00Z");
    let modified = props
        .modified_utc
        .as_deref()
        .unwrap_or("2026-01-01T00:00:00Z");
    xml.push_str(r#"<dcterms:created xsi:type="dcterms:W3CDTF">"#);
    xml.push_str(&escape_xml_text(created));
    xml.push_str("</dcterms:created>");
    xml.push_str(r#"<dcterms:modified xsi:type="dcterms:W3CDTF">"#);
    xml.push_str(&escape_xml_text(modified));
    xml.push_str("</dcterms:modified>");
    if let Some(ref category) = props.category {
        xml.push_str("<cp:category>");
        xml.push_str(&escape_xml_text(category));
        xml.push_str("</cp:category>");
    }
    if let Some(ref content_status) = props.content_status {
        xml.push_str("<cp:contentStatus>");
        xml.push_str(&escape_xml_text(content_status));
        xml.push_str("</cp:contentStatus>");
    }
    if let Some(ref language) = props.language {
        xml.push_str("<dc:language>");
        xml.push_str(&escape_xml_text(language));
        xml.push_str("</dc:language>");
    }
    if let Some(ref version) = props.version {
        xml.push_str("<cp:version>");
        xml.push_str(&escape_xml_text(version));
        xml.push_str("</cp:version>");
    }
    if let Some(ref identifier) = props.identifier {
        xml.push_str("<dc:identifier>");
        xml.push_str(&escape_xml_text(identifier));
        xml.push_str("</dc:identifier>");
    }
    if let Some(ref last_printed) = props.last_printed {
        xml.push_str("<cp:lastPrinted>");
        xml.push_str(&escape_xml_text(last_printed));
        xml.push_str("</cp:lastPrinted>");
    }
    xml.push_str("</cp:coreProperties>");
    dest.write_all(xml.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

fn write_default_app_props_xml<W: Write>(
    dest: &mut W,
    wb: &Workbook,
    plan: &PackagePlan<'_>,
) -> Result<(), GridError> {
    let props = wb.doc_properties();
    let sheet_count = plan.sheets.len();
    let mut xml = String::with_capacity(512 + sheet_count * 48);
    xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    xml.push_str(
        r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">"#,
    );
    if let Some(ref template) = props.template {
        xml.push_str("<Template>");
        xml.push_str(&escape_xml_text(template));
        xml.push_str("</Template>");
    }
    xml.push_str("<Application>HMS-ECELL</Application>");
    xml.push_str(&format!(
        "<DocSecurity>{}</DocSecurity><ScaleCrop>{}</ScaleCrop>",
        props.doc_security.unwrap_or(0),
        if props.scale_crop { "true" } else { "false" }
    ));
    xml.push_str(r#"<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>"#);
    xml.push_str(&sheet_count.to_string());
    xml.push_str("</vt:i4></vt:variant></vt:vector></HeadingPairs>");
    xml.push_str(&format!(
        r#"<TitlesOfParts><vt:vector size="{sheet_count}" baseType="lpstr">"#
    ));
    for sp in &plan.sheets {
        xml.push_str("<vt:lpstr>");
        xml.push_str(&escape_xml_text(sp.ws.name()));
        xml.push_str("</vt:lpstr>");
    }
    xml.push_str("</vt:vector></TitlesOfParts>");
    if let Some(ref manager) = props.manager {
        xml.push_str("<Manager>");
        xml.push_str(&escape_xml_text(manager));
        xml.push_str("</Manager>");
    }
    if let Some(ref company) = props.company {
        xml.push_str("<Company>");
        xml.push_str(&escape_xml_text(company));
        xml.push_str("</Company>");
    }
    xml.push_str(&format!(
        "<LinksUpToDate>{}</LinksUpToDate><SharedDoc>{}</SharedDoc>",
        if props.links_up_to_date {
            "true"
        } else {
            "false"
        },
        if props.shared_doc { "true" } else { "false" }
    ));
    if let Some(ref hbase) = props.hyperlink_base {
        xml.push_str("<HyperlinkBase>");
        xml.push_str(&escape_xml_text(hbase));
        xml.push_str("</HyperlinkBase>");
    }
    xml.push_str(&format!(
        "<HyperlinksChanged>{}</HyperlinksChanged><AppVersion>16.0301</AppVersion>",
        if props.hyperlinks_changed {
            "true"
        } else {
            "false"
        }
    ));
    xml.push_str("</Properties>");
    dest.write_all(xml.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

fn write_custom_props_xml<W: Write>(dest: &mut W, wb: &Workbook) -> Result<(), GridError> {
    let custom = &wb.doc_properties().custom;
    let mut xml = String::with_capacity(256 + custom.len() * 96);
    xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    xml.push_str(
        r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">"#,
    );
    for (idx, (name, val)) in custom.iter().enumerate() {
        let pid = idx + 2;
        xml.push_str(&format!(
            r#"<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{pid}" name="{}">"#,
            escape_xml_text(name)
        ));
        match val {
            crate::grid::CustomPropertyValue::Text(s) => {
                xml.push_str("<vt:lpwstr>");
                xml.push_str(&escape_xml_text(s));
                xml.push_str("</vt:lpwstr>");
            }
            crate::grid::CustomPropertyValue::Int(i) => {
                xml.push_str(&format!("<vt:i4>{i}</vt:i4>"));
            }
            crate::grid::CustomPropertyValue::Float(f) => {
                xml.push_str(&format!("<vt:r8>{}</vt:r8>", fmt_num(*f)));
            }
            crate::grid::CustomPropertyValue::Bool(b) => {
                xml.push_str(if *b {
                    "<vt:bool>true</vt:bool>"
                } else {
                    "<vt:bool>false</vt:bool>"
                });
            }
        }
        xml.push_str("</property>");
    }
    xml.push_str("</Properties>");
    dest.write_all(xml.as_bytes())
        .map_err(|e| GridError::Io(e.to_string()))
}

fn xml_io_err(err: std::io::Error) -> GridError {
    GridError::Ooxml(format!("XML write error: {err}"))
}
