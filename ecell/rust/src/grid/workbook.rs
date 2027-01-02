use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::ControlFlow;
use std::path::Path;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex, RwLock};

use serde::{Deserialize, Serialize};

use crate::format::format_cell_value;
use crate::formula::eval::EvalContext;
use crate::formula::parser::{
    escape_structured_ref_name, parse_a1_ref, parse_defined_name_formula, parse_formula,
    rewrite_structured_ref_column_name, rewrite_structured_ref_table_name, shift_formula,
};
use crate::formula::{
    eval_defined_name_preview, eval_workbook_dirty, eval_worksheet_function_call,
    evaluate_formula_expression, evaluate_formula_steps, trace_dependents, trace_precedents,
    AuditRect, EvalValue, Expr, FormulaEngineState,
};
use crate::ooxml::OoxmlArchiveCache;
use crate::vba::{
    eval_vba_udf, extract_vba_procedures, separate_vb_attributes, VbaModuleInfo, VbaModuleKind,
    VbaProjectInfo,
};
use crate::xll::{XllAddinInfo, XllHost};

use super::cell::{
    format_bool, format_number, CellRecord, CellValue, ExcelError, StoredValue, StringId,
};
use super::cf::{evaluate_cf_viewport, CfCellVisual};
use super::chart::{
    evaluate_chart_snapshot, rewrite_chart_sheet_refs, rewrite_sheet_prefix_in_formula,
    ChartSnapshot, ChartSpec,
};
use super::coord::CellCoord;
use super::drawing::{detect_media_format, DrawingKind, DrawingObject, MediaAsset};
use super::filter_sort::{
    build_column_filter_options, compute_filter_hidden_rows_for_state, ColumnFilterOptions,
};
use super::page_setup::{
    format_print_area_formula, format_print_titles_formula, generate_custom_view_guid,
    normalize_custom_view_guid, parse_print_area_for_sheet, parse_print_area_formula,
    parse_print_titles_formula, CustomSheetViewSpec, CustomWorkbookViewSpec, PrintTitlesSpec,
};
use super::pivot::{PivotCache, PivotSlicer, PivotTable, PivotTimeline};
use super::protection::{FileSharingSpec, SheetPermission, WorkbookProtection};
use super::sheet::{
    CellComment, CellHyperlink, EndDirection, InkPenKind, InkStroke, PersonRecord, RichTextRun,
    SheetVisibility, Worksheet, DEFAULT_COL_WIDTH,
};
use super::sparkline::{
    evaluate_sparkline_viewport, rewrite_sparkline_sheet_refs, SparklineCellVisual,
};
use super::style::{CellStyle, DxfStyle, DxfTable, StyleTable};
use super::table::{
    normalize_table_creation_bounds as table_normalize_creation_bounds, ExcelTable,
    TableCellVisual, TableColumn, TotalsCalculation,
};
use super::validation::ValidationType;
use super::GridError;

/// Workbook formula calculation mode.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum CalcMode {
    #[default]
    Auto,
    AutoExceptTables,
    Manual,
}

impl CalcMode {
    pub fn as_str(self) -> &'static str {
        match self {
            CalcMode::Auto => "auto",
            CalcMode::AutoExceptTables => "auto_except_tables",
            CalcMode::Manual => "manual",
        }
    }

    pub fn parse(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "auto" | "automatic" => Ok(CalcMode::Auto),
            "auto_except_tables" | "autonotable" | "semiautomatic" => {
                Ok(CalcMode::AutoExceptTables)
            }
            "manual" => Ok(CalcMode::Manual),
            _ => Err(GridError::InvalidCalcMode(s.to_string())),
        }
    }
}

/// Workbook-level display policy for drawing objects (`<workbookPr showObjects="..."/>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum ShowObjectsMode {
    #[default]
    All,
    Placeholders,
    None,
}

impl ShowObjectsMode {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::All => "all",
            Self::Placeholders => "placeholders",
            Self::None => "none",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "all" => Some(Self::All),
            "placeholders" => Some(Self::Placeholders),
            "none" => Some(Self::None),
            _ => None,
        }
    }
}

/// Workbook-level external link update policy (`<workbookPr updateLinks="..."/>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum UpdateLinksMode {
    #[default]
    UserSet,
    Never,
    Always,
}

impl UpdateLinksMode {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::UserSet => "userSet",
            Self::Never => "never",
            Self::Always => "always",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "userset" | "user_set" => Some(Self::UserSet),
            "never" => Some(Self::Never),
            "always" => Some(Self::Always),
            _ => None,
        }
    }
}

fn default_true_opt() -> bool {
    true
}

/// Excel 16 `<workbookView visibility="visible|hidden|veryHidden"/>`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum WorkbookWindowVisibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

impl WorkbookWindowVisibility {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Visible => "visible",
            Self::Hidden => "hidden",
            Self::VeryHidden => "veryHidden",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "visible" | "" => Some(Self::Visible),
            "hidden" => Some(Self::Hidden),
            "veryhidden" | "very_hidden" => Some(Self::VeryHidden),
            _ => None,
        }
    }
}

/// Workbook-level calculation, calendar epoch, reference style, and iteration options.
/// Excel 16 `<webPublishing targetScreenSize="..."/>` (`ST_TargetScreenSize`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum TargetScreenSize {
    S544x376,
    S640x480,
    S720x512,
    S800x600,
    S1024x768,
    S1152x882,
    S1152x900,
    S1280x1024,
    S1600x1200,
    S1800x1440,
    S1920x1200,
}

impl TargetScreenSize {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::S544x376 => "544x376",
            Self::S640x480 => "640x480",
            Self::S720x512 => "720x512",
            Self::S800x600 => "800x600",
            Self::S1024x768 => "1024x768",
            Self::S1152x882 => "1152x882",
            Self::S1152x900 => "1152x900",
            Self::S1280x1024 => "1280x1024",
            Self::S1600x1200 => "1600x1200",
            Self::S1800x1440 => "1800x1440",
            Self::S1920x1200 => "1920x1200",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "544x376" => Some(Self::S544x376),
            "640x480" => Some(Self::S640x480),
            "720x512" => Some(Self::S720x512),
            "800x600" => Some(Self::S800x600),
            "1024x768" => Some(Self::S1024x768),
            "1152x882" => Some(Self::S1152x882),
            "1152x900" => Some(Self::S1152x900),
            "1280x1024" => Some(Self::S1280x1024),
            "1600x1200" => Some(Self::S1600x1200),
            "1800x1440" => Some(Self::S1800x1440),
            "1920x1200" => Some(Self::S1920x1200),
            _ => None,
        }
    }
}

/// Excel 16 `<smartTagPr show="all|none|noIndicator"/>` (`ST_SmartTagShow`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum SmartTagShowMode {
    All,
    None,
    NoIndicator,
}

impl SmartTagShowMode {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::All => "all",
            Self::None => "none",
            Self::NoIndicator => "noIndicator",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "all" => Some(Self::All),
            "none" => Some(Self::None),
            "noindicator" | "no_indicator" => Some(Self::NoIndicator),
            _ => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct WorkbookOptions {
    pub calc_mode: CalcMode,
    pub date_1904: bool,
    pub r1c1_mode: bool,
    pub iterate: bool,
    pub iterate_count: u32,
    pub iterate_delta: f64,
    #[serde(default)]
    pub filter_privacy: bool,
    #[serde(default)]
    pub hide_pivot_field_list: bool,
    #[serde(default)]
    pub tab_ratio: Option<u16>,
    #[serde(default = "default_true_opt")]
    pub show_horizontal_scroll: bool,
    #[serde(default = "default_true_opt")]
    pub show_vertical_scroll: bool,
    #[serde(default = "default_true_opt")]
    pub show_sheet_tabs: bool,
    #[serde(default)]
    pub show_objects: ShowObjectsMode,
    #[serde(default)]
    pub backup_file: bool,
    #[serde(default = "default_true_opt")]
    pub auto_compress_pictures: bool,
    /// Excel 16 `<calcPr fullPrecision="0"/>` when Precision as Displayed is enabled (default true)
    #[serde(default = "default_true_opt")]
    pub full_precision: bool,
    /// Excel 16 `<calcPr forceFullCalc="1"/>` (ForceFullCalculation)
    #[serde(default)]
    pub force_full_calc: bool,
    /// Excel 16 `<calcPr concurrentCalc="0"/>` when multi-threaded calculation is disabled (default true)
    #[serde(default = "default_true_opt")]
    pub concurrent_calc: bool,
    /// Excel 16 `<workbookPr saveExternalLinkValues="0"/>` when SaveLinkValues is False (default true)
    #[serde(default = "default_true_opt")]
    pub save_external_link_values: bool,
    /// Excel 16 `<workbookPr checkCompatibility="1"/>`
    #[serde(default)]
    pub check_compatibility: bool,
    /// Excel 16 `<workbookPr refreshAllConnections="1"/>`
    #[serde(default)]
    pub refresh_all_connections: bool,
    /// Excel 16 `<workbookPr updateLinks="userSet|never|always"/>`
    #[serde(default)]
    pub update_links: UpdateLinksMode,
    /// Excel 16 `<workbookPr allowRefreshQuery="0"/>` (default true)
    #[serde(default = "default_true_opt")]
    pub allow_refresh_query: bool,
    /// Excel 16 `<workbookView autoFilterDateGrouping="0"/>` (default true)
    #[serde(default = "default_true_opt")]
    pub auto_filter_date_grouping: bool,
    /// Excel 16 `<calcPr calcOnSave="0"/>` (default true)
    #[serde(default = "default_true_opt")]
    pub calc_on_save: bool,
    /// Excel 16 `<fileRecoveryPr autoRecover="0"/>` (default true)
    #[serde(default = "default_true_opt")]
    pub auto_recover: bool,
    /// Excel 16 `<workbookPr showBorderUnselectedTables="0"/>` (default true)
    #[serde(default = "default_true_opt")]
    pub show_border_unselected_tables: bool,
    /// Excel 16 `<workbookPr showInkAnnotation="0"/>` (default true)
    #[serde(default = "default_true_opt")]
    pub show_ink_annotation: bool,
    /// Excel 16 `<workbookView visibility="visible|hidden|veryHidden"/>` (default visible)
    #[serde(default)]
    pub window_visibility: WorkbookWindowVisibility,
    /// Excel 16 `<workbookView firstSheet="N"/>` (default 0)
    #[serde(default)]
    pub first_sheet: u32,
    /// Excel 16 `<workbookPr showPivotChartFilter="1"/>` (`ShowPivotChartActiveFields`)
    #[serde(default)]
    pub show_pivot_chart_filter: bool,
    /// Excel 16 `<workbookPr publishItems="1"/>`
    #[serde(default)]
    pub publish_items: bool,
    /// Excel 16 `<workbookView minimized="1"/>` (`WindowState = xlMinimized`)
    #[serde(default)]
    pub window_minimized: bool,
    /// Excel 16 `<workbookView xWindow/yWindow/windowWidth/windowHeight>` (twips)
    #[serde(default)]
    pub window_x: Option<i32>,
    #[serde(default)]
    pub window_y: Option<i32>,
    #[serde(default)]
    pub window_width: Option<u32>,
    #[serde(default)]
    pub window_height: Option<u32>,
    /// Excel 16 `<calcPr concurrentManualCount="N"/>`
    #[serde(default)]
    pub concurrent_manual_count: Option<u32>,
    /// Excel 16 `<fileRecoveryPr repairLoad="1" crashSave="1" dataExtractLoad="1"/>`
    #[serde(default)]
    pub repair_load: bool,
    #[serde(default)]
    pub crash_save: bool,
    #[serde(default)]
    pub data_extract_load: bool,
    /// Excel 16 `<workbookPr dateCompatibility="0|1" promptedSolutions="1"/>`
    #[serde(default)]
    pub date_compatibility: Option<bool>,
    #[serde(default)]
    pub prompted_solutions: bool,
    /// Excel 16 `<functionGroups builtInGroupCount="N"/>`
    #[serde(default)]
    pub builtin_function_group_count: Option<u32>,
    /// Excel 16 `<webPublishing css="..." thicket="..." longFileNames="..." vml="..." allowPng="..." targetScreenSize="..." dpi="..." codePage="..."/>`
    #[serde(default)]
    pub web_pub_css: Option<bool>,
    #[serde(default)]
    pub web_pub_thicket: Option<bool>,
    #[serde(default)]
    pub web_pub_long_file_names: Option<bool>,
    #[serde(default)]
    pub web_pub_vml: Option<bool>,
    #[serde(default)]
    pub web_pub_allow_png: Option<bool>,
    #[serde(default)]
    pub web_pub_target_screen_size: Option<TargetScreenSize>,
    #[serde(default)]
    pub web_pub_dpi: Option<u32>,
    #[serde(default)]
    pub web_pub_code_page: Option<u32>,
    /// Excel 16 `<workbookPr defaultThemeVersion="166925"/>`
    #[serde(default)]
    pub default_theme_version: Option<u32>,
    /// Excel 16 `<smartTagPr embed="1" show="all|none|noIndicator"/>`
    #[serde(default)]
    pub smart_tag_embed: bool,
    #[serde(default)]
    pub smart_tag_show: Option<SmartTagShowMode>,
}

impl Default for WorkbookOptions {
    fn default() -> Self {
        Self {
            calc_mode: CalcMode::Auto,
            date_1904: false,
            r1c1_mode: false,
            iterate: false,
            iterate_count: 100,
            iterate_delta: 0.001,
            filter_privacy: false,
            hide_pivot_field_list: false,
            tab_ratio: None,
            show_horizontal_scroll: true,
            show_vertical_scroll: true,
            show_sheet_tabs: true,
            show_objects: ShowObjectsMode::All,
            backup_file: false,
            auto_compress_pictures: true,
            full_precision: true,
            force_full_calc: false,
            concurrent_calc: true,
            save_external_link_values: true,
            check_compatibility: false,
            refresh_all_connections: false,
            update_links: UpdateLinksMode::UserSet,
            allow_refresh_query: true,
            auto_filter_date_grouping: true,
            calc_on_save: true,
            auto_recover: true,
            show_border_unselected_tables: true,
            show_ink_annotation: true,
            window_visibility: WorkbookWindowVisibility::Visible,
            first_sheet: 0,
            show_pivot_chart_filter: false,
            publish_items: false,
            window_minimized: false,
            window_x: None,
            window_y: None,
            window_width: None,
            window_height: None,
            concurrent_manual_count: None,
            repair_load: false,
            crash_save: false,
            data_extract_load: false,
            date_compatibility: None,
            prompted_solutions: false,
            builtin_function_group_count: None,
            web_pub_css: None,
            web_pub_thicket: None,
            web_pub_long_file_names: None,
            web_pub_vml: None,
            web_pub_allow_png: None,
            web_pub_target_screen_size: None,
            web_pub_dpi: None,
            web_pub_code_page: None,
            default_theme_version: None,
            smart_tag_embed: false,
            smart_tag_show: None,
        }
    }
}

pub const HMS_INK_ANNOTATIONS_PART: &str = "customXml/hmsInkAnnotations.xml";
pub const HMS_TRACK_CHANGES_PART: &str = "customXml/hmsTrackChanges.xml";
pub const HMS_CUSTOM_VIEWS_PART: &str = "customXml/hmsCustomViews.xml";

/// Review disposition for an individual Track Changes entry.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum ChangeReviewStatus {
    #[default]
    Pending,
    Accepted,
    Rejected,
}

impl ChangeReviewStatus {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Pending => "pending",
            Self::Accepted => "accepted",
            Self::Rejected => "rejected",
        }
    }

    pub fn parse_str(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "pending" => Ok(Self::Pending),
            "accepted" => Ok(Self::Accepted),
            "rejected" => Ok(Self::Rejected),
            _ => Err(GridError::InvalidDataTool(format!(
                "unknown change review status '{s}'"
            ))),
        }
    }
}

/// Logged workbook mutation recorded when Track Changes or Co-Authoring is enabled.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ChangeLogEntry {
    pub id: u64,
    pub sheet: String,
    pub coord: CellCoord,
    pub old_input: Option<String>,
    pub new_input: String,
    pub author: String,
    pub timestamp_utc: String,
    pub status: ChangeReviewStatus,
}

/// Typed value stored in `docProps/custom.xml` (Office 16 custom document properties).
#[derive(Debug, Clone, PartialEq)]
pub enum CustomPropertyValue {
    Text(String),
    Int(i32),
    Float(f64),
    Bool(bool),
}

/// Core (`docProps/core.xml`), extended (`docProps/app.xml`), and custom (`docProps/custom.xml`)
/// workbook metadata matching Microsoft Excel 16 OOXML schemas.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct WorkbookDocumentProperties {
    pub title: Option<String>,
    pub subject: Option<String>,
    pub creator: Option<String>,
    pub keywords: Option<String>,
    pub description: Option<String>,
    pub category: Option<String>,
    pub last_modified_by: Option<String>,
    pub company: Option<String>,
    pub manager: Option<String>,
    pub hyperlink_base: Option<String>,
    pub content_status: Option<String>,
    pub language: Option<String>,
    pub version: Option<String>,
    pub template: Option<String>,
    pub identifier: Option<String>,
    pub last_printed: Option<String>,
    pub revision: Option<String>,
    pub created_utc: Option<String>,
    pub modified_utc: Option<String>,
    pub doc_security: Option<u32>,
    pub scale_crop: bool,
    pub shared_doc: bool,
    pub links_up_to_date: bool,
    pub hyperlinks_changed: bool,
    pub custom: std::collections::BTreeMap<String, CustomPropertyValue>,
    pub dirty: bool,
}

/// Summary produced by `Workbook::inspect_document()` for Backstage Info / Document Inspector.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct DocumentInspectSummary {
    pub comments_count: usize,
    pub threaded_comments_count: usize,
    pub persons_count: usize,
    pub ink_strokes_count: usize,
    pub track_changes_count: usize,
    pub hidden_sheets_count: usize,
    pub hidden_rows_cols_count: usize,
    pub xml_signatures_count: usize,
    pub custom_xml_parts_count: usize,
    pub doc_props_parts_count: usize,
    pub has_vba_project: bool,
}

const FORBIDDEN_SHEET_CHARS: [char; 7] = ['\\', '/', '?', '*', '[', ']', ':'];
const MAX_SHEET_NAME_UTF16_LEN: usize = 31;

/// Sparse cell snapshot: `(row, col, display_string, numeric_value_excluding_bool)`.
pub type NonEmptyCellEntry = (u32, u16, String, Option<f64>);

/// Sparse styled cell snapshot:
/// `(row, col, display_string, numeric_value_excluding_bool, style_id, display_color_rgb, value_kind)`.
pub type StyledCellEntry = (
    u32,
    u16,
    String,
    Option<f64>,
    u32,
    Option<u32>,
    &'static str,
);

/// Deduplicated string table shared across all worksheets in a `Workbook`.
#[derive(Debug, Default, Clone)]
pub struct SharedStringTable {
    strings: Vec<String>,
    /// Plain texts only: a text with formats of its own always gets an id of its own.
    index: HashMap<String, StringId>,
    extras: HashMap<StringId, TextExtras>,
}

/// What a text carries besides its characters. It belongs to the text and not to a cell, so it
/// goes wherever the cell record goes: sort, insert, copy, undo.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct TextExtras {
    pub runs: Vec<RichTextRun>,
    pub phonetic: Option<String>,
}

impl SharedStringTable {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn intern(&mut self, s: &str) -> StringId {
        if let Some(&id) = self.index.get(s) {
            return id;
        }
        let id = StringId(self.strings.len() as u32);
        let owned = s.to_owned();
        self.strings.push(owned.clone());
        self.index.insert(owned, id);
        id
    }

    pub fn get(&self, id: StringId) -> Option<&str> {
        self.strings.get(id.0 as usize).map(String::as_str)
    }

    /// Stores a text with character formats or a reading. Runs that do not spell `s` are dropped.
    pub fn intern_with_extras(&mut self, s: &str, mut extras: TextExtras) -> StringId {
        let same = |runs: &[RichTextRun]| {
            let mut rest = s;
            runs.iter().all(|r| match rest.strip_prefix(&r.text) {
                Some(tail) => {
                    rest = tail;
                    true
                }
                None => false,
            }) && rest.is_empty()
        };
        if !same(&extras.runs) {
            extras.runs.clear();
        }
        extras.phonetic = extras
            .phonetic
            .map(|p| p.trim().to_string())
            .filter(|p| !p.is_empty());
        if extras == TextExtras::default() {
            return self.intern(s);
        }
        let id = StringId(self.strings.len() as u32);
        self.strings.push(s.to_owned());
        self.extras.insert(id, extras);
        id
    }

    pub fn extras(&self, id: StringId) -> Option<&TextExtras> {
        self.extras.get(&id)
    }

    pub fn has_extras(&self) -> bool {
        !self.extras.is_empty()
    }

    pub fn len(&self) -> usize {
        self.strings.len()
    }

    pub fn is_empty(&self) -> bool {
        self.strings.is_empty()
    }
}

/// Validates Excel worksheet tab naming rules.
pub fn validate_sheet_name(name: &str) -> Result<(), GridError> {
    if name.trim().is_empty() {
        return Err(GridError::InvalidSheetName(name.to_string()));
    }
    if name.encode_utf16().count() > MAX_SHEET_NAME_UTF16_LEN {
        return Err(GridError::InvalidSheetName(name.to_string()));
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Err(GridError::InvalidSheetName(name.to_string()));
    }
    if name.chars().any(|ch| FORBIDDEN_SHEET_CHARS.contains(&ch)) {
        return Err(GridError::InvalidSheetName(name.to_string()));
    }
    Ok(())
}

/// Workbook-level or worksheet-scoped named formula/reference definition.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DefinedName {
    pub name: String,
    pub scope: Option<String>,
    pub formula_or_ref: String,
    pub comment: String,
    pub hidden: bool,
}

/// Validates Excel Defined Name naming rules.
pub fn validate_defined_name(name: &str) -> Result<(), GridError> {
    if name.is_empty() || name.len() > 255 {
        return Err(GridError::InvalidDefinedName(name.to_string()));
    }
    if name.chars().any(char::is_whitespace) {
        return Err(GridError::InvalidDefinedName(name.to_string()));
    }
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return Err(GridError::InvalidDefinedName(name.to_string()));
    };
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return Err(GridError::InvalidDefinedName(name.to_string()));
    }
    if !chars.all(|ch| ch.is_alphanumeric() || ch == '_' || ch == '.' || ch == '?') {
        return Err(GridError::InvalidDefinedName(name.to_string()));
    }
    if name.eq_ignore_ascii_case("TRUE")
        || name.eq_ignore_ascii_case("FALSE")
        || parse_a1_ref(name).is_some()
    {
        return Err(GridError::InvalidDefinedName(name.to_string()));
    }
    Ok(())
}

/// Metadata detached when removing a worksheet so sheet deletion can undo losslessly.
#[derive(Debug, Clone)]
pub(crate) struct DeletedSheetMetadata {
    pub idx: usize,
    pub worksheet: Worksheet,
    pub defined_names: Vec<DefinedName>,
    pub charts: Vec<ChartSpec>,
    pub pivot_caches: Vec<PivotCache>,
    pub pivot_tables: Vec<PivotTable>,
    pub pivot_slicers: Vec<PivotSlicer>,
    pub pivot_timelines: Vec<PivotTimeline>,
    pub custom_views_prev: Vec<CustomWorkbookViewSpec>,
}

/// Metadata describing an active in-cell `=IMAGE(...)` formula for UI/PDF rendering.
#[derive(Debug, Clone, PartialEq)]
pub struct ImageViewportEntry {
    pub row: u32,
    pub col: u16,
    pub source: String,
    pub alt_text: String,
    pub sizing: u8,
    pub height: Option<f64>,
    pub width: Option<f64>,
    pub blocked: bool,
}

/// Maximum characters accepted from a live `WEBSERVICE()` response (Excel 32,767-char limit).
pub const MAX_WEBSERVICE_RESPONSE_CHARS: usize = 32_767;
const MAX_BLOCKED_WEBSERVICE_URLS: usize = 256;

/// Excel 16 named cell style (`<cellStyleXfs>` + `<cellStyles><cellStyle .../>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct NamedCellStyleSpec {
    pub name: String,
    pub builtin_id: Option<u32>,
    pub custom_builtin: bool,
    pub hidden: bool,
    pub style: CellStyle,
}

/// Excel 16 workbook-level web publish object (`<webPublishObjects><webPublishObject .../>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct WebPublishObjectSpec {
    pub id: u32,
    pub div_id: String,
    pub source_object: Option<String>,
    pub destination_file: String,
    pub title: Option<String>,
    pub auto_republish: bool,
}

/// Excel 16 calculation chain entry (`xl/calcChain.xml` `<c r="D1" i="1" l="1" a="1"/>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct CalcChainEntry {
    pub sheet_id: u32,
    pub cell_ref: String,
    #[serde(default)]
    pub new_dep_level: bool,
    #[serde(default)]
    pub is_array: bool,
}

/// Host-provided external HTTP/HTTPS fetch callback for live `WEBSERVICE()`.
pub type WebFetchFn = Arc<dyn Fn(&str) -> Result<String, ExcelError> + Send + Sync>;

pub(crate) fn normalize_display_source_path(path: &Path) -> String {
    let abs = if path.is_absolute() {
        path.to_path_buf()
    } else {
        std::env::current_dir()
            .map(|cwd| cwd.join(path))
            .unwrap_or_else(|_| path.to_path_buf())
    };
    abs.to_string_lossy().into_owned()
}

/// Validates HTTP/HTTPS URL syntax cleanly inside Rust before consulting trust gate or Python callback.
pub fn is_valid_webservice_url(url: &str) -> bool {
    if url.is_empty() || url.chars().any(|c| c.is_whitespace() || c.is_control()) {
        return false;
    }
    let bytes = url.as_bytes();
    let after_scheme = if bytes
        .get(..8)
        .is_some_and(|b| b.eq_ignore_ascii_case(b"https://"))
    {
        &url[8..]
    } else if bytes
        .get(..7)
        .is_some_and(|b| b.eq_ignore_ascii_case(b"http://"))
    {
        &url[7..]
    } else {
        return false;
    };
    let authority_end = after_scheme
        .find(['/', '?', '#'])
        .unwrap_or(after_scheme.len());
    let authority = &after_scheme[..authority_end];
    if authority.is_empty() || authority.contains('@') {
        return false;
    }
    if let Some(rest_v6) = authority.strip_prefix('[') {
        let Some(close) = rest_v6.find(']') else {
            return false;
        };
        let host = &rest_v6[..close];
        if host.is_empty() {
            return false;
        }
        let tail = &rest_v6[close + 1..];
        if !tail.is_empty() {
            let Some(port_str) = tail.strip_prefix(':') else {
                return false;
            };
            return !port_str.is_empty()
                && port_str.bytes().all(|b| b.is_ascii_digit())
                && port_str.parse::<u16>().is_ok_and(|p| p > 0);
        }
        return true;
    }
    match authority.rsplit_once(':') {
        Some((host, port_str)) => {
            !host.is_empty()
                && !host.contains(':')
                && !port_str.is_empty()
                && port_str.bytes().all(|b| b.is_ascii_digit())
                && port_str.parse::<u16>().is_ok_and(|p| p > 0)
        }
        None => !authority.is_empty() && !authority.contains(':'),
    }
}

/// Returns `true` when `raw` is a bare unsaved workbook display title (e.g. `"Sổ làm việc1"`
/// or `"Book1"`) with no directory separator (`'\\'`, `'/'`, `':'`) and no file extension (`'.'`).
pub(crate) fn is_bare_unsaved_workbook_title(raw: &str) -> bool {
    !raw.is_empty()
        && !raw.contains('\\')
        && !raw.contains('/')
        && !raw.contains(':')
        && !raw.contains('.')
}

struct WebServiceRuntime {
    enabled: AtomicBool,
    fetcher: RwLock<Option<WebFetchFn>>,
    cache: RwLock<HashMap<String, Result<String, ExcelError>>>,
    blocked_urls: Mutex<Vec<String>>,
    source_path: RwLock<Option<String>>,
    unsaved_title: RwLock<Option<String>>,
}

impl Default for WebServiceRuntime {
    fn default() -> Self {
        Self {
            enabled: AtomicBool::new(false),
            fetcher: RwLock::new(None),
            cache: RwLock::new(HashMap::new()),
            blocked_urls: Mutex::new(Vec::new()),
            source_path: RwLock::new(None),
            unsaved_title: RwLock::new(None),
        }
    }
}

impl std::fmt::Debug for WebServiceRuntime {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("WebServiceRuntime")
            .field("enabled", &self.enabled.load(Ordering::Relaxed))
            .field(
                "has_fetcher",
                &self.fetcher.read().is_ok_and(|g| g.is_some()),
            )
            .field("cache_len", &self.cache.read().map_or(0, |g| g.len()))
            .field(
                "blocked_len",
                &self.blocked_urls.lock().map_or(0, |g| g.len()),
            )
            .field(
                "source_path",
                &self.source_path.read().ok().and_then(|g| g.clone()),
            )
            .field(
                "unsaved_title",
                &self.unsaved_title.read().ok().and_then(|g| g.clone()),
            )
            .finish()
    }
}

/// Multi-sheet workbook owning worksheets, shared strings, styles, media, and formula DAG/evaluator state.
/// Excel 16 `<smartTagTypes><smartTagType namespaceUri="..." name="..." url="..."/></smartTagTypes>` entry.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct SmartTagTypeSpec {
    pub namespace_uri: String,
    pub name: String,
    #[serde(default)]
    pub url: Option<String>,
}

type ScopedNameBindingMap =
    BTreeMap<(String, String), crate::formula::eval::CompileScopedNameBinding>;

#[derive(Debug, Clone)]
pub struct Workbook {
    sheets: Vec<Worksheet>,
    sst: SharedStringTable,
    styles: StyleTable,
    dxfs: DxfTable,
    media: Vec<MediaAsset>,
    charts: Vec<ChartSpec>,
    pivot_caches: Vec<PivotCache>,
    pivot_tables: Vec<PivotTable>,
    pivot_slicers: Vec<PivotSlicer>,
    pivot_timelines: Vec<PivotTimeline>,
    data_model: crate::grid::DataModel,
    formula_state: FormulaEngineState,
    compile_cell_scoped_names: BTreeMap<(String, CellCoord), ScopedNameBindingMap>,
    compile_name_scoped_names: BTreeMap<(Option<String>, String), ScopedNameBindingMap>,
    unresolved_name_table: BTreeSet<String>,
    materialized_missing_sheets: Arc<std::sync::RwLock<BTreeSet<String>>>,
    defined_names: Vec<DefinedName>,
    external_links: Vec<crate::grid::ExternalWorkbookLink>,
    options: WorkbookOptions,
    ole_size_ref: Option<String>,
    default_table_style: Option<String>,
    default_pivot_style: Option<String>,
    indexed_palette_overrides: BTreeMap<u8, u32>,
    mru_colors: Vec<u32>,
    smart_tag_types: Vec<SmartTagTypeSpec>,
    named_cell_styles: Vec<NamedCellStyleSpec>,
    web_publish_objects: Vec<WebPublishObjectSpec>,
    calc_chain_entries: Vec<CalcChainEntry>,
    custom_views: Vec<CustomWorkbookViewSpec>,
    workbook_protection: Option<WorkbookProtection>,
    file_sharing: Option<FileSharingSpec>,
    protection_bypass: bool,
    ooxml_cache: Option<OoxmlArchiveCache>,
    doc_properties: WorkbookDocumentProperties,
    vba_project: Option<VbaProjectInfo>,
    xll_host: Arc<XllHost>,
    persons: Vec<PersonRecord>,
    change_tracking_enabled: bool,
    change_tracking_author: String,
    change_log: Vec<ChangeLogEntry>,
    next_change_id: u64,
    next_ink_stroke_id: u32,
    parallel_recalc: bool,
    parallel_recalc_threshold: usize,
    last_recalc_ms: f64,
    last_recalc_threads: usize,
    last_eval_cell_count: usize,
    web_runtime: Arc<WebServiceRuntime>,
}

impl Default for Workbook {
    fn default() -> Self {
        Self::new()
    }
}

impl Workbook {
    pub fn new() -> Self {
        Self {
            sheets: vec![Worksheet::new("Sheet1")],
            sst: SharedStringTable::new(),
            styles: StyleTable::new(),
            dxfs: DxfTable::new(),
            media: Vec::new(),
            charts: Vec::new(),
            pivot_caches: Vec::new(),
            pivot_tables: Vec::new(),
            pivot_slicers: Vec::new(),
            pivot_timelines: Vec::new(),
            data_model: crate::grid::DataModel::default(),
            formula_state: FormulaEngineState::default(),
            compile_cell_scoped_names: BTreeMap::new(),
            compile_name_scoped_names: BTreeMap::new(),
            unresolved_name_table: BTreeSet::new(),
            materialized_missing_sheets: Arc::new(RwLock::new(BTreeSet::new())),
            defined_names: Vec::new(),
            external_links: Vec::new(),
            options: WorkbookOptions::default(),
            ole_size_ref: None,
            default_table_style: None,
            default_pivot_style: None,
            indexed_palette_overrides: BTreeMap::new(),
            mru_colors: Vec::new(),
            smart_tag_types: Vec::new(),
            named_cell_styles: Vec::new(),
            web_publish_objects: Vec::new(),
            calc_chain_entries: Vec::new(),
            custom_views: Vec::new(),
            workbook_protection: None,
            file_sharing: None,
            protection_bypass: false,
            ooxml_cache: None,
            doc_properties: WorkbookDocumentProperties::default(),
            vba_project: None,
            xll_host: Arc::new(XllHost::new()),
            persons: Vec::new(),
            change_tracking_enabled: false,
            change_tracking_author: "User".to_string(),
            change_log: Vec::new(),
            next_change_id: 1,
            next_ink_stroke_id: 1,
            parallel_recalc: true,
            parallel_recalc_threshold: 128,
            last_recalc_ms: 0.0,
            last_recalc_threads: 1,
            last_eval_cell_count: 0,
            web_runtime: Arc::new(WebServiceRuntime::default()),
        }
    }

    pub(crate) fn mark_missing_sheet_materialized(&self, missing_sheet_key: &str) {
        if let Ok(mut guard) = self.materialized_missing_sheets.write() {
            guard.insert(missing_sheet_key.to_string());
        }
    }

    pub(crate) fn is_missing_sheet_materialized(&self, missing_sheet_key: &str) -> bool {
        self.materialized_missing_sheets
            .read()
            .ok()
            .is_some_and(|guard| guard.contains(missing_sheet_key))
    }

    pub fn ooxml_cache(&self) -> Option<&OoxmlArchiveCache> {
        self.ooxml_cache.as_ref()
    }

    pub fn ooxml_cache_mut(&mut self) -> Option<&mut OoxmlArchiveCache> {
        self.ooxml_cache.as_mut()
    }

    pub fn ooxml_cache_mut_or_init(&mut self) -> &mut OoxmlArchiveCache {
        self.ooxml_cache
            .get_or_insert_with(crate::ooxml::OoxmlArchiveCache::default_empty)
    }

    pub fn strip_xml_signatures_cache(&mut self) -> Result<usize, GridError> {
        if let Some(cache) = self.ooxml_cache.as_mut() {
            return cache.remove_parts_with_prefix("_xmlsignatures/");
        }
        Ok(0)
    }

    pub fn set_ooxml_cache(&mut self, cache: Option<OoxmlArchiveCache>) {
        self.ooxml_cache = cache;
    }

    pub fn doc_properties(&self) -> &WorkbookDocumentProperties {
        &self.doc_properties
    }

    pub fn doc_properties_mut(&mut self) -> &mut WorkbookDocumentProperties {
        &mut self.doc_properties
    }

    pub fn set_doc_properties_direct(&mut self, props: WorkbookDocumentProperties) {
        self.doc_properties = props;
    }

    pub fn set_document_property(
        &mut self,
        key: &str,
        value: Option<String>,
    ) -> Result<(), GridError> {
        let cleaned = value.and_then(|s| {
            let t = s.trim().to_string();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
        match key.trim().to_ascii_lowercase().as_str() {
            "title" => self.doc_properties.title = cleaned,
            "subject" => self.doc_properties.subject = cleaned,
            "creator" | "author" => self.doc_properties.creator = cleaned,
            "keywords" | "tags" => self.doc_properties.keywords = cleaned,
            "description" | "comments" => self.doc_properties.description = cleaned,
            "category" => self.doc_properties.category = cleaned,
            "last_modified_by" | "lastmodifiedby" => self.doc_properties.last_modified_by = cleaned,
            "company" => self.doc_properties.company = cleaned,
            "manager" => self.doc_properties.manager = cleaned,
            "hyperlink_base" | "hyperlinkbase" | "hyperlink base" => {
                self.doc_properties.hyperlink_base = cleaned
            }
            "content_status" | "contentstatus" | "content status" => {
                self.doc_properties.content_status = cleaned
            }
            "language" => self.doc_properties.language = cleaned,
            "version" => self.doc_properties.version = cleaned,
            "template" => self.doc_properties.template = cleaned,
            "identifier" => self.doc_properties.identifier = cleaned,
            "last_printed" | "lastprinted" | "last printed" | "last print date" => {
                self.doc_properties.last_printed = cleaned
            }
            "revision" | "revision_number" | "revision number" => {
                self.doc_properties.revision = cleaned
            }
            "created" | "created_utc" | "creation_date" | "creation date" => {
                self.doc_properties.created_utc = cleaned
            }
            "modified" | "modified_utc" | "last_save_time" | "last save time" => {
                self.doc_properties.modified_utc = cleaned
            }
            other => {
                return Err(GridError::Ooxml(format!(
                    "unknown workbook document property '{other}'"
                )));
            }
        }
        self.doc_properties.dirty = true;
        Ok(())
    }

    pub fn set_custom_property(
        &mut self,
        name: &str,
        value: CustomPropertyValue,
    ) -> Result<(), GridError> {
        let trimmed = name.trim();
        if trimmed.is_empty() {
            return Err(GridError::Ooxml(
                "custom document property name must not be empty".to_string(),
            ));
        }
        self.doc_properties
            .custom
            .insert(trimmed.to_string(), value);
        self.doc_properties.dirty = true;
        Ok(())
    }

    pub fn delete_custom_property(&mut self, name: &str) -> bool {
        let removed = self.doc_properties.custom.remove(name.trim()).is_some();
        if removed {
            self.doc_properties.dirty = true;
        }
        removed
    }

    pub fn clear_doc_properties(&mut self) {
        self.doc_properties = WorkbookDocumentProperties::default();
    }

    pub fn data_model(&self) -> &crate::grid::DataModel {
        &self.data_model
    }

    pub fn data_model_mut(&mut self) -> &mut crate::grid::DataModel {
        &mut self.data_model
    }

    pub fn set_loaded_data_model(&mut self, model: crate::grid::DataModel) {
        self.data_model = model;
    }

    pub fn import_sheet_range_to_data_model(
        &mut self,
        table_name: &str,
        sheet: &str,
        tl: CellCoord,
        br: CellCoord,
        has_headers: bool,
    ) -> Result<(), GridError> {
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let r0 = tl.row.min(br.row);
        let r1 = tl.row.max(br.row);
        let c0 = tl.col.min(br.col);
        let c1 = tl.col.max(br.col);
        let ws = self.sheet_by_index(idx);
        let canonical_sheet = ws.name().to_string();

        let (raw_headers, data_start) = if has_headers {
            let hdrs = (c0..=c1)
                .map(|c| {
                    let coord = CellCoord { row: r0, col: c };
                    ws.get_record(coord)
                        .map(|rec| self.record_display_and_color_at(ws, coord, rec).0)
                        .unwrap_or_default()
                })
                .collect::<Vec<_>>();
            (hdrs, r0 + 1)
        } else {
            let hdrs = (c0..=c1)
                .enumerate()
                .map(|(i, _)| format!("Column{}", i + 1))
                .collect::<Vec<_>>();
            (hdrs, r0)
        };
        let headers = crate::grid::disambiguate_header_names(&raw_headers);
        let mut rows = Vec::new();
        if data_start <= r1 {
            for r in data_start..=r1 {
                let mut row_vals = Vec::with_capacity(headers.len());
                for c in c0..=c1 {
                    let coord = CellCoord { row: r, col: c };
                    let cv = match ws.get_record(coord) {
                        Some(rec) => self.resolve_value(&rec.value),
                        None => crate::grid::CellValue::Empty,
                    };
                    row_vals.push(crate::grid::DataModelValue::from_cell_value(&cv));
                }
                rows.push(row_vals);
            }
        }
        let range_ref = format!(
            "{}{}:{}{}",
            crate::grid::col_to_letters(c0),
            r0 + 1,
            crate::grid::col_to_letters(c1),
            r1 + 1
        );
        let tbl = crate::grid::DataModelTable::new(
            table_name,
            headers,
            rows,
            Some(canonical_sheet),
            Some(range_ref),
        )?;
        self.data_model.upsert_table(tbl)
    }

    pub fn archive_part_names(&self) -> Vec<String> {
        self.ooxml_cache
            .as_ref()
            .map_or_else(Vec::new, |c| c.part_names().map(str::to_owned).collect())
    }

    pub fn get_custom_part(&self, part_path: &str) -> Option<&[u8]> {
        self.ooxml_cache.as_ref()?.get_part(part_path)
    }

    pub fn validate_custom_part_path(&self, part_path: &str) -> Result<String, GridError> {
        if let Some(cache) = &self.ooxml_cache {
            cache.validate_custom_part_path(part_path)
        } else {
            crate::ooxml::OoxmlArchiveCache::default_empty().validate_custom_part_path(part_path)
        }
    }

    pub fn set_custom_part(
        &mut self,
        part_path: &str,
        bytes: Vec<u8>,
        content_type: Option<&str>,
        workbook_rel_type: Option<&str>,
    ) -> Result<(), GridError> {
        let cache = self
            .ooxml_cache
            .get_or_insert_with(crate::ooxml::OoxmlArchiveCache::default_empty);
        let key = cache.upsert_part(part_path, bytes, content_type)?;
        if let Some(rel_type) = workbook_rel_type.filter(|s| !s.is_empty()) {
            cache.upsert_workbook_relationship(rel_type, &key)?;
        }
        Ok(())
    }

    pub fn remove_custom_part(&mut self, part_path: &str) -> Result<bool, GridError> {
        let Some(cache) = self.ooxml_cache.as_mut() else {
            return Ok(false);
        };
        cache.remove_part(part_path)
    }

    pub fn list_custom_parts(&self) -> Vec<String> {
        self.archive_part_names()
    }

    pub fn workbook_protection(&self) -> Option<&WorkbookProtection> {
        self.workbook_protection.as_ref()
    }

    pub fn set_workbook_protection(
        &mut self,
        prot: Option<WorkbookProtection>,
    ) -> Option<WorkbookProtection> {
        let normalized = prot.filter(|p| p.is_active() || p.revisions_password_verifier.is_some());
        std::mem::replace(&mut self.workbook_protection, normalized)
    }

    pub fn file_sharing(&self) -> Option<&FileSharingSpec> {
        self.file_sharing.as_ref()
    }

    pub fn set_file_sharing(&mut self, spec: Option<FileSharingSpec>) -> Option<FileSharingSpec> {
        let normalized = spec.filter(FileSharingSpec::is_active);
        std::mem::replace(&mut self.file_sharing, normalized)
    }

    pub fn is_protection_bypassed(&self) -> bool {
        self.protection_bypass
    }

    /// Temporarily bypasses runtime protection checks for internal undo/redo replay or loading.
    pub fn with_protection_bypass<R>(&mut self, f: impl FnOnce(&mut Self) -> R) -> R {
        struct BypassReset<'a> {
            wb: &'a mut Workbook,
            prev: bool,
        }
        impl Drop for BypassReset<'_> {
            fn drop(&mut self) {
                self.wb.protection_bypass = self.prev;
            }
        }
        let prev = self.protection_bypass;
        self.protection_bypass = true;
        let guard = BypassReset { wb: self, prev };
        f(guard.wb)
    }

    /// Returns `true` if `coord` can be edited under current sheet protection, cell lock state,
    /// and unlocked `ProtectedRange` (`AllowEditRange`) rules.
    pub fn is_cell_editable(&self, sheet: &str, row: u32, col: u16) -> Result<bool, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        let Some(sp) = ws.sheet_protection() else {
            return Ok(true);
        };
        if !sp.sheet {
            return Ok(true);
        }
        let locked = self
            .styles
            .get(ws.effective_style_id(coord))
            .protection
            .locked;
        Ok(!locked || ws.is_coord_in_unlocked_protected_range(coord))
    }

    /// Returns `true` when cell `hidden` protection hides its formula on a protected sheet.
    pub fn is_cell_formula_hidden(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<bool, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        let active = ws.sheet_protection().is_some_and(|sp| sp.sheet);
        if !active {
            return Ok(false);
        }
        Ok(self
            .styles
            .get(ws.effective_style_id(coord))
            .protection
            .hidden)
    }

    pub fn unlock_protected_range(
        &mut self,
        sheet: &str,
        title: &str,
        password: &str,
    ) -> Result<(), GridError> {
        self.sheet_mut(sheet)?
            .unlock_protected_range(title, password)
    }

    pub fn ensure_cell_editable(&self, sheet: &str, coord: CellCoord) -> Result<(), GridError> {
        if self.protection_bypass {
            return Ok(());
        }
        let ws = self.sheet(sheet)?;
        if let Some(sp) = ws.sheet_protection() {
            if sp.sheet {
                let locked = self
                    .styles
                    .get(ws.effective_style_id(coord))
                    .protection
                    .locked;
                if locked && !ws.is_coord_in_unlocked_protected_range(coord) {
                    return Err(GridError::SheetProtected(format!(
                        "cell {} on sheet '{}' is protected",
                        coord.to_a1(),
                        ws.name()
                    )));
                }
            }
        }
        Ok(())
    }

    pub fn ensure_range_editable(
        &self,
        sheet: &str,
        tl: CellCoord,
        br: CellCoord,
    ) -> Result<(), GridError> {
        if self.protection_bypass {
            return Ok(());
        }
        let ws = self.sheet(sheet)?;
        let Some(sp) = ws.sheet_protection() else {
            return Ok(());
        };
        if !sp.sheet {
            return Ok(());
        }
        let r0 = tl.row.min(br.row);
        let r1 = tl.row.max(br.row);
        let c0 = tl.col.min(br.col);
        let c1 = tl.col.max(br.col);
        let area = (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64;
        if area <= 4096 {
            for r in r0..=r1 {
                for c in c0..=c1 {
                    let coord = CellCoord { row: r, col: c };
                    let locked = self
                        .styles
                        .get(ws.effective_style_id(coord))
                        .protection
                        .locked;
                    if locked && !ws.is_coord_in_unlocked_protected_range(coord) {
                        return Err(GridError::SheetProtected(format!(
                            "cell {} on sheet '{}' is protected",
                            coord.to_a1(),
                            ws.name()
                        )));
                    }
                }
            }
            return Ok(());
        }
        self.ensure_range_editable_sparse(ws, r0, c0, r1, c1)
    }

    fn ensure_range_editable_sparse(
        &self,
        ws: &Worksheet,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Result<(), GridError> {
        let protected_err = |coord: CellCoord| -> GridError {
            GridError::SheetProtected(format!(
                "cell {} on sheet '{}' is protected",
                coord.to_a1(),
                ws.name()
            ))
        };

        let mut rem = vec![(
            CellCoord { row: r0, col: c0 },
            CellCoord { row: r1, col: c1 },
        )];
        for pr in ws.protected_ranges() {
            if pr.password_verifier.is_none() || ws.is_protected_range_unlocked(&pr.title) {
                for &(u_tl, u_br) in &pr.sqref {
                    rem = super::cf::subtract_rect_from_sqref(&rem, u_tl, u_br);
                    if rem.is_empty() {
                        return Ok(());
                    }
                }
            }
        }

        let mut overrides_by_row: HashMap<u32, HashSet<u16>> = HashMap::new();
        let mut overrides_by_col: HashMap<u16, HashSet<u32>> = HashMap::new();
        let mut cell_blocker: Option<CellCoord> = None;
        let _ = ws.visit_range_records(r0, r1, c0, c1, |coord, rec| {
            if rec.style_id != 0 {
                if self.styles.get(rec.style_id).protection.locked
                    && !ws.is_coord_in_unlocked_protected_range(coord)
                {
                    cell_blocker = Some(coord);
                    return ControlFlow::Break(());
                }
                overrides_by_row
                    .entry(coord.row)
                    .or_default()
                    .insert(coord.col);
                overrides_by_col
                    .entry(coord.col)
                    .or_default()
                    .insert(coord.row);
            }
            ControlFlow::Continue(())
        });
        if let Some(coord) = cell_blocker {
            return Err(protected_err(coord));
        }
        for coord in ws.iter_default_style_overrides(r0, c0, r1, c1) {
            let sid = ws.effective_style_id(coord);
            if self.styles.get(sid).protection.locked
                && !ws.is_coord_in_unlocked_protected_range(coord)
            {
                return Err(protected_err(coord));
            }
            overrides_by_row
                .entry(coord.row)
                .or_default()
                .insert(coord.col);
            overrides_by_col
                .entry(coord.col)
                .or_default()
                .insert(coord.row);
        }

        for (r, row_sid) in ws.row_styles_in_range(r0, r1) {
            if !self.styles.get(row_sid).protection.locked {
                continue;
            }
            let row_ovrs = overrides_by_row.get(&r);
            for &(rt, rb) in &rem {
                if r < rt.row || r > rb.row {
                    continue;
                }
                for c in rt.col..=rb.col {
                    if row_ovrs.is_none_or(|cols| !cols.contains(&c)) {
                        return Err(protected_err(CellCoord { row: r, col: c }));
                    }
                }
            }
        }

        let row_styles = ws.row_styles();
        let mut first_free_row_cache: Vec<Option<Option<u32>>> = vec![None; rem.len()];
        for (c, col_sid) in ws.col_styles_in_range(c0, c1) {
            if !self.styles.get(col_sid).protection.locked {
                continue;
            }
            let col_ovrs = overrides_by_col.get(&c);
            for (idx, &(rt, rb)) in rem.iter().enumerate() {
                if c < rt.col || c > rb.col {
                    continue;
                }
                if let Some(col_rows) = col_ovrs {
                    for r in rt.row..=rb.row {
                        if !row_styles.contains_key(&r) && !col_rows.contains(&r) {
                            return Err(protected_err(CellCoord { row: r, col: c }));
                        }
                    }
                } else {
                    let first_free = match first_free_row_cache[idx] {
                        Some(cached) => cached,
                        None => {
                            let span_rows = (rb.row - rt.row + 1) as usize;
                            let row_styled = row_styles
                                .keys()
                                .filter(|&&r| r >= rt.row && r <= rb.row)
                                .count();
                            let val = if row_styled >= span_rows {
                                None
                            } else {
                                (rt.row..=rb.row).find(|r| !row_styles.contains_key(r))
                            };
                            first_free_row_cache[idx] = Some(val);
                            val
                        }
                    };
                    if let Some(r) = first_free {
                        return Err(protected_err(CellCoord { row: r, col: c }));
                    }
                }
            }
        }

        if !self.styles.get(ws.default_style_id()).protection.locked {
            return Ok(());
        }
        let col_styles = ws.col_styles();
        for &(rt, rb) in &rem {
            let span_cols = (rb.col - rt.col + 1) as usize;
            let col_styled_count = col_styles
                .keys()
                .filter(|&&c| c >= rt.col && c <= rb.col)
                .count();
            if col_styled_count >= span_cols {
                continue;
            }
            let span_rows = (rb.row - rt.row + 1) as usize;
            let row_styled_count = row_styles
                .keys()
                .filter(|&&r| r >= rt.row && r <= rb.row)
                .count();
            if row_styled_count >= span_rows {
                continue;
            }
            let Some(first_free_col) = (rt.col..=rb.col).find(|c| !col_styles.contains_key(c))
            else {
                continue;
            };
            for r in rt.row..=rb.row {
                if row_styles.contains_key(&r) {
                    continue;
                }
                let Some(row_ovrs) = overrides_by_row.get(&r) else {
                    return Err(protected_err(CellCoord {
                        row: r,
                        col: first_free_col,
                    }));
                };
                for c in rt.col..=rb.col {
                    if !col_styles.contains_key(&c) && !row_ovrs.contains(&c) {
                        return Err(protected_err(CellCoord { row: r, col: c }));
                    }
                }
            }
        }
        Ok(())
    }

    /// Verifies that selecting every cell in `tl..=br` is allowed under active sheet protection
    /// (`allow_select_locked_cells` and `allow_select_unlocked_cells`).
    pub fn ensure_range_selectable(
        &self,
        sheet: &str,
        tl: CellCoord,
        br: CellCoord,
    ) -> Result<(), GridError> {
        let ws = self.sheet(sheet)?;
        let Some(sp) = ws.sheet_protection() else {
            return Ok(());
        };
        if !sp.sheet {
            return Ok(());
        }
        let allow_locked = sp.allow_select_locked_cells;
        let allow_unlocked = sp.allow_select_unlocked_cells;
        if !allow_locked && !allow_unlocked {
            return Err(GridError::SheetProtected(format!(
                "cell selection is disabled on protected sheet '{}'",
                ws.name()
            )));
        }
        if allow_locked && allow_unlocked {
            return Ok(());
        }
        if !allow_locked {
            return self.ensure_range_editable(sheet, tl, br);
        }

        // allow_locked == true && allow_unlocked == false: reject if ANY cell in range is unlocked.
        let r0 = tl.row.min(br.row);
        let r1 = tl.row.max(br.row);
        let c0 = tl.col.min(br.col);
        let c1 = tl.col.max(br.col);
        let sel = (
            CellCoord { row: r0, col: c0 },
            CellCoord { row: r1, col: c1 },
        );
        for pr in ws.protected_ranges() {
            if pr.password_verifier.is_none() || ws.is_protected_range_unlocked(&pr.title) {
                for &(u_tl, u_br) in &pr.sqref {
                    if super::ranges_overlap(sel, (u_tl, u_br)) {
                        let hit_r = r0.max(u_tl.row.min(u_br.row));
                        let hit_c = c0.max(u_tl.col.min(u_br.col));
                        return Err(GridError::SheetProtected(format!(
                            "selection of unlocked cell {} is disabled on protected sheet '{}'",
                            CellCoord {
                                row: hit_r,
                                col: hit_c
                            }
                            .to_a1(),
                            ws.name()
                        )));
                    }
                }
            }
        }

        let area = (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64;
        if area <= 4096 {
            for r in r0..=r1 {
                for c in c0..=c1 {
                    let coord = CellCoord { row: r, col: c };
                    if !self
                        .styles
                        .get(ws.effective_style_id(coord))
                        .protection
                        .locked
                    {
                        return Err(GridError::SheetProtected(format!(
                            "selection of unlocked cell {} is disabled on protected sheet '{}'",
                            coord.to_a1(),
                            ws.name()
                        )));
                    }
                }
            }
            return Ok(());
        }
        self.ensure_range_all_locked_sparse(ws, r0, c0, r1, c1)
    }

    fn ensure_range_all_locked_sparse(
        &self,
        ws: &Worksheet,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Result<(), GridError> {
        let unlocked_err = |coord: CellCoord| -> GridError {
            GridError::SheetProtected(format!(
                "selection of unlocked cell {} is disabled on protected sheet '{}'",
                coord.to_a1(),
                ws.name()
            ))
        };

        let mut locked_ovrs_by_row: HashMap<u32, HashSet<u16>> = HashMap::new();
        let mut locked_ovrs_by_col: HashMap<u16, HashSet<u32>> = HashMap::new();
        let mut cell_blocker: Option<CellCoord> = None;
        let _ = ws.visit_range_records(r0, r1, c0, c1, |coord, rec| {
            if rec.style_id != 0 {
                if !self.styles.get(rec.style_id).protection.locked {
                    cell_blocker = Some(coord);
                    return ControlFlow::Break(());
                }
                locked_ovrs_by_row
                    .entry(coord.row)
                    .or_default()
                    .insert(coord.col);
                locked_ovrs_by_col
                    .entry(coord.col)
                    .or_default()
                    .insert(coord.row);
            }
            ControlFlow::Continue(())
        });
        if let Some(coord) = cell_blocker {
            return Err(unlocked_err(coord));
        }
        for coord in ws.iter_default_style_overrides(r0, c0, r1, c1) {
            let sid = ws.effective_style_id(coord);
            if !self.styles.get(sid).protection.locked {
                return Err(unlocked_err(coord));
            }
            locked_ovrs_by_row
                .entry(coord.row)
                .or_default()
                .insert(coord.col);
            locked_ovrs_by_col
                .entry(coord.col)
                .or_default()
                .insert(coord.row);
        }

        for (r, row_sid) in ws.row_styles_in_range(r0, r1) {
            if self.styles.get(row_sid).protection.locked {
                continue;
            }
            let row_ovrs = locked_ovrs_by_row.get(&r);
            for c in c0..=c1 {
                if row_ovrs.is_none_or(|cols| !cols.contains(&c)) {
                    return Err(unlocked_err(CellCoord { row: r, col: c }));
                }
            }
        }

        let row_styles = ws.row_styles();
        let span_rows = (r1 - r0 + 1) as usize;
        let row_styled_count = row_styles.keys().filter(|&&r| r >= r0 && r <= r1).count();
        let mut first_free_row_cache: Option<Option<u32>> = None;
        for (c, col_sid) in ws.col_styles_in_range(c0, c1) {
            if self.styles.get(col_sid).protection.locked {
                continue;
            }
            if let Some(col_rows) = locked_ovrs_by_col.get(&c) {
                for r in r0..=r1 {
                    if !row_styles.contains_key(&r) && !col_rows.contains(&r) {
                        return Err(unlocked_err(CellCoord { row: r, col: c }));
                    }
                }
            } else {
                let first_free = match first_free_row_cache {
                    Some(cached) => cached,
                    None => {
                        let val = if row_styled_count >= span_rows {
                            None
                        } else {
                            (r0..=r1).find(|r| !row_styles.contains_key(r))
                        };
                        first_free_row_cache = Some(val);
                        val
                    }
                };
                if let Some(r) = first_free {
                    return Err(unlocked_err(CellCoord { row: r, col: c }));
                }
            }
        }

        if self.styles.get(ws.default_style_id()).protection.locked {
            return Ok(());
        }
        let col_styles = ws.col_styles();
        let span_cols = (c1 - c0 + 1) as usize;
        let col_styled_count = col_styles.keys().filter(|&&c| c >= c0 && c <= c1).count();
        if col_styled_count >= span_cols || row_styled_count >= span_rows {
            return Ok(());
        }
        let Some(first_free_col) = (c0..=c1).find(|c| !col_styles.contains_key(c)) else {
            return Ok(());
        };
        for r in r0..=r1 {
            if row_styles.contains_key(&r) {
                continue;
            }
            let Some(row_ovrs) = locked_ovrs_by_row.get(&r) else {
                return Err(unlocked_err(CellCoord {
                    row: r,
                    col: first_free_col,
                }));
            };
            for c in c0..=c1 {
                if !col_styles.contains_key(&c) && !row_ovrs.contains(&c) {
                    return Err(unlocked_err(CellCoord { row: r, col: c }));
                }
            }
        }
        Ok(())
    }

    pub fn ensure_sheet_permission(
        &self,
        sheet: &str,
        perm: SheetPermission,
    ) -> Result<(), GridError> {
        if self.protection_bypass {
            return Ok(());
        }
        let ws = self.sheet(sheet)?;
        if let Some(sp) = ws.sheet_protection() {
            if !sp.allows(perm) {
                return Err(GridError::SheetProtected(format!(
                    "cannot {} on protected sheet '{}'",
                    perm.label(),
                    ws.name()
                )));
            }
        }
        Ok(())
    }

    pub fn ensure_sheet_contents_unlocked(&self, sheet: &str) -> Result<(), GridError> {
        self.ensure_sheet_permission(sheet, SheetPermission::EditCells)
    }

    pub fn ensure_workbook_structure_unlocked(&self, action: &str) -> Result<(), GridError> {
        if self.protection_bypass {
            return Ok(());
        }
        if let Some(wp) = &self.workbook_protection {
            if wp.lock_structure {
                return Err(GridError::WorkbookProtected(format!(
                    "cannot {action}: workbook structure is protected"
                )));
            }
        }
        Ok(())
    }

    pub fn ensure_workbook_windows_unlocked(&self) -> Result<(), GridError> {
        if self.protection_bypass {
            return Ok(());
        }
        if let Some(wp) = &self.workbook_protection {
            if wp.lock_windows {
                return Err(GridError::WorkbookProtected(
                    "workbook windows are protected".to_string(),
                ));
            }
        }
        Ok(())
    }

    pub fn ensure_workbook_revisions_unlocked(&self, action: &str) -> Result<(), GridError> {
        if self.protection_bypass {
            return Ok(());
        }
        if let Some(wp) = &self.workbook_protection {
            if wp.lock_revision {
                return Err(GridError::WorkbookProtected(format!(
                    "cannot {action}: workbook revision tracking is protected"
                )));
            }
        }
        Ok(())
    }

    pub fn set_sheet_visibility(
        &mut self,
        sheet: &str,
        vis: SheetVisibility,
    ) -> Result<SheetVisibility, GridError> {
        self.ensure_workbook_structure_unlocked("change sheet visibility")?;
        if vis != SheetVisibility::Visible {
            let target_idx = self
                .sheet_index(sheet)
                .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
            let other_visible = self
                .sheets
                .iter()
                .enumerate()
                .any(|(i, s)| i != target_idx && s.visibility() == SheetVisibility::Visible);
            if !other_visible {
                return Err(GridError::InvalidProtection(
                    "a workbook must contain at least one visible worksheet".to_string(),
                ));
            }
        }
        Ok(self.sheet_mut(sheet)?.set_visibility(vis))
    }

    pub fn move_sheet(&mut self, sheet: &str, new_index: usize) -> Result<usize, GridError> {
        self.ensure_workbook_structure_unlocked("move sheet")?;
        let old_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let target = new_index.min(self.sheets.len().saturating_sub(1));
        if old_idx != target {
            let ws = self.sheets.remove(old_idx);
            self.sheets.insert(target, ws);
        }
        Ok(old_idx)
    }

    pub(crate) fn set_loaded_sheets(&mut self, sheets: Vec<Worksheet>) {
        self.sheets = sheets;
    }

    pub(crate) fn sync_formula_deps_only(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        formula_str: &str,
    ) {
        let mut state = std::mem::take(&mut self.formula_state);
        state.sync_cell_deps_with_wb(sheet, coord, formula_str, Some(self));
        self.formula_state = state;
    }

    pub fn styles(&self) -> &StyleTable {
        &self.styles
    }

    pub fn styles_mut(&mut self) -> &mut StyleTable {
        &mut self.styles
    }

    pub fn dxfs(&self) -> &DxfTable {
        &self.dxfs
    }

    pub fn dxfs_mut(&mut self) -> &mut DxfTable {
        &mut self.dxfs
    }

    pub fn intern_dxf(&mut self, style: DxfStyle) -> u32 {
        self.dxfs.intern(style)
    }

    pub fn get_dxf(&self, id: u32) -> Option<&DxfStyle> {
        self.dxfs.get(id)
    }

    pub fn media_assets(&self) -> &[MediaAsset] {
        &self.media
    }

    pub fn get_media(&self, id: u32) -> Option<&MediaAsset> {
        self.media.iter().find(|m| m.id == id)
    }

    /// Interns image bytes into `Workbook::media`, deduplicating identical binary payloads.
    pub fn intern_media(
        &mut self,
        bytes: Vec<u8>,
        content_type: Option<&str>,
        extension: Option<&str>,
    ) -> Result<u32, GridError> {
        let (detected_ext, detected_ct) = detect_media_format(&bytes, extension, content_type)?;
        if let Some(existing) = self.media.iter().find(|m| m.bytes == bytes) {
            return Ok(existing.id);
        }
        let next_id = self.media.iter().map(|m| m.id).max().unwrap_or(0) + 1;
        self.media.push(MediaAsset {
            id: next_id,
            content_type: detected_ct,
            extension: detected_ext,
            bytes,
        });
        Ok(next_id)
    }

    pub fn next_drawing_id(&self) -> u32 {
        self.sheets
            .iter()
            .flat_map(|s| s.drawings())
            .map(|d| d.id)
            .max()
            .unwrap_or(0)
            + 1
    }

    pub fn next_default_drawing_name(
        &self,
        sheet: &str,
        prefix: &str,
    ) -> Result<String, GridError> {
        let ws = self.sheet(sheet)?;
        let mut n = ws.drawings().len() + 1;
        loop {
            let cand = format!("{prefix} {n}");
            if !ws
                .drawings()
                .iter()
                .any(|d| d.name.eq_ignore_ascii_case(&cand))
            {
                return Ok(cand);
            }
            n += 1;
        }
    }

    pub fn drawing_by_id(&self, sheet: &str, id: u32) -> Result<&DrawingObject, GridError> {
        let ws = self.sheet(sheet)?;
        ws.drawing_by_id(id).ok_or(GridError::DrawingNotFound(id))
    }

    pub fn charts(&self) -> &[ChartSpec] {
        &self.charts
    }

    pub fn charts_for_sheet(&self, sheet: &str) -> Result<Vec<&ChartSpec>, GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        Ok(self
            .charts
            .iter()
            .filter(|c| c.sheet.eq_ignore_ascii_case(&canonical))
            .collect())
    }

    pub fn get_chart(&self, id: u32) -> Option<&ChartSpec> {
        self.charts.iter().find(|c| c.id == id)
    }

    pub fn get_chart_mut(&mut self, id: u32) -> Option<&mut ChartSpec> {
        self.charts.iter_mut().find(|c| c.id == id)
    }

    pub fn next_chart_id(&self) -> u32 {
        let max_chart = self.charts.iter().map(|c| c.id).max().unwrap_or(0);
        let max_ref = self
            .sheets
            .iter()
            .flat_map(|s| s.drawings())
            .filter_map(|d| match d.kind {
                DrawingKind::ChartRef { chart_id } => Some(chart_id),
                _ => None,
            })
            .max()
            .unwrap_or(0);
        max_chart.max(max_ref) + 1
    }

    pub(crate) fn insert_chart_direct(&mut self, chart: ChartSpec) -> Result<(), GridError> {
        chart.validate()?;
        if let Some(existing) = self.charts.iter_mut().find(|c| c.id == chart.id) {
            *existing = chart;
        } else {
            self.charts.push(chart);
        }
        Ok(())
    }

    pub(crate) fn remove_chart_direct(&mut self, id: u32) -> Result<ChartSpec, GridError> {
        let pos = self
            .charts
            .iter()
            .position(|c| c.id == id)
            .ok_or(GridError::ChartNotFound(id))?;
        Ok(self.charts.remove(pos))
    }

    pub(crate) fn restore_chart_direct(&mut self, chart: ChartSpec) {
        if let Some(existing) = self.charts.iter_mut().find(|c| c.id == chart.id) {
            *existing = chart;
        } else {
            self.charts.push(chart);
        }
    }

    pub(crate) fn set_loaded_charts(&mut self, charts: Vec<ChartSpec>) {
        self.charts = charts;
    }

    pub fn evaluate_chart_snapshot(&self, chart_id: u32) -> Result<ChartSnapshot, GridError> {
        evaluate_chart_snapshot(self, chart_id)
    }

    pub fn pivot_caches(&self) -> &[PivotCache] {
        &self.pivot_caches
    }

    pub fn get_pivot_cache(&self, id: u32) -> Option<&PivotCache> {
        self.pivot_caches.iter().find(|c| c.id == id)
    }

    pub fn pivot_tables(&self) -> &[PivotTable] {
        &self.pivot_tables
    }

    pub fn pivot_tables_on_sheet(&self, sheet: &str) -> Vec<&PivotTable> {
        self.pivot_tables
            .iter()
            .filter(|p| p.sheet.eq_ignore_ascii_case(sheet))
            .collect()
    }

    pub fn get_pivot_table(&self, id: u32) -> Option<&PivotTable> {
        self.pivot_tables.iter().find(|p| p.id == id)
    }

    pub(crate) fn get_pivot_table_mut(&mut self, id: u32) -> Option<&mut PivotTable> {
        self.pivot_tables.iter_mut().find(|p| p.id == id)
    }

    pub fn pivot_slicers(&self) -> &[PivotSlicer] {
        &self.pivot_slicers
    }

    pub fn pivot_slicers_on_sheet(&self, sheet: &str) -> Vec<&PivotSlicer> {
        self.pivot_slicers
            .iter()
            .filter(|s| s.sheet.eq_ignore_ascii_case(sheet))
            .collect()
    }

    pub fn get_pivot_slicer(&self, id: u32) -> Option<&PivotSlicer> {
        self.pivot_slicers.iter().find(|s| s.id == id)
    }

    pub(crate) fn next_pivot_cache_id(&self) -> u32 {
        self.pivot_caches
            .iter()
            .map(|c| c.id)
            .max()
            .unwrap_or(0)
            .saturating_add(1)
    }

    pub(crate) fn next_pivot_table_id(&self) -> u32 {
        self.pivot_tables
            .iter()
            .map(|p| p.id)
            .max()
            .unwrap_or(0)
            .saturating_add(1)
    }

    pub(crate) fn next_pivot_slicer_id(&self) -> u32 {
        self.pivot_slicers
            .iter()
            .map(|s| s.id)
            .max()
            .unwrap_or(0)
            .saturating_add(1)
    }

    pub(crate) fn next_default_pivot_name(&self) -> String {
        let mut idx = 1usize;
        loop {
            let candidate = format!("PivotTable{idx}");
            if !self
                .pivot_tables
                .iter()
                .any(|p| p.name.eq_ignore_ascii_case(&candidate))
            {
                return candidate;
            }
            idx += 1;
        }
    }

    pub(crate) fn next_default_slicer_name(&self) -> String {
        let mut idx = 1usize;
        loop {
            let candidate = format!("Slicer_{idx}");
            if !self
                .pivot_slicers
                .iter()
                .any(|s| s.name.eq_ignore_ascii_case(&candidate))
            {
                return candidate;
            }
            idx += 1;
        }
    }

    pub(crate) fn insert_pivot_cache_direct(&mut self, cache: PivotCache) {
        self.restore_pivot_cache_direct(cache);
    }

    pub(crate) fn restore_pivot_cache_direct(&mut self, cache: PivotCache) {
        if let Some(existing) = self.pivot_caches.iter_mut().find(|c| c.id == cache.id) {
            *existing = cache;
        } else {
            self.pivot_caches.push(cache);
        }
    }

    pub(crate) fn remove_pivot_cache_direct(&mut self, id: u32) -> Result<PivotCache, GridError> {
        let pos = self
            .pivot_caches
            .iter()
            .position(|c| c.id == id)
            .ok_or(GridError::PivotCacheNotFound(id))?;
        Ok(self.pivot_caches.remove(pos))
    }

    pub(crate) fn insert_pivot_table_direct(&mut self, table: PivotTable) {
        self.restore_pivot_table_direct(table);
    }

    pub(crate) fn restore_pivot_table_direct(&mut self, table: PivotTable) {
        if let Some(existing) = self.pivot_tables.iter_mut().find(|p| p.id == table.id) {
            *existing = table;
        } else {
            self.pivot_tables.push(table);
        }
    }

    pub(crate) fn remove_pivot_table_direct(&mut self, id: u32) -> Result<PivotTable, GridError> {
        let pos = self
            .pivot_tables
            .iter()
            .position(|p| p.id == id)
            .ok_or(GridError::PivotTableNotFound(id))?;
        Ok(self.pivot_tables.remove(pos))
    }

    pub(crate) fn insert_pivot_slicer_direct(&mut self, slicer: PivotSlicer) {
        self.restore_pivot_slicer_direct(slicer);
    }

    pub(crate) fn restore_pivot_slicer_direct(&mut self, slicer: PivotSlicer) {
        if let Some(existing) = self.pivot_slicers.iter_mut().find(|s| s.id == slicer.id) {
            *existing = slicer;
        } else {
            self.pivot_slicers.push(slicer);
        }
    }

    pub(crate) fn remove_pivot_slicer_direct(&mut self, id: u32) -> Result<PivotSlicer, GridError> {
        let pos = self
            .pivot_slicers
            .iter()
            .position(|s| s.id == id)
            .ok_or(GridError::PivotSlicerNotFound(id))?;
        Ok(self.pivot_slicers.remove(pos))
    }

    pub(crate) fn set_loaded_pivots(
        &mut self,
        caches: Vec<PivotCache>,
        tables: Vec<PivotTable>,
        slicers: Vec<PivotSlicer>,
        timelines: Vec<PivotTimeline>,
    ) {
        self.pivot_caches = caches;
        self.pivot_tables = tables;
        self.pivot_slicers = slicers;
        self.pivot_timelines = timelines;
    }

    pub fn relink_pivot_charts(&mut self) {
        let pivot_refs: Vec<(u32, String)> = self
            .pivot_tables
            .iter()
            .map(|p| (p.id, p.name.clone()))
            .collect();
        for ch in &mut self.charts {
            if let Some(ref mut ps) = ch.pivot_source {
                let raw = ps.pivot_name.trim();
                let bare = raw.rsplit('!').next().unwrap_or(raw).trim();
                if !bare.is_empty() {
                    if let Some((pid, pname)) = pivot_refs
                        .iter()
                        .find(|(_, n)| n.eq_ignore_ascii_case(bare))
                    {
                        ps.pivot_table_id = *pid;
                        ps.pivot_name = pname.clone();
                        continue;
                    }
                }
                if ps.pivot_table_id != 0 {
                    if let Some((pid, pname)) =
                        pivot_refs.iter().find(|(id, _)| *id == ps.pivot_table_id)
                    {
                        ps.pivot_table_id = *pid;
                        ps.pivot_name = pname.clone();
                    }
                }
            }
        }
    }

    pub fn pivot_timelines(&self) -> &[PivotTimeline] {
        &self.pivot_timelines
    }

    pub fn pivot_timelines_on_sheet(&self, sheet: &str) -> Vec<&PivotTimeline> {
        self.pivot_timelines
            .iter()
            .filter(|t| t.sheet.eq_ignore_ascii_case(sheet))
            .collect()
    }

    pub fn get_pivot_timeline(&self, id: u32) -> Option<&PivotTimeline> {
        self.pivot_timelines.iter().find(|t| t.id == id)
    }

    pub(crate) fn next_pivot_timeline_id(&self) -> u32 {
        self.pivot_timelines
            .iter()
            .map(|t| t.id)
            .max()
            .unwrap_or(0)
            .saturating_add(1)
    }

    pub(crate) fn next_default_timeline_name(&self) -> String {
        let mut idx = 1usize;
        loop {
            let candidate = format!("NativeTimeline_{idx}");
            if !self
                .pivot_timelines
                .iter()
                .any(|t| t.name.eq_ignore_ascii_case(&candidate))
            {
                return candidate;
            }
            idx += 1;
        }
    }

    pub(crate) fn insert_pivot_timeline_direct(&mut self, timeline: PivotTimeline) {
        self.restore_pivot_timeline_direct(timeline);
    }

    pub(crate) fn restore_pivot_timeline_direct(&mut self, timeline: PivotTimeline) {
        if let Some(existing) = self
            .pivot_timelines
            .iter_mut()
            .find(|t| t.id == timeline.id)
        {
            *existing = timeline;
        } else {
            self.pivot_timelines.push(timeline);
        }
    }

    pub(crate) fn remove_pivot_timeline_direct(
        &mut self,
        id: u32,
    ) -> Result<PivotTimeline, GridError> {
        let pos = self
            .pivot_timelines
            .iter()
            .position(|t| t.id == id)
            .ok_or(GridError::PivotTimelineNotFound(id))?;
        Ok(self.pivot_timelines.remove(pos))
    }

    pub fn mark_pivots_dirty(&mut self) {
        self.formula_state.mark_pivots_dirty();
    }

    pub fn evaluate_cf_viewport(
        &self,
        sheet: &str,
        vr0: u32,
        vc0: u16,
        vr1: u32,
        vc1: u16,
    ) -> Result<std::collections::BTreeMap<(u32, u16), CfCellVisual>, GridError> {
        evaluate_cf_viewport(self, sheet, vr0, vc0, vr1, vc1)
    }

    pub fn evaluate_sparkline_viewport(
        &self,
        sheet: &str,
        vr0: u32,
        vc0: u16,
        vr1: u32,
        vc1: u16,
    ) -> Result<std::collections::BTreeMap<(u32, u16), SparklineCellVisual>, GridError> {
        evaluate_sparkline_viewport(self, sheet, vr0, vc0, vr1, vc1)
    }

    pub fn options(&self) -> &WorkbookOptions {
        &self.options
    }

    pub fn options_mut(&mut self) -> &mut WorkbookOptions {
        &mut self.options
    }

    pub fn calc_mode(&self) -> CalcMode {
        self.options.calc_mode
    }

    pub fn set_calc_mode(&mut self, mode: CalcMode) {
        self.options.calc_mode = mode;
        self.eval_if_auto();
    }

    pub fn date_1904(&self) -> bool {
        self.options.date_1904
    }

    pub fn set_date_1904(&mut self, enabled: bool) {
        if self.options.date_1904 != enabled {
            self.options.date_1904 = enabled;
            self.formula_state.mark_all_dirty();
            self.eval_if_auto();
        }
    }

    pub fn r1c1_mode(&self) -> bool {
        self.options.r1c1_mode
    }

    pub fn set_r1c1_mode(&mut self, enabled: bool) {
        self.options.r1c1_mode = enabled;
    }

    pub fn filter_privacy(&self) -> bool {
        self.options.filter_privacy
    }

    pub fn set_filter_privacy(&mut self, enabled: bool) {
        self.options.filter_privacy = enabled;
    }

    pub fn hide_pivot_field_list(&self) -> bool {
        self.options.hide_pivot_field_list
    }

    pub fn set_hide_pivot_field_list(&mut self, hidden: bool) {
        self.options.hide_pivot_field_list = hidden;
    }

    pub fn tab_ratio(&self) -> Option<u16> {
        self.options.tab_ratio
    }

    pub fn set_tab_ratio(&mut self, permille: Option<u16>) {
        self.options.tab_ratio = permille.map(|v| v.min(1000));
    }

    pub fn show_horizontal_scroll(&self) -> bool {
        self.options.show_horizontal_scroll
    }

    pub fn set_show_horizontal_scroll(&mut self, show: bool) {
        self.options.show_horizontal_scroll = show;
    }

    pub fn show_vertical_scroll(&self) -> bool {
        self.options.show_vertical_scroll
    }

    pub fn set_show_vertical_scroll(&mut self, show: bool) {
        self.options.show_vertical_scroll = show;
    }

    pub fn show_sheet_tabs(&self) -> bool {
        self.options.show_sheet_tabs
    }

    pub fn set_show_sheet_tabs(&mut self, show: bool) {
        self.options.show_sheet_tabs = show;
    }

    pub fn show_objects(&self) -> ShowObjectsMode {
        self.options.show_objects
    }

    pub fn set_show_objects(&mut self, mode: ShowObjectsMode) {
        self.options.show_objects = mode;
    }

    pub fn backup_file(&self) -> bool {
        self.options.backup_file
    }

    pub fn set_backup_file(&mut self, enabled: bool) {
        self.options.backup_file = enabled;
    }

    pub fn auto_compress_pictures(&self) -> bool {
        self.options.auto_compress_pictures
    }

    pub fn set_auto_compress_pictures(&mut self, enabled: bool) {
        self.options.auto_compress_pictures = enabled;
    }

    pub fn full_precision(&self) -> bool {
        self.options.full_precision
    }

    pub fn set_full_precision(&mut self, enabled: bool) {
        self.options.full_precision = enabled;
    }

    pub fn force_full_calc(&self) -> bool {
        self.options.force_full_calc
    }

    pub fn set_force_full_calc(&mut self, enabled: bool) {
        self.options.force_full_calc = enabled;
    }

    pub fn concurrent_calc(&self) -> bool {
        self.options.concurrent_calc
    }

    pub fn set_concurrent_calc(&mut self, enabled: bool) {
        self.options.concurrent_calc = enabled;
    }

    pub fn save_external_link_values(&self) -> bool {
        self.options.save_external_link_values
    }

    pub fn set_save_external_link_values(&mut self, enabled: bool) {
        self.options.save_external_link_values = enabled;
    }

    pub fn check_compatibility(&self) -> bool {
        self.options.check_compatibility
    }

    pub fn set_check_compatibility(&mut self, enabled: bool) {
        self.options.check_compatibility = enabled;
    }

    pub fn refresh_all_connections(&self) -> bool {
        self.options.refresh_all_connections
    }

    pub fn set_refresh_all_connections(&mut self, enabled: bool) {
        self.options.refresh_all_connections = enabled;
    }

    pub fn update_links(&self) -> UpdateLinksMode {
        self.options.update_links
    }

    pub fn set_update_links(&mut self, mode: UpdateLinksMode) {
        self.options.update_links = mode;
    }

    pub fn allow_refresh_query(&self) -> bool {
        self.options.allow_refresh_query
    }

    pub fn set_allow_refresh_query(&mut self, allow: bool) {
        self.options.allow_refresh_query = allow;
    }

    pub fn auto_filter_date_grouping(&self) -> bool {
        self.options.auto_filter_date_grouping
    }

    pub fn set_auto_filter_date_grouping(&mut self, enabled: bool) {
        self.options.auto_filter_date_grouping = enabled;
    }

    pub fn calc_on_save(&self) -> bool {
        self.options.calc_on_save
    }

    pub fn set_calc_on_save(&mut self, enabled: bool) {
        self.options.calc_on_save = enabled;
    }

    pub fn auto_recover(&self) -> bool {
        self.options.auto_recover
    }

    pub fn set_auto_recover(&mut self, enabled: bool) {
        self.options.auto_recover = enabled;
    }

    pub fn show_border_unselected_tables(&self) -> bool {
        self.options.show_border_unselected_tables
    }

    pub fn set_show_border_unselected_tables(&mut self, show: bool) {
        self.options.show_border_unselected_tables = show;
    }

    pub fn show_ink_annotation(&self) -> bool {
        self.options.show_ink_annotation
    }

    pub fn set_show_ink_annotation(&mut self, show: bool) {
        self.options.show_ink_annotation = show;
    }

    pub fn window_visibility(&self) -> WorkbookWindowVisibility {
        self.options.window_visibility
    }

    pub fn set_window_visibility(&mut self, visibility: WorkbookWindowVisibility) {
        self.options.window_visibility = visibility;
    }

    pub fn first_sheet(&self) -> u32 {
        self.options.first_sheet
    }

    pub fn set_first_sheet(&mut self, idx: u32) {
        self.options.first_sheet = idx;
    }

    pub fn show_pivot_chart_filter(&self) -> bool {
        self.options.show_pivot_chart_filter
    }

    pub fn set_show_pivot_chart_filter(&mut self, show: bool) {
        self.options.show_pivot_chart_filter = show;
    }

    pub fn publish_items(&self) -> bool {
        self.options.publish_items
    }

    pub fn set_publish_items(&mut self, enabled: bool) {
        self.options.publish_items = enabled;
    }

    pub fn window_minimized(&self) -> bool {
        self.options.window_minimized
    }

    pub fn set_window_minimized(&mut self, minimized: bool) {
        self.options.window_minimized = minimized;
    }

    pub fn window_geometry(&self) -> (Option<i32>, Option<i32>, Option<u32>, Option<u32>) {
        (
            self.options.window_x,
            self.options.window_y,
            self.options.window_width,
            self.options.window_height,
        )
    }

    pub fn set_window_geometry(
        &mut self,
        x: Option<i32>,
        y: Option<i32>,
        width: Option<u32>,
        height: Option<u32>,
    ) {
        self.options.window_x = x;
        self.options.window_y = y;
        self.options.window_width = width;
        self.options.window_height = height;
    }

    pub fn concurrent_manual_count(&self) -> Option<u32> {
        self.options.concurrent_manual_count
    }

    pub fn set_concurrent_manual_count(&mut self, count: Option<u32>) {
        self.options.concurrent_manual_count = count.filter(|&c| c > 0);
    }

    pub fn repair_load(&self) -> bool {
        self.options.repair_load
    }

    pub fn set_repair_load(&mut self, enabled: bool) {
        self.options.repair_load = enabled;
    }

    pub fn crash_save(&self) -> bool {
        self.options.crash_save
    }

    pub fn set_crash_save(&mut self, enabled: bool) {
        self.options.crash_save = enabled;
    }

    pub fn data_extract_load(&self) -> bool {
        self.options.data_extract_load
    }

    pub fn set_data_extract_load(&mut self, enabled: bool) {
        self.options.data_extract_load = enabled;
    }

    pub fn date_compatibility(&self) -> Option<bool> {
        self.options.date_compatibility
    }

    pub fn set_date_compatibility(&mut self, enabled: Option<bool>) {
        self.options.date_compatibility = enabled;
    }

    pub fn prompted_solutions(&self) -> bool {
        self.options.prompted_solutions
    }

    pub fn set_prompted_solutions(&mut self, enabled: bool) {
        self.options.prompted_solutions = enabled;
    }

    pub fn builtin_function_group_count(&self) -> Option<u32> {
        self.options.builtin_function_group_count
    }

    pub fn set_builtin_function_group_count(&mut self, count: Option<u32>) {
        self.options.builtin_function_group_count = count.filter(|&c| c > 0);
    }

    pub fn web_pub_css(&self) -> Option<bool> {
        self.options.web_pub_css
    }

    pub fn set_web_pub_css(&mut self, enabled: Option<bool>) {
        self.options.web_pub_css = enabled;
    }

    pub fn web_pub_thicket(&self) -> Option<bool> {
        self.options.web_pub_thicket
    }

    pub fn set_web_pub_thicket(&mut self, enabled: Option<bool>) {
        self.options.web_pub_thicket = enabled;
    }

    pub fn web_pub_long_file_names(&self) -> Option<bool> {
        self.options.web_pub_long_file_names
    }

    pub fn set_web_pub_long_file_names(&mut self, enabled: Option<bool>) {
        self.options.web_pub_long_file_names = enabled;
    }

    pub fn web_pub_vml(&self) -> Option<bool> {
        self.options.web_pub_vml
    }

    pub fn set_web_pub_vml(&mut self, enabled: Option<bool>) {
        self.options.web_pub_vml = enabled;
    }

    pub fn web_pub_allow_png(&self) -> Option<bool> {
        self.options.web_pub_allow_png
    }

    pub fn set_web_pub_allow_png(&mut self, enabled: Option<bool>) {
        self.options.web_pub_allow_png = enabled;
    }

    pub fn web_pub_target_screen_size(&self) -> Option<&'static str> {
        self.options
            .web_pub_target_screen_size
            .map(TargetScreenSize::as_ooxml_str)
    }

    pub fn set_web_pub_target_screen_size(&mut self, size: Option<String>) {
        self.options.web_pub_target_screen_size =
            size.as_deref().and_then(TargetScreenSize::parse_ooxml);
    }

    pub fn web_pub_dpi(&self) -> Option<u32> {
        self.options.web_pub_dpi
    }

    pub fn set_web_pub_dpi(&mut self, dpi: Option<u32>) {
        self.options.web_pub_dpi = dpi.map(|d| d.clamp(72, 600));
    }

    pub fn web_pub_code_page(&self) -> Option<u32> {
        self.options.web_pub_code_page
    }

    pub fn set_web_pub_code_page(&mut self, code_page: Option<u32>) {
        self.options.web_pub_code_page = code_page.filter(|&c| c > 0);
    }

    pub fn default_theme_version(&self) -> Option<u32> {
        self.options.default_theme_version
    }

    pub fn set_default_theme_version(&mut self, version: Option<u32>) {
        self.options.default_theme_version = version.filter(|&v| v > 0);
    }

    pub fn ole_size_ref(&self) -> Option<&str> {
        self.ole_size_ref.as_deref()
    }

    pub fn set_ole_size_ref(&mut self, ref_str: Option<String>) {
        self.ole_size_ref = ref_str.and_then(|s| {
            let t = s.trim().to_string();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn default_table_style(&self) -> Option<&str> {
        self.default_table_style.as_deref()
    }

    pub fn set_default_table_style(&mut self, style: Option<String>) {
        self.default_table_style = style.and_then(|s| {
            let t = s.trim().to_string();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn default_pivot_style(&self) -> Option<&str> {
        self.default_pivot_style.as_deref()
    }

    pub fn set_default_pivot_style(&mut self, style: Option<String>) {
        self.default_pivot_style = style.and_then(|s| {
            let t = s.trim().to_string();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn indexed_palette_overrides(&self) -> &BTreeMap<u8, u32> {
        &self.indexed_palette_overrides
    }

    pub fn set_indexed_palette_overrides(&mut self, overrides: BTreeMap<u8, u32>) {
        self.indexed_palette_overrides = overrides
            .into_iter()
            .filter(|&(idx, _)| idx < 64)
            .map(|(idx, rgb)| (idx, rgb & 0x00FF_FFFF))
            .collect();
    }

    pub fn set_indexed_palette_color(&mut self, index: u8, rgb: u32) {
        if index < 64 {
            self.indexed_palette_overrides
                .insert(index, rgb & 0x00FF_FFFF);
        }
    }

    pub fn mru_colors(&self) -> &[u32] {
        &self.mru_colors
    }

    pub fn set_mru_colors(&mut self, colors: Vec<u32>) {
        self.mru_colors = colors
            .into_iter()
            .map(|c| c & 0x00FF_FFFF)
            .take(10)
            .collect();
    }

    pub fn smart_tag_types(&self) -> &[SmartTagTypeSpec] {
        &self.smart_tag_types
    }

    pub fn set_smart_tag_types(&mut self, types: Vec<SmartTagTypeSpec>) {
        self.smart_tag_types = types
            .into_iter()
            .filter(|t| !t.namespace_uri.trim().is_empty() && !t.name.trim().is_empty())
            .collect();
    }

    pub fn named_cell_styles(&self) -> &[NamedCellStyleSpec] {
        &self.named_cell_styles
    }

    pub fn set_named_cell_styles(&mut self, styles: Vec<NamedCellStyleSpec>) {
        let mut clean: Vec<NamedCellStyleSpec> = Vec::new();
        for mut st in styles {
            st.name = st.name.trim().to_string();
            if st.name.is_empty() || st.name.eq_ignore_ascii_case("Normal") {
                continue;
            }
            st.style.named_style = None;
            st.style.canonicalize();
            if let Some(slot) = clean
                .iter_mut()
                .find(|s| s.name.eq_ignore_ascii_case(&st.name))
            {
                *slot = st;
            } else {
                clean.push(st);
            }
        }
        self.named_cell_styles = clean;
    }

    pub fn upsert_named_cell_style(&mut self, mut spec: NamedCellStyleSpec) {
        spec.name = spec.name.trim().to_string();
        if spec.name.is_empty() || spec.name.eq_ignore_ascii_case("Normal") {
            return;
        }
        spec.style.named_style = None;
        spec.style.canonicalize();
        if let Some(slot) = self
            .named_cell_styles
            .iter_mut()
            .find(|s| s.name.eq_ignore_ascii_case(&spec.name))
        {
            *slot = spec;
        } else {
            self.named_cell_styles.push(spec);
        }
    }

    pub fn web_publish_objects(&self) -> &[WebPublishObjectSpec] {
        &self.web_publish_objects
    }

    pub fn set_web_publish_objects(&mut self, objs: Vec<WebPublishObjectSpec>) {
        self.web_publish_objects = objs
            .into_iter()
            .filter(|o| !o.div_id.trim().is_empty() && !o.destination_file.trim().is_empty())
            .collect();
    }

    pub fn has_any_dynamic_array_spills(&self) -> bool {
        self.sheets.iter().any(|ws| !ws.spill_origins().is_empty())
    }

    pub fn calc_chain_entries(&self) -> &[CalcChainEntry] {
        &self.calc_chain_entries
    }

    pub fn set_calc_chain_entries(&mut self, entries: Vec<CalcChainEntry>) {
        self.calc_chain_entries = entries;
    }

    /// Collects deterministic Excel 16 `xl/calcChain.xml` entries for all formula cells across sheets.
    /// Each entry maps to the sheet's OOXML `sheetId`, cell A1 ref, dependency level flag, and array flag.
    pub fn collect_formula_calc_chain(&self, sheet_ids: &[u32]) -> Vec<CalcChainEntry> {
        let mut out = Vec::new();
        for (idx, ws) in self.sheets.iter().enumerate() {
            let sid = sheet_ids.get(idx).copied().unwrap_or((idx + 1) as u32);
            let spill_origins = ws.spill_origins();
            let mut coords: Vec<(CellCoord, bool)> = ws
                .iter_non_empty()
                .filter_map(|(coord, rec)| {
                    rec.formula.as_ref()?;
                    let is_arr = spill_origins.contains_key(&coord);
                    Some((coord, is_arr))
                })
                .collect();
            coords.sort_by_key(|(c, _)| (c.row, c.col));
            for (pos, (coord, is_arr)) in coords.into_iter().enumerate() {
                out.push(CalcChainEntry {
                    sheet_id: sid,
                    cell_ref: coord.to_a1(),
                    new_dep_level: pos == 0,
                    is_array: is_arr,
                });
            }
        }
        out
    }

    pub fn smart_tag_embed(&self) -> bool {
        self.options.smart_tag_embed
    }

    pub fn set_smart_tag_embed(&mut self, embed: bool) {
        self.options.smart_tag_embed = embed;
    }

    pub fn smart_tag_show(&self) -> Option<&'static str> {
        self.options
            .smart_tag_show
            .map(SmartTagShowMode::as_ooxml_str)
    }

    pub fn set_smart_tag_show(&mut self, mode: Option<String>) {
        self.options.smart_tag_show = mode.as_deref().and_then(SmartTagShowMode::parse_ooxml);
    }

    pub fn set_doc_security(&mut self, security: Option<u32>) {
        self.doc_properties.doc_security = security;
        self.doc_properties.dirty = true;
    }

    pub fn set_scale_crop(&mut self, enabled: bool) {
        self.doc_properties.scale_crop = enabled;
        self.doc_properties.dirty = true;
    }

    pub fn set_shared_doc(&mut self, enabled: bool) {
        self.doc_properties.shared_doc = enabled;
        self.doc_properties.dirty = true;
    }

    pub fn set_links_up_to_date(&mut self, enabled: bool) {
        self.doc_properties.links_up_to_date = enabled;
        self.doc_properties.dirty = true;
    }

    pub fn set_hyperlinks_changed(&mut self, enabled: bool) {
        self.doc_properties.hyperlinks_changed = enabled;
        self.doc_properties.dirty = true;
    }

    pub fn iterate(&self) -> bool {
        self.options.iterate
    }

    pub fn set_iterate(&mut self, enabled: bool) {
        if self.options.iterate != enabled {
            self.options.iterate = enabled;
            if enabled {
                let stale_keys: Vec<_> =
                    self.formula_state.circular_cells.iter().cloned().collect();
                for (sheet_low, coord) in stale_keys {
                    if let Some(s_idx) = self.sheet_index(sheet_low.as_ref()) {
                        let is_stale_cycle_ref = matches!(
                            self.get_cell_value_by_index(s_idx, coord.row, coord.col),
                            CellValue::Error(ExcelError::Ref)
                        );
                        if is_stale_cycle_ref {
                            self.set_formula_evaluated_value(s_idx, coord, CellValue::Empty);
                        }
                    }
                }
            }
            self.formula_state.mark_all_dirty();
            self.eval_if_auto();
        }
    }

    pub fn iterate_count(&self) -> u32 {
        self.options.iterate_count
    }

    pub fn set_iterate_count(&mut self, count: u32) -> Result<(), GridError> {
        if !(1..=32_767).contains(&count) {
            return Err(GridError::InvalidCalcMode(format!(
                "iterate_count must be between 1 and 32767, got {count}"
            )));
        }
        if self.options.iterate_count != count {
            self.options.iterate_count = count;
            if self.options.iterate {
                self.formula_state.mark_all_dirty();
                self.eval_if_auto();
            }
        }
        Ok(())
    }

    pub fn iterate_delta(&self) -> f64 {
        self.options.iterate_delta
    }

    pub fn set_iterate_delta(&mut self, delta: f64) -> Result<(), GridError> {
        if !delta.is_finite() || delta < 0.0 {
            return Err(GridError::InvalidCalcMode(format!(
                "iterate_delta must be finite and >= 0, got {delta}"
            )));
        }
        if (self.options.iterate_delta - delta).abs() > 0.0 || self.options.iterate_delta != delta {
            self.options.iterate_delta = if delta == 0.0 { 0.0 } else { delta };
            if self.options.iterate {
                self.formula_state.mark_all_dirty();
                self.eval_if_auto();
            }
        }
        Ok(())
    }

    pub fn set_web_fetch_fn(&self, fetcher: Option<WebFetchFn>) {
        if let Ok(mut guard) = self.web_runtime.fetcher.write() {
            *guard = fetcher;
        }
        self.clear_webservice_cache();
    }

    pub fn webservice_enabled(&self) -> bool {
        self.web_runtime.enabled.load(Ordering::SeqCst)
    }

    pub fn set_webservice_enabled(&mut self, enabled: bool) {
        let prev = self.web_runtime.enabled.swap(enabled, Ordering::SeqCst);
        if prev != enabled {
            self.clear_webservice_cache();
            if let Ok(mut blocked) = self.web_runtime.blocked_urls.lock() {
                blocked.clear();
            }
            self.formula_state.mark_all_dirty();
            self.eval_if_auto();
        } else if enabled {
            if let Ok(mut blocked) = self.web_runtime.blocked_urls.lock() {
                blocked.clear();
            }
        }
    }

    pub fn clear_webservice_cache(&self) {
        if let Ok(mut cache) = self.web_runtime.cache.write() {
            cache.clear();
        }
    }

    pub fn blocked_webservice_urls(&self) -> Vec<String> {
        self.web_runtime
            .blocked_urls
            .lock()
            .map(|g| g.clone())
            .unwrap_or_default()
    }

    pub fn clear_blocked_webservice_urls(&self) {
        if let Ok(mut blocked) = self.web_runtime.blocked_urls.lock() {
            blocked.clear();
        }
    }

    pub(crate) fn record_blocked_webservice_url(&self, url: &str) {
        if let Ok(mut blocked) = self.web_runtime.blocked_urls.lock() {
            if blocked.len() < MAX_BLOCKED_WEBSERVICE_URLS && !blocked.iter().any(|u| u == url) {
                blocked.push(url.to_string());
            }
        }
    }

    /// Evaluates visible (and intersecting merged-anchor) `=IMAGE()` cells in `[vr0..=vr1, vc0..=vc1]`.
    pub fn evaluate_image_viewport(
        &self,
        sheet: &str,
        vr0: u32,
        vc0: u16,
        vr1: u32,
        vc1: u16,
    ) -> Result<Vec<(u32, u16, ImageViewportEntry)>, GridError> {
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let ws = &self.sheets[s_idx];
        let r0 = vr0.min(vr1);
        let r1 = vr0.max(vr1);
        let c0 = vc0.min(vc1);
        let c1 = vc0.max(vc1);
        let trusted = self.webservice_enabled();

        let mut coords_to_check: Vec<CellCoord> = Vec::new();
        let _ = ws.visit_range_non_empty(r0, r1, c0, c1, |coord, _rec| {
            coords_to_check.push(coord);
            ControlFlow::<()>::Continue(())
        });
        for &(mr0, mr1) in ws.merged_ranges() {
            if mr0.row <= r1
                && mr1.row >= r0
                && mr0.col <= c1
                && mr1.col >= c0
                && (mr0.row < r0 || mr0.col < c0)
            {
                coords_to_check.push(mr0);
            }
        }

        let mut out = Vec::new();
        for coord in coords_to_check {
            let Some(rec) = ws.get_record(coord) else {
                continue;
            };
            let resolved = self.resolve_value(&rec.value);
            if matches!(resolved, CellValue::Error(_)) {
                continue;
            }
            let origin = ws.spill_origin_for(coord).unwrap_or(coord);
            let formula_opt = if origin == coord {
                rec.formula.as_deref()
            } else {
                ws.get_record(origin).and_then(|o| o.formula.as_deref())
            };
            let Some(formula) = formula_opt else {
                continue;
            };
            if !formula
                .as_bytes()
                .windows(5)
                .any(|w| w.eq_ignore_ascii_case(b"IMAGE"))
            {
                continue;
            }
            let Some(meta) = crate::formula::functions_db_info::evaluate_cell_image_formula(
                self, s_idx, origin, formula,
            ) else {
                continue;
            };
            if origin != coord {
                let expected = if meta.alt_text.is_empty() {
                    meta.source.as_str()
                } else {
                    meta.alt_text.as_str()
                };
                match &resolved {
                    CellValue::Text(t) if t == expected => {}
                    _ => continue,
                }
            }
            let is_inline_data = crate::formula::functions_db_info::is_data_image_uri(&meta.source);
            let blocked = !is_inline_data && !trusted;
            if blocked {
                self.record_blocked_webservice_url(&meta.source);
            }
            out.push((
                coord.row,
                coord.col,
                ImageViewportEntry {
                    row: coord.row,
                    col: coord.col,
                    source: meta.source,
                    alt_text: meta.alt_text,
                    sizing: meta.sizing,
                    height: meta.height,
                    width: meta.width,
                    blocked,
                },
            ));
        }
        Ok(out)
    }

    pub fn has_webservice_formulas(&self) -> bool {
        let contains_ws = |s: &str| -> bool {
            s.as_bytes()
                .windows(10)
                .any(|w| w.eq_ignore_ascii_case(b"webservice"))
        };
        if self
            .defined_names
            .iter()
            .any(|dn| contains_ws(&dn.formula_or_ref))
        {
            return true;
        }
        self.sheets.iter().any(|ws| {
            ws.iter_non_empty()
                .any(|(_c, rec)| rec.formula.as_deref().is_some_and(contains_ws))
        })
    }

    pub fn refresh_webservice_trust_cells(&mut self) {
        if !self.has_webservice_formulas() {
            return;
        }
        self.formula_state.mark_all_dirty();
        self.eval_if_auto();
    }

    pub fn set_source_path(&self, path: Option<String>) {
        match path {
            Some(s) if is_bare_unsaved_workbook_title(&s) => {
                if let Ok(mut sp) = self.web_runtime.source_path.write() {
                    *sp = None;
                }
                if let Ok(mut ut) = self.web_runtime.unsaved_title.write() {
                    *ut = Some(s);
                }
            }
            other => {
                if let Ok(mut sp) = self.web_runtime.source_path.write() {
                    *sp = other;
                }
                if let Ok(mut ut) = self.web_runtime.unsaved_title.write() {
                    *ut = None;
                }
            }
        }
    }

    pub fn source_path(&self) -> Option<String> {
        self.web_runtime
            .source_path
            .read()
            .ok()
            .and_then(|g| g.clone())
    }

    /// Returns the workbook display name (`wb.Name` in Excel 16) used by cross-sheet
    /// `CELL("address", ...)`: saved filename when `source_path` is set, explicit bare
    /// `unsaved_title` when configured, or the host `vi-VN` Office 16 default unsaved title
    /// `"Sổ làm việc1"` (`P45-T09`).
    pub fn workbook_display_title(&self) -> String {
        if let Some(sp) = self.source_path() {
            if let Some(fname) = Path::new(&sp)
                .file_name()
                .map(|f| f.to_string_lossy().into_owned())
                .filter(|s| !s.is_empty())
            {
                return fname;
            }
        }
        if let Some(ut) = self
            .web_runtime
            .unsaved_title
            .read()
            .ok()
            .and_then(|g| g.clone())
            .filter(|s| !s.is_empty())
        {
            return ut;
        }
        "S\u{00f4}\u{0309} la\u{0300}m vi\u{00ea}\u{0323}c1".to_string()
    }

    pub(crate) fn eval_webservice_url(&self, url: &str) -> Result<String, ExcelError> {
        if !is_valid_webservice_url(url) {
            return Err(ExcelError::Value);
        }
        if !self.webservice_enabled() {
            if let Ok(mut blocked) = self.web_runtime.blocked_urls.lock() {
                if blocked.len() < MAX_BLOCKED_WEBSERVICE_URLS && !blocked.iter().any(|u| u == url)
                {
                    blocked.push(url.to_string());
                }
            }
            return Err(ExcelError::Value);
        }
        if let Ok(cache) = self.web_runtime.cache.read() {
            if let Some(cached) = cache.get(url) {
                return cached.clone();
            }
        }
        let fetcher_opt = self
            .web_runtime
            .fetcher
            .read()
            .ok()
            .and_then(|g| g.as_ref().cloned());
        let Some(fetcher) = fetcher_opt else {
            return Err(ExcelError::Value);
        };
        let outcome = match fetcher(url) {
            Ok(text) => {
                if text.chars().count() > MAX_WEBSERVICE_RESPONSE_CHARS {
                    Err(ExcelError::Value)
                } else {
                    Ok(text)
                }
            }
            Err(e) => Err(e),
        };
        if let Ok(mut cache) = self.web_runtime.cache.write() {
            cache.insert(url.to_string(), outcome.clone());
        }
        outcome
    }

    /// Evaluates dirty formulas when `calc_mode` is automatic (`Auto` or `AutoExceptTables`).
    pub fn eval_if_auto(&mut self) {
        match self.options.calc_mode {
            CalcMode::Auto => {
                eval_workbook_dirty(self);
                if !self.formula_state.in_data_table_eval {
                    self.recalc_data_tables_if_any();
                }
            }
            CalcMode::AutoExceptTables => {
                eval_workbook_dirty(self);
            }
            CalcMode::Manual => {}
        }
    }

    pub fn sheet_names(&self) -> Vec<&str> {
        self.sheets.iter().map(Worksheet::name).collect()
    }

    pub fn sheet_count(&self) -> usize {
        self.sheets.len()
    }

    pub fn sheet_index(&self, name: &str) -> Option<usize> {
        let needle = name.to_lowercase();
        self.sheets
            .iter()
            .position(|s| s.name().to_lowercase() == needle)
    }

    pub fn sheet(&self, name: &str) -> Result<&Worksheet, GridError> {
        let idx = self
            .sheet_index(name)
            .ok_or_else(|| GridError::SheetNotFound(name.to_string()))?;
        Ok(&self.sheets[idx])
    }

    pub fn sheet_mut(&mut self, name: &str) -> Result<&mut Worksheet, GridError> {
        let idx = self
            .sheet_index(name)
            .ok_or_else(|| GridError::SheetNotFound(name.to_string()))?;
        Ok(&mut self.sheets[idx])
    }

    pub fn shared_strings(&self) -> &SharedStringTable {
        &self.sst
    }

    pub fn shared_strings_mut(&mut self) -> &mut SharedStringTable {
        &mut self.sst
    }

    pub fn add_sheet_direct(&mut self, name: &str) -> Result<usize, GridError> {
        self.ensure_workbook_structure_unlocked("add sheet")?;
        validate_sheet_name(name)?;
        if self.sheet_index(name).is_some() {
            return Err(GridError::DuplicateSheet(name.to_string()));
        }
        self.sheets.push(Worksheet::new(name));
        self.formula_state.mark_sheet_added(name);
        Ok(self.sheets.len() - 1)
    }

    pub fn insert_sheet_at(&mut self, idx: usize, sheet: Worksheet) -> Result<(), GridError> {
        validate_sheet_name(sheet.name())?;
        if self.sheet_index(sheet.name()).is_some() {
            return Err(GridError::DuplicateSheet(sheet.name().to_string()));
        }
        let sheet_name = sheet.name().to_string();
        let table_names: Vec<String> = sheet.tables().iter().map(|t| t.name.clone()).collect();
        let formula_coords: Vec<CellCoord> = sheet
            .iter_non_empty()
            .filter_map(|(coord, rec)| rec.formula.as_ref().map(|_| coord))
            .collect();
        let pos = idx.min(self.sheets.len());
        self.sheets.insert(pos, sheet);
        self.formula_state.mark_sheet_added(&sheet_name);
        for tname in table_names {
            self.formula_state.mark_table_dirty(&tname);
        }
        for coord in formula_coords {
            self.formula_state.mark_cell_dirty(&sheet_name, coord);
        }
        Ok(())
    }

    pub(crate) fn surviving_pivot_ids_for_sheet_slicers(&self, sheet: &str) -> Vec<u32> {
        let filtered_slicers: Vec<&PivotSlicer> = self
            .pivot_slicers
            .iter()
            .filter(|sl| sl.sheet.eq_ignore_ascii_case(sheet) && sl.selected_items.is_some())
            .collect();
        let filtered_timelines: Vec<&PivotTimeline> = self
            .pivot_timelines
            .iter()
            .filter(|tl| {
                tl.sheet.eq_ignore_ascii_case(sheet)
                    && (tl.start_date.is_some() || tl.end_date.is_some())
            })
            .collect();
        if filtered_slicers.is_empty() && filtered_timelines.is_empty() {
            return Vec::new();
        }
        self.pivot_tables
            .iter()
            .filter(|pt| {
                !pt.sheet.eq_ignore_ascii_case(sheet)
                    && (filtered_slicers.iter().any(|sl| sl.targets_pivot(pt))
                        || filtered_timelines.iter().any(|tl| tl.targets_pivot(pt)))
            })
            .map(|pt| pt.id)
            .collect()
    }

    pub fn remove_sheet_direct(&mut self, name: &str) -> Result<(usize, Worksheet), GridError> {
        let affected_pids = self.surviving_pivot_ids_for_sheet_slicers(name);
        let meta = self.remove_sheet_with_metadata(name)?;
        if !affected_pids.is_empty() {
            for pid in affected_pids {
                for (sheet, coord) in super::pivot::refresh_pivot_table(self, pid, false)? {
                    self.mark_cell_dirty(&sheet, coord);
                }
            }
            self.mark_pivots_dirty();
            self.eval_if_auto();
        } else if !meta.pivot_tables.is_empty()
            || !meta.pivot_slicers.is_empty()
            || !meta.pivot_timelines.is_empty()
        {
            self.eval_if_auto();
        }
        Ok((meta.idx, meta.worksheet))
    }

    pub(crate) fn remove_sheet_with_metadata(
        &mut self,
        name: &str,
    ) -> Result<DeletedSheetMetadata, GridError> {
        self.ensure_workbook_structure_unlocked("delete sheet")?;
        if self.sheets.len() <= 1 {
            return Err(GridError::CannotDeleteLastSheet);
        }
        let idx = self
            .sheet_index(name)
            .ok_or_else(|| GridError::SheetNotFound(name.to_string()))?;
        let removed = self.sheets.remove(idx);
        let removed_name = removed.name().to_string();
        let mut removed_names = Vec::new();
        let mut kept = Vec::with_capacity(self.defined_names.len());
        for dn in self.defined_names.drain(..) {
            if dn
                .scope
                .as_deref()
                .is_some_and(|s| s.eq_ignore_ascii_case(&removed_name))
            {
                self.formula_state.mark_defined_name_dirty(&dn.name);
                removed_names.push(dn);
            } else {
                kept.push(dn);
            }
        }
        self.defined_names = kept;

        let mut removed_charts = Vec::new();
        let mut kept_charts = Vec::with_capacity(self.charts.len());
        for ch in self.charts.drain(..) {
            let owned_by_sheet = ch.sheet.eq_ignore_ascii_case(&removed_name);
            let linked_by_drawing = removed
                .drawings()
                .iter()
                .any(|d| matches!(d.kind, DrawingKind::ChartRef { chart_id } if chart_id == ch.id));
            if owned_by_sheet || linked_by_drawing {
                removed_charts.push(ch);
            } else {
                kept_charts.push(ch);
            }
        }
        self.charts = kept_charts;

        let mut removed_pivot_tables = Vec::new();
        let mut kept_pivot_tables = Vec::with_capacity(self.pivot_tables.len());
        for pt in self.pivot_tables.drain(..) {
            if pt.sheet.eq_ignore_ascii_case(&removed_name) {
                removed_pivot_tables.push(pt);
            } else {
                kept_pivot_tables.push(pt);
            }
        }
        self.pivot_tables = kept_pivot_tables;

        let mut removed_pivot_slicers = Vec::new();
        let mut kept_pivot_slicers = Vec::with_capacity(self.pivot_slicers.len());
        for sl in self.pivot_slicers.drain(..) {
            if sl.sheet.eq_ignore_ascii_case(&removed_name) {
                removed_pivot_slicers.push(sl);
            } else {
                kept_pivot_slicers.push(sl);
            }
        }
        self.pivot_slicers = kept_pivot_slicers;

        let mut removed_pivot_timelines = Vec::new();
        let mut kept_pivot_timelines = Vec::with_capacity(self.pivot_timelines.len());
        for tl in self.pivot_timelines.drain(..) {
            if tl.sheet.eq_ignore_ascii_case(&removed_name) {
                removed_pivot_timelines.push(tl);
            } else {
                kept_pivot_timelines.push(tl);
            }
        }
        self.pivot_timelines = kept_pivot_timelines;

        let mut removed_pivot_caches = Vec::new();
        let mut kept_pivot_caches = Vec::with_capacity(self.pivot_caches.len());
        for cache in self.pivot_caches.drain(..) {
            let still_used = self.pivot_tables.iter().any(|p| p.cache_id == cache.id)
                || self
                    .pivot_slicers
                    .iter()
                    .any(|s| s.pivot_cache_id == cache.id)
                || self
                    .pivot_timelines
                    .iter()
                    .any(|t| t.pivot_cache_id == cache.id);
            if !still_used {
                removed_pivot_caches.push(cache);
            } else {
                kept_pivot_caches.push(cache);
            }
        }
        self.pivot_caches = kept_pivot_caches;
        if !removed_pivot_tables.is_empty()
            || !removed_pivot_slicers.is_empty()
            || !removed_pivot_timelines.is_empty()
        {
            self.formula_state.mark_pivots_dirty();
        }

        for tbl in removed.tables() {
            self.formula_state.mark_table_dirty(&tbl.name);
        }
        let custom_views_prev = if self.custom_views.iter().any(|cv| {
            cv.active_sheet.eq_ignore_ascii_case(&removed_name)
                || cv
                    .sheets
                    .keys()
                    .any(|k| k.eq_ignore_ascii_case(&removed_name))
        }) {
            let prev = self.custom_views.clone();
            let fallback_active = self
                .sheets
                .first()
                .map(|s| s.name().to_string())
                .unwrap_or_default();
            for cv in &mut self.custom_views {
                cv.sheets
                    .retain(|k, _| !k.eq_ignore_ascii_case(&removed_name));
                if cv.active_sheet.eq_ignore_ascii_case(&removed_name)
                    && !fallback_active.is_empty()
                {
                    cv.active_sheet = fallback_active.clone();
                }
            }
            prev
        } else {
            Vec::new()
        };
        self.formula_state.mark_sheet_removed(&removed_name);
        Ok(DeletedSheetMetadata {
            idx,
            worksheet: removed,
            defined_names: removed_names,
            charts: removed_charts,
            pivot_caches: removed_pivot_caches,
            pivot_tables: removed_pivot_tables,
            pivot_slicers: removed_pivot_slicers,
            pivot_timelines: removed_pivot_timelines,
            custom_views_prev,
        })
    }

    pub fn rename_sheet_direct(
        &mut self,
        old_name: &str,
        new_name: &str,
    ) -> Result<String, GridError> {
        self.ensure_workbook_structure_unlocked("rename sheet")?;
        validate_sheet_name(new_name)?;
        let idx = self
            .sheet_index(old_name)
            .ok_or_else(|| GridError::SheetNotFound(old_name.to_string()))?;
        if let Some(existing_idx) = self.sheet_index(new_name) {
            if existing_idx != idx {
                return Err(GridError::DuplicateSheet(new_name.to_string()));
            }
        }
        let previous_name = self.sheets[idx].name().to_string();
        self.sheets[idx].set_name(new_name);
        for dn in &mut self.defined_names {
            let rewritten =
                rewrite_sheet_prefix_in_formula(&dn.formula_or_ref, &previous_name, new_name);
            let mut touched = false;
            if rewritten != dn.formula_or_ref {
                dn.formula_or_ref = rewritten;
                touched = true;
            }
            if dn
                .scope
                .as_deref()
                .is_some_and(|s| s.eq_ignore_ascii_case(&previous_name))
            {
                dn.scope = Some(new_name.to_string());
                touched = true;
            }
            if touched {
                self.formula_state.mark_defined_name_dirty(&dn.name);
            }
        }
        for ch in &mut self.charts {
            rewrite_chart_sheet_refs(ch, &previous_name, new_name);
        }
        for ws in &mut self.sheets {
            for grp in ws.sparkline_groups_mut() {
                rewrite_sparkline_sheet_refs(grp, &previous_name, new_name);
            }
            if !ws.drawings().is_empty() {
                let mut next_dr = ws.drawings().to_vec();
                let mut touched = false;
                for d in &mut next_dr {
                    let refs = match &mut d.kind {
                        DrawingKind::CameraPicture { formula, .. } => [Some(formula), None],
                        DrawingKind::FormControl {
                            linked_cell,
                            input_range,
                            ..
                        } => [linked_cell.as_mut(), input_range.as_mut()],
                        _ => continue,
                    };
                    for f in refs.into_iter().flatten() {
                        let next = rewrite_sheet_prefix_in_formula(f, &previous_name, new_name);
                        if next != *f {
                            *f = next;
                            touched = true;
                        }
                    }
                }
                if touched {
                    ws.set_drawings(next_dr);
                }
            }
        }
        for pt in &mut self.pivot_tables {
            if pt.sheet.eq_ignore_ascii_case(&previous_name) {
                pt.sheet = new_name.to_string();
            }
        }
        for sl in &mut self.pivot_slicers {
            if sl.sheet.eq_ignore_ascii_case(&previous_name) {
                sl.sheet = new_name.to_string();
            }
        }
        for tl in &mut self.pivot_timelines {
            if tl.sheet.eq_ignore_ascii_case(&previous_name) {
                tl.sheet = new_name.to_string();
            }
        }
        for pc in &mut self.pivot_caches {
            if pc.source_sheet.eq_ignore_ascii_case(&previous_name) {
                pc.source_sheet = new_name.to_string();
            }
        }
        for entry in &mut self.change_log {
            if entry.sheet.eq_ignore_ascii_case(&previous_name) {
                entry.sheet = new_name.to_string();
            }
        }
        for cv in &mut self.custom_views {
            cv.rename_sheet_ci(&previous_name, new_name);
        }
        let table_names: Vec<String> = self.sheets[idx]
            .tables()
            .iter()
            .map(|t| t.name.clone())
            .collect();
        for tname in table_names {
            self.formula_state.mark_table_dirty(&tname);
        }
        self.formula_state
            .mark_sheet_renamed(&previous_name, new_name);
        self.rename_sheet_in_formulas(&previous_name, new_name);
        Ok(previous_name)
    }

    pub fn defined_names(&self) -> &[DefinedName] {
        &self.defined_names
    }

    pub fn external_links(&self) -> &[crate::grid::ExternalWorkbookLink] {
        &self.external_links
    }

    pub(crate) fn set_loaded_external_links(
        &mut self,
        links: Vec<crate::grid::ExternalWorkbookLink>,
    ) {
        self.external_links = links;
    }

    pub(crate) fn set_external_links_direct(
        &mut self,
        links: Vec<crate::grid::ExternalWorkbookLink>,
    ) {
        self.external_links = links;
    }

    pub fn match_external_link_idx(&self, book_or_idx: &str) -> Option<usize> {
        let needle = book_or_idx.trim();
        if needle.is_empty() {
            return None;
        }
        if let Some(pos) = self.external_links.iter().position(|link| {
            let target_base = std::path::Path::new(&link.target)
                .file_name()
                .and_then(|s| s.to_str())
                .unwrap_or(&link.target);
            link.name.eq_ignore_ascii_case(needle)
                || link.target.eq_ignore_ascii_case(needle)
                || target_base.eq_ignore_ascii_case(needle)
        }) {
            return Some(pos);
        }
        if let Ok(one_based) = needle.parse::<usize>() {
            if one_based >= 1 && one_based - 1 < self.external_links.len() {
                return Some(one_based - 1);
            }
        }
        None
    }

    pub fn lookup_external_cell(
        &self,
        book_or_idx: &str,
        sheet: &str,
        coord: CellCoord,
    ) -> Result<CellValue, ExcelError> {
        let idx = self
            .match_external_link_idx(book_or_idx)
            .ok_or(ExcelError::Ref)?;
        let link = &self.external_links[idx];
        let s_low = sheet.to_lowercase();
        let sheet_known = link.cached_cells.contains_key(&s_low)
            || link
                .sheet_names
                .iter()
                .any(|n| n.eq_ignore_ascii_case(sheet));
        if !sheet_known {
            return Err(ExcelError::Ref);
        }
        Ok(link
            .cached_cells
            .get(&s_low)
            .and_then(|cells| cells.get(&coord))
            .cloned()
            .unwrap_or(CellValue::Empty))
    }

    pub fn lookup_external_sheet_bounds(
        &self,
        book_or_idx: &str,
        sheet: &str,
    ) -> Result<(u32, u16), ExcelError> {
        let idx = self
            .match_external_link_idx(book_or_idx)
            .ok_or(ExcelError::Ref)?;
        let link = &self.external_links[idx];
        let s_low = sheet.to_lowercase();
        let sheet_known = link.cached_cells.contains_key(&s_low)
            || link
                .sheet_names
                .iter()
                .any(|n| n.eq_ignore_ascii_case(sheet));
        if !sheet_known {
            return Err(ExcelError::Ref);
        }
        let Some(cells) = link.cached_cells.get(&s_low) else {
            return Ok((0, 0));
        };
        let mut max_r = 0u32;
        let mut max_c = 0u16;
        for c in cells.keys() {
            max_r = max_r.max(c.row);
            max_c = max_c.max(c.col);
        }
        Ok((max_r, max_c))
    }

    pub fn set_external_link_cache(
        &mut self,
        name: &str,
        target: &str,
        sheet_names: Vec<String>,
        cached_cells: HashMap<String, HashMap<CellCoord, CellValue>>,
    ) {
        let clean_name = name.trim().to_string();
        let clean_target = if target.trim().is_empty() {
            clean_name.clone()
        } else {
            target.trim().to_string()
        };
        let normalized_cache: HashMap<String, HashMap<CellCoord, CellValue>> = cached_cells
            .into_iter()
            .map(|(k, v)| (k.to_lowercase(), v))
            .collect();
        let entry = crate::grid::ExternalWorkbookLink {
            name: clean_name.clone(),
            target: clean_target,
            sheet_names,
            cached_cells: normalized_cache,
        };
        if let Some(pos) = self.match_external_link_idx(&clean_name) {
            self.external_links[pos] = entry;
        } else {
            self.external_links.push(entry);
        }
        self.formula_state.mark_all_dirty();
        self.eval_if_auto();
    }

    pub(crate) fn decode_file_uri_path(raw: &str) -> String {
        fn percent_decode_utf8(input: &str) -> String {
            let bytes = input.as_bytes();
            let mut out = Vec::with_capacity(bytes.len());
            let mut i = 0usize;
            while i < bytes.len() {
                if bytes[i] == b'%' && i + 2 < bytes.len() {
                    if let (Some(h1), Some(h2)) = (
                        (bytes[i + 1] as char).to_digit(16),
                        (bytes[i + 2] as char).to_digit(16),
                    ) {
                        out.push(((h1 << 4) | h2) as u8);
                        i += 3;
                        continue;
                    }
                }
                out.push(bytes[i]);
                i += 1;
            }
            String::from_utf8(out).unwrap_or_else(|_| input.to_string())
        }

        let trimmed = raw.trim();
        let rest = if trimmed.is_char_boundary(8) && trimmed[..8].eq_ignore_ascii_case("file:///") {
            &trimmed[8..]
        } else if trimmed.is_char_boundary(7) && trimmed[..7].eq_ignore_ascii_case("file://") {
            let unc = &trimmed[7..];
            let decoded = percent_decode_utf8(unc);
            return if cfg!(windows) {
                format!("\\\\{}", decoded.replace('/', "\\"))
            } else {
                decoded
            };
        } else {
            return trimmed.to_string();
        };
        let decoded = percent_decode_utf8(rest);
        if cfg!(windows) {
            decoded.replace('/', "\\")
        } else {
            format!("/{decoded}")
        }
    }

    pub fn update_external_link_from_path(
        &mut self,
        book_name: &str,
        file_path: Option<&str>,
    ) -> Result<usize, GridError> {
        let existing_idx = self.match_external_link_idx(book_name);
        let raw_target = file_path
            .map(str::trim)
            .filter(|s| !s.is_empty())
            .map(str::to_string)
            .or_else(|| existing_idx.map(|i| self.external_links[i].target.clone()))
            .unwrap_or_else(|| book_name.trim().to_string());
        let target_path = Self::decode_file_uri_path(&raw_target);
        let bytes = std::fs::read(&target_path).map_err(|e| {
            GridError::InvalidDataTool(format!("Cannot read linked workbook '{target_path}': {e}"))
        })?;
        let ext_wb = crate::ooxml::read_xlsx_bytes(&bytes)?;
        let mut sheet_names = Vec::with_capacity(ext_wb.sheet_count());
        let mut cached_cells: HashMap<String, HashMap<CellCoord, CellValue>> = HashMap::new();
        let mut count = 0usize;
        for ws in ext_wb.sheets() {
            let sname = ws.name().to_string();
            let mut cells_map: HashMap<CellCoord, CellValue> = HashMap::new();
            for (coord, rec) in ws.iter_non_empty() {
                let cv = ext_wb.resolve_value(&rec.value);
                if !matches!(cv, CellValue::Empty) {
                    cells_map.insert(coord, cv);
                    count += 1;
                }
            }
            cached_cells.insert(sname.to_lowercase(), cells_map);
            sheet_names.push(sname);
        }
        let link_name = existing_idx
            .map(|i| self.external_links[i].name.clone())
            .unwrap_or_else(|| {
                std::path::Path::new(&target_path)
                    .file_name()
                    .and_then(|s| s.to_str())
                    .filter(|s| !s.is_empty())
                    .unwrap_or(book_name)
                    .to_string()
            });
        self.set_external_link_cache(&link_name, &target_path, sheet_names, cached_cells);
        Ok(count)
    }

    pub(crate) fn has_unresolved_name_slot(&self, name: &str) -> bool {
        self.unresolved_name_table.contains(&name.to_lowercase())
    }

    fn update_compile_name_scoped_bindings(
        &mut self,
        scope: Option<&str>,
        name: &str,
        formula_or_ref: &str,
    ) {
        let key = (scope.map(str::to_lowercase), name.to_lowercase());
        self.compile_name_scoped_names.remove(&key);
        if let Ok(expr) = parse_defined_name_formula(formula_or_ref) {
            let unres = crate::formula::eval::collect_unresolved_name_tokens(&expr, scope, self);
            for tok in unres {
                self.unresolved_name_table.insert(tok);
            }
            let bindings = crate::formula::eval::collect_compile_scoped_name_bindings(&expr, self);
            if !bindings.is_empty() {
                self.compile_name_scoped_names.insert(key, bindings);
            }
        }
    }

    pub(crate) fn set_loaded_defined_names(&mut self, names: Vec<DefinedName>) {
        self.defined_names = names;
        self.compile_name_scoped_names.clear();
        let snapshot: Vec<(Option<String>, String, String)> = self
            .defined_names
            .iter()
            .map(|dn| (dn.scope.clone(), dn.name.clone(), dn.formula_or_ref.clone()))
            .collect();
        for (scope, name, formula_or_ref) in snapshot {
            self.update_compile_name_scoped_bindings(scope.as_deref(), &name, &formula_or_ref);
        }
    }

    pub fn get_defined_name(&self, name: &str, scope: Option<&str>) -> Option<&DefinedName> {
        self.defined_names.iter().find(|dn| {
            dn.name.eq_ignore_ascii_case(name)
                && match (&dn.scope, scope) {
                    (None, None) => true,
                    (Some(a), Some(b)) => a.eq_ignore_ascii_case(b),
                    _ => false,
                }
        })
    }

    pub fn lookup_defined_name(&self, name: &str, active_sheet: &str) -> Option<&DefinedName> {
        self.get_defined_name(name, Some(active_sheet))
            .or_else(|| self.get_defined_name(name, None))
    }

    fn latch_unresolved_scoped_name_bindings(&mut self, scope: Option<&str>, name: &str) {
        // P58-T09: When a `DefinedName` is created after a formula/name already referenced
        // `Sheet!Name` while unresolved, Excel 16 permanently latches that `Unresolved` slot to
        // `SheetLocal` (if the first-created name is scoped to `Sheet`) or `Workbook` (if the
        // first-created name is workbook-scoped).
        let name_low = name.to_lowercase();
        let scope_low = scope.map(str::to_lowercase);
        let latch_map = |m: &mut ScopedNameBindingMap| {
            for ((target_sheet_low, target_name_low), binding) in m.iter_mut() {
                if *binding == crate::formula::eval::CompileScopedNameBinding::Unresolved
                    && *target_name_low == name_low
                {
                    match scope_low.as_deref() {
                        None => {
                            *binding = crate::formula::eval::CompileScopedNameBinding::Workbook;
                        }
                        Some(sc) if sc == target_sheet_low.as_str() => {
                            *binding = crate::formula::eval::CompileScopedNameBinding::SheetLocal;
                        }
                        Some(_) => {}
                    }
                }
            }
        };
        for m in self.compile_cell_scoped_names.values_mut() {
            latch_map(m);
        }
        for m in self.compile_name_scoped_names.values_mut() {
            latch_map(m);
        }
    }

    pub fn set_defined_name_direct(
        &mut self,
        mut entry: DefinedName,
    ) -> Result<Option<DefinedName>, GridError> {
        validate_defined_name(&entry.name)?;
        if entry.formula_or_ref.trim().is_empty()
            || parse_defined_name_formula(&entry.formula_or_ref).is_err()
        {
            return Err(GridError::InvalidDefinedName(format!(
                "invalid formula/reference for '{}'",
                entry.name
            )));
        }
        if let Some(sc) = entry.scope.as_deref() {
            let ws = self.sheet(sc)?;
            entry.scope = Some(ws.name().to_string());
        }
        let existing_pos = self.defined_names.iter().position(|dn| {
            dn.name.eq_ignore_ascii_case(&entry.name)
                && match (&dn.scope, &entry.scope) {
                    (None, None) => true,
                    (Some(a), Some(b)) => a.eq_ignore_ascii_case(b),
                    _ => false,
                }
        });
        let scope_copy = entry.scope.clone();
        let name_copy = entry.name.clone();
        let formula_copy = entry.formula_or_ref.clone();
        let prev = if let Some(pos) = existing_pos {
            Some(std::mem::replace(&mut self.defined_names[pos], entry))
        } else {
            self.defined_names.push(entry);
            None
        };
        self.update_compile_name_scoped_bindings(scope_copy.as_deref(), &name_copy, &formula_copy);
        self.latch_unresolved_scoped_name_bindings(scope_copy.as_deref(), &name_copy);
        self.formula_state.mark_defined_name_dirty(&name_copy);
        Ok(prev)
    }

    pub fn remove_defined_name_direct(
        &mut self,
        name: &str,
        scope: Option<&str>,
    ) -> Result<DefinedName, GridError> {
        let pos = self.defined_names.iter().position(|dn| {
            dn.name.eq_ignore_ascii_case(name)
                && match (&dn.scope, scope) {
                    (None, None) => true,
                    (Some(a), Some(b)) => a.eq_ignore_ascii_case(b),
                    _ => false,
                }
        });
        let Some(idx) = pos else {
            return Err(GridError::DefinedNameNotFound(name.to_string()));
        };
        let removed = self.defined_names.remove(idx);
        self.compile_name_scoped_names.remove(&(
            removed.scope.as_deref().map(str::to_lowercase),
            removed.name.to_lowercase(),
        ));
        // P59-T07A: Deleting a sheet-local `DefinedName` when NO workbook-scoped name of the same
        // name exists reverts previously latched `SheetLocal` bindings back to `Unresolved` so a
        // subsequent workbook-scoped name creation latches to `Workbook` (whereas if a workbook
        // name already existed at deletion time, `SheetLocal` stays pinned to `#NAME?` until
        // re-created, matching Excel 16).
        if let Some(ref sc) = removed.scope {
            if self.get_defined_name(&removed.name, None).is_none() {
                let target_key = (sc.to_lowercase(), removed.name.to_lowercase());
                for m in self.compile_cell_scoped_names.values_mut() {
                    if let Some(binding) = m.get_mut(&target_key) {
                        if *binding == crate::formula::eval::CompileScopedNameBinding::SheetLocal {
                            *binding = crate::formula::eval::CompileScopedNameBinding::Unresolved;
                        }
                    }
                }
                for m in self.compile_name_scoped_names.values_mut() {
                    if let Some(binding) = m.get_mut(&target_key) {
                        if *binding == crate::formula::eval::CompileScopedNameBinding::SheetLocal {
                            *binding = crate::formula::eval::CompileScopedNameBinding::Unresolved;
                        }
                    }
                }
            }
        }
        self.formula_state.mark_defined_name_dirty(&removed.name);
        Ok(removed)
    }

    pub(crate) fn restore_defined_name_direct(&mut self, entry: DefinedName) {
        let scope_copy = entry.scope.clone();
        let name_copy = entry.name.clone();
        let formula_copy = entry.formula_or_ref.clone();
        let existing_pos = self.defined_names.iter().position(|dn| {
            dn.name.eq_ignore_ascii_case(&entry.name)
                && match (&dn.scope, &entry.scope) {
                    (None, None) => true,
                    (Some(a), Some(b)) => a.eq_ignore_ascii_case(b),
                    _ => false,
                }
        });
        if let Some(pos) = existing_pos {
            self.defined_names[pos] = entry;
        } else {
            self.defined_names.push(entry);
        }
        self.update_compile_name_scoped_bindings(scope_copy.as_deref(), &name_copy, &formula_copy);
        self.latch_unresolved_scoped_name_bindings(scope_copy.as_deref(), &name_copy);
        self.formula_state.mark_defined_name_dirty(&name_copy);
    }

    pub fn get_print_area(&self, sheet: &str) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        let Some(dn) = self.get_defined_name("_xlnm.Print_Area", Some(&canonical)) else {
            return Ok(Vec::new());
        };
        parse_print_area_formula(&dn.formula_or_ref)
    }

    pub fn parse_print_area_str(
        &self,
        sheet: &str,
        raw: &str,
    ) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        parse_print_area_for_sheet(&canonical, raw)
    }

    pub fn set_print_area_direct(
        &mut self,
        sheet: &str,
        areas: Option<&[(CellCoord, CellCoord)]>,
    ) -> Result<(), GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        match areas {
            Some(list) if !list.is_empty() => {
                for &(tl, br) in list {
                    let _ = CellCoord::new(tl.row, tl.col)?;
                    let _ = CellCoord::new(br.row, br.col)?;
                }
                let formula = format_print_area_formula(&canonical, list);
                self.set_defined_name_direct(DefinedName {
                    name: "_xlnm.Print_Area".to_string(),
                    scope: Some(canonical),
                    formula_or_ref: formula,
                    comment: String::new(),
                    hidden: false,
                })?;
            }
            _ => {
                if self
                    .get_defined_name("_xlnm.Print_Area", Some(&canonical))
                    .is_some()
                {
                    let _ =
                        self.remove_defined_name_direct("_xlnm.Print_Area", Some(&canonical))?;
                }
            }
        }
        Ok(())
    }

    pub fn get_print_titles(&self, sheet: &str) -> Result<PrintTitlesSpec, GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        let Some(dn) = self.get_defined_name("_xlnm.Print_Titles", Some(&canonical)) else {
            return Ok(PrintTitlesSpec::default());
        };
        parse_print_titles_formula(&dn.formula_or_ref)
    }

    pub fn set_print_titles_direct(
        &mut self,
        sheet: &str,
        titles: &PrintTitlesSpec,
    ) -> Result<(), GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        if let Some((r0, r1)) = titles.row_range {
            super::coord::validate_row(r0)?;
            super::coord::validate_row(r1)?;
        }
        if let Some((c0, c1)) = titles.col_range {
            super::coord::validate_col(c0)?;
            super::coord::validate_col(c1)?;
        }
        if let Some(formula) = format_print_titles_formula(&canonical, titles) {
            self.set_defined_name_direct(DefinedName {
                name: "_xlnm.Print_Titles".to_string(),
                scope: Some(canonical),
                formula_or_ref: formula,
                comment: String::new(),
                hidden: false,
            })?;
        } else if self
            .get_defined_name("_xlnm.Print_Titles", Some(&canonical))
            .is_some()
        {
            let _ = self.remove_defined_name_direct("_xlnm.Print_Titles", Some(&canonical))?;
        }
        Ok(())
    }

    /// Parses user input literal into a `CellRecord` (empty -> `None`).
    pub fn parse_input_to_record(&mut self, raw: &str) -> Option<CellRecord> {
        if raw.is_empty() {
            return None;
        }
        if raw.starts_with('=') {
            return Some(CellRecord::new_formula(raw.to_string()));
        }

        let trimmed = raw.trim();
        if trimmed.eq_ignore_ascii_case("TRUE") {
            return Some(CellRecord::new(StoredValue::Bool(true)));
        }
        if trimmed.eq_ignore_ascii_case("FALSE") {
            return Some(CellRecord::new(StoredValue::Bool(false)));
        }
        if let Some(err) = ExcelError::parse(trimmed) {
            return Some(CellRecord::new(StoredValue::Error(err)));
        }
        if let Ok(num) = trimmed.parse::<f64>() {
            if num.is_finite() {
                // Excel 16 flushes subnormal numeric cell inputs (`< f64::MIN_POSITIVE`) to `0.0`.
                let normalized = if num == 0.0 || num.abs() < f64::MIN_POSITIVE {
                    0.0
                } else {
                    num
                };
                return Some(CellRecord::new(StoredValue::Number(normalized)));
            }
        }

        let escaped = crate::formula::excel_formula_xll_calc::excel_escape_raw_str(raw);
        let id = self.sst.intern(&escaped);
        Some(CellRecord::new(StoredValue::SharedText(id)))
    }

    /// P68-T01, P69-T01 & P70-T01: Returns `true` when `style_id` carries a pure-text `@` number
    /// format (including single-section color/locale-tagged variants like `"[Red]@"`, `"[$-409]@"`,
    /// and multi-section formats whose other sections are `Empty`/`TextOnly`/`General` such as
    /// `";@"`, `";;@"`, `";;;@"`, `"General;;;"@"`, `"\"a\";\"b\";\"c\";@"`), while returning
    /// `false` for `General`, empty format, `";;;"`, or formats with any numeric/datetime section
    /// (`"0;0;0;@"`, `"yyyy;;;@"`).
    pub fn is_text_num_format_style(&self, style_id: u32) -> bool {
        if style_id == 0 {
            return false;
        }
        let nf = self.styles.get(style_id).num_format.as_str();
        if nf == "@" {
            return true;
        }
        if nf.is_empty() || nf.eq_ignore_ascii_case("general") || !nf.contains('@') {
            return false;
        }
        crate::format::parser::parse_format(nf)
            .ok()
            .is_some_and(|pf| {
                pf.sections
                    .iter()
                    .any(|s| s.kind == crate::format::parser::SectionKind::TextOnly)
                    && pf.sections.iter().all(|s| {
                        s.kind != crate::format::parser::SectionKind::DateTime
                            && !s.tokens.iter().any(|t| {
                                matches!(
                                    t,
                                    crate::format::parser::FormatToken::DigitZero
                                        | crate::format::parser::FormatToken::DigitHash
                                        | crate::format::parser::FormatToken::DigitQuestion
                                        | crate::format::parser::FormatToken::DecimalPoint
                                        | crate::format::parser::FormatToken::Percent
                                        | crate::format::parser::FormatToken::Exponent { .. }
                                )
                            })
                    })
            })
    }

    /// P68-T01: Returns `true` when the cell's effective style (cell -> row -> column) carries
    /// a single-section pure-text `@` format.
    pub fn is_text_num_format_at(&self, sheet: &str, row: u32, col: u16) -> bool {
        let Ok(coord) = CellCoord::new(row, col) else {
            return false;
        };
        let Some(idx) = self.sheet_index(sheet) else {
            return false;
        };
        let eff_style_id = self.sheets[idx].effective_style_id(coord);
        self.is_text_num_format_style(eff_style_id)
    }

    /// Parses user input literal into a `CellRecord` while preserving an existing `style_id`.
    /// P60-T02, P66-T02 & P68-T01: When `effective_style_id` (cell -> row -> col) carries a
    /// single-section Text format (`"@"`, `"[Red]@"`, `"[$-409]@"`), ALL non-empty inputs —
    /// including strings starting with `'='` (e.g. `"=g_g*"`, `"="`, `"=1+1"`) — are stored
    /// verbatim as text instead of being parsed as formulas, numbers, booleans, or errors
    /// (mirroring Excel 16 Text-formatted cell entry) while keeping the cell's own `cell_style_id`.
    pub fn parse_input_preserving_style_with_effective(
        &mut self,
        raw: &str,
        cell_style_id: u32,
        effective_style_id: u32,
    ) -> Option<CellRecord> {
        if self.is_text_num_format_style(effective_style_id) {
            if raw.is_empty() {
                return if cell_style_id != 0 {
                    Some(CellRecord::empty_with_style(cell_style_id))
                } else {
                    None
                };
            }
            let escaped = crate::formula::excel_formula_xll_calc::excel_escape_raw_str(raw);
            let id = self.sst.intern(&escaped);
            let mut rec = CellRecord::new(StoredValue::SharedText(id));
            rec.style_id = cell_style_id;
            return Some(rec);
        }
        match self.parse_input_to_record(raw) {
            Some(mut rec) => {
                rec.style_id = cell_style_id;
                Some(rec)
            }
            None if cell_style_id != 0 => Some(CellRecord::empty_with_style(cell_style_id)),
            None => None,
        }
    }

    pub fn parse_input_preserving_style(&mut self, raw: &str, style_id: u32) -> Option<CellRecord> {
        self.parse_input_preserving_style_with_effective(raw, style_id, style_id)
    }

    /// Formats and reading of the text in a cell.
    pub fn cell_text_extras(&self, sheet: &str, coord: CellCoord) -> Option<&TextExtras> {
        match self.sheet(sheet).ok()?.get_record(coord)?.value {
            StoredValue::SharedText(id) => self.sst.extras(id),
            _ => None,
        }
    }

    pub fn cell_rich_text(&self, sheet: &str, coord: CellCoord) -> Option<&[RichTextRun]> {
        self.cell_text_extras(sheet, coord)
            .map(|x| x.runs.as_slice())
            .filter(|runs| !runs.is_empty())
    }

    pub fn cell_phonetic(&self, sheet: &str, coord: CellCoord) -> Option<&str> {
        self.cell_text_extras(sheet, coord)?.phonetic.as_deref()
    }

    /// Replaces the text of a cell by one with character formats.
    pub fn set_cell_rich_text(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        runs: Vec<RichTextRun>,
    ) -> Result<(), GridError> {
        let text: String = runs.iter().map(|r| r.text.as_str()).collect();
        self.set_cell_text_extras(
            sheet,
            coord,
            &text,
            TextExtras {
                runs,
                phonetic: None,
            },
        )
    }

    /// Sets the reading of the text in a cell; other cells have none.
    pub fn set_cell_phonetic(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        phonetic: Option<String>,
    ) -> Result<(), GridError> {
        let text = match self.sheet(sheet)?.get_record(coord) {
            Some(rec) if rec.formula.is_none() => match self.resolve_value(&rec.value) {
                CellValue::Text(s) => s,
                _ => return Ok(()),
            },
            _ => return Ok(()),
        };
        let mut extras = self
            .cell_text_extras(sheet, coord)
            .cloned()
            .unwrap_or_default();
        extras.phonetic = phonetic;
        self.set_cell_text_extras(sheet, coord, &text, extras)
    }

    fn set_cell_text_extras(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        text: &str,
        extras: TextExtras,
    ) -> Result<(), GridError> {
        let id = self.sst.intern_with_extras(text, extras);
        let ws = self.sheet_mut(sheet)?;
        let mut rec = CellRecord::new(StoredValue::SharedText(id));
        rec.style_id = ws.get_record(coord).map_or(0, |r| r.style_id);
        ws.set_record(coord, Some(rec));
        Ok(())
    }

    pub fn resolve_value(&self, value: &StoredValue) -> CellValue {
        match value {
            StoredValue::Empty => CellValue::Empty,
            StoredValue::Number(n) => CellValue::Number(*n),
            StoredValue::SharedText(id) => {
                CellValue::Text(self.sst.get(*id).map(str::to_owned).unwrap_or_default())
            }
            StoredValue::InlineText(s) => CellValue::Text(s.clone()),
            StoredValue::Bool(b) => CellValue::Bool(*b),
            StoredValue::Error(e) => CellValue::Error(*e),
        }
    }

    fn record_display_and_color_with_style(
        &self,
        record: &CellRecord,
        style_id: u32,
        col_width_chars: usize,
    ) -> (String, Option<u32>) {
        format_record_display_with_style(
            record,
            style_id,
            (col_width_chars, None),
            false,
            &self.styles,
            &self.sst,
            self.options.date_1904,
        )
    }

    pub fn record_display_and_color(&self, record: &CellRecord) -> (String, Option<u32>) {
        self.record_display_and_color_with_style(record, record.style_id, 8)
    }

    pub fn record_display_and_color_at(
        &self,
        ws: &Worksheet,
        coord: CellCoord,
        record: &CellRecord,
    ) -> (String, Option<u32>) {
        format_record_display_at(
            ws,
            coord,
            record,
            &self.styles,
            &self.sst,
            self.options.date_1904,
        )
    }

    pub fn record_display(&self, record: &CellRecord) -> String {
        self.record_display_and_color(record).0
    }

    pub fn record_raw(&self, record: &CellRecord) -> String {
        if let Some(formula) = &record.formula {
            return formula.clone();
        }
        self.resolve_value(&record.value).display_string()
    }

    pub(crate) fn compile_cell_scoped_name_binding(
        &self,
        origin_sheet_idx: usize,
        origin_coord: CellCoord,
        target_sheet: &str,
        name: &str,
    ) -> Option<crate::formula::eval::CompileScopedNameBinding> {
        if self.compile_cell_scoped_names.is_empty() {
            return None;
        }
        let origin_low = self.sheets[origin_sheet_idx].name().to_lowercase();
        let bound = self
            .compile_cell_scoped_names
            .get(&(origin_low, origin_coord))?;
        bound
            .get(&(target_sheet.to_lowercase(), name.to_lowercase()))
            .copied()
    }

    pub(crate) fn compile_name_scoped_name_binding(
        &self,
        dn_key: &(Option<String>, String),
        target_sheet: &str,
        name: &str,
    ) -> Option<crate::formula::eval::CompileScopedNameBinding> {
        if self.compile_name_scoped_names.is_empty() {
            return None;
        }
        let bound = self.compile_name_scoped_names.get(dn_key)?;
        bound
            .get(&(target_sheet.to_lowercase(), name.to_lowercase()))
            .copied()
    }

    pub(crate) fn update_compile_rejected_structured_ref(
        &mut self,
        canonical_sheet: &str,
        s_idx: usize,
        coord: CellCoord,
        raw: &str,
    ) {
        let key = crate::formula::make_cell_key(canonical_sheet, coord);
        let sheet_low = canonical_sheet.to_lowercase();
        self.formula_state
            .compile_rejected_structured_refs
            .remove(&key);
        self.compile_cell_scoped_names
            .remove(&(sheet_low.clone(), coord));
        if raw.starts_with('=') {
            if let Ok(expr) = crate::formula::parse_formula(raw) {
                if !crate::formula::eval::validate_structured_refs_exist(&expr, self, s_idx, coord)
                {
                    self.formula_state
                        .compile_rejected_structured_refs
                        .insert(key);
                }
                // P55-T12, P56-T11 & P59-T07B: Record compile-time `Sheet!Name` binding and
                // register any unresolved name tokens in the workbook's Name Table so a later
                // `ListObject` of the same name cannot retroactively claim new formulas (`#NAME?`).
                let unres = crate::formula::eval::collect_unresolved_name_tokens(
                    &expr,
                    Some(canonical_sheet),
                    self,
                );
                for tok in unres {
                    self.unresolved_name_table.insert(tok);
                }
                let bound = crate::formula::eval::collect_compile_scoped_name_bindings(&expr, self);
                if !bound.is_empty() {
                    self.compile_cell_scoped_names
                        .insert((sheet_low, coord), bound);
                }
            }
        }
    }

    pub(crate) fn eval_manual_entry_formula(&mut self, sheet: &str, coord: CellCoord, _raw: &str) {
        if self.options.calc_mode == CalcMode::Manual {
            let canonical = self
                .sheet(sheet)
                .ok()
                .filter(|s| s.get_record(coord).is_some_and(|c| c.formula.is_some()))
                .map(|s| s.name().to_string());
            if let Some(canonical) = canonical {
                crate::formula::eval_single_formula_on_manual_entry(self, &canonical, coord);
            }
        }
    }

    pub fn set_cell_input_direct(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        raw: &str,
    ) -> Result<Option<CellRecord>, GridError> {
        let coord = CellCoord::new(row, col)?;
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[idx].name().to_string();
        if let Some(origin) = self.sheets[idx].detach_spill_ghost(coord) {
            self.formula_state.mark_cell_dirty(&canonical, origin);
        }
        let prior_style_id = self.sheets[idx]
            .get_record(coord)
            .map_or(0, |rec| rec.style_id);
        let eff_style_id = self.sheets[idx].effective_style_id(coord);
        let next =
            self.parse_input_preserving_style_with_effective(raw, prior_style_id, eff_style_id);
        // P67-T01: Only register compile-rejected/unresolved names when the stored cell actually
        // carries a formula (`"@"` Text-formatted cells store `"=..."` verbatim as `SharedText`
        // and must never poison `unresolved_name_table` for later-created Tables/Names).
        let next_is_formula = next.as_ref().is_some_and(|r| r.formula.is_some());
        let prev = self.sheets[idx].set_record(coord, next);
        self.update_compile_rejected_structured_ref(
            &canonical,
            idx,
            coord,
            if next_is_formula { raw } else { "" },
        );
        self.formula_state.mark_cell_dirty(&canonical, coord);
        Ok(prev)
    }

    /// Detaches any spill ghost ownership on `coord` before a user edit, clearing transient
    /// ghost value (preserving style) when `clear_transient_value` is true, and marking its
    /// spill origin dirty.
    pub(crate) fn detach_spill_ghost_for_edit(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        clear_transient_value: bool,
    ) -> Result<(), GridError> {
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[idx].name().to_string();
        if let Some(origin) = self.sheets[idx].detach_spill_ghost(coord) {
            if clear_transient_value {
                if let Some(rec) = self.sheets[idx].get_record(coord) {
                    if rec.formula.is_none() {
                        let sid = rec.style_id;
                        let empty_rec = (sid != 0).then(|| CellRecord::empty_with_style(sid));
                        self.sheets[idx].set_record(coord, empty_rec);
                    }
                }
            }
            self.formula_state.mark_cell_dirty(&canonical, origin);
        }
        Ok(())
    }

    /// Sets cell input and recalculates dirty/dependent formulas when `calc_mode == CalcMode::Auto`.
    pub fn set_cell_input(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        raw: &str,
    ) -> Result<Option<CellRecord>, GridError> {
        let coord = CellCoord::new(row, col)?;
        self.ensure_cell_editable(sheet, coord)?;
        let prev = self.set_cell_input_direct(sheet, row, col, raw)?;
        let canonical = self.sheet(sheet)?.name().to_string();
        let _ = self.apply_table_edit_side_effects(&canonical, &[coord], &mut None)?;
        if self.options.calc_mode == CalcMode::Manual {
            // P66-T02: Only evaluate newly entered formulas when the stored cell actually carries a
            // formula (`"@"` Text-formatted cells store `"=..."` verbatim as `SharedText`).
            let is_stored_formula = self
                .sheet(&canonical)
                .ok()
                .and_then(|s| s.get_record(coord))
                .is_some_and(|c| c.formula.is_some());
            if is_stored_formula {
                crate::formula::eval_single_formula_on_manual_entry(self, &canonical, coord);
            }
        } else {
            self.eval_if_auto();
        }
        Ok(prev)
    }

    /// Marks a cell dirty for incremental formula dependency sync and recalculation.
    pub fn mark_cell_dirty(&mut self, sheet: &str, coord: CellCoord) {
        self.formula_state.mark_cell_dirty(sheet, coord);
    }

    pub(crate) fn mark_spill_blockers_in_rect(
        &mut self,
        sheet: &str,
        tl: CellCoord,
        br: CellCoord,
    ) -> Result<(), GridError> {
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[idx].name().to_string();
        let canonical_low = canonical.to_lowercase();

        let min_r = tl.row.min(br.row);
        let max_r = tl.row.max(br.row);
        let min_c = tl.col.min(br.col);
        let max_c = tl.col.max(br.col);

        let rect_tl = CellCoord {
            row: min_r,
            col: min_c,
        };
        let rect_br = CellCoord {
            row: max_r,
            col: max_c,
        };

        let overlapping_origins: Vec<CellCoord> = self.sheets[idx]
            .spill_origins()
            .iter()
            .filter_map(|(&origin, &(rows, cols))| {
                let s_br = CellCoord {
                    row: origin.row + rows.saturating_sub(1),
                    col: origin.col + cols.saturating_sub(1),
                };
                super::sheet::ranges_overlap((origin, s_br), (rect_tl, rect_br)).then_some(origin)
            })
            .collect();

        for origin in overlapping_origins {
            self.formula_state.mark_cell_dirty(&canonical, origin);
        }
        self.formula_state
            .wake_spill_watchers_in_rect(&canonical_low, rect_tl, rect_br);
        Ok(())
    }

    /// Batch-inserts raw values or formulas on `sheet` without per-cell sheet lookups or undo bloat,
    /// then recalculates if `calc_mode == CalcMode::Auto`.
    pub fn set_cells_bulk<S: AsRef<str>>(
        &mut self,
        sheet: &str,
        entries: &[(u32, u16, S)],
    ) -> Result<usize, GridError> {
        let count = self.set_cells_bulk_raw(sheet, entries)?;
        self.eval_if_auto();
        Ok(count)
    }

    /// Batch-inserts raw values or formulas on `sheet` without triggering evaluation.
    pub fn set_cells_bulk_raw<S: AsRef<str>>(
        &mut self,
        sheet: &str,
        entries: &[(u32, u16, S)],
    ) -> Result<usize, GridError> {
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        if entries.is_empty() {
            return Ok(0);
        }

        let check_prot = !self.protection_bypass
            && self.sheets[idx]
                .sheet_protection()
                .is_some_and(|sp| sp.sheet);
        for &(row, col, _) in entries {
            let coord = CellCoord::new(row, col)?;
            if check_prot {
                let ws = &self.sheets[idx];
                let locked = self
                    .styles
                    .get(ws.effective_style_id(coord))
                    .protection
                    .locked;
                if locked && !ws.is_coord_in_unlocked_protected_range(coord) {
                    return Err(GridError::SheetProtected(format!(
                        "cell {} on sheet '{}' is protected",
                        coord.to_a1(),
                        ws.name()
                    )));
                }
            }
        }

        let canonical = self.sheets[idx].name().to_string();
        let sheet_arc = self.formula_state.intern_sheet(&canonical);
        let has_spills = !self.sheets[idx].spill_targets().is_empty();
        let has_tables = !self.sheets[idx].tables().is_empty();
        let mut edited_coords = if has_tables {
            Vec::with_capacity(entries.len())
        } else {
            Vec::new()
        };

        for (row, col, raw_val) in entries {
            let coord = CellCoord {
                row: *row,
                col: *col,
            };
            if has_tables {
                edited_coords.push(coord);
            }
            if has_spills {
                if let Some(origin) = self.sheets[idx].detach_spill_ghost(coord) {
                    self.formula_state.mark_cell_dirty_arc(&sheet_arc, origin);
                }
            }
            let raw = raw_val.as_ref();
            let prior_style_id = self.sheets[idx]
                .get_record(coord)
                .map_or(0, |rec| rec.style_id);
            let eff_style_id = self.sheets[idx].effective_style_id(coord);
            let next =
                self.parse_input_preserving_style_with_effective(raw, prior_style_id, eff_style_id);
            let new_has_formula = next.as_ref().is_some_and(|r| r.formula.is_some());
            let prev = self.sheets[idx].set_record(coord, next);
            let prev_has_formula = prev.as_ref().is_some_and(|r| r.formula.is_some());
            if new_has_formula || prev_has_formula {
                self.formula_state.mark_cell_dirty_arc(&sheet_arc, coord);
            } else {
                self.formula_state
                    .dirty_cells
                    .insert((Arc::clone(&sheet_arc), coord));
            }
        }
        if has_tables {
            self.apply_table_edit_side_effects(&canonical, &edited_coords, &mut None)?;
        }
        Ok(entries.len())
    }

    pub fn set_parallel_recalc(&mut self, enabled: bool) {
        self.parallel_recalc = enabled;
    }

    pub fn is_parallel_recalc_enabled(&self) -> bool {
        self.parallel_recalc
    }

    pub fn set_parallel_recalc_threshold(&mut self, threshold: usize) {
        self.parallel_recalc_threshold = threshold.max(1);
    }

    pub fn parallel_recalc_threshold(&self) -> usize {
        self.parallel_recalc_threshold
    }

    pub fn last_recalc_ms(&self) -> f64 {
        self.last_recalc_ms
    }

    pub fn last_recalc_threads(&self) -> usize {
        self.last_recalc_threads
    }

    pub fn last_eval_cell_count(&self) -> usize {
        self.last_eval_cell_count
    }

    pub fn formula_cell_count(&self) -> usize {
        self.sheets.iter().map(Worksheet::formula_cell_count).sum()
    }

    pub(crate) fn record_recalc_metrics(
        &mut self,
        elapsed_ms: f64,
        threads: usize,
        eval_cell_count: usize,
    ) {
        self.last_recalc_ms = elapsed_ms;
        self.last_recalc_threads = threads.max(1);
        self.last_eval_cell_count = eval_cell_count;
    }

    /// Forces a full topological recalculation across all formulas and data tables in the workbook.
    pub fn recalculate(&mut self) {
        self.formula_state.mark_all_dirty();
        eval_workbook_dirty(self);
        if !self.formula_state.in_data_table_eval {
            self.recalc_data_tables_if_any();
        }
    }

    pub(crate) fn recalc_data_tables_if_any(&mut self) {
        let has_any = self.sheets.iter().any(|s| !s.data_tables().is_empty());
        if !has_any || self.formula_state.in_data_table_eval {
            return;
        }
        self.formula_state.in_data_table_eval = true;
        let mut any_changed = false;
        let sheet_count = self.sheets.len();
        for s_idx in 0..sheet_count {
            let specs = self.sheets[s_idx].data_tables().to_vec();
            if specs.is_empty() {
                continue;
            }
            let s_name = self.sheets[s_idx].name().to_string();
            for dt in specs {
                if let Ok(results) =
                    crate::grid::data_tools::eval_data_table_on_workbook(self, s_idx, &dt)
                {
                    let mut updates: Vec<(CellCoord, CellRecord)> =
                        Vec::with_capacity(results.len());
                    for (coord, val) in results {
                        let style_id = self.sheets[s_idx]
                            .get_record(coord)
                            .map(|r| r.style_id)
                            .unwrap_or(0);
                        let changed = self.sheets[s_idx]
                            .get_record(coord)
                            .map(|r| r.value != val || r.formula.is_some())
                            .unwrap_or(!matches!(val, StoredValue::Empty));
                        if changed {
                            any_changed = true;
                            self.formula_state.mark_cell_dirty(&s_name, coord);
                        }
                        updates.push((
                            coord,
                            CellRecord {
                                value: val,
                                formula: None,
                                style_id,
                                array: Default::default(),
                            },
                        ));
                    }
                    let ws = &mut self.sheets[s_idx];
                    for (coord, rec) in updates {
                        if rec.is_empty() {
                            ws.set_record(coord, None);
                        } else {
                            ws.set_record(coord, Some(rec));
                        }
                    }
                }
            }
        }
        if any_changed {
            eval_workbook_dirty(self);
        }
        self.formula_state.in_data_table_eval = false;
    }

    pub fn has_circular_ref(&self, sheet: &str, row: u32, col: u16) -> Result<bool, GridError> {
        let coord = CellCoord::new(row, col)?;
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical_low = self.sheets[idx].name().to_lowercase();
        Ok(self
            .formula_state
            .circular_cells
            .contains(&(Arc::from(canonical_low), coord)))
    }

    pub fn last_eval_count(&self, sheet: &str, row: u32, col: u16) -> Result<usize, GridError> {
        let coord = CellCoord::new(row, col)?;
        let idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical_low = self.sheets[idx].name().to_lowercase();
        Ok(self
            .formula_state
            .last_eval_counts
            .get(&(Arc::from(canonical_low), coord))
            .copied()
            .unwrap_or(0))
    }

    pub(crate) fn sheets(&self) -> &[Worksheet] {
        &self.sheets
    }

    pub(crate) fn sheet_by_index(&self, idx: usize) -> &Worksheet {
        &self.sheets[idx]
    }

    pub(crate) fn sheet_by_index_mut(&mut self, idx: usize) -> &mut Worksheet {
        &mut self.sheets[idx]
    }

    pub(crate) fn sheets_mut(&mut self) -> &mut Vec<Worksheet> {
        &mut self.sheets
    }

    pub(crate) fn defined_names_mut(&mut self) -> &mut Vec<DefinedName> {
        &mut self.defined_names
    }

    pub(crate) fn charts_mut(&mut self) -> &mut Vec<ChartSpec> {
        &mut self.charts
    }

    pub(crate) fn pivot_tables_mut(&mut self) -> &mut Vec<PivotTable> {
        &mut self.pivot_tables
    }

    pub(crate) fn pivot_caches_mut(&mut self) -> &mut Vec<PivotCache> {
        &mut self.pivot_caches
    }

    pub(crate) fn value_to_stored(&self, value: CellValue) -> StoredValue {
        match value {
            CellValue::Empty => StoredValue::Empty,
            CellValue::Number(n) => StoredValue::Number(if n == 0.0 { 0.0 } else { n }),
            CellValue::Text(s) => StoredValue::InlineText(s),
            CellValue::Bool(b) => StoredValue::Bool(b),
            CellValue::Error(e) => StoredValue::Error(e),
        }
    }

    pub(crate) fn get_cell_value_by_index(
        &self,
        sheet_idx: usize,
        row: u32,
        col: u16,
    ) -> CellValue {
        let coord = CellCoord { row, col };
        match self.sheets[sheet_idx].get_record(coord) {
            Some(rec) => self.resolve_value(&rec.value),
            None => CellValue::Empty,
        }
    }

    pub(crate) fn formula_state(&self) -> &FormulaEngineState {
        &self.formula_state
    }

    pub(crate) fn formula_state_mut(&mut self) -> &mut FormulaEngineState {
        &mut self.formula_state
    }

    pub fn trace_precedents(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Vec<AuditRect>, GridError> {
        trace_precedents(self, sheet, row, col)
    }

    pub fn trace_dependents(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Vec<AuditRect>, GridError> {
        trace_dependents(self, sheet, row, col)
    }

    pub fn evaluate_formula_steps(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Vec<(String, usize, usize, String)>, GridError> {
        evaluate_formula_steps(self, sheet, row, col)
    }

    pub fn eval_defined_name_preview(
        &self,
        name: &str,
        scope: Option<&str>,
        active_sheet: &str,
    ) -> String {
        eval_defined_name_preview(self, name, scope, active_sheet)
    }

    pub fn evaluate_expression(&self, sheet: &str, expr_str: &str) -> Result<EvalValue, GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        Ok(evaluate_formula_expression(self, &canonical, expr_str))
    }

    pub fn call_worksheet_function(
        &self,
        sheet: &str,
        func_name: &str,
        args: &[Option<Expr>],
    ) -> Result<EvalValue, GridError> {
        let canonical = self.sheet(sheet)?.name().to_string();
        Ok(eval_worksheet_function_call(
            self, &canonical, func_name, args,
        ))
    }

    pub fn find_end_coord(
        &self,
        sheet: &str,
        start: CellCoord,
        dir: EndDirection,
    ) -> Result<CellCoord, GridError> {
        self.sheet(sheet)?.find_end_coord(start, dir)
    }

    // ------------------------------------------------------------------------
    // Phase 8 Task 2: VBA Project & Sandboxed UDFs + Native XLL Add-Ins
    // ------------------------------------------------------------------------

    pub fn set_vba_project(&mut self, project: Option<VbaProjectInfo>) {
        if let Some(ref old) = self.vba_project {
            for m in &old.modules {
                for p in &m.procedures {
                    self.formula_state.mark_defined_name_dirty(&p.name);
                }
            }
        }
        if let Some(ref new_p) = project {
            for m in &new_p.modules {
                for p in &m.procedures {
                    self.formula_state.mark_defined_name_dirty(&p.name);
                }
            }
        }
        self.vba_project = project;
    }

    pub fn vba_project_info(&self) -> Option<&VbaProjectInfo> {
        self.vba_project.as_ref()
    }

    pub fn list_vba_modules(&self) -> Vec<&VbaModuleInfo> {
        self.vba_project
            .as_ref()
            .map_or_else(Vec::new, |p| p.modules.iter().collect())
    }

    pub fn get_vba_module_source(&self, name: &str) -> Result<String, GridError> {
        let proj = self
            .vba_project
            .as_ref()
            .ok_or_else(|| GridError::VbaError("no VBA project in workbook".into()))?;
        proj.find_module(name)
            .map(|m| m.source.clone())
            .ok_or_else(|| GridError::VbaError(format!("VBA module '{name}' not found")))
    }

    pub fn set_vba_source_module(
        &mut self,
        name: &str,
        kind: VbaModuleKind,
        source: &str,
    ) -> Result<(), GridError> {
        let trimmed = name.trim();
        if trimmed.is_empty() {
            return Err(GridError::VbaError(
                "VBA module name cannot be empty".into(),
            ));
        }
        let (attributes, clean_no_attr) = separate_vb_attributes(source);
        let (parsed_userform_spec, clean_source) = if kind == VbaModuleKind::UserForm {
            crate::vba::split_userform_designer_and_code(trimmed, &clean_no_attr)
        } else {
            (None, clean_no_attr)
        };
        let procedures = extract_vba_procedures(&clean_source);

        let proj = self.vba_project.get_or_insert_with(|| VbaProjectInfo {
            project_name: "VBAProject".to_string(),
            sys_kind: 3,
            lcid: 0x0409,
            codepage: 1252,
            doc_string: String::new(),
            references: Vec::new(),
            modules: Vec::new(),
            removed_modules: Vec::new(),
            parse_error: None,
        });
        if let Some(existing) = proj
            .modules
            .iter_mut()
            .find(|m| m.name.eq_ignore_ascii_case(trimmed))
        {
            for p in &existing.procedures {
                self.formula_state.mark_defined_name_dirty(&p.name);
            }
            existing.kind = kind;
            existing.source = clean_source;
            existing.attributes = attributes;
            existing.procedures = procedures.clone();
            if parsed_userform_spec.is_some() {
                existing.userform_spec = parsed_userform_spec;
                existing.raw_source = source.to_string();
            } else if kind == VbaModuleKind::UserForm {
                if let Some(ref spec_ref) = existing.userform_spec {
                    existing.raw_source =
                        crate::vba::format_vba_userform_frm(spec_ref, &existing.source);
                } else {
                    let blank = crate::vba::VbaUserFormSpec {
                        name: trimmed.to_string(),
                        caption: trimmed.to_string(),
                        width: 340,
                        height: 220,
                        controls: Vec::new(),
                    };
                    existing.raw_source =
                        crate::vba::format_vba_userform_frm(&blank, &existing.source);
                    existing.userform_spec = Some(blank);
                }
            } else {
                existing.userform_spec = None;
                existing.raw_source = source.to_string();
            }
            existing.user_edited = true;
            proj.removed_modules
                .retain(|r| !r.eq_ignore_ascii_case(trimmed));
        } else {
            let has_frm_hdr = parsed_userform_spec.is_some();
            let userform_spec = if kind == VbaModuleKind::UserForm {
                parsed_userform_spec.or_else(|| {
                    Some(crate::vba::VbaUserFormSpec {
                        name: trimmed.to_string(),
                        caption: trimmed.to_string(),
                        width: 340,
                        height: 220,
                        controls: Vec::new(),
                    })
                })
            } else {
                None
            };
            let raw_source = if let Some(ref sp) = userform_spec {
                if has_frm_hdr {
                    source.to_string()
                } else {
                    crate::vba::format_vba_userform_frm(sp, &clean_source)
                }
            } else {
                source.to_string()
            };
            proj.modules.push(VbaModuleInfo {
                name: trimmed.to_string(),
                stream_name: trimmed.to_string(),
                kind,
                text_offset: 0,
                source: clean_source,
                raw_source,
                attributes,
                procedures: procedures.clone(),
                userform_spec,
                user_edited: true,
            });
            proj.removed_modules
                .retain(|r| !r.eq_ignore_ascii_case(trimmed));
        }
        for p in &procedures {
            self.formula_state.mark_defined_name_dirty(&p.name);
        }
        self.eval_if_auto();
        Ok(())
    }

    pub fn remove_vba_module(&mut self, name: &str) -> Result<(), GridError> {
        let Some(proj) = self.vba_project.as_mut() else {
            return Err(GridError::VbaError(format!(
                "VBA module '{name}' not found"
            )));
        };
        let Some(idx) = proj
            .modules
            .iter()
            .position(|m| m.name.eq_ignore_ascii_case(name))
        else {
            return Err(GridError::VbaError(format!(
                "VBA module '{name}' not found"
            )));
        };
        let removed = proj.modules.remove(idx);
        if !removed.user_edited
            && !proj
                .removed_modules
                .iter()
                .any(|x| x.eq_ignore_ascii_case(&removed.name))
        {
            proj.removed_modules.push(removed.name.clone());
        }
        for p in &removed.procedures {
            self.formula_state.mark_defined_name_dirty(&p.name);
        }
        self.eval_if_auto();
        Ok(())
    }

    pub fn has_vba_udf(&self, name: &str) -> bool {
        self.vba_project
            .as_ref()
            .is_some_and(|p| p.has_callable_function(name))
    }

    pub fn has_vba_module_proc(&self, module_name: &str, proc_name: &str) -> bool {
        self.vba_project.as_ref().is_some_and(|p| {
            p.find_module(module_name).is_some_and(|m| {
                m.procedures
                    .iter()
                    .any(|pr| pr.name.eq_ignore_ascii_case(proc_name))
            })
        })
    }

    pub fn set_vba_userform_spec(
        &mut self,
        name: &str,
        spec: crate::vba::VbaUserFormSpec,
    ) -> Result<(), GridError> {
        let trimmed = name.trim();
        if trimmed.is_empty() {
            return Err(GridError::VbaError("UserForm name cannot be empty".into()));
        }
        if self.vba_project.is_none() {
            self.set_vba_source_module(trimmed, VbaModuleKind::UserForm, "")?;
        }
        let Some(proj) = self.vba_project.as_mut() else {
            return Err(GridError::VbaError("VBA project not initialized".into()));
        };
        if let Some(existing) = proj
            .modules
            .iter_mut()
            .find(|m| m.name.eq_ignore_ascii_case(trimmed))
        {
            existing.kind = VbaModuleKind::UserForm;
            existing.raw_source = crate::vba::format_vba_userform_frm(&spec, &existing.source);
            existing.userform_spec = Some(spec);
            existing.user_edited = true;
        } else {
            let raw_source = crate::vba::format_vba_userform_frm(&spec, "");
            proj.modules.push(VbaModuleInfo {
                name: trimmed.to_string(),
                stream_name: trimmed.to_string(),
                kind: VbaModuleKind::UserForm,
                text_offset: 0,
                source: String::new(),
                raw_source,
                attributes: Vec::new(),
                procedures: Vec::new(),
                userform_spec: Some(spec),
                user_edited: true,
            });
        }
        Ok(())
    }

    pub fn format_vba_userform_source(&self, name: &str) -> Result<String, GridError> {
        let trimmed = name.trim();
        let proj = self
            .vba_project
            .as_ref()
            .ok_or_else(|| GridError::VbaError("no VBA project in workbook".into()))?;
        let m = proj
            .find_module(trimmed)
            .ok_or_else(|| GridError::VbaError(format!("VBA module '{trimmed}' not found")))?;
        if m.kind != VbaModuleKind::UserForm {
            return Err(GridError::VbaError(format!(
                "VBA module '{trimmed}' is not a UserForm"
            )));
        }
        let spec = m
            .userform_spec
            .clone()
            .unwrap_or_else(|| crate::vba::VbaUserFormSpec {
                name: m.name.clone(),
                caption: m.name.clone(),
                width: 340,
                height: 220,
                controls: Vec::new(),
            });
        Ok(crate::vba::format_vba_userform_frm(&spec, &m.source))
    }

    pub fn eval_vba_function(
        &self,
        name: &str,
        args: &[EvalValue],
    ) -> Result<EvalValue, GridError> {
        let proj = self
            .vba_project
            .as_ref()
            .ok_or_else(|| GridError::VbaError("no VBA project in workbook".into()))?;
        eval_vba_udf(proj, name, args)
    }

    pub fn eval_vba_function_opts(
        &self,
        name: &str,
        args: &[Option<EvalValue>],
    ) -> Result<EvalValue, GridError> {
        let proj = self
            .vba_project
            .as_ref()
            .ok_or_else(|| GridError::VbaError("no VBA project in workbook".into()))?;
        crate::vba::eval_vba_udf_opts(proj, name, args)
    }

    pub fn load_xll_addin(&mut self, path: impl AsRef<Path>) -> Result<XllAddinInfo, GridError> {
        let info = self.xll_host.load_addin(path.as_ref())?;
        for f in &info.functions {
            self.formula_state.mark_defined_name_dirty(&f.name);
        }
        self.eval_if_auto();
        Ok(info)
    }

    pub fn unload_xll_addin(&mut self, path_or_name: &str) -> Result<(), GridError> {
        let removed_names = self.xll_host.unload_addin(path_or_name)?;
        for nm in &removed_names {
            self.formula_state.mark_defined_name_dirty(nm);
        }
        self.eval_if_auto();
        Ok(())
    }

    pub fn list_xll_addins(&self) -> Vec<XllAddinInfo> {
        self.xll_host.list_addins()
    }

    pub fn has_xll_udf(&self, name: &str) -> bool {
        self.xll_host.has_function(name)
    }

    pub fn is_udf_volatile(&self, name: &str) -> bool {
        self.xll_host.is_volatile(name)
    }

    pub fn is_xll_thread_safe(&self, name: &str) -> bool {
        self.xll_host.is_thread_safe(name)
    }

    pub fn has_non_thread_safe_xll(&self) -> bool {
        self.xll_host.has_non_thread_safe_function()
    }

    pub(crate) fn invoke_xll_udf_from_eval(
        &self,
        name: &str,
        args: &[Option<EvalValue>],
        ctx: &EvalContext<'_>,
    ) -> EvalValue {
        self.xll_host.invoke_function(name, args, ctx)
    }

    pub(crate) fn set_formula_evaluated_value(
        &mut self,
        sheet_idx: usize,
        coord: CellCoord,
        value: CellValue,
    ) {
        let stored = match value {
            CellValue::Empty => StoredValue::Empty,
            CellValue::Number(n) => StoredValue::Number(if n == 0.0 { 0.0 } else { n }),
            CellValue::Text(s) => StoredValue::InlineText(s),
            CellValue::Bool(b) => StoredValue::Bool(b),
            CellValue::Error(e) => StoredValue::Error(e),
        };
        if let Some(rec) = self.sheets[sheet_idx].get_record_mut(coord) {
            rec.value = stored;
        }
    }

    pub fn get_cell_value(&self, sheet: &str, row: u32, col: u16) -> Result<CellValue, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        Ok(match ws.get_record(coord) {
            Some(rec) => self.resolve_value(&rec.value),
            None => CellValue::Empty,
        })
    }

    pub fn get_cell_display(&self, sheet: &str, row: u32, col: u16) -> Result<String, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        Ok(ws
            .get_record(coord)
            .map(|rec| self.record_display_and_color_at(ws, coord, rec).0)
            .unwrap_or_default())
    }

    pub fn get_cell_style_id(&self, sheet: &str, row: u32, col: u16) -> Result<u32, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        Ok(ws.effective_style_id(coord))
    }

    pub fn get_cell_style(&self, sheet: &str, row: u32, col: u16) -> Result<&CellStyle, GridError> {
        let sid = self.get_cell_style_id(sheet, row, col)?;
        Ok(self.styles.get(sid))
    }

    pub fn get_cell_style_json(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<String, GridError> {
        let sid = self.get_cell_style_id(sheet, row, col)?;
        Ok(self.styles.get_json(sid))
    }

    pub fn get_cell_raw(&self, sheet: &str, row: u32, col: u16) -> Result<String, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        if let Some(dt) = ws.data_table_at(coord) {
            return Ok(dt.to_table_formula_braced());
        }
        Ok(ws
            .get_record(coord)
            .map(|rec| self.record_raw(rec))
            .unwrap_or_default())
    }

    pub fn get_cell_formula(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Option<String>, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        if let Some(dt) = ws.data_table_at(coord) {
            return Ok(Some(dt.to_table_formula_braced()));
        }
        Ok(ws.get_record(coord).and_then(|rec| rec.formula.clone()))
    }

    /// Visits non-empty content cells in `[r0..=r1, c0..=c1]` in deterministic row-major order,
    /// returning `(row, col, display_string, numeric_value_excluding_bool)`.
    pub fn iter_non_empty_cells(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Result<Vec<NonEmptyCellEntry>, GridError> {
        let _ = CellCoord::new(r0, c0)?;
        let _ = CellCoord::new(r1, c1)?;
        let ws = self.sheet(sheet)?;
        if r0 > r1 || c0 > c1 {
            return Ok(Vec::new());
        }
        let mut out = Vec::new();
        let _ = ws.visit_range_non_empty(r0, r1, c0, c1, |coord, rec| {
            let (display, _) = self.record_display_and_color_at(ws, coord, rec);
            let num = match rec.value {
                StoredValue::Number(n) => Some(n),
                _ => None,
            };
            out.push((coord.row, coord.col, display, num));
            ControlFlow::<()>::Continue(())
        });
        Ok(out)
    }

    /// The formatted text of a cell without regard to the width of its column (no `####`).
    pub(crate) fn cell_text_unfitted(
        &self,
        sheet: &str,
        coord: CellCoord,
    ) -> Result<Option<String>, GridError> {
        let ws = self.sheet(sheet)?;
        Ok(ws.get_record(coord).map(|rec| {
            let style_id = if rec.style_id != 0 {
                rec.style_id
            } else {
                ws.effective_style_id(coord)
            };
            format_record_display_with_style(
                rec,
                style_id,
                (11, None),
                false,
                &self.styles,
                &self.sst,
                self.options.date_1904,
            )
            .0
        }))
    }

    /// Texts of the non-empty cells for text files: the number format applies, the column width
    /// does not (no `####`, no rounded General numbers).
    pub(crate) fn export_cell_texts(
        &self,
        sheet: &str,
        r1: u32,
        c1: u16,
    ) -> Result<Vec<(u32, u16, String)>, GridError> {
        let ws = self.sheet(sheet)?;
        let mut out = Vec::new();
        let _ = ws.visit_range_non_empty(0, r1, 0, c1, |coord, rec| {
            let style_id = if rec.style_id != 0 {
                rec.style_id
            } else {
                ws.effective_style_id(coord)
            };
            let nf = &self.styles.get(style_id).num_format;
            let text = match rec.value {
                StoredValue::Number(n) if nf.is_empty() || nf.eq_ignore_ascii_case("general") => {
                    number_with_all_digits(n)
                }
                _ => {
                    format_record_display_with_style(
                        rec,
                        style_id,
                        (1, None),
                        false,
                        &self.styles,
                        &self.sst,
                        self.options.date_1904,
                    )
                    .0
                }
            };
            out.push((coord.row, coord.col, text));
            ControlFlow::<()>::Continue(())
        });
        Ok(out)
    }

    /// Visits all stored tile records (`!rec.is_empty()`, including empty styled cells) in
    /// `[r0..=r1, c0..=c1]` in deterministic row-major order, returning
    /// `(row, col, display, num_val, style_id, color_rgb, value_kind)`.
    pub fn iter_styled_cells(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Result<Vec<StyledCellEntry>, GridError> {
        let _ = CellCoord::new(r0, c0)?;
        let _ = CellCoord::new(r1, c1)?;
        let ws = self.sheet(sheet)?;
        if r0 > r1 || c0 > c1 {
            return Ok(Vec::new());
        }
        let mut out = Vec::new();
        let _ = ws.visit_range_records(r0, r1, c0, c1, |coord, rec| {
            let (display, color_rgb) = self.record_display_and_color_at(ws, coord, rec);
            let style_id = if rec.style_id != 0 {
                rec.style_id
            } else {
                ws.effective_style_id(coord)
            };
            let (num, value_kind) = match rec.value {
                StoredValue::Empty => (None, "empty"),
                StoredValue::Number(n) => (Some(n), "number"),
                StoredValue::SharedText(_) | StoredValue::InlineText(_) => (None, "text"),
                StoredValue::Bool(_) => (None, "bool"),
                StoredValue::Error(_) => (None, "error"),
            };
            out.push((
                coord.row, coord.col, display, num, style_id, color_rgb, value_kind,
            ));
            ControlFlow::<()>::Continue(())
        });
        Ok(out)
    }

    /// Returns sorted `(row, col)` coordinates of cells with explicit default-style (`0`) overrides
    /// inside `[r0..=r1, c0..=c1]`.
    pub fn iter_default_style_overrides(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Result<Vec<(u32, u16)>, GridError> {
        let _ = CellCoord::new(r0, c0)?;
        let _ = CellCoord::new(r1, c1)?;
        let ws = self.sheet(sheet)?;
        Ok(ws
            .iter_default_style_overrides(r0, c0, r1, c1)
            .into_iter()
            .map(|c| (c.row, c.col))
            .collect())
    }

    pub fn get_cell_comment(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Option<String>, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        Ok(ws.get_comment(coord).map(|c| c.text.clone()))
    }

    pub fn set_cell_comment(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        comment: Option<CellComment>,
    ) -> Result<Option<CellComment>, GridError> {
        let coord = CellCoord::new(row, col)?;
        self.ensure_sheet_permission(sheet, SheetPermission::EditObjects)?;
        let ws = self.sheet_mut(sheet)?;
        Ok(ws.set_comment(coord, comment))
    }

    pub fn get_cell_hyperlink(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Option<String>, GridError> {
        let coord = CellCoord::new(row, col)?;
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let ws = &self.sheets[s_idx];
        if let Some(target) = ws
            .get_hyperlink(coord)
            .map(CellHyperlink::effective_target)
            .filter(|s| !s.is_empty())
        {
            return Ok(Some(target));
        }
        let origin = ws.spill_origin_for(coord).unwrap_or(coord);
        if matches!(
            ws.get_record(coord)
                .map(|rec| self.resolve_value(&rec.value)),
            Some(CellValue::Error(_))
        ) {
            return Ok(None);
        }
        if let Some(formula) = ws.get_record(origin).and_then(|rec| rec.formula.as_deref()) {
            return Ok(
                crate::formula::functions_lookup_text::eval_hyperlink_formula_target(
                    self, s_idx, origin, coord, formula,
                ),
            );
        }
        Ok(None)
    }

    pub fn get_cell_hyperlink_struct(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Option<CellHyperlink>, GridError> {
        let coord = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        Ok(ws.get_hyperlink(coord).cloned())
    }

    pub fn list_cell_hyperlinks(
        &self,
        sheet: &str,
    ) -> Result<Vec<(CellCoord, CellHyperlink)>, GridError> {
        let ws = self.sheet(sheet)?;
        let mut items: Vec<(CellCoord, CellHyperlink)> = ws
            .hyperlinks()
            .iter()
            .map(|(&c, l)| (c, l.clone()))
            .collect();
        items.sort_by_key(|(c, _)| (c.row, c.col));
        Ok(items)
    }

    pub fn list_viewport_dynamic_hyperlinks(
        &self,
        sheet: &str,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Result<Vec<(u32, u16)>, GridError> {
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let ws = &self.sheets[s_idx];
        let mut coords = Vec::new();
        let _ = ws.visit_range_non_empty(r0, r1, c0, c1, |coord, rec| {
            let origin = ws.spill_origin_for(coord).unwrap_or(coord);
            let formula_opt = if origin == coord {
                rec.formula.as_deref()
            } else {
                ws.get_record(origin).and_then(|o| o.formula.as_deref())
            };
            if let Some(formula) = formula_opt {
                if !matches!(self.resolve_value(&rec.value), CellValue::Error(_))
                    && formula
                        .as_bytes()
                        .windows(9)
                        .any(|w| w.eq_ignore_ascii_case(b"HYPERLINK"))
                    && crate::formula::functions_lookup_text::eval_hyperlink_formula_target(
                        self, s_idx, origin, coord, formula,
                    )
                    .is_some()
                {
                    coords.push((coord.row, coord.col));
                }
            }
            ControlFlow::<()>::Continue(())
        });
        Ok(coords)
    }

    pub fn set_cell_hyperlink(
        &mut self,
        sheet: &str,
        row: u32,
        col: u16,
        link: Option<CellHyperlink>,
    ) -> Result<Option<CellHyperlink>, GridError> {
        let coord = CellCoord::new(row, col)?;
        self.ensure_sheet_permission(sheet, SheetPermission::InsertHyperlinks)?;
        self.ensure_cell_editable(sheet, coord)?;
        let ws = self.sheet_mut(sheet)?;
        Ok(ws.set_hyperlink(coord, link))
    }

    pub fn set_row_hidden(
        &mut self,
        sheet: &str,
        row: u32,
        hidden: bool,
    ) -> Result<bool, GridError> {
        self.ensure_sheet_permission(sheet, SheetPermission::FormatRows)?;
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[s_idx].name().to_string();
        let prev = self.sheets[s_idx].set_row_hidden(row, hidden)?;
        if prev != hidden {
            self.mark_row_visibility_dirty(&canonical, &[row]);
            self.eval_if_auto();
        }
        Ok(prev)
    }

    pub fn set_rows_hidden_range(
        &mut self,
        sheet: &str,
        start_row: u32,
        end_row: u32,
        hidden: bool,
    ) -> Result<(), GridError> {
        self.ensure_sheet_permission(sheet, SheetPermission::FormatRows)?;
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[s_idx].name().to_string();
        let changed = self.sheets[s_idx].set_rows_hidden_range(start_row, end_row, hidden)?;
        if changed {
            self.mark_row_visibility_range_dirty(&canonical, start_row, end_row);
            self.eval_if_auto();
        }
        Ok(())
    }

    pub fn set_cols_hidden_range(
        &mut self,
        sheet: &str,
        start_col: u16,
        end_col: u16,
        hidden: bool,
    ) -> Result<(), GridError> {
        self.ensure_sheet_permission(sheet, SheetPermission::FormatColumns)?;
        self.sheet_mut(sheet)?
            .set_cols_hidden_range(start_col, end_col, hidden)
    }

    pub fn is_row_hidden(&self, sheet: &str, row: u32) -> Result<bool, GridError> {
        self.sheet(sheet)?.is_row_hidden(row)
    }

    pub fn mark_row_visibility_range_dirty(&mut self, sheet: &str, start_row: u32, end_row: u32) {
        let Some(s_idx) = self.sheet_index(sheet) else {
            return;
        };
        let (s0, s1) = (start_row.min(end_row), start_row.max(end_row));
        let canonical = self.sheets[s_idx].name().to_string();
        let sheet_order_lower: Vec<String> = self
            .sheets
            .iter()
            .map(|s| s.name().to_lowercase())
            .collect();
        self.formula_state
            .mark_row_visibility_range_dirty(&canonical, s0, s1, &sheet_order_lower);
        let touched_tables: Vec<String> = self.sheets[s_idx]
            .tables()
            .iter()
            .filter(|tbl| tbl.range.0.row <= s1 && tbl.range.1.row >= s0)
            .map(|tbl| tbl.name.clone())
            .collect();
        for tname in touched_tables {
            self.formula_state.mark_table_dirty(&tname);
        }
    }

    /// Marks all formulas dependent on row visibility (e.g. `SUBTOTAL`/`AGGREGATE`/table totals)
    /// dirty for `rows` on `sheet`.
    pub fn mark_row_visibility_dirty(&mut self, sheet: &str, rows: &[u32]) {
        if rows.is_empty() {
            return;
        }
        let Some(s_idx) = self.sheet_index(sheet) else {
            return;
        };
        let canonical = self.sheets[s_idx].name().to_string();
        let sheet_order_lower: Vec<String> = self
            .sheets
            .iter()
            .map(|s| s.name().to_lowercase())
            .collect();
        self.formula_state
            .mark_row_visibility_dirty(&canonical, rows, &sheet_order_lower);
        let touched_tables: Vec<String> = self.sheets[s_idx]
            .tables()
            .iter()
            .filter(|tbl| {
                rows.iter()
                    .any(|&r| r >= tbl.range.0.row && r <= tbl.range.1.row)
            })
            .map(|tbl| tbl.name.clone())
            .collect();
        for tname in touched_tables {
            self.formula_state.mark_table_dirty(&tname);
        }
    }

    /// Recomputes `filter_hidden_rows` for `sheet` from all active AutoFilters (sheet + tables),
    /// preserving `manual_hidden_rows`, and marks affected `SUBTOTAL`/`AGGREGATE`/table totals dirty.
    pub fn recompute_sheet_filter_hidden_rows(
        &mut self,
        sheet: &str,
    ) -> Result<Vec<u32>, GridError> {
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[s_idx].name().to_string();
        let old_filtered = self.sheets[s_idx].filter_hidden_rows().clone();

        let mut new_filtered = std::collections::HashSet::new();
        {
            let ws = &self.sheets[s_idx];
            if let Some(af) = ws.auto_filter() {
                new_filtered.extend(compute_filter_hidden_rows_for_state(
                    ws,
                    af,
                    &self.styles,
                    &self.sst,
                    &self.options,
                ));
            }
            for tbl in ws.tables() {
                if let Some(af) = &tbl.auto_filter {
                    new_filtered.extend(compute_filter_hidden_rows_for_state(
                        ws,
                        af,
                        &self.styles,
                        &self.sst,
                        &self.options,
                    ));
                }
            }
        }

        let mut changed_rows: Vec<u32> = old_filtered
            .symmetric_difference(&new_filtered)
            .copied()
            .collect();
        changed_rows.sort_unstable();

        self.sheets[s_idx].set_filter_hidden_rows(new_filtered);
        if !changed_rows.is_empty() {
            self.mark_row_visibility_dirty(&canonical, &changed_rows);
        }
        Ok(changed_rows)
    }

    /// Reconciles loaded OOXML `<row hidden="1">` rows with active `<autoFilter>` rules on open
    /// so clearing an AutoFilter immediately unhides filtered rows while preserving manual hides.
    pub(crate) fn reconcile_loaded_filter_hidden_rows(&mut self) {
        for s_idx in 0..self.sheets.len() {
            let mut active_filters = Vec::new();
            if let Some(af) = self.sheets[s_idx].auto_filter() {
                if !af.columns.is_empty() {
                    active_filters.push(af.clone());
                }
            }
            for tbl in self.sheets[s_idx].tables() {
                if let Some(af) = &tbl.auto_filter {
                    if !af.columns.is_empty() {
                        active_filters.push(af.clone());
                    }
                }
            }
            if active_filters.is_empty() {
                continue;
            }
            let mut to_promote: Vec<u32> = Vec::new();
            {
                let ws = &self.sheets[s_idx];
                for af in &active_filters {
                    let hidden_by_rule = compute_filter_hidden_rows_for_state(
                        ws,
                        af,
                        &self.styles,
                        &self.sst,
                        &self.options,
                    );
                    for r in hidden_by_rule {
                        if ws.is_row_hidden(r).unwrap_or(false) {
                            to_promote.push(r);
                        }
                    }
                }
            }
            let ws_mut = &mut self.sheets[s_idx];
            for r in to_promote {
                ws_mut.promote_row_to_filter_hidden(r);
            }
        }
    }

    /// Returns unique values, Year/Month/Day hierarchy, blank count, colors, and active filter rule
    /// for column `col_id` of an active sheet or table AutoFilter.
    pub fn get_column_filter_options(
        &self,
        sheet: &str,
        col_id: u16,
        table_name: Option<&str>,
    ) -> Result<ColumnFilterOptions, GridError> {
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let ws = &self.sheets[s_idx];
        let af = match table_name {
            Some(tname) => {
                let tbl = ws
                    .table_by_name(tname)
                    .ok_or_else(|| GridError::TableNotFound(tname.to_string()))?;
                tbl.auto_filter.as_ref().ok_or_else(|| {
                    GridError::InvalidAutoFilterRange(format!(
                        "table '{}' has no AutoFilter",
                        tbl.name
                    ))
                })?
            }
            None => ws.auto_filter().ok_or_else(|| {
                GridError::InvalidAutoFilterRange(format!(
                    "sheet '{}' has no active AutoFilter",
                    ws.name()
                ))
            })?,
        };
        build_column_filter_options(self, s_idx, af, col_id)
    }

    pub fn set_col_hidden(
        &mut self,
        sheet: &str,
        col: u16,
        hidden: bool,
    ) -> Result<bool, GridError> {
        self.ensure_sheet_permission(sheet, SheetPermission::FormatColumns)?;
        self.sheet_mut(sheet)?.set_col_hidden(col, hidden)
    }

    pub fn is_col_hidden(&self, sheet: &str, col: u16) -> Result<bool, GridError> {
        self.sheet(sheet)?.is_col_hidden(col)
    }

    pub fn get_tab_color(&self, sheet: &str) -> Result<Option<u32>, GridError> {
        Ok(self.sheet(sheet)?.tab_color_rgb())
    }

    pub fn set_tab_color(
        &mut self,
        sheet: &str,
        rgb: Option<u32>,
    ) -> Result<Option<u32>, GridError> {
        self.ensure_sheet_contents_unlocked(sheet)?;
        self.sheet_mut(sheet)?.set_tab_color_rgb(rgb)
    }

    // ========================================================================
    // Excel Tables Helpers
    // ========================================================================

    pub fn next_table_id(&self) -> u32 {
        self.sheets
            .iter()
            .flat_map(|s| s.tables())
            .map(|t| t.id)
            .max()
            .unwrap_or(0)
            + 1
    }

    pub fn table_name_exists(&self, name: &str, ignore_id: Option<u32>) -> bool {
        self.sheets.iter().any(|s| {
            s.tables()
                .iter()
                .any(|t| Some(t.id) != ignore_id && t.name.eq_ignore_ascii_case(name))
        })
    }

    pub fn next_default_table_name(&self) -> String {
        let mut n = 1usize;
        loop {
            let cand = format!("Table{n}");
            if !self.table_name_exists(&cand, None) {
                return cand;
            }
            n += 1;
        }
    }

    pub fn find_table_by_name(&self, name: &str) -> Option<(usize, &ExcelTable)> {
        for (idx, ws) in self.sheets.iter().enumerate() {
            if let Some(tbl) = ws.table_by_name(name) {
                return Some((idx, tbl));
            }
        }
        None
    }

    pub fn list_tables(
        &self,
        sheet: Option<&str>,
    ) -> Result<Vec<(String, &ExcelTable)>, GridError> {
        let mut out = Vec::new();
        match sheet {
            Some(s) => {
                let ws = self.sheet(s)?;
                let name = ws.name().to_string();
                for tbl in ws.tables() {
                    out.push((name.clone(), tbl));
                }
            }
            None => {
                for ws in &self.sheets {
                    let name = ws.name().to_string();
                    for tbl in ws.tables() {
                        out.push((name.clone(), tbl));
                    }
                }
            }
        }
        Ok(out)
    }

    /// Colours of the theme of the file, in the order cells number them: paper before ink.
    pub fn theme_colors(&self) -> Option<Vec<u32>> {
        let mut all = self.ooxml_cache.as_ref()?.theme_palette.colors.to_vec();
        all.swap(0, 1);
        all.swap(2, 3);
        Some(all)
    }

    pub fn theme_accents(&self) -> Option<[u32; 6]> {
        self.ooxml_cache.as_ref().map(|c| {
            let col = &c.theme_palette.colors;
            [col[4], col[5], col[6], col[7], col[8], col[9]]
        })
    }

    pub fn get_table_cell_visual(
        &self,
        sheet: &str,
        row: u32,
        col: u16,
    ) -> Result<Option<TableCellVisual>, GridError> {
        let _ = CellCoord::new(row, col)?;
        let ws = self.sheet(sheet)?;
        let accents = self.theme_accents();
        Ok(ws
            .table_at(row, col)
            .and_then(|t| t.cell_visual(row, col, accents.as_ref())))
    }

    pub(crate) fn mark_formulas_in_rect_dirty(
        &mut self,
        sheet: &str,
        tl: CellCoord,
        br: CellCoord,
    ) {
        let Some(idx) = self.sheet_index(sheet) else {
            return;
        };
        let canonical = self.sheets[idx].name().to_string();
        let mut coords = Vec::new();
        let _ = self.sheets[idx].visit_range_non_empty(
            tl.row.min(br.row),
            tl.row.max(br.row),
            tl.col.min(br.col),
            tl.col.max(br.col),
            |coord, rec| {
                if rec.formula.is_some() {
                    coords.push(coord);
                }
                ControlFlow::<()>::Continue(())
            },
        );
        for coord in coords {
            self.formula_state.mark_cell_dirty(&canonical, coord);
        }
    }

    /// Follows a renamed sheet in cells, tables, conditional formats, validation and links.
    fn rename_sheet_in_formulas(&mut self, old_name: &str, new_name: &str) {
        let rename = |f: &str| rewrite_sheet_prefix_in_formula(f, old_name, new_name);
        for ws in &mut self.sheets {
            let s_name = ws.name().to_string();
            let cells: Vec<(CellCoord, CellRecord)> = ws
                .iter_non_empty()
                .filter_map(|(coord, rec)| {
                    let old = rec.formula.as_deref()?;
                    let next = rename(old);
                    (next != old).then(|| {
                        let mut rec = rec.clone();
                        rec.formula = Some(next);
                        (coord, rec)
                    })
                })
                .collect();
            for (coord, rec) in cells {
                ws.set_record(coord, Some(rec));
                self.formula_state.mark_cell_dirty(&s_name, coord);
            }
            for tbl in ws.tables_mut() {
                for col in &mut tbl.columns {
                    for f in [&mut col.calculated_column_formula, &mut col.totals_formula]
                        .into_iter()
                        .flatten()
                    {
                        *f = rename(f);
                    }
                }
            }
            if !ws.cf_rules().is_empty() {
                let mut rules = ws.cf_rules().to_vec();
                for rule in &mut rules {
                    super::cf::rename_sheet_in_rule(&mut rule.kind, old_name, new_name);
                }
                if rules != ws.cf_rules() {
                    ws.set_cf_rules(rules);
                }
            }
            if !ws.validation_rules().is_empty() {
                let mut rules = ws.validation_rules().to_vec();
                for rule in &mut rules {
                    let typed_list = rule.dv_type == ValidationType::List;
                    for f in [&mut rule.formula1, &mut rule.formula2]
                        .into_iter()
                        .flatten()
                    {
                        if !typed_list || f.trim_start().starts_with('=') {
                            *f = rename(f);
                        }
                    }
                }
                if rules != ws.validation_rules() {
                    ws.set_validation_rules(rules);
                }
            }
            let links: Vec<(CellCoord, CellHyperlink)> = ws
                .hyperlinks()
                .iter()
                .filter_map(|(&coord, link)| {
                    let old = link.location.as_deref()?;
                    let next = rename(old);
                    (next != old).then(|| {
                        let mut link = link.clone();
                        link.location = Some(next);
                        (coord, link)
                    })
                })
                .collect();
            for (coord, link) in links {
                ws.set_hyperlink(coord, Some(link));
            }
        }
    }

    pub(crate) fn rewrite_formulas_for_table_rename(
        &mut self,
        old_name: &str,
        new_name: &str,
        capture: &mut Option<&mut Vec<(String, CellCoord, Option<CellRecord>)>>,
    ) {
        let mut updates: Vec<(usize, String, CellCoord, CellRecord, String)> = Vec::new();
        for (s_idx, ws) in self.sheets.iter().enumerate() {
            let s_name = ws.name().to_string();
            for (coord, rec) in ws.iter_non_empty() {
                if let Some(ref f_str) = rec.formula {
                    let rewritten = rewrite_structured_ref_table_name(f_str, old_name, new_name);
                    if rewritten != *f_str {
                        updates.push((s_idx, s_name.clone(), coord, rec.clone(), rewritten));
                    }
                }
            }
        }
        for (s_idx, s_name, coord, old_rec, rewritten) in updates {
            if let Some(cap) = capture.as_deref_mut() {
                record_capture_once(cap, &s_name, coord, Some(old_rec.clone()));
            }
            let mut next = old_rec;
            next.formula = Some(rewritten);
            self.sheets[s_idx].set_record(coord, Some(next));
            self.formula_state.mark_cell_dirty(&s_name, coord);
        }

        // Also rewrite table column calculated/totals formulas
        for ws in &mut self.sheets {
            for tbl in ws.tables_mut() {
                for col in &mut tbl.columns {
                    if let Some(ref cf) = col.calculated_column_formula {
                        let rw = rewrite_structured_ref_table_name(cf, old_name, new_name);
                        if rw != *cf {
                            col.calculated_column_formula = Some(rw);
                        }
                    }
                    if let Some(ref tf) = col.totals_formula {
                        let rw = rewrite_structured_ref_table_name(tf, old_name, new_name);
                        if rw != *tf {
                            col.totals_formula = Some(rw);
                        }
                    }
                }
            }
        }
    }

    pub(crate) fn rewrite_formulas_for_column_rename(
        &mut self,
        table_sheet: &str,
        table_name: &str,
        table_range: (CellCoord, CellCoord),
        rename_pair: (&str, &str),
        capture: &mut Option<&mut Vec<(String, CellCoord, Option<CellRecord>)>>,
    ) {
        let (old_col, new_col) = rename_pair;
        let mut updates: Vec<(usize, String, CellCoord, CellRecord, String)> = Vec::new();
        for (s_idx, ws) in self.sheets.iter().enumerate() {
            let s_name = ws.name().to_string();
            let same_sheet = s_name.eq_ignore_ascii_case(table_sheet);
            for (coord, rec) in ws.iter_non_empty() {
                if let Some(ref f_str) = rec.formula {
                    let in_table = same_sheet
                        && coord.row >= table_range.0.row
                        && coord.row <= table_range.1.row
                        && coord.col >= table_range.0.col
                        && coord.col <= table_range.1.col;
                    let rewritten = rewrite_structured_ref_column_name(
                        f_str, in_table, table_name, old_col, new_col,
                    );
                    if rewritten != *f_str {
                        updates.push((s_idx, s_name.clone(), coord, rec.clone(), rewritten));
                    }
                }
            }
        }
        for (s_idx, s_name, coord, old_rec, rewritten) in updates {
            if let Some(cap) = capture.as_deref_mut() {
                record_capture_once(cap, &s_name, coord, Some(old_rec.clone()));
            }
            let mut next = old_rec;
            next.formula = Some(rewritten);
            self.sheets[s_idx].set_record(coord, Some(next));
            self.formula_state.mark_cell_dirty(&s_name, coord);
        }

        if let Ok(ws) = self.sheet_mut(table_sheet) {
            if let Some(tbl) = ws.table_by_name_mut(table_name) {
                for col in &mut tbl.columns {
                    if let Some(ref cf) = col.calculated_column_formula {
                        let rw = rewrite_structured_ref_column_name(
                            cf, true, table_name, old_col, new_col,
                        );
                        if rw != *cf {
                            col.calculated_column_formula = Some(rw);
                        }
                    }
                    if let Some(ref tf) = col.totals_formula {
                        let rw = rewrite_structured_ref_column_name(
                            tf, true, table_name, old_col, new_col,
                        );
                        if rw != *tf {
                            col.totals_formula = Some(rw);
                        }
                    }
                }
            }
        }
    }

    pub fn sync_table_header_edit(
        &mut self,
        sheet: &str,
        coord: CellCoord,
    ) -> Result<bool, GridError> {
        self.apply_table_edit_side_effects(sheet, &[coord], &mut None)
    }

    /// Synchronizes table headers, totals row configs, calculated columns, and row-below
    /// auto-expansion after direct or command-driven cell edits on `sheet`.
    pub(crate) fn apply_table_edit_side_effects(
        &mut self,
        sheet: &str,
        edited_coords: &[CellCoord],
        capture: &mut Option<&mut Vec<(String, CellCoord, Option<CellRecord>)>>,
    ) -> Result<bool, GridError> {
        let s_idx = self
            .sheet_index(sheet)
            .ok_or_else(|| GridError::SheetNotFound(sheet.to_string()))?;
        let canonical = self.sheets[s_idx].name().to_string();
        if self.sheets[s_idx].tables().is_empty() || edited_coords.is_empty() {
            return Ok(false);
        }

        let mut mutated = false;
        let edited_set: std::collections::HashSet<CellCoord> =
            edited_coords.iter().copied().collect();

        // 1. Header edits -> update column name (auto-fill/disambiguate) + rewrite structured refs
        for &coord in edited_coords {
            let header_hit = {
                let ws = &self.sheets[s_idx];
                ws.tables().iter().enumerate().find_map(|(t_idx, tbl)| {
                    if tbl.header_row() == Some(coord.row)
                        && coord.col >= tbl.range.0.col
                        && coord.col <= tbl.range.1.col
                    {
                        let col_idx = (coord.col - tbl.range.0.col) as usize;
                        Some((
                            t_idx,
                            tbl.name.clone(),
                            tbl.range,
                            col_idx,
                            tbl.columns
                                .iter()
                                .map(|c| c.name.clone())
                                .collect::<Vec<_>>(),
                        ))
                    } else {
                        None
                    }
                })
            };

            if let Some((t_idx, t_name, t_range, col_idx, existing_names)) = header_hit {
                let old_col_name = existing_names[col_idx].clone();
                let raw_cell_text = self
                    .get_cell_display(&canonical, coord.row, coord.col)
                    .unwrap_or_default();
                let trimmed = raw_cell_text.trim();
                let base = if trimmed.is_empty() {
                    format!("Column{}", col_idx + 1)
                } else {
                    trimmed.to_string()
                };
                let mut unique = base.clone();
                let mut suffix = 2usize;
                while existing_names
                    .iter()
                    .enumerate()
                    .any(|(j, n)| j != col_idx && n.eq_ignore_ascii_case(&unique))
                {
                    unique = format!("{base}{suffix}");
                    suffix += 1;
                }

                if unique != raw_cell_text {
                    let old_rec = self.sheets[s_idx].get_record(coord).cloned();
                    let style_id = old_rec.as_ref().map_or(0, |r| r.style_id);
                    if let Some(cap) = capture.as_deref_mut() {
                        record_capture_once(cap, &canonical, coord, old_rec);
                    }
                    let next = self.parse_input_preserving_style(&unique, style_id);
                    self.sheets[s_idx].set_record(coord, next);
                    self.formula_state.mark_cell_dirty(&canonical, coord);
                }

                if unique != old_col_name {
                    self.sheets[s_idx].tables_mut()[t_idx].columns[col_idx].name = unique.clone();
                    self.formula_state.mark_table_dirty(&t_name);
                    if !old_col_name.eq_ignore_ascii_case(&unique) {
                        self.rewrite_formulas_for_column_rename(
                            &canonical,
                            &t_name,
                            t_range,
                            (&old_col_name, &unique),
                            capture,
                        );
                    }
                    mutated = true;
                }
            }
        }

        // 2. Totals row edits -> sync TableColumn totals metadata
        for &coord in edited_coords {
            let totals_hit = {
                let ws = &self.sheets[s_idx];
                ws.tables().iter().enumerate().find_map(|(t_idx, tbl)| {
                    if tbl.totals_row() == Some(coord.row)
                        && coord.col >= tbl.range.0.col
                        && coord.col <= tbl.range.1.col
                    {
                        Some((t_idx, (coord.col - tbl.range.0.col) as usize))
                    } else {
                        None
                    }
                })
            };
            if let Some((t_idx, col_idx)) = totals_hit {
                let rec_opt = self.sheets[s_idx].get_record(coord).cloned();
                let disp = rec_opt
                    .as_ref()
                    .map(|r| {
                        self.record_display_and_color_at(&self.sheets[s_idx], coord, r)
                            .0
                    })
                    .unwrap_or_default();
                let col_meta = &mut self.sheets[s_idx].tables_mut()[t_idx].columns[col_idx];
                match rec_opt.and_then(|r| r.formula) {
                    Some(f) => {
                        if let Some(calc) = detect_subtotal_calc(&f) {
                            col_meta.totals_calculation = calc;
                            col_meta.totals_formula = None;
                            col_meta.totals_label = None;
                        } else {
                            col_meta.totals_calculation = TotalsCalculation::Custom;
                            col_meta.totals_formula = Some(f);
                            col_meta.totals_label = None;
                        }
                    }
                    None => {
                        col_meta.totals_calculation = TotalsCalculation::None;
                        col_meta.totals_formula = None;
                        col_meta.totals_label = (!disp.is_empty()).then_some(disp);
                    }
                }
                mutated = true;
            }
        }

        // 3. Calculated column formula propagation within data body
        for &coord in edited_coords {
            let data_hit = {
                let ws = &self.sheets[s_idx];
                ws.tables().iter().enumerate().find_map(|(t_idx, tbl)| {
                    if let Some((d0, d1)) = tbl.data_row_range() {
                        if coord.row >= d0
                            && coord.row <= d1
                            && coord.col >= tbl.range.0.col
                            && coord.col <= tbl.range.1.col
                        {
                            let col_idx = (coord.col - tbl.range.0.col) as usize;
                            let prev_cf = tbl.columns[col_idx].calculated_column_formula.clone();
                            return Some((t_idx, tbl.name.clone(), d0, d1, col_idx, prev_cf));
                        }
                    }
                    None
                })
            };

            if let Some((t_idx, t_name, d0, d1, col_idx, prev_cf)) = data_hit {
                let edited_formula = self.sheets[s_idx]
                    .get_record(coord)
                    .and_then(|r| r.formula.clone());

                if let Some(f) = edited_formula {
                    let uniform_or_empty = (d0..=d1).all(|r| {
                        let c = CellCoord {
                            row: r,
                            col: coord.col,
                        };
                        if c == coord || edited_set.contains(&c) {
                            return true;
                        }
                        match self.sheets[s_idx].get_record(c) {
                            None => true,
                            Some(rec) if !rec.has_content() => true,
                            Some(rec) => match (&rec.formula, &prev_cf) {
                                (Some(rf), Some(pcf)) => {
                                    let expected = shift_formula(pcf, r as i32 - d0 as i32, 0);
                                    *rf == expected
                                }
                                _ => false,
                            },
                        }
                    });

                    if uniform_or_empty {
                        let base_f = shift_formula(&f, d0 as i32 - coord.row as i32, 0);
                        for r in d0..=d1 {
                            let c = CellCoord {
                                row: r,
                                col: coord.col,
                            };
                            if c == coord || edited_set.contains(&c) {
                                continue;
                            }
                            let shifted = shift_formula(&base_f, r as i32 - d0 as i32, 0);
                            let old_rec = self.sheets[s_idx].get_record(c).cloned();
                            let style_id = old_rec.as_ref().map_or(0, |rec| rec.style_id);
                            if let Some(cap) = capture.as_deref_mut() {
                                record_capture_once(cap, &canonical, c, old_rec);
                            }
                            let next = self.parse_input_preserving_style(&shifted, style_id);
                            self.sheets[s_idx].set_record(c, next);
                            self.formula_state.mark_cell_dirty(&canonical, c);
                        }
                        self.sheets[s_idx].tables_mut()[t_idx].columns[col_idx]
                            .calculated_column_formula = Some(base_f);
                        self.formula_state.mark_table_dirty(&t_name);
                        mutated = true;
                    } else if prev_cf.is_some() {
                        self.sheets[s_idx].tables_mut()[t_idx].columns[col_idx]
                            .calculated_column_formula = None;
                        self.formula_state.mark_table_dirty(&t_name);
                        mutated = true;
                    }
                } else if prev_cf.is_some() {
                    self.sheets[s_idx].tables_mut()[t_idx].columns[col_idx]
                        .calculated_column_formula = None;
                    self.formula_state.mark_table_dirty(&t_name);
                    mutated = true;
                }
            }
        }

        // 4. Auto-expand when editing directly on the row immediately below a table without totals
        let mut sorted_edits: Vec<CellCoord> = edited_coords.to_vec();
        sorted_edits.sort_by_key(|c| (c.row, c.col));
        let mut expanded_rows: std::collections::HashSet<(u32, u32)> =
            std::collections::HashSet::new();

        for coord in sorted_edits {
            let has_content = self.sheets[s_idx]
                .get_record(coord)
                .is_some_and(CellRecord::has_content);
            if !has_content {
                continue;
            }

            let expand_target = {
                let ws = &self.sheets[s_idx];
                ws.tables().iter().enumerate().find_map(|(t_idx, tbl)| {
                    if tbl.totals_row_count == 0
                        && coord.row == tbl.range.1.row + 1
                        && coord.col >= tbl.range.0.col
                        && coord.col <= tbl.range.1.col
                    {
                        let new_br = CellCoord {
                            row: coord.row,
                            col: tbl.range.1.col,
                        };
                        if ws
                            .validate_table_bounds(tbl.range.0, new_br, Some(tbl.id))
                            .is_ok()
                        {
                            return Some((t_idx, tbl.id, tbl.name.clone(), tbl.range));
                        }
                    }
                    None
                })
            };

            if let Some((t_idx, t_id, t_name, old_range)) = expand_target {
                if !expanded_rows.insert((t_id, coord.row)) {
                    continue;
                }

                let d0 =
                    old_range.0.row + self.sheets[s_idx].tables()[t_idx].header_row_count as u32;
                let old_d1 = old_range.1.row;
                let col_count = self.sheets[s_idx].tables()[t_idx].columns.len();

                let mut calc_formulas: Vec<(usize, String)> = Vec::new();
                for c_idx in 0..col_count {
                    let stored_cf = self.sheets[s_idx].tables()[t_idx].columns[c_idx]
                        .calculated_column_formula
                        .clone();
                    if let Some(cf) = stored_cf {
                        calc_formulas.push((c_idx, cf));
                    } else if d0 <= old_d1 {
                        let abs_col = old_range.0.col + c_idx as u16;
                        if let Some(first_f) = self.sheets[s_idx]
                            .get_record(CellCoord {
                                row: d0,
                                col: abs_col,
                            })
                            .and_then(|r| r.formula.clone())
                        {
                            let all_match = (d0..=old_d1).all(|r| {
                                let expected = shift_formula(&first_f, r as i32 - d0 as i32, 0);
                                self.sheets[s_idx]
                                    .get_record(CellCoord {
                                        row: r,
                                        col: abs_col,
                                    })
                                    .and_then(|rec| rec.formula.as_deref())
                                    == Some(expected.as_str())
                            });
                            if all_match {
                                calc_formulas.push((c_idx, first_f));
                            }
                        }
                    }
                }

                let is_total_row_formula = self.sheets[s_idx]
                    .get_record(coord)
                    .and_then(|r| r.formula.as_deref())
                    .is_some();
                {
                    let tbl = &mut self.sheets[s_idx].tables_mut()[t_idx];
                    tbl.range.1.row = coord.row;
                    if is_total_row_formula {
                        // P73-T08 & P74-T10: Entering ANY formula (structured-ref or plain, e.g.
                        // `=1+2`, `="hi"`, `=SUM(...)`) on the row immediately below a table turns
                        // on the Totals Row (`ShowTotals=True`), keeping `DataBodyRange` unchanged.
                        tbl.totals_row_count = 1;
                    }
                    tbl.sync_auto_filter_range(old_range.0.col);
                    for (c_idx, cf) in &calc_formulas {
                        if tbl.columns[*c_idx].calculated_column_formula.is_none() {
                            tbl.columns[*c_idx].calculated_column_formula = Some(cf.clone());
                        }
                    }
                }

                for (c_idx, base_f) in calc_formulas {
                    let target = CellCoord {
                        row: coord.row,
                        col: old_range.0.col + c_idx as u16,
                    };
                    let already_has_edit = edited_set.contains(&target)
                        && self.sheets[s_idx]
                            .get_record(target)
                            .is_some_and(CellRecord::has_content);
                    if already_has_edit {
                        continue;
                    }
                    let shifted = shift_formula(&base_f, coord.row as i32 - d0 as i32, 0);
                    let old_rec = self.sheets[s_idx].get_record(target).cloned();
                    let style_id = old_rec.as_ref().map_or(0, |r| r.style_id);
                    if let Some(cap) = capture.as_deref_mut() {
                        record_capture_once(cap, &canonical, target, old_rec);
                    }
                    let next = self.parse_input_preserving_style(&shifted, style_id);
                    self.sheets[s_idx].set_record(target, next);
                    self.formula_state.mark_cell_dirty(&canonical, target);
                }

                self.formula_state.mark_table_dirty(&t_name);
                mutated = true;
            }
        }

        Ok(mutated)
    }

    pub(crate) fn format_subtotal_formula(table_name: &str, col_name: &str, code: u8) -> String {
        let esc = escape_structured_ref_name(col_name);
        format!("=SUBTOTAL({code},{table_name}[{esc}])")
    }

    pub(crate) fn build_table_columns_from_sheet(
        &self,
        sheet: &str,
        tl: CellCoord,
        br: CellCoord,
        has_headers: bool,
    ) -> Result<BuiltTableColumns, GridError> {
        let ws = self.sheet(sheet)?;
        let col_count = (br.col - tl.col + 1) as usize;
        let raw_headers: Vec<String> = if has_headers {
            (0..col_count)
                .map(|i| {
                    let coord = CellCoord {
                        row: tl.row,
                        col: tl.col + i as u16,
                    };
                    ws.get_record(coord)
                        .map(|rec| self.record_display_and_color_at(ws, coord, rec).0)
                        .unwrap_or_default()
                })
                .collect()
        } else {
            vec![String::new(); col_count]
        };

        let names = super::table::disambiguate_header_names(&raw_headers);
        let mut cell_updates = Vec::new();
        let mut columns = Vec::with_capacity(col_count);
        for (i, name) in names.into_iter().enumerate() {
            if has_headers && raw_headers[i] != name {
                cell_updates.push((
                    CellCoord {
                        row: tl.row,
                        col: tl.col + i as u16,
                    },
                    name.clone(),
                ));
            }
            columns.push(TableColumn::new((i + 1) as u32, name));
        }
        Ok((columns, cell_updates))
    }

    pub(crate) fn normalize_table_creation_bounds(
        start: CellCoord,
        end: CellCoord,
        has_headers: bool,
    ) -> Result<(CellCoord, CellCoord), GridError> {
        table_normalize_creation_bounds(start, end, has_headers)
    }

    // ------------------------------------------------------------------------
    // Phase 10E: Persons, Threaded Comments, Track Changes, Ink & Inspector
    // ------------------------------------------------------------------------

    pub fn persons(&self) -> &[PersonRecord] {
        &self.persons
    }

    pub fn set_persons(&mut self, persons: Vec<PersonRecord>) -> Vec<PersonRecord> {
        std::mem::replace(&mut self.persons, persons)
    }

    pub fn person_by_id(&self, id: &str) -> Option<&PersonRecord> {
        self.persons.iter().find(|p| p.id == id)
    }

    pub fn ensure_person(
        &mut self,
        display_name: &str,
        user_id: Option<&str>,
        provider_id: Option<&str>,
    ) -> PersonRecord {
        let name = display_name.trim();
        let clean_name = if name.is_empty() { "User" } else { name };
        if let Some(existing) = self.persons.iter().find(|p| {
            p.display_name.eq_ignore_ascii_case(clean_name)
                && (user_id.is_none() || p.user_id.as_deref() == user_id)
        }) {
            return existing.clone();
        }
        let next_idx = self.persons.len() as u64 + 1;
        let id = loop {
            let cand = format!(
                "{{{:08X}-0000-4000-8000-000000000001}}",
                0xA10E_0000u64.wrapping_add(next_idx.wrapping_add(self.persons.len() as u64))
            );
            if !self
                .persons
                .iter()
                .any(|p| p.id.eq_ignore_ascii_case(&cand))
            {
                break cand;
            }
        };
        let rec = PersonRecord {
            id,
            display_name: clean_name.to_string(),
            user_id: user_id
                .map(str::trim)
                .filter(|s| !s.is_empty())
                .map(str::to_string)
                .or_else(|| Some(clean_name.to_ascii_lowercase().replace(' ', "."))),
            provider_id: Some(
                provider_id
                    .map(str::trim)
                    .filter(|s| !s.is_empty())
                    .unwrap_or("None")
                    .to_string(),
            ),
        };
        self.persons.push(rec.clone());
        rec
    }

    pub fn is_change_tracking_enabled(&self) -> bool {
        self.change_tracking_enabled
    }

    pub fn change_tracking_author(&self) -> &str {
        &self.change_tracking_author
    }

    pub fn set_change_tracking_enabled(&mut self, enabled: bool, author: Option<&str>) {
        self.change_tracking_enabled = enabled;
        if let Some(a) = author.map(str::trim).filter(|s| !s.is_empty()) {
            self.change_tracking_author = a.to_string();
        }
    }

    pub fn change_log(&self) -> &[ChangeLogEntry] {
        &self.change_log
    }

    pub fn next_change_id_value(&self) -> u64 {
        self.next_change_id
    }

    pub fn set_change_log_state(&mut self, entries: Vec<ChangeLogEntry>, next_id: u64) {
        self.change_log = entries;
        let max_seen = self.change_log.iter().map(|e| e.id).max().unwrap_or(0);
        self.next_change_id = next_id.max(max_seen.saturating_add(1));
    }

    pub fn without_change_tracking<R>(&mut self, f: impl FnOnce(&mut Self) -> R) -> R {
        let prev = self.change_tracking_enabled;
        self.change_tracking_enabled = false;
        let out = f(self);
        self.change_tracking_enabled = prev;
        out
    }

    pub fn format_record_input(&self, rec: Option<&CellRecord>) -> Option<String> {
        let r = rec?;
        let raw = self.record_raw(r);
        if raw.is_empty() {
            None
        } else {
            Some(raw)
        }
    }

    pub fn record_cell_change(
        &mut self,
        sheet: &str,
        coord: CellCoord,
        old_input: Option<String>,
        new_input: String,
        timestamp_utc: String,
    ) -> u64 {
        let id = self.next_change_id;
        self.next_change_id = self.next_change_id.saturating_add(1);
        self.change_log.push(ChangeLogEntry {
            id,
            sheet: sheet.to_string(),
            coord,
            old_input,
            new_input,
            author: self.change_tracking_author.clone(),
            timestamp_utc,
            status: ChangeReviewStatus::Pending,
        });
        id
    }

    pub fn alloc_ink_stroke_id(&mut self) -> u32 {
        let max_existing = self
            .sheets
            .iter()
            .flat_map(|s| s.ink_strokes().iter().map(|st| st.id))
            .max()
            .unwrap_or(0);
        if self.next_ink_stroke_id <= max_existing {
            self.next_ink_stroke_id = max_existing.saturating_add(1);
        }
        let id = self.next_ink_stroke_id;
        self.next_ink_stroke_id = self.next_ink_stroke_id.saturating_add(1);
        id
    }

    pub fn sync_next_ink_stroke_id(&mut self) {
        let max_existing = self
            .sheets
            .iter()
            .flat_map(|s| s.ink_strokes().iter().map(|st| st.id))
            .max()
            .unwrap_or(0);
        self.next_ink_stroke_id = max_existing.saturating_add(1).max(1);
    }

    pub fn has_any_ink_strokes(&self) -> bool {
        self.sheets.iter().any(|s| !s.ink_strokes().is_empty())
    }

    pub fn inspect_document(&self) -> DocumentInspectSummary {
        let mut summary = DocumentInspectSummary {
            persons_count: self.persons.len(),
            track_changes_count: self.change_log.len(),
            has_vba_project: self.vba_project.is_some(),
            ..DocumentInspectSummary::default()
        };
        for ws in &self.sheets {
            summary.comments_count += ws.comments().len();
            summary.threaded_comments_count += ws.threaded_comments().len();
            summary.ink_strokes_count += ws.ink_strokes().len();
            if ws.visibility() != SheetVisibility::Visible {
                summary.hidden_sheets_count += 1;
            }
            summary.hidden_rows_cols_count += ws.hidden_rows_cols_count();
        }
        if let Some(cache) = &self.ooxml_cache {
            let managed_custom = [
                "customxml/hmsdatamodel.xml",
                "customxml/hmsvbamodules.xml",
                "customxml/hmsinkannotations.xml",
                "customxml/hmstrackchanges.xml",
            ];
            for name in cache.part_names() {
                let low = name.replace('\\', "/").to_ascii_lowercase();
                if low.starts_with("_xmlsignatures/")
                    && low.ends_with(".xml")
                    && !low.contains("/_rels/")
                {
                    summary.xml_signatures_count += 1;
                } else if low.starts_with("docprops/") && low.ends_with(".xml") {
                    summary.doc_props_parts_count += 1;
                } else if low.starts_with("customxml/") && !managed_custom.contains(&low.as_str()) {
                    summary.custom_xml_parts_count += 1;
                }
            }
        }
        if self.doc_properties.dirty {
            let mut has_core = false;
            let mut has_app = false;
            let mut has_custom = false;
            if let Some(cache) = &self.ooxml_cache {
                for name in cache.part_names() {
                    let low = name.replace('\\', "/").to_ascii_lowercase();
                    if low == "docprops/core.xml" {
                        has_core = true;
                    } else if low == "docprops/app.xml" {
                        has_app = true;
                    } else if low == "docprops/custom.xml" {
                        has_custom = true;
                    }
                }
            }
            if !has_core {
                summary.doc_props_parts_count += 1;
            }
            if !has_app {
                summary.doc_props_parts_count += 1;
            }
            if !self.doc_properties.custom.is_empty() && !has_custom {
                summary.doc_props_parts_count += 1;
            }
        }
        summary
    }

    pub fn ink_annotations_to_xml_bytes(&self) -> Result<Vec<u8>, GridError> {
        use quick_xml::events::{BytesDecl, BytesStart, BytesText, Event};
        use quick_xml::Writer;

        let mut buf = Vec::with_capacity(512);
        {
            let mut w = Writer::new(&mut buf);
            w.write_event(Event::Decl(BytesDecl::new(
                "1.0",
                Some("UTF-8"),
                Some("yes"),
            )))
            .map_err(|e| GridError::Ooxml(format!("ink xml write: {e}")))?;
            w.create_element("hmsInkWorkbook")
                .with_attribute(("xmlns", "urn:hms-excel:ink-annotations"))
                .write_inner_content(|w| {
                    for ws in &self.sheets {
                        if ws.ink_strokes().is_empty() {
                            continue;
                        }
                        w.create_element("sheet")
                            .with_attribute(("name", ws.name()))
                            .write_inner_content(|w| {
                                for st in ws.ink_strokes() {
                                    let id_s = st.id.to_string();
                                    let kind_s = st.pen_kind.as_str();
                                    let col_s = format!("{:06X}", st.color_rgb & 0x00FF_FFFF);
                                    let width_s = st.width_px.to_string();
                                    let op_s = st.opacity.to_string();
                                    let pts_s: String = st
                                        .points
                                        .iter()
                                        .map(|(x, y)| format!("{x:.2},{y:.2}"))
                                        .collect::<Vec<_>>()
                                        .join(" ");
                                    let mut elem = BytesStart::new("stroke");
                                    elem.push_attribute(("id", id_s.as_str()));
                                    elem.push_attribute(("kind", kind_s));
                                    elem.push_attribute(("color", col_s.as_str()));
                                    elem.push_attribute(("width", width_s.as_str()));
                                    elem.push_attribute(("opacity", op_s.as_str()));
                                    w.write_event(Event::Start(elem))?;
                                    w.write_event(Event::Text(BytesText::new(&pts_s)))?;
                                    w.write_event(Event::End(quick_xml::events::BytesEnd::new(
                                        "stroke",
                                    )))?;
                                }
                                Ok(())
                            })?;
                    }
                    Ok(())
                })
                .map_err(|e| GridError::Ooxml(format!("ink xml write: {e}")))?;
        }
        Ok(buf)
    }

    pub fn apply_ink_annotations_xml_bytes(&mut self, bytes: &[u8]) -> Result<(), GridError> {
        use quick_xml::events::Event;

        let mut cur_sheet: Option<String> = None;
        let mut cur_strokes: Vec<InkStroke> = Vec::new();
        let mut cur_stroke: Option<InkStroke> = None;
        let mut cur_text = String::new();

        crate::ooxml::for_each_xml_event(bytes, "hmsInkAnnotations.xml", |ev| {
            match ev {
                Event::Start(e) => match e.name().local_name().as_ref() {
                    "sheet" => {
                        cur_sheet = crate::ooxml::get_attr(&e, "name");
                        cur_strokes.clear();
                    }
                    "stroke" => {
                        let id = crate::ooxml::get_attr_u32(&e, "id").unwrap_or(1);
                        let pen_kind = crate::ooxml::get_attr(&e, "kind")
                            .and_then(|s| InkPenKind::parse_str(&s).ok())
                            .unwrap_or_default();
                        let color_rgb = crate::ooxml::get_attr(&e, "color")
                            .and_then(|s| u32::from_str_radix(s.trim(), 16).ok())
                            .unwrap_or(0);
                        let width_px = crate::ooxml::get_attr_f64(&e, "width").unwrap_or(2.5);
                        let opacity = crate::ooxml::get_attr_f64(&e, "opacity").unwrap_or(1.0);
                        cur_stroke = Some(InkStroke {
                            id,
                            pen_kind,
                            color_rgb,
                            width_px,
                            opacity,
                            points: Vec::new(),
                        });
                        cur_text.clear();
                    }
                    _ => {}
                },
                Event::End(e) => match e.name().local_name().as_ref() {
                    "stroke" => {
                        if let Some(mut st) = cur_stroke.take() {
                            for pair in cur_text.split_whitespace() {
                                if let Some((xs, ys)) = pair.split_once(',') {
                                    if let (Ok(x), Ok(y)) = (xs.parse::<f64>(), ys.parse::<f64>()) {
                                        if x.is_finite() && y.is_finite() {
                                            st.points.push((x, y));
                                        }
                                    }
                                }
                            }
                            if !st.points.is_empty() {
                                cur_strokes.push(st);
                            }
                        }
                        cur_text.clear();
                    }
                    "sheet" => {
                        if let Some(sh) = cur_sheet.take() {
                            if let Ok(ws) = self.sheet_mut(&sh) {
                                ws.set_ink_strokes(std::mem::take(&mut cur_strokes));
                            }
                        }
                        cur_strokes.clear();
                    }
                    _ => {}
                },
                ref other if cur_stroke.is_some() => {
                    crate::ooxml::push_xml_text_or_ref(&mut cur_text, other)?;
                }
                _ => {}
            }
            Ok(())
        })?;
        self.sync_next_ink_stroke_id();
        Ok(())
    }

    pub fn track_changes_to_xml_bytes(&self) -> Result<Vec<u8>, GridError> {
        use quick_xml::events::{BytesDecl, BytesStart, BytesText, Event};
        use quick_xml::Writer;

        let mut buf = Vec::with_capacity(512);
        {
            let mut w = Writer::new(&mut buf);
            w.write_event(Event::Decl(BytesDecl::new(
                "1.0",
                Some("UTF-8"),
                Some("yes"),
            )))
            .map_err(|e| GridError::Ooxml(format!("track changes xml write: {e}")))?;
            let enabled_s = if self.change_tracking_enabled {
                "1"
            } else {
                "0"
            };
            let next_s = self.next_change_id.to_string();
            w.create_element("hmsTrackChanges")
                .with_attribute(("xmlns", "urn:hms-excel:track-changes"))
                .with_attribute(("enabled", enabled_s))
                .with_attribute(("author", self.change_tracking_author.as_str()))
                .with_attribute(("nextId", next_s.as_str()))
                .write_inner_content(|w| {
                    for entry in &self.change_log {
                        let id_s = entry.id.to_string();
                        let a1_s = entry.coord.to_a1();
                        let esc_sheet = crate::ooxml::escape_ooxml_text(&entry.sheet);
                        let esc_author = crate::ooxml::escape_ooxml_text(&entry.author);
                        w.create_element("change")
                            .with_attribute(("id", id_s.as_str()))
                            .with_attribute(("sheet", esc_sheet.as_str()))
                            .with_attribute(("ref", a1_s.as_str()))
                            .with_attribute(("author", esc_author.as_str()))
                            .with_attribute(("timestamp", entry.timestamp_utc.as_str()))
                            .with_attribute(("status", entry.status.as_str()))
                            .write_inner_content(|w| {
                                if let Some(ref old_v) = entry.old_input {
                                    let esc_old = crate::ooxml::escape_ooxml_text(old_v);
                                    w.create_element("old")
                                        .with_attribute(("xml:space", "preserve"))
                                        .write_inner_content(|w| {
                                            w.write_event(Event::Text(BytesText::new(&esc_old)))
                                        })?;
                                }
                                let esc_new = crate::ooxml::escape_ooxml_text(&entry.new_input);
                                let mut new_el = BytesStart::new("new");
                                new_el.push_attribute(("xml:space", "preserve"));
                                w.write_event(Event::Start(new_el))?;
                                w.write_event(Event::Text(BytesText::new(&esc_new)))?;
                                w.write_event(Event::End(quick_xml::events::BytesEnd::new("new")))?;
                                Ok(())
                            })?;
                    }
                    Ok(())
                })
                .map_err(|e| GridError::Ooxml(format!("track changes xml write: {e}")))?;
        }
        Ok(buf)
    }

    pub fn apply_track_changes_xml_bytes(&mut self, bytes: &[u8]) -> Result<(), GridError> {
        use quick_xml::events::Event;

        let mut enabled = false;
        let mut default_author = "User".to_string();
        let mut next_id = 1u64;
        let mut entries: Vec<ChangeLogEntry> = Vec::new();

        let mut cur_entry: Option<ChangeLogEntry> = None;
        let mut in_old = false;
        let mut in_new = false;
        let mut text_buf = String::new();

        crate::ooxml::for_each_xml_event(bytes, "hmsTrackChanges.xml", |ev| {
            match ev {
                Event::Start(e) => match e.name().local_name().as_ref() {
                    "hmsTrackChanges" => {
                        enabled = crate::ooxml::get_attr_bool(&e, "enabled").unwrap_or(false);
                        if let Some(a) = crate::ooxml::get_attr(&e, "author") {
                            if !a.trim().is_empty() {
                                default_author = a;
                            }
                        }
                        if let Some(nid) =
                            crate::ooxml::get_attr(&e, "nextId").and_then(|v| v.parse().ok())
                        {
                            next_id = nid;
                        }
                    }
                    "change" => {
                        let id = crate::ooxml::get_attr(&e, "id")
                            .and_then(|v| v.parse().ok())
                            .unwrap_or(1);
                        let sheet = crate::ooxml::get_attr(&e, "sheet")
                            .map(|v| crate::ooxml::unescape_ooxml_text(&v))
                            .unwrap_or_default();
                        let coord = crate::ooxml::get_attr(&e, "ref")
                            .and_then(|v| CellCoord::from_a1(v.trim()).ok())
                            .unwrap_or(CellCoord { row: 0, col: 0 });
                        let author = crate::ooxml::get_attr(&e, "author")
                            .map(|v| crate::ooxml::unescape_ooxml_text(&v))
                            .unwrap_or_else(|| "User".to_string());
                        let timestamp_utc =
                            crate::ooxml::get_attr(&e, "timestamp").unwrap_or_default();
                        let status = crate::ooxml::get_attr(&e, "status")
                            .and_then(|v| ChangeReviewStatus::parse_str(&v).ok())
                            .unwrap_or_default();
                        cur_entry = Some(ChangeLogEntry {
                            id,
                            sheet,
                            coord,
                            old_input: None,
                            new_input: String::new(),
                            author,
                            timestamp_utc,
                            status,
                        });
                    }
                    "old" if cur_entry.is_some() => {
                        in_old = true;
                        text_buf.clear();
                    }
                    "new" if cur_entry.is_some() => {
                        in_new = true;
                        text_buf.clear();
                    }
                    _ => {}
                },
                Event::Empty(e) if e.name().local_name().as_ref() == "old" => {
                    if let Some(ref mut ce) = cur_entry {
                        ce.old_input = Some(String::new());
                    }
                }
                Event::End(e) => match e.name().local_name().as_ref() {
                    "old" if in_old => {
                        in_old = false;
                        if let Some(ref mut ce) = cur_entry {
                            ce.old_input = Some(crate::ooxml::unescape_ooxml_text(&text_buf));
                        }
                        text_buf.clear();
                    }
                    "new" if in_new => {
                        in_new = false;
                        if let Some(ref mut ce) = cur_entry {
                            ce.new_input = crate::ooxml::unescape_ooxml_text(&text_buf);
                        }
                        text_buf.clear();
                    }
                    "change" => {
                        if let Some(ce) = cur_entry.take() {
                            if !ce.sheet.is_empty() {
                                entries.push(ce);
                            }
                        }
                    }
                    _ => {}
                },
                ref other if in_old || in_new => {
                    crate::ooxml::push_xml_text_or_ref(&mut text_buf, other)?;
                }
                _ => {}
            }
            Ok(())
        })?;
        self.change_tracking_enabled = enabled;
        self.change_tracking_author = default_author;
        self.set_change_log_state(entries, next_id);
        Ok(())
    }

    pub fn custom_views(&self) -> &[CustomWorkbookViewSpec] {
        &self.custom_views
    }

    pub fn custom_view(&self, name: &str) -> Option<&CustomWorkbookViewSpec> {
        let needle = name.trim();
        self.custom_views
            .iter()
            .find(|v| v.name.eq_ignore_ascii_case(needle))
    }

    pub(crate) fn set_custom_views_direct(
        &mut self,
        views: Vec<CustomWorkbookViewSpec>,
    ) -> Vec<CustomWorkbookViewSpec> {
        std::mem::replace(&mut self.custom_views, views)
    }

    pub(crate) fn upsert_custom_view_direct(&mut self, view: CustomWorkbookViewSpec) {
        if let Some(pos) = self
            .custom_views
            .iter()
            .position(|v| v.name.eq_ignore_ascii_case(&view.name))
        {
            self.custom_views[pos] = view;
        } else {
            self.custom_views.push(view);
        }
    }

    pub(crate) fn remove_custom_view_direct(
        &mut self,
        name: &str,
    ) -> Option<CustomWorkbookViewSpec> {
        let needle = name.trim();
        let pos = self
            .custom_views
            .iter()
            .position(|v| v.name.eq_ignore_ascii_case(needle))?;
        Some(self.custom_views.remove(pos))
    }

    pub fn capture_custom_view(
        &self,
        name: &str,
        active_sheet: &str,
        include_print_settings: bool,
        include_hidden_rows_cols_filter: bool,
        sheet_ui_meta: &HashMap<String, SheetUiViewMeta>,
    ) -> Result<CustomWorkbookViewSpec, GridError> {
        let clean = name.trim();
        if clean.is_empty() {
            return Err(GridError::InvalidPageSetup(
                "Custom view name cannot be empty".to_string(),
            ));
        }
        let existing_guid = self
            .custom_view(clean)
            .map(|v| normalize_custom_view_guid(&v.guid))
            .unwrap_or_else(generate_custom_view_guid);
        let canonical_active = self
            .sheet(active_sheet)
            .map(|s| s.name().to_string())
            .unwrap_or_else(|_| {
                self.sheets
                    .first()
                    .map(|s| s.name().to_string())
                    .unwrap_or_else(|| "Sheet1".to_string())
            });
        let mut sheets_map = std::collections::BTreeMap::new();
        for ws in &self.sheets {
            let sname = ws.name().to_string();
            let (scale, top_left, selection) = sheet_ui_meta
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case(&sname))
                .map(|(_, v)| *v)
                .unwrap_or((100, None, None));
            let sv = CustomSheetViewSpec::capture_from_sheet(
                ws,
                &existing_guid,
                include_print_settings,
                include_hidden_rows_cols_filter,
                scale,
                top_left,
                selection,
            );
            sheets_map.insert(sname, sv);
        }
        Ok(CustomWorkbookViewSpec {
            name: clean.to_string(),
            guid: existing_guid,
            active_sheet: canonical_active,
            include_print_settings,
            include_hidden_rows_cols_filter,
            show_formula_bar: true,
            show_status_bar: true,
            show_horizontal_scroll: true,
            show_vertical_scroll: true,
            show_sheet_tabs: true,
            sheets: sheets_map,
        })
    }

    pub fn custom_views_to_xml_bytes(&self) -> Result<Vec<u8>, GridError> {
        use quick_xml::events::{BytesDecl, BytesText, Event};
        use quick_xml::Writer;

        let json = serde_json::to_string(&self.custom_views)
            .map_err(|e| GridError::Ooxml(format!("custom views json serialize: {e}")))?;
        let mut buf = Vec::with_capacity(256 + json.len());
        {
            let mut w = Writer::new(&mut buf);
            w.write_event(Event::Decl(BytesDecl::new(
                "1.0",
                Some("UTF-8"),
                Some("yes"),
            )))
            .map_err(|e| GridError::Ooxml(format!("custom views xml write: {e}")))?;
            w.create_element("hmsCustomViews")
                .with_attribute(("xmlns", "urn:hms-excel:custom-views"))
                .write_inner_content(|w| {
                    let esc = crate::ooxml::escape_ooxml_text(&json);
                    w.create_element("payload")
                        .with_attribute(("xml:space", "preserve"))
                        .write_inner_content(|w| {
                            w.write_event(Event::Text(BytesText::new(&esc)))
                        })?;
                    Ok(())
                })
                .map_err(|e| GridError::Ooxml(format!("custom views xml write: {e}")))?;
        }
        Ok(buf)
    }

    pub fn apply_custom_views_xml_bytes(&mut self, bytes: &[u8]) -> Result<(), GridError> {
        use quick_xml::events::Event;

        let mut in_payload = false;
        let mut text_buf = String::new();
        let mut parsed: Option<Vec<CustomWorkbookViewSpec>> = None;

        crate::ooxml::for_each_xml_event(bytes, "hmsCustomViews.xml", |ev| {
            match ev {
                Event::Start(e) if e.name().local_name().as_ref() == "payload" => {
                    in_payload = true;
                    text_buf.clear();
                }
                Event::End(e) if e.name().local_name().as_ref() == "payload" && in_payload => {
                    in_payload = false;
                    let raw = crate::ooxml::unescape_ooxml_text(&text_buf);
                    let trimmed = raw.trim();
                    if !trimmed.is_empty() {
                        parsed = Some(serde_json::from_str(trimmed).map_err(|e| {
                            GridError::Ooxml(format!("custom views json parse: {e}"))
                        })?);
                    }
                    text_buf.clear();
                }
                ref other if in_payload => {
                    crate::ooxml::push_xml_text_or_ref(&mut text_buf, other)?;
                }
                _ => {}
            }
            Ok(())
        })?;
        if let Some(views) = parsed {
            self.custom_views = views;
        }
        Ok(())
    }
}

pub type SheetUiViewMeta = (u16, Option<(u32, u16)>, Option<(u32, u16)>);

pub(crate) type BuiltTableColumns = (Vec<TableColumn>, Vec<(CellCoord, String)>);

fn record_capture_once(
    capture: &mut Vec<(String, CellCoord, Option<CellRecord>)>,
    sheet: &str,
    coord: CellCoord,
    old_rec: Option<CellRecord>,
) {
    if !capture
        .iter()
        .any(|(s, c, _)| s.eq_ignore_ascii_case(sheet) && *c == coord)
    {
        capture.push((sheet.to_string(), coord, old_rec));
    }
}

fn detect_subtotal_calc(formula: &str) -> Option<TotalsCalculation> {
    let expr = parse_formula(formula).ok()?;
    let crate::formula::Expr::Call { name, args } = expr else {
        return None;
    };
    if name != "SUBTOTAL" || args.len() != 2 {
        return None;
    }
    let Some(crate::formula::Expr::Number(n)) = args[0].as_ref() else {
        return None;
    };
    if n.fract() != 0.0 {
        return None;
    }
    TotalsCalculation::from_subtotal_code(*n as i64)
}

/// The 15 digits that Excel keeps, without an exponent where that stays readable.
fn number_with_all_digits(n: f64) -> String {
    let n: f64 = format!("{n:.14e}").parse().unwrap_or(n);
    if n != 0.0 && !(1e-9..1e21).contains(&n.abs()) {
        format!("{n:E}")
    } else {
        format_number(n)
    }
}

pub(crate) fn format_record_display_at(
    ws: &Worksheet,
    coord: CellCoord,
    record: &CellRecord,
    styles: &StyleTable,
    sst: &SharedStringTable,
    date_1904: bool,
) -> (String, Option<u32>) {
    let style_id = if record.style_id != 0 {
        record.style_id
    } else {
        ws.effective_style_id(coord)
    };
    let col_px = ws.get_col_width(coord.col).unwrap_or(DEFAULT_COL_WIDTH);
    let col_avail_px = (col_px - 5.0).max(0.0).round() as u32;
    let col_width_chars = (f64::from(col_avail_px) / ws.digit_px()) as usize;
    format_record_display_with_style(
        record,
        style_id,
        (col_width_chars, Some(col_avail_px)),
        true,
        styles,
        sst,
        date_1904,
    )
}

fn format_record_display_with_style(
    record: &CellRecord,
    style_id: u32,
    width: (usize, Option<u32>),
    overflow_hash_fill: bool,
    styles: &StyleTable,
    sst: &SharedStringTable,
    date_1904: bool,
) -> (String, Option<u32>) {
    let (col_width_chars, col_avail_px) = width;
    let style = styles.get(style_id);
    let default_color = style.font.color_rgb;
    let is_general = style.num_format.is_empty() || style.num_format == "General";

    match &record.value {
        StoredValue::Empty => (record.formula.clone().unwrap_or_default(), default_color),
        StoredValue::Bool(b) => {
            // P57-T08B: Booleans format through a custom text section (`4th section` or single
            // section containing `@`, e.g. `0;0;0;"B:"@`, `"FLAG:"@`) and `#`-fill when wider
            // than an explicit narrow column width (`col_width_chars * 7` px).
            let raw = format_bool(*b).to_string();
            let (mut text, color) = if is_general {
                (raw, default_color)
            } else if let Ok(parsed) = crate::format::parser::parse_format(&style.num_format) {
                let uses_text_sec = parsed.sections.len() >= 4
                    || (parsed.sections.len() == 1
                        && parsed.sections[0]
                            .tokens
                            .iter()
                            .any(|t| matches!(t, crate::format::parser::FormatToken::TextAt)))
                    || parsed.sections.last().is_some_and(|last| {
                        last.tokens
                            .iter()
                            .any(|t| matches!(t, crate::format::parser::FormatToken::TextAt))
                    });
                if uses_text_sec {
                    match format_cell_value(
                        &CellValue::Text(raw.clone()),
                        &style.num_format,
                        col_width_chars,
                        date_1904,
                    ) {
                        Ok(fmt) => (fmt.text, fmt.color_rgb.or(default_color)),
                        Err(_) => (raw, default_color),
                    }
                } else {
                    (raw, default_color)
                }
            } else {
                (raw, default_color)
            };
            if overflow_hash_fill && !text.is_empty() {
                if col_width_chars == 0 {
                    text.clear();
                } else {
                    let text_px = crate::win_locale::measure_calibri11_text_px(&text)
                        .unwrap_or_else(|| (text.chars().count() as u32).saturating_mul(7));
                    if text_px > (col_width_chars as u32).saturating_mul(7) {
                        text = "#".repeat(col_width_chars);
                    }
                }
            }
            (text, color)
        }
        StoredValue::Error(e) => {
            // P57-T08C & P58-T10B: Error values ignore text `@` sections but `#`-fill when wider
            // than an explicit narrow column width (`col_width_chars * 7` px, or `""` at width 0).
            let mut text = e.as_str().to_string();
            if overflow_hash_fill && !text.is_empty() {
                if col_width_chars == 0 {
                    text.clear();
                } else {
                    let text_px = crate::win_locale::measure_calibri11_text_px(&text)
                        .unwrap_or_else(|| (text.chars().count() as u32).saturating_mul(7));
                    if text_px > (col_width_chars as u32).saturating_mul(7) {
                        text = "#".repeat(col_width_chars);
                    }
                }
            }
            (text, default_color)
        }
        StoredValue::Number(n) => {
            if is_general {
                (
                    crate::format::format_general_cell_number_for_width(
                        *n,
                        col_width_chars,
                        overflow_hash_fill,
                    ),
                    default_color,
                )
            } else {
                match crate::format::format_cell_display_value_px(
                    &CellValue::Number(*n),
                    &style.num_format,
                    col_width_chars,
                    col_avail_px,
                    date_1904,
                    overflow_hash_fill,
                ) {
                    Ok(fmt) => (fmt.text, fmt.color_rgb.or(default_color)),
                    Err(_) => (
                        if overflow_hash_fill {
                            "#".repeat(col_width_chars)
                        } else {
                            format_number(*n)
                        },
                        default_color,
                    ),
                }
            }
        }
        StoredValue::SharedText(id) => {
            let s = sst.get(*id).unwrap_or_default().to_string();
            if is_general {
                (s, default_color)
            } else {
                match format_cell_value(
                    &CellValue::Text(s.clone()),
                    &style.num_format,
                    col_width_chars,
                    date_1904,
                ) {
                    Ok(fmt) => (fmt.text, fmt.color_rgb.or(default_color)),
                    Err(_) => (s, default_color),
                }
            }
        }
        StoredValue::InlineText(s) => {
            if is_general {
                (s.clone(), default_color)
            } else {
                match format_cell_value(
                    &CellValue::Text(s.clone()),
                    &style.num_format,
                    col_width_chars,
                    date_1904,
                ) {
                    Ok(fmt) => (fmt.text, fmt.color_rgb.or(default_color)),
                    Err(_) => (s.clone(), default_color),
                }
            }
        }
    }
}
