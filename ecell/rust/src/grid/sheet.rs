use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::ControlFlow;

use serde::{Deserialize, Serialize};

use super::cell::{CellRecord, CellValue, StoredValue};
use super::cf::ConditionalFormatRule;
use super::coord::{validate_col, validate_row, CellBounds, CellCoord};
use super::drawing::{normalize_drawing_z_orders, resolve_drawing_rect, DrawingObject};
use super::filter_sort::{AutoFilterState, SortSpec};
use super::page_setup::{PageSetupSpec, WindowViewMode};
use super::protection::{ProtectedRange, SheetProtection};
use super::sparkline::SparklineGroup;
use super::style::validate_rgb;
use super::style::{FontPatch, FontVertAlign, UnderlineStyle};
use super::table::{ExcelTable, TableCellVisual};
use super::validation::ValidationRule;
use super::GridError;
use crate::{MAX_COLS, MAX_ROWS};

pub const TILE_ROWS: u32 = 64;
pub const TILE_COLS: u16 = 16;
pub const TILE_CELLS: usize = (TILE_ROWS as usize) * (TILE_COLS as usize);

pub const DEFAULT_COL_WIDTH: f64 = 64.0;
pub const DEFAULT_ROW_HEIGHT: f64 = 20.0;

const NONE_CELL: Option<CellRecord> = None;

pub(crate) const PART_OF_ARRAY: &str = "You can't change part of an array.";

/// Fixed-size `64 x 16` sparse storage tile allocated on demand.
#[derive(Debug, Clone)]
pub struct Tile {
    cells: [Option<CellRecord>; TILE_CELLS],
    non_empty_count: u16,
}

impl Tile {
    fn new() -> Self {
        Self {
            cells: [NONE_CELL; TILE_CELLS],
            non_empty_count: 0,
        }
    }

    #[inline]
    fn local_index(row: u32, col: u16) -> usize {
        ((row % TILE_ROWS) as usize) * (TILE_COLS as usize) + ((col % TILE_COLS) as usize)
    }

    #[inline]
    fn tile_key(row: u32, col: u16) -> (u32, u16) {
        (row / TILE_ROWS, col / TILE_COLS)
    }
}

/// Worksheet tab visibility matching OOXML `ST_SheetState`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum SheetVisibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

impl SheetVisibility {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Visible => "visible",
            Self::Hidden => "hidden",
            Self::VeryHidden => "veryHidden",
        }
    }

    pub fn parse_ooxml(s: &str) -> Self {
        match s.trim() {
            "hidden" => Self::Hidden,
            "veryHidden" => Self::VeryHidden,
            _ => Self::Visible,
        }
    }

    pub fn parse_api(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "visible" => Ok(Self::Visible),
            "hidden" => Ok(Self::Hidden),
            "veryhidden" | "very_hidden" => Ok(Self::VeryHidden),
            _ => Err(GridError::InvalidProtection(format!(
                "unknown sheet visibility '{s}'; expected 'visible', 'hidden', or 'veryHidden'"
            ))),
        }
    }
}

/// Cell comment metadata (plain text concatenated from runs + optional author).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct CellComment {
    pub text: String,
    pub author: Option<String>,
}

/// Inline rich-text formatting run inside a cell string (`xl/sharedStrings.xml` `<si><r>`).
#[derive(Debug, Clone, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub struct RichTextRun {
    pub text: String,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strike: bool,
    pub font_name: Option<String>,
    /// Font size in tenths of a point (e.g. `140` = 14.0 pt).
    pub font_size_tenth_pt: Option<u16>,
    /// 8-hex ARGB color string (e.g. `"FFFF0000"`).
    pub color_argb: Option<String>,
    #[serde(default)]
    pub vert_align: FontVertAlign,
}

impl RichTextRun {
    pub fn has_formatting(&self) -> bool {
        self.bold
            || self.italic
            || self.underline
            || self.strike
            || self.font_name.as_deref().is_some_and(|s| !s.is_empty())
            || self.font_size_tenth_pt.is_some()
            || self.color_argb.as_deref().is_some_and(|s| !s.is_empty())
            || self.vert_align != FontVertAlign::None
    }

    /// Takes the font settings given to the whole cell; what the patch leaves out stays.
    pub fn apply_font_patch(&mut self, patch: &FontPatch) {
        if let Some(name) = &patch.name {
            self.font_name = Some(name.clone());
        }
        if let Some(size) = patch.size {
            self.font_size_tenth_pt = Some((size * 10.0).round() as u16);
        }
        if let Some(on) = patch.bold {
            self.bold = on;
        }
        if let Some(on) = patch.italic {
            self.italic = on;
        }
        if let Some(kind) = patch.underline {
            self.underline = kind != UnderlineStyle::None;
        }
        if let Some(on) = patch.strikethrough {
            self.strike = on;
        }
        if let Some(align) = patch.vert_align {
            self.vert_align = align;
        }
        for (flag, align) in [
            (patch.superscript, FontVertAlign::Superscript),
            (patch.subscript, FontVertAlign::Subscript),
        ] {
            match flag {
                Some(true) => self.vert_align = align,
                Some(false) if self.vert_align == align => self.vert_align = FontVertAlign::None,
                _ => {}
            }
        }
        if let Some(color) = patch.color_rgb {
            self.color_argb = color.map(|rgb| format!("FF{:06X}", rgb & 0xFF_FFFF));
        }
    }
}

/// Collaborator identity entry (`xl/persons/person.xml`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PersonRecord {
    pub id: String,
    pub display_name: String,
    pub user_id: Option<String>,
    pub provider_id: Option<String>,
}

/// `@mention` span inside a threaded comment (`<mentions><mention .../></mentions>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ThreadedMention {
    pub mention_person_id: String,
    pub mention_id: String,
    pub start_index: u32,
    pub length: u32,
}

/// Modern Excel 365 threaded comment or reply (`xl/threadedComments/threadedComment*.xml`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ThreadedComment {
    pub id: String,
    pub coord: CellCoord,
    pub parent_id: Option<String>,
    pub person_id: String,
    pub done: bool,
    pub d_t: String,
    pub text: String,
    pub mentions: Vec<ThreadedMention>,
}

/// Pen style for worksheet digital ink strokes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum InkPenKind {
    #[default]
    Pen,
    Highlighter,
}

impl InkPenKind {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Pen => "pen",
            Self::Highlighter => "highlighter",
        }
    }

    pub fn parse_str(s: &str) -> Result<Self, GridError> {
        match s.trim().to_ascii_lowercase().as_str() {
            "pen" => Ok(Self::Pen),
            "highlighter" => Ok(Self::Highlighter),
            _ => Err(GridError::InvalidDrawing(format!(
                "unknown ink pen kind '{s}'; expected 'pen' or 'highlighter'"
            ))),
        }
    }
}

/// Freehand digital ink stroke stored in scrollable sheet pixel coordinates.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct InkStroke {
    pub id: u32,
    pub pen_kind: InkPenKind,
    pub color_rgb: u32,
    pub width_px: f64,
    pub opacity: f64,
    pub points: Vec<(f64, f64)>,
}

/// Excel 16 worksheet `<webPublishItems><webPublishItem .../>` entry (`Workbook.PublishObjects`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct WebPublishItemSpec {
    pub id: u32,
    pub div_id: String,
    pub source_type: String,
    pub source_ref: Option<String>,
    pub source_object: Option<String>,
    pub destination_file: String,
    pub title: Option<String>,
    pub auto_republish: bool,
}

/// Snapshot of worksheet hidden row/column visibility state for Document Inspector & Custom Views.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub struct SheetHiddenSnapshot {
    manual_hidden_rows: HashSet<u32>,
    manual_hidden_row_bands: Vec<(u32, u32)>,
    filter_hidden_rows: HashSet<u32>,
    outline_hidden_rows: HashSet<u32>,
    hidden_rows: HashSet<u32>,
    manual_hidden_cols: HashSet<u16>,
    manual_hidden_col_bands: Vec<(u32, u32)>,
    outline_hidden_cols: HashSet<u16>,
    hidden_cols: HashSet<u16>,
    collapsed_outline_rows: HashSet<u32>,
    collapsed_outline_cols: HashSet<u16>,
}

impl SheetHiddenSnapshot {
    pub fn has_hidden_rows(&self) -> bool {
        !self.manual_hidden_rows.is_empty()
            || !self.manual_hidden_row_bands.is_empty()
            || !self.outline_hidden_rows.is_empty()
            || !self.filter_hidden_rows.is_empty()
            || !self.hidden_rows.is_empty()
    }

    pub fn has_hidden_cols(&self) -> bool {
        !self.manual_hidden_cols.is_empty()
            || !self.manual_hidden_col_bands.is_empty()
            || !self.outline_hidden_cols.is_empty()
            || !self.hidden_cols.is_empty()
    }
}

/// Cell hyperlink metadata (external URL or internal workbook location).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct CellHyperlink {
    pub target: String,
    pub location: Option<String>,
    pub display: Option<String>,
    pub tooltip: Option<String>,
}

impl CellHyperlink {
    /// Returns the combined target URI/location string for external or internal links.
    pub fn effective_target(&self) -> String {
        match (&self.target.is_empty(), &self.location) {
            (false, Some(loc)) if !loc.is_empty() => format!("{}#{}", self.target, loc),
            (false, _) => self.target.clone(),
            (true, Some(loc)) => loc.clone(),
            (true, None) => String::new(),
        }
    }
}

/// Sparse worksheet grid supporting Excel's full `1,048,576 x 16,384` bounds.
/// Excel 16 worksheet `<ignoredErrors><ignoredError .../></ignoredErrors>` entry.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct IgnoredErrorEntry {
    pub sqref: String,
    #[serde(default)]
    pub eval_error: bool,
    #[serde(default)]
    pub two_digit_text_year: bool,
    #[serde(default)]
    pub number_stored_as_text: bool,
    #[serde(default)]
    pub formula: bool,
    #[serde(default)]
    pub formula_range: bool,
    #[serde(default)]
    pub unlocked_formula: bool,
    #[serde(default)]
    pub empty_cell_reference: bool,
    #[serde(default)]
    pub list_data_validation: bool,
    #[serde(default)]
    pub calculated_column: bool,
}

impl IgnoredErrorEntry {
    pub fn has_any_flag(&self) -> bool {
        self.eval_error
            || self.two_digit_text_year
            || self.number_stored_as_text
            || self.formula
            || self.formula_range
            || self.unlocked_formula
            || self.empty_cell_reference
            || self.list_data_validation
            || self.calculated_column
    }
}

/// Excel 16 `<dataConsolidate><dataRefs><dataRef ref="..." name="..." sheet="..." r:id="..."/></dataRefs></dataConsolidate>` source reference.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct DataConsolidateRef {
    #[serde(default)]
    pub ref_range: String,
    #[serde(default)]
    pub name: Option<String>,
    #[serde(default)]
    pub sheet: Option<String>,
    #[serde(default)]
    pub rid: Option<String>,
}

/// Excel 16 worksheet `<dataConsolidate function="..." startLabels="1" leftLabels="1" topLabels="1" link="1">` model.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct DataConsolidateSpec {
    #[serde(default)]
    pub function: String,
    #[serde(default)]
    pub start_labels: bool,
    #[serde(default)]
    pub left_labels: bool,
    #[serde(default)]
    pub top_labels: bool,
    #[serde(default)]
    pub link: bool,
    #[serde(default)]
    pub refs: Vec<DataConsolidateRef>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct HeaderFooterPictureSpec {
    pub media_id: u32,
    pub title: String,
    pub width_pt: f64,
    pub height_pt: f64,
}

#[derive(Debug, Clone)]
pub struct Worksheet {
    name: String,
    tiles: HashMap<(u32, u16), Box<Tile>>,
    col_widths: HashMap<u16, f64>,
    row_heights: HashMap<u32, f64>,
    col_width_bands: Vec<(u32, u32, f64)>,
    row_height_bands: Vec<(u32, u32, f64)>,
    row_styles: HashMap<u32, u32>,
    col_styles: HashMap<u16, u32>,
    manual_hidden_rows: HashSet<u32>,
    manual_hidden_row_bands: Vec<(u32, u32)>,
    filter_hidden_rows: HashSet<u32>,
    outline_hidden_rows: HashSet<u32>,
    hidden_rows: HashSet<u32>,
    manual_hidden_cols: HashSet<u16>,
    manual_hidden_col_bands: Vec<(u32, u32)>,
    outline_hidden_cols: HashSet<u16>,
    hidden_cols: HashSet<u16>,
    row_outline_levels: HashMap<u32, u8>,
    col_outline_levels: HashMap<u16, u8>,
    collapsed_outline_rows: HashSet<u32>,
    collapsed_outline_cols: HashSet<u16>,
    outline_summary_below: bool,
    outline_summary_right: bool,
    outline_apply_styles: bool,
    auto_page_breaks: bool,
    tab_color_rgb: Option<u32>,
    visibility: SheetVisibility,
    comments: HashMap<CellCoord, CellComment>,
    threaded_comments: Vec<ThreadedComment>,
    ink_strokes: Vec<InkStroke>,
    comments_dirty: bool,
    form_controls_dirty: bool,
    hyperlinks: HashMap<CellCoord, CellHyperlink>,
    default_style_id: u32,
    default_style_overrides: HashSet<CellCoord>,
    merged_ranges: Vec<(CellCoord, CellCoord)>,
    tables: Vec<ExcelTable>,
    auto_filter: Option<AutoFilterState>,
    sort_state: Option<SortSpec>,
    cf_rules: Vec<ConditionalFormatRule>,
    validation_rules: Vec<ValidationRule>,
    drawings: Vec<DrawingObject>,
    sparkline_groups: Vec<SparklineGroup>,
    freeze_panes: (u32, u16),
    split_panes: (u32, u16),
    split_active_pane: Option<String>,
    right_to_left: bool,
    page_setup: PageSetupSpec,
    manual_row_breaks: BTreeSet<u32>,
    manual_col_breaks: BTreeSet<u16>,
    window_view: WindowViewMode,
    show_gridlines: bool,
    show_headings: bool,
    show_outline_symbols: bool,
    show_formulas: bool,
    show_zeros: bool,
    zoom_scale: Option<u16>,
    zoom_scale_normal: Option<u16>,
    zoom_scale_page_layout: Option<u16>,
    zoom_scale_page_break: Option<u16>,
    active_cell: Option<String>,
    selection_sqref: Option<String>,
    top_left_cell: Option<String>,
    gridline_color_id: Option<u8>,
    show_white_space: bool,
    show_ruler: bool,
    window_protection: bool,
    code_name: Option<String>,
    enable_format_conditions_calc: bool,
    transition_evaluation: bool,
    transition_entry: bool,
    published: bool,
    sync_horizontal: bool,
    sync_vertical: bool,
    sync_ref: Option<String>,
    sheet_format_thick_top: bool,
    sheet_format_thick_bottom: bool,
    base_col_width: Option<u8>,
    /// Size of cells that have none of their own, when it is not the usual one.
    default_col_px: Option<f64>,
    default_row_px: Option<f64>,
    /// Style of the Normal font, which column widths and paper sizes are based on.
    normal_style_id: u32,
    digit_px: f64,
    cell_watches: Vec<String>,
    sheet_calc_full_on_load: bool,
    phonetic_type: Option<String>,
    phonetic_alignment: Option<String>,
    filter_mode: bool,
    data_consolidate: Option<DataConsolidateSpec>,
    custom_properties: Vec<(String, String)>,
    web_publish_items: Vec<WebPublishItemSpec>,
    ignored_errors: Vec<IgnoredErrorEntry>,
    background_image_media_id: Option<u32>,
    header_footer_pictures: BTreeMap<String, HeaderFooterPictureSpec>,
    sheet_protection: Option<SheetProtection>,
    protected_ranges: Vec<ProtectedRange>,
    unlocked_range_titles: HashSet<String>,
    data_tables: Vec<crate::grid::DataTableSpec>,
    scenarios: Vec<crate::grid::ScenarioSpec>,
    current_scenario: Option<usize>,
    show_scenario: Option<usize>,
    used_bounds: Option<CellBounds>,
    formula_cell_count: usize,
    spill_origins: HashMap<CellCoord, (u32, u16)>,
    spill_targets: HashMap<CellCoord, CellCoord>,
}

impl Worksheet {
    pub fn new(name: impl Into<String>) -> Self {
        Self {
            name: name.into(),
            tiles: HashMap::new(),
            col_widths: HashMap::new(),
            row_heights: HashMap::new(),
            col_width_bands: Vec::new(),
            row_height_bands: Vec::new(),
            row_styles: HashMap::new(),
            col_styles: HashMap::new(),
            manual_hidden_rows: HashSet::new(),
            manual_hidden_row_bands: Vec::new(),
            filter_hidden_rows: HashSet::new(),
            outline_hidden_rows: HashSet::new(),
            hidden_rows: HashSet::new(),
            manual_hidden_cols: HashSet::new(),
            manual_hidden_col_bands: Vec::new(),
            outline_hidden_cols: HashSet::new(),
            hidden_cols: HashSet::new(),
            row_outline_levels: HashMap::new(),
            col_outline_levels: HashMap::new(),
            collapsed_outline_rows: HashSet::new(),
            collapsed_outline_cols: HashSet::new(),
            outline_summary_below: true,
            outline_summary_right: true,
            outline_apply_styles: false,
            auto_page_breaks: true,
            tab_color_rgb: None,
            visibility: SheetVisibility::Visible,
            comments: HashMap::new(),
            threaded_comments: Vec::new(),
            ink_strokes: Vec::new(),
            comments_dirty: false,
            form_controls_dirty: false,
            hyperlinks: HashMap::new(),
            default_style_id: 0,
            default_style_overrides: HashSet::new(),
            merged_ranges: Vec::new(),
            tables: Vec::new(),
            auto_filter: None,
            sort_state: None,
            cf_rules: Vec::new(),
            validation_rules: Vec::new(),
            drawings: Vec::new(),
            sparkline_groups: Vec::new(),
            freeze_panes: (0, 0),
            split_panes: (0, 0),
            split_active_pane: None,
            right_to_left: false,
            page_setup: PageSetupSpec::default(),
            manual_row_breaks: BTreeSet::new(),
            manual_col_breaks: BTreeSet::new(),
            window_view: WindowViewMode::Normal,
            show_gridlines: true,
            show_headings: true,
            show_outline_symbols: true,
            show_formulas: false,
            show_zeros: true,
            zoom_scale: None,
            zoom_scale_normal: None,
            zoom_scale_page_layout: None,
            zoom_scale_page_break: None,
            active_cell: None,
            selection_sqref: None,
            top_left_cell: None,
            gridline_color_id: None,
            show_white_space: true,
            show_ruler: true,
            window_protection: false,
            code_name: None,
            enable_format_conditions_calc: true,
            transition_evaluation: false,
            transition_entry: false,
            published: true,
            sync_horizontal: false,
            sync_vertical: false,
            sync_ref: None,
            sheet_format_thick_top: false,
            sheet_format_thick_bottom: false,
            base_col_width: None,
            default_col_px: None,
            default_row_px: None,
            normal_style_id: 0,
            digit_px: 7.0,
            cell_watches: Vec::new(),
            sheet_calc_full_on_load: false,
            phonetic_type: None,
            phonetic_alignment: None,
            filter_mode: false,
            data_consolidate: None,
            custom_properties: Vec::new(),
            web_publish_items: Vec::new(),
            ignored_errors: Vec::new(),
            background_image_media_id: None,
            header_footer_pictures: BTreeMap::new(),
            sheet_protection: None,
            protected_ranges: Vec::new(),
            unlocked_range_titles: HashSet::new(),
            data_tables: Vec::new(),
            scenarios: Vec::new(),
            current_scenario: None,
            show_scenario: None,
            used_bounds: None,
            formula_cell_count: 0,
            spill_origins: HashMap::new(),
            spill_targets: HashMap::new(),
        }
    }

    pub fn name(&self) -> &str {
        &self.name
    }

    pub fn set_name(&mut self, name: impl Into<String>) {
        self.name = name.into();
    }

    pub fn allocated_chunk_count(&self) -> usize {
        self.tiles.len()
    }

    pub fn formula_cell_count(&self) -> usize {
        self.formula_cell_count
    }

    pub fn used_range(&self) -> Option<CellBounds> {
        self.used_bounds
    }

    pub fn merged_ranges(&self) -> &[(CellCoord, CellCoord)] {
        &self.merged_ranges
    }

    pub fn merge_containing(&self, row: u32, col: u16) -> Option<(CellCoord, CellCoord)> {
        self.merged_ranges
            .iter()
            .copied()
            .find(|&(tl, br)| row >= tl.row && row <= br.row && col >= tl.col && col <= br.col)
    }

    pub fn can_merge(&self, tl: CellCoord, br: CellCoord) -> Result<(), GridError> {
        let req_tl = CellCoord {
            row: tl.row.min(br.row),
            col: tl.col.min(br.col),
        };
        let req_br = CellCoord {
            row: tl.row.max(br.row),
            col: tl.col.max(br.col),
        };
        for &(e_tl, e_br) in &self.merged_ranges {
            if ranges_overlap((req_tl, req_br), (e_tl, e_br)) {
                return Err(GridError::MergeOverlap {
                    existing: (e_tl.as_tuple(), e_br.as_tuple()),
                    requested: (req_tl.as_tuple(), req_br.as_tuple()),
                });
            }
        }
        for tbl in &self.tables {
            if ranges_overlap((req_tl, req_br), tbl.range) {
                return Err(GridError::TableMergeConflict {
                    requested: (req_tl.as_tuple(), req_br.as_tuple()),
                    merge: (tbl.range.0.as_tuple(), tbl.range.1.as_tuple()),
                });
            }
        }
        Ok(())
    }

    pub(crate) fn set_merged_ranges(&mut self, ranges: Vec<(CellCoord, CellCoord)>) {
        self.merged_ranges = ranges;
    }

    pub fn tables(&self) -> &[ExcelTable] {
        &self.tables
    }

    pub(crate) fn tables_mut(&mut self) -> &mut Vec<ExcelTable> {
        &mut self.tables
    }

    pub(crate) fn set_tables(&mut self, tables: Vec<ExcelTable>) {
        self.tables = tables;
    }

    pub fn table_by_name(&self, name: &str) -> Option<&ExcelTable> {
        self.tables
            .iter()
            .find(|t| t.name.eq_ignore_ascii_case(name))
    }

    pub fn table_by_name_mut(&mut self, name: &str) -> Option<&mut ExcelTable> {
        self.tables
            .iter_mut()
            .find(|t| t.name.eq_ignore_ascii_case(name))
    }

    pub fn table_at(&self, row: u32, col: u16) -> Option<&ExcelTable> {
        let coord = CellCoord { row, col };
        self.tables.iter().find(|t| t.contains_coord(coord))
    }

    pub fn table_cell_visual(&self, row: u32, col: u16) -> Option<TableCellVisual> {
        self.table_at(row, col)
            .and_then(|t| t.cell_visual(row, col, None))
    }

    pub fn validate_table_bounds(
        &self,
        tl: CellCoord,
        br: CellCoord,
        ignore_table_id: Option<u32>,
    ) -> Result<(), GridError> {
        let req_tl = CellCoord {
            row: tl.row.min(br.row),
            col: tl.col.min(br.col),
        };
        let req_br = CellCoord {
            row: tl.row.max(br.row),
            col: tl.col.max(br.col),
        };
        for tbl in &self.tables {
            if Some(tbl.id) == ignore_table_id {
                continue;
            }
            if ranges_overlap((req_tl, req_br), tbl.range) {
                return Err(GridError::TableOverlap {
                    existing: (tbl.range.0.as_tuple(), tbl.range.1.as_tuple()),
                    requested: (req_tl.as_tuple(), req_br.as_tuple()),
                });
            }
        }
        for &(m_tl, m_br) in &self.merged_ranges {
            if ranges_overlap((req_tl, req_br), (m_tl, m_br)) {
                return Err(GridError::TableMergeConflict {
                    requested: (req_tl.as_tuple(), req_br.as_tuple()),
                    merge: (m_tl.as_tuple(), m_br.as_tuple()),
                });
            }
        }
        Ok(())
    }

    pub fn spill_origins(&self) -> &HashMap<CellCoord, (u32, u16)> {
        &self.spill_origins
    }

    pub fn spill_targets(&self) -> &HashMap<CellCoord, CellCoord> {
        &self.spill_targets
    }

    pub fn spill_bounds(&self, origin: CellCoord) -> Option<(u32, u16, u32, u16)> {
        self.spill_origins.get(&origin).map(|&(rows, cols)| {
            (
                origin.row,
                origin.col,
                origin.row + rows.saturating_sub(1),
                origin.col + cols.saturating_sub(1),
            )
        })
    }

    pub fn spill_origin_for(&self, coord: CellCoord) -> Option<CellCoord> {
        if self.spill_origins.contains_key(&coord) {
            Some(coord)
        } else {
            self.spill_targets.get(&coord).copied()
        }
    }

    /// The array formulas over several cells entered with Ctrl+Shift+Enter: first and last cell.
    pub fn array_blocks(&self) -> impl Iterator<Item = (CellCoord, CellCoord)> + '_ {
        self.spill_origins.keys().filter_map(|&tl| {
            let (rows, cols) = self.get_record(tl)?.array.get()?;
            let br = CellCoord {
                row: tl.row + rows - 1,
                col: tl.col + cols - 1,
            };
            (br != tl).then_some((tl, br))
        })
    }

    /// Excel changes such an array only as a whole.
    pub(crate) fn ensure_arrays_whole(
        &self,
        touched: impl Fn(CellCoord) -> bool,
    ) -> Result<(), GridError> {
        for (tl, br) in self.array_blocks() {
            let mut cells = (tl.row..=br.row)
                .flat_map(|row| (tl.col..=br.col).map(move |col| CellCoord { row, col }));
            let first = touched(tl);
            if cells.any(|c| touched(c) != first) {
                return Err(GridError::InvalidDataTool(PART_OF_ARRAY.to_string()));
            }
        }
        Ok(())
    }

    /// The same for something that takes no array at all, not even a whole one.
    pub(crate) fn ensure_no_arrays(&self, tl: CellCoord, br: CellCoord) -> Result<(), GridError> {
        if self
            .array_blocks()
            .any(|block| ranges_overlap(block, (tl, br)))
        {
            return Err(GridError::InvalidDataTool(PART_OF_ARRAY.to_string()));
        }
        Ok(())
    }

    pub fn is_spill_ghost(&self, coord: CellCoord) -> bool {
        self.spill_targets.contains_key(&coord)
    }

    pub(crate) fn register_spill_metadata(&mut self, origin: CellCoord, rows: u32, cols: u16) {
        if rows == 0 || cols == 0 {
            return;
        }
        self.spill_origins.insert(origin, (rows, cols));
        for dr in 0..rows {
            for dc in 0..cols {
                if dr == 0 && dc == 0 {
                    continue;
                }
                let ghost = CellCoord {
                    row: origin.row + dr,
                    col: origin.col + dc,
                };
                self.spill_targets.insert(ghost, origin);
            }
        }
    }

    pub(crate) fn detach_spill_ghost(&mut self, coord: CellCoord) -> Option<CellCoord> {
        self.spill_targets.remove(&coord)
    }

    pub(crate) fn set_spill_ghost_value(
        &mut self,
        origin: CellCoord,
        ghost: CellCoord,
        stored: StoredValue,
    ) {
        let style_id = self.get_record(ghost).map_or(0, |r| r.style_id);
        let mut rec = CellRecord::new(stored);
        rec.style_id = style_id;
        self.set_record(ghost, Some(rec));
        self.spill_targets.insert(ghost, origin);
    }

    pub(crate) fn set_spill_origin_dims(&mut self, origin: CellCoord, rows: u32, cols: u16) {
        self.spill_origins.insert(origin, (rows, cols));
    }

    pub(crate) fn clear_spill_outside_rect(
        &mut self,
        origin: CellCoord,
        rows: u32,
        cols: u16,
    ) -> Vec<CellCoord> {
        let Some((old_rows, old_cols)) = self.spill_origins.get(&origin).copied() else {
            return Vec::new();
        };
        let end_r = origin.row + rows;
        let end_c = origin.col + cols;
        let mut outside: Vec<CellCoord> = Vec::new();
        if (old_rows as u64) * (old_cols as u64) <= 262_144 {
            for dr in 0..old_rows {
                for dc in 0..old_cols {
                    if dr == 0 && dc == 0 {
                        continue;
                    }
                    let c = CellCoord {
                        row: origin.row + dr,
                        col: origin.col + dc,
                    };
                    if (c.row >= end_r || c.col >= end_c)
                        && self.spill_targets.get(&c) == Some(&origin)
                    {
                        outside.push(c);
                    }
                }
            }
        } else {
            outside.extend(self.spill_targets.iter().filter_map(|(&g, &owner)| {
                (owner == origin && (g.row >= end_r || g.col >= end_c)).then_some(g)
            }));
        }

        let mut hit_boundary = false;
        for &g in &outside {
            self.spill_targets.remove(&g);
            if let Some(rec) = self.get_record(g) {
                if rec.formula.is_none() {
                    let style_id = rec.style_id;
                    let next = (style_id != 0).then(|| CellRecord::empty_with_style(style_id));
                    if self.set_record_deferred_bounds(g, next).1 {
                        hit_boundary = true;
                    }
                }
            }
        }
        if hit_boundary {
            self.recompute_used_bounds();
        }
        outside
    }

    pub(crate) fn clear_spill_for_origin(&mut self, origin: CellCoord) -> Vec<CellCoord> {
        let old_dims = self.spill_origins.remove(&origin);
        let mut ghosts: Vec<CellCoord> = Vec::new();
        if let Some((rows, cols)) = old_dims {
            if (rows as u64) * (cols as u64) <= 262_144 {
                for dr in 0..rows {
                    for dc in 0..cols {
                        if dr == 0 && dc == 0 {
                            continue;
                        }
                        let c = CellCoord {
                            row: origin.row + dr,
                            col: origin.col + dc,
                        };
                        if self.spill_targets.get(&c) == Some(&origin) {
                            ghosts.push(c);
                        }
                    }
                }
            } else {
                ghosts.extend(
                    self.spill_targets
                        .iter()
                        .filter_map(|(&g, &owner)| (owner == origin).then_some(g)),
                );
            }
        } else {
            ghosts.extend(
                self.spill_targets
                    .iter()
                    .filter_map(|(&g, &owner)| (owner == origin).then_some(g)),
            );
        }

        let mut hit_boundary = false;
        for &g in &ghosts {
            self.spill_targets.remove(&g);
            if let Some(rec) = self.get_record(g) {
                if rec.formula.is_none() {
                    let style_id = rec.style_id;
                    let next = (style_id != 0).then(|| CellRecord::empty_with_style(style_id));
                    if self.set_record_deferred_bounds(g, next).1 {
                        hit_boundary = true;
                    }
                }
            }
        }
        if hit_boundary {
            self.recompute_used_bounds();
        }
        ghosts
    }

    pub fn freeze_panes(&self) -> (u32, u16) {
        self.freeze_panes
    }

    pub fn set_freeze_panes(&mut self, rows: u32, cols: u16) -> Result<(u32, u16), GridError> {
        validate_row(rows)?;
        validate_col(cols)?;
        let prev = self.freeze_panes;
        self.freeze_panes = (rows, cols);
        if rows > 0 || cols > 0 {
            self.split_panes = (0, 0);
            self.split_active_pane = None;
        }
        Ok(prev)
    }

    pub fn split_panes(&self) -> (u32, u16) {
        self.split_panes
    }

    pub fn set_split_panes(&mut self, rows: u32, cols: u16) -> Result<(u32, u16), GridError> {
        validate_row(rows)?;
        validate_col(cols)?;
        let prev = self.split_panes;
        self.split_panes = (rows, cols);
        if rows > 0 || cols > 0 {
            self.freeze_panes = (0, 0);
        } else {
            self.split_active_pane = None;
        }
        Ok(prev)
    }

    pub fn split_active_pane(&self) -> Option<&str> {
        self.split_active_pane.as_deref()
    }

    pub fn set_split_active_pane(&mut self, pane: Option<String>) -> Option<String> {
        let norm = pane.and_then(|s| match s.trim() {
            "topLeft" | "topRight" | "bottomLeft" | "bottomRight" => Some(s.trim().to_string()),
            _ => None,
        });
        std::mem::replace(&mut self.split_active_pane, norm)
    }

    pub fn right_to_left(&self) -> bool {
        self.right_to_left
    }

    pub fn set_right_to_left(&mut self, rtl: bool) -> bool {
        std::mem::replace(&mut self.right_to_left, rtl)
    }

    pub(crate) fn set_spill_state(
        &mut self,
        origins: HashMap<CellCoord, (u32, u16)>,
        targets: HashMap<CellCoord, CellCoord>,
    ) {
        self.spill_origins = origins;
        self.spill_targets = targets;
    }

    pub fn page_setup(&self) -> &PageSetupSpec {
        &self.page_setup
    }

    pub fn set_page_setup(&mut self, spec: PageSetupSpec) -> Result<PageSetupSpec, GridError> {
        spec.validate()?;
        Ok(std::mem::replace(&mut self.page_setup, spec))
    }

    pub fn manual_row_breaks(&self) -> &BTreeSet<u32> {
        &self.manual_row_breaks
    }

    pub fn set_manual_row_break(&mut self, row: u32, enabled: bool) -> Result<bool, GridError> {
        validate_row(row)?;
        if row == 0 {
            return Err(GridError::InvalidPageSetup(
                "row page break index must be >= 1".to_string(),
            ));
        }
        if enabled {
            Ok(!self.manual_row_breaks.insert(row))
        } else {
            Ok(self.manual_row_breaks.remove(&row))
        }
    }

    pub(crate) fn set_manual_row_breaks(&mut self, breaks: BTreeSet<u32>) {
        self.manual_row_breaks = breaks;
    }

    pub fn manual_col_breaks(&self) -> &BTreeSet<u16> {
        &self.manual_col_breaks
    }

    pub fn set_manual_col_break(&mut self, col: u16, enabled: bool) -> Result<bool, GridError> {
        validate_col(col)?;
        if col == 0 {
            return Err(GridError::InvalidPageSetup(
                "column page break index must be >= 1".to_string(),
            ));
        }
        if enabled {
            Ok(!self.manual_col_breaks.insert(col))
        } else {
            Ok(self.manual_col_breaks.remove(&col))
        }
    }

    pub(crate) fn set_manual_col_breaks(&mut self, breaks: BTreeSet<u16>) {
        self.manual_col_breaks = breaks;
    }

    pub fn reset_all_page_breaks(&mut self) -> (BTreeSet<u32>, BTreeSet<u16>) {
        let prev_r = std::mem::take(&mut self.manual_row_breaks);
        let prev_c = std::mem::take(&mut self.manual_col_breaks);
        (prev_r, prev_c)
    }

    pub fn window_view(&self) -> WindowViewMode {
        self.window_view
    }

    pub fn set_window_view(&mut self, view: WindowViewMode) -> WindowViewMode {
        std::mem::replace(&mut self.window_view, view)
    }

    pub fn show_gridlines(&self) -> bool {
        self.show_gridlines
    }

    pub fn set_show_gridlines(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_gridlines, show)
    }

    pub fn show_headings(&self) -> bool {
        self.show_headings
    }

    pub fn set_show_headings(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_headings, show)
    }

    pub fn show_outline_symbols(&self) -> bool {
        self.show_outline_symbols
    }

    pub fn set_show_outline_symbols(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_outline_symbols, show)
    }

    pub fn active_cell(&self) -> Option<&str> {
        self.active_cell.as_deref()
    }

    pub fn set_active_cell(&mut self, a1: Option<String>) {
        self.active_cell = a1.and_then(|s| {
            let t = s.trim().to_ascii_uppercase();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn selection_sqref(&self) -> Option<&str> {
        self.selection_sqref.as_deref()
    }

    pub fn set_selection_sqref(&mut self, sqref: Option<String>) {
        self.selection_sqref = sqref.and_then(|s| {
            let t = s.trim().to_ascii_uppercase();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn top_left_cell(&self) -> Option<&str> {
        self.top_left_cell.as_deref()
    }

    pub fn set_top_left_cell(&mut self, a1: Option<String>) {
        self.top_left_cell = a1.and_then(|s| {
            let t = s.trim().to_ascii_uppercase();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn gridline_color_id(&self) -> Option<u8> {
        self.gridline_color_id
    }

    pub fn set_gridline_color_id(&mut self, color_id: Option<u8>) {
        self.gridline_color_id = color_id.map(|c| c.min(64));
    }

    pub fn show_white_space(&self) -> bool {
        self.show_white_space
    }

    pub fn set_show_white_space(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_white_space, show)
    }

    pub fn show_ruler(&self) -> bool {
        self.show_ruler
    }

    pub fn set_show_ruler(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_ruler, show)
    }

    pub fn window_protection(&self) -> bool {
        self.window_protection
    }

    pub fn set_window_protection(&mut self, protected: bool) -> bool {
        std::mem::replace(&mut self.window_protection, protected)
    }

    pub fn outline_apply_styles(&self) -> bool {
        self.outline_apply_styles
    }

    pub fn set_outline_apply_styles(&mut self, apply: bool) {
        self.outline_apply_styles = apply;
    }

    pub fn auto_page_breaks(&self) -> bool {
        self.auto_page_breaks
    }

    pub fn set_auto_page_breaks(&mut self, enabled: bool) {
        self.auto_page_breaks = enabled;
    }

    pub fn code_name(&self) -> Option<&str> {
        self.code_name.as_deref()
    }

    pub fn enable_format_conditions_calc(&self) -> bool {
        self.enable_format_conditions_calc
    }

    pub fn set_enable_format_conditions_calc(&mut self, enabled: bool) {
        self.enable_format_conditions_calc = enabled;
    }

    pub fn transition_evaluation(&self) -> bool {
        self.transition_evaluation
    }

    pub fn set_transition_evaluation(&mut self, enabled: bool) {
        self.transition_evaluation = enabled;
    }

    pub fn transition_entry(&self) -> bool {
        self.transition_entry
    }

    pub fn set_transition_entry(&mut self, enabled: bool) {
        self.transition_entry = enabled;
    }

    pub fn published(&self) -> bool {
        self.published
    }

    pub fn set_published(&mut self, published: bool) {
        self.published = published;
    }

    pub fn sync_horizontal(&self) -> bool {
        self.sync_horizontal
    }

    pub fn set_sync_horizontal(&mut self, enabled: bool) {
        self.sync_horizontal = enabled;
    }

    pub fn sync_vertical(&self) -> bool {
        self.sync_vertical
    }

    pub fn set_sync_vertical(&mut self, enabled: bool) {
        self.sync_vertical = enabled;
    }

    pub fn sync_ref(&self) -> Option<&str> {
        self.sync_ref.as_deref()
    }

    pub fn set_sync_ref(&mut self, a1: Option<String>) {
        self.sync_ref = a1.and_then(|s| {
            let t = s.trim().to_string();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn sheet_format_thick_top(&self) -> bool {
        self.sheet_format_thick_top
    }

    pub fn set_sheet_format_thick_top(&mut self, enabled: bool) {
        self.sheet_format_thick_top = enabled;
    }

    pub fn sheet_format_thick_bottom(&self) -> bool {
        self.sheet_format_thick_bottom
    }

    pub fn set_sheet_format_thick_bottom(&mut self, enabled: bool) {
        self.sheet_format_thick_bottom = enabled;
    }

    pub fn default_col_px(&self) -> f64 {
        self.default_col_px.unwrap_or(DEFAULT_COL_WIDTH)
    }

    pub fn default_row_px(&self) -> f64 {
        self.default_row_px.unwrap_or(DEFAULT_ROW_HEIGHT)
    }

    /// Pixels of a digit of the Normal font: files give the width of columns in this unit.
    pub fn digit_px(&self) -> f64 {
        self.digit_px
    }

    pub fn normal_style_id(&self) -> u32 {
        self.normal_style_id
    }

    /// Sets the Normal style and the size of the cells that have none of their own.
    pub(crate) fn set_normal_cell(
        &mut self,
        style_id: u32,
        digit_px: f64,
        col_px: f64,
        row_px: f64,
    ) {
        self.normal_style_id = style_id;
        self.digit_px = digit_px.max(1.0);
        self.default_col_px =
            (validate_dimension(col_px).is_ok() && col_px != DEFAULT_COL_WIDTH).then_some(col_px);
        self.default_row_px =
            (validate_dimension(row_px).is_ok() && row_px != DEFAULT_ROW_HEIGHT).then_some(row_px);
    }

    pub fn base_col_width(&self) -> Option<u8> {
        self.base_col_width
    }

    pub fn set_base_col_width(&mut self, width: Option<u8>) {
        self.base_col_width = width.filter(|&w| w > 0);
    }

    pub fn cell_watches(&self) -> &[String] {
        &self.cell_watches
    }

    pub fn set_cell_watches(&mut self, watches: Vec<String>) {
        self.cell_watches = watches
            .into_iter()
            .map(|s| s.trim().to_ascii_uppercase())
            .filter(|s| !s.is_empty())
            .collect();
    }

    pub fn push_cell_watch(&mut self, r: String) {
        let norm = r.trim().to_ascii_uppercase();
        if !norm.is_empty() && !self.cell_watches.contains(&norm) {
            self.cell_watches.push(norm);
        }
    }

    pub fn sheet_calc_full_on_load(&self) -> bool {
        self.sheet_calc_full_on_load
    }

    pub fn set_sheet_calc_full_on_load(&mut self, full: bool) {
        self.sheet_calc_full_on_load = full;
    }

    pub fn phonetic_type(&self) -> Option<&str> {
        self.phonetic_type.as_deref()
    }

    pub fn set_phonetic_type(&mut self, kind: Option<String>) {
        self.phonetic_type = kind.and_then(|s| match s.trim() {
            "halfwidthKatakana" | "fullwidthKatakana" | "Hiragana" | "noConversion" => {
                Some(s.trim().to_string())
            }
            other if other.eq_ignore_ascii_case("hiragana") => Some("Hiragana".to_string()),
            other if other.eq_ignore_ascii_case("noconversion") => Some("noConversion".to_string()),
            _ => None,
        });
    }

    pub fn phonetic_alignment(&self) -> Option<&str> {
        self.phonetic_alignment.as_deref()
    }

    pub fn set_phonetic_alignment(&mut self, align: Option<String>) {
        self.phonetic_alignment = align.and_then(|s| match s.trim() {
            "noControl" | "left" | "center" | "distributed" => Some(s.trim().to_string()),
            _ => None,
        });
    }

    pub fn filter_mode(&self) -> bool {
        self.filter_mode
    }

    pub fn set_filter_mode(&mut self, enabled: bool) {
        self.filter_mode = enabled;
    }

    pub fn data_consolidate(&self) -> Option<&DataConsolidateSpec> {
        self.data_consolidate.as_ref()
    }

    pub fn set_data_consolidate(&mut self, spec: Option<DataConsolidateSpec>) {
        self.data_consolidate = spec.filter(|s| !s.refs.is_empty());
    }

    pub fn custom_properties(&self) -> &[(String, String)] {
        &self.custom_properties
    }

    pub fn set_custom_properties(&mut self, props: Vec<(String, String)>) {
        let mut clean = Vec::new();
        for (k, v) in props {
            let kt = k.trim().to_string();
            if kt.is_empty() {
                continue;
            }
            if let Some(existing) = clean
                .iter_mut()
                .find(|(ek, _): &&mut (String, String)| ek.eq_ignore_ascii_case(&kt))
            {
                existing.1 = v;
            } else {
                clean.push((kt, v));
            }
        }
        self.custom_properties = clean;
    }

    pub fn web_publish_items(&self) -> &[WebPublishItemSpec] {
        &self.web_publish_items
    }

    pub fn set_web_publish_items(&mut self, items: Vec<WebPublishItemSpec>) {
        self.web_publish_items = items
            .into_iter()
            .filter(|it| !it.div_id.trim().is_empty() && !it.destination_file.trim().is_empty())
            .collect();
    }

    pub fn ignored_errors(&self) -> &[IgnoredErrorEntry] {
        &self.ignored_errors
    }

    pub fn set_ignored_errors(&mut self, entries: Vec<IgnoredErrorEntry>) {
        self.ignored_errors = entries
            .into_iter()
            .filter(|e| !e.sqref.trim().is_empty() && e.has_any_flag())
            .collect();
    }

    pub fn background_image_media_id(&self) -> Option<u32> {
        self.background_image_media_id
    }

    pub fn set_background_image_media_id(&mut self, media_id: Option<u32>) {
        self.background_image_media_id = media_id;
    }

    pub fn header_footer_pictures(&self) -> &BTreeMap<String, HeaderFooterPictureSpec> {
        &self.header_footer_pictures
    }

    pub fn header_footer_picture(&self, slot: &str) -> Option<&HeaderFooterPictureSpec> {
        self.header_footer_pictures
            .get(&slot.trim().to_ascii_uppercase())
    }

    pub fn set_header_footer_picture(&mut self, slot: &str, pic: Option<HeaderFooterPictureSpec>) {
        let key = slot.trim().to_ascii_uppercase();
        if !matches!(key.as_str(), "LH" | "CH" | "RH" | "LF" | "CF" | "RF") {
            return;
        }
        match pic {
            Some(spec) => {
                self.header_footer_pictures.insert(key, spec);
            }
            None => {
                self.header_footer_pictures.remove(&key);
            }
        }
    }

    pub fn push_ignored_error(&mut self, entry: IgnoredErrorEntry) {
        if !entry.sqref.trim().is_empty() && entry.has_any_flag() {
            self.ignored_errors.push(entry);
        }
    }

    pub fn set_code_name(&mut self, name: Option<String>) {
        self.code_name = name.and_then(|s| {
            let t = s.trim().to_string();
            if t.is_empty() {
                None
            } else {
                Some(t)
            }
        });
    }

    pub fn show_formulas(&self) -> bool {
        self.show_formulas
    }

    pub fn set_show_formulas(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_formulas, show)
    }

    pub fn show_zeros(&self) -> bool {
        self.show_zeros
    }

    pub fn set_show_zeros(&mut self, show: bool) -> bool {
        std::mem::replace(&mut self.show_zeros, show)
    }

    pub fn zoom_scale(&self) -> Option<u16> {
        self.zoom_scale
    }

    pub fn set_zoom_scale(&mut self, pct: Option<u16>) -> Option<u16> {
        let clamped = pct.map(|v| v.clamp(10, 400));
        std::mem::replace(&mut self.zoom_scale, clamped)
    }

    pub fn zoom_scale_normal(&self) -> Option<u16> {
        self.zoom_scale_normal
    }

    pub fn set_zoom_scale_normal(&mut self, pct: Option<u16>) -> Option<u16> {
        let clamped = pct.map(|v| v.clamp(10, 400));
        std::mem::replace(&mut self.zoom_scale_normal, clamped)
    }

    pub fn zoom_scale_page_layout(&self) -> Option<u16> {
        self.zoom_scale_page_layout
    }

    pub fn set_zoom_scale_page_layout(&mut self, pct: Option<u16>) -> Option<u16> {
        let clamped = pct.map(|v| v.clamp(10, 400));
        std::mem::replace(&mut self.zoom_scale_page_layout, clamped)
    }

    pub fn zoom_scale_page_break(&self) -> Option<u16> {
        self.zoom_scale_page_break
    }

    pub fn set_zoom_scale_page_break(&mut self, pct: Option<u16>) -> Option<u16> {
        let clamped = pct.map(|v| v.clamp(10, 400));
        std::mem::replace(&mut self.zoom_scale_page_break, clamped)
    }

    pub fn sheet_protection(&self) -> Option<&SheetProtection> {
        self.sheet_protection.as_ref()
    }

    pub(crate) fn set_sheet_protection(
        &mut self,
        prot: Option<SheetProtection>,
    ) -> Option<SheetProtection> {
        if prot.is_none() {
            self.unlocked_range_titles.clear();
        }
        std::mem::replace(&mut self.sheet_protection, prot)
    }

    pub fn protected_ranges(&self) -> &[ProtectedRange] {
        &self.protected_ranges
    }

    pub(crate) fn set_protected_ranges(
        &mut self,
        ranges: Vec<ProtectedRange>,
    ) -> Vec<ProtectedRange> {
        self.unlocked_range_titles.clear();
        std::mem::replace(&mut self.protected_ranges, ranges)
    }

    pub fn data_tables(&self) -> &[crate::grid::DataTableSpec] {
        &self.data_tables
    }

    pub(crate) fn set_data_tables(
        &mut self,
        tables: Vec<crate::grid::DataTableSpec>,
    ) -> Vec<crate::grid::DataTableSpec> {
        std::mem::replace(&mut self.data_tables, tables)
    }

    pub(crate) fn push_data_table(&mut self, table: crate::grid::DataTableSpec) {
        self.data_tables.retain(|existing| {
            !ranges_overlap(
                (existing.result_tl, existing.result_br),
                (table.result_tl, table.result_br),
            )
        });
        self.data_tables.push(table);
    }

    pub fn data_table_at(&self, coord: CellCoord) -> Option<&crate::grid::DataTableSpec> {
        self.data_tables.iter().find(|dt| dt.contains_result(coord))
    }

    pub fn scenarios(&self) -> &[crate::grid::ScenarioSpec] {
        &self.scenarios
    }

    pub(crate) fn set_scenarios(
        &mut self,
        scenarios: Vec<crate::grid::ScenarioSpec>,
    ) -> Vec<crate::grid::ScenarioSpec> {
        std::mem::replace(&mut self.scenarios, scenarios)
    }

    pub fn current_scenario(&self) -> Option<usize> {
        self.current_scenario
    }

    pub(crate) fn set_current_scenario(&mut self, idx: Option<usize>) -> Option<usize> {
        std::mem::replace(&mut self.current_scenario, idx)
    }

    pub fn show_scenario(&self) -> Option<usize> {
        self.show_scenario
    }

    pub(crate) fn set_show_scenario(&mut self, idx: Option<usize>) -> Option<usize> {
        std::mem::replace(&mut self.show_scenario, idx)
    }

    pub(crate) fn unlocked_range_titles(&self) -> &HashSet<String> {
        &self.unlocked_range_titles
    }

    pub(crate) fn set_unlocked_range_titles(&mut self, titles: HashSet<String>) -> HashSet<String> {
        std::mem::replace(&mut self.unlocked_range_titles, titles)
    }

    pub fn is_protected_range_unlocked(&self, title: &str) -> bool {
        self.unlocked_range_titles
            .contains(&title.trim().to_ascii_lowercase())
    }

    pub fn is_coord_in_unlocked_protected_range(&self, coord: CellCoord) -> bool {
        self.protected_ranges.iter().any(|pr| {
            pr.contains(coord)
                && (pr.password_verifier.is_none() || self.is_protected_range_unlocked(&pr.title))
        })
    }

    pub fn unlock_protected_range(&mut self, title: &str, password: &str) -> Result<(), GridError> {
        let needle = title.trim();
        let pr = self
            .protected_ranges
            .iter()
            .find(|r| r.title.eq_ignore_ascii_case(needle))
            .ok_or_else(|| {
                GridError::InvalidProtection(format!(
                    "protected range '{needle}' not found on sheet '{}'",
                    self.name
                ))
            })?;
        if let Some(ref verifier) = pr.password_verifier {
            if !verifier.verify(password) {
                return Err(GridError::InvalidPassword);
            }
        }
        let key = pr.title.to_ascii_lowercase();
        self.unlocked_range_titles.insert(key);
        Ok(())
    }

    pub fn default_style_id(&self) -> u32 {
        self.default_style_id
    }

    pub(crate) fn set_default_style_id(&mut self, style_id: u32) -> u32 {
        let prev = self.default_style_id;
        self.default_style_id = style_id;
        prev
    }

    pub fn set_row_style(
        &mut self,
        row: u32,
        style_id: Option<u32>,
    ) -> Result<Option<u32>, GridError> {
        validate_row(row)?;
        let prev = match style_id {
            Some(sid) => self.row_styles.insert(row, sid),
            None => self.row_styles.remove(&row),
        };
        Ok(prev)
    }

    pub fn get_row_style_override(&self, row: u32) -> Result<Option<u32>, GridError> {
        validate_row(row)?;
        Ok(self.row_styles.get(&row).copied())
    }

    pub fn get_row_style(&self, row: u32) -> Result<u32, GridError> {
        validate_row(row)?;
        Ok(self
            .row_styles
            .get(&row)
            .copied()
            .unwrap_or(self.default_style_id))
    }

    pub fn set_col_style(
        &mut self,
        col: u16,
        style_id: Option<u32>,
    ) -> Result<Option<u32>, GridError> {
        validate_col(col)?;
        let prev = match style_id {
            Some(sid) => self.col_styles.insert(col, sid),
            None => self.col_styles.remove(&col),
        };
        Ok(prev)
    }

    pub fn get_col_style_override(&self, col: u16) -> Result<Option<u32>, GridError> {
        validate_col(col)?;
        Ok(self.col_styles.get(&col).copied())
    }

    pub fn get_col_style(&self, col: u16) -> Result<u32, GridError> {
        validate_col(col)?;
        Ok(self
            .col_styles
            .get(&col)
            .copied()
            .unwrap_or(self.default_style_id))
    }

    pub fn row_styles(&self) -> &HashMap<u32, u32> {
        &self.row_styles
    }

    pub fn col_styles(&self) -> &HashMap<u16, u32> {
        &self.col_styles
    }

    pub fn sorted_row_styles(&self) -> Vec<(u32, u32)> {
        let mut out: Vec<(u32, u32)> = self.row_styles.iter().map(|(&r, &s)| (r, s)).collect();
        out.sort_by_key(|&(r, _)| r);
        out
    }

    pub fn sorted_col_styles(&self) -> Vec<(u16, u32)> {
        let mut out: Vec<(u16, u32)> = self.col_styles.iter().map(|(&c, &s)| (c, s)).collect();
        out.sort_by_key(|&(c, _)| c);
        out
    }

    pub fn row_styles_in_range(&self, r0: u32, r1: u32) -> Vec<(u32, u32)> {
        if r0 > r1 || self.row_styles.is_empty() {
            return Vec::new();
        }
        let mut out: Vec<(u32, u32)> = self
            .row_styles
            .iter()
            .filter_map(|(&r, &sid)| (r >= r0 && r <= r1).then_some((r, sid)))
            .collect();
        out.sort_by_key(|&(r, _)| r);
        out
    }

    pub fn col_styles_in_range(&self, c0: u16, c1: u16) -> Vec<(u16, u32)> {
        if c0 > c1 || self.col_styles.is_empty() {
            return Vec::new();
        }
        let mut out: Vec<(u16, u32)> = self
            .col_styles
            .iter()
            .filter_map(|(&c, &sid)| (c >= c0 && c <= c1).then_some((c, sid)))
            .collect();
        out.sort_by_key(|&(c, _)| c);
        out
    }

    pub fn effective_style_id(&self, coord: CellCoord) -> u32 {
        if let Some(rec) = self.get_record(coord) {
            if rec.style_id != 0 {
                return rec.style_id;
            }
        }
        if self.default_style_overrides.contains(&coord) {
            return 0;
        }
        resolve_parent_style(
            self.row_styles.get(&coord.row).copied(),
            self.col_styles.get(&coord.col).copied(),
            self.default_style_id,
        )
    }

    pub(crate) fn default_style_overrides(&self) -> &HashSet<CellCoord> {
        &self.default_style_overrides
    }

    pub(crate) fn set_default_style_override(
        &mut self,
        coord: CellCoord,
        override_default: bool,
    ) -> bool {
        if override_default {
            !self.default_style_overrides.insert(coord)
        } else {
            self.default_style_overrides.remove(&coord)
        }
    }

    pub(crate) fn has_default_style_override(&self, coord: CellCoord) -> bool {
        self.default_style_overrides.contains(&coord)
    }

    /// Returns sorted `(row, col)` coordinates with explicit default-style (`0`) overrides inside
    /// `[r0..=r1, c0..=c1]`.
    pub fn iter_default_style_overrides(
        &self,
        r0: u32,
        c0: u16,
        r1: u32,
        c1: u16,
    ) -> Vec<CellCoord> {
        if r0 > r1 || c0 > c1 || self.default_style_overrides.is_empty() {
            return Vec::new();
        }
        let mut out: Vec<CellCoord> = self
            .default_style_overrides
            .iter()
            .copied()
            .filter(|c| c.row >= r0 && c.row <= r1 && c.col >= c0 && c.col <= c1)
            .collect();
        out.sort_by_key(|c| (c.row, c.col));
        out
    }

    /// Sets or clears a cell's explicit `style_id`, returning its previous raw `style_id`.
    pub fn set_cell_style(&mut self, coord: CellCoord, style_id: u32) -> u32 {
        if let Some(mut rec) = self.get_record(coord).cloned() {
            let prev = rec.style_id;
            rec.style_id = style_id;
            self.set_record(coord, Some(rec));
            prev
        } else {
            if style_id != 0 {
                self.set_record(coord, Some(CellRecord::empty_with_style(style_id)));
            }
            0
        }
    }

    pub fn get_record(&self, coord: CellCoord) -> Option<&CellRecord> {
        let key = Tile::tile_key(coord.row, coord.col);
        let tile = self.tiles.get(&key)?;
        tile.cells[Tile::local_index(coord.row, coord.col)].as_ref()
    }

    pub(crate) fn get_record_mut(&mut self, coord: CellCoord) -> Option<&mut CellRecord> {
        let key = Tile::tile_key(coord.row, coord.col);
        let tile = self.tiles.get_mut(&key)?;
        tile.cells[Tile::local_index(coord.row, coord.col)].as_mut()
    }

    /// Sets or clears a cell record without immediately rescanning `used_bounds` on shrink.
    /// Returns `(previous_record, boundary_cleared)` so batch callers can invoke
    /// `recompute_used_bounds()` once in O(N) instead of O(N^2).
    fn set_record_deferred_bounds(
        &mut self,
        coord: CellCoord,
        record: Option<CellRecord>,
    ) -> (Option<CellRecord>, bool) {
        let key = Tile::tile_key(coord.row, coord.col);
        let idx = Tile::local_index(coord.row, coord.col);

        match record.filter(|r| !r.is_empty()) {
            Some(rec) => {
                let new_has_formula = rec.formula.is_some();
                let tile = self
                    .tiles
                    .entry(key)
                    .or_insert_with(|| Box::new(Tile::new()));
                let prev = tile.cells[idx].replace(rec);
                let old_has_formula = prev.as_ref().is_some_and(|p| p.formula.is_some());
                if new_has_formula && !old_has_formula {
                    self.formula_cell_count += 1;
                } else if !new_has_formula && old_has_formula {
                    self.formula_cell_count -= 1;
                }
                if prev.is_none() {
                    tile.non_empty_count += 1;
                    self.expand_used_bounds(coord);
                }
                (prev, false)
            }
            None => {
                let Some(tile) = self.tiles.get_mut(&key) else {
                    return (None, false);
                };
                let prev = tile.cells[idx].take();
                let mut hit_boundary = false;
                if let Some(ref old_rec) = prev {
                    if old_rec.formula.is_some() {
                        self.formula_cell_count -= 1;
                    }
                    tile.non_empty_count -= 1;
                    if tile.non_empty_count == 0 {
                        self.tiles.remove(&key);
                    }
                    if let Some(((min_r, min_c), (max_r, max_c))) = self.used_bounds {
                        hit_boundary = coord.row == min_r
                            || coord.row == max_r
                            || coord.col == min_c
                            || coord.col == max_c;
                    }
                }
                (prev, hit_boundary)
            }
        }
    }

    /// Sets or clears a cell record, pruning empty tiles and maintaining `used_range`.
    pub fn set_record(
        &mut self,
        coord: CellCoord,
        record: Option<CellRecord>,
    ) -> Option<CellRecord> {
        let (prev, hit_boundary) = self.set_record_deferred_bounds(coord, record);
        if hit_boundary {
            self.recompute_used_bounds();
        }
        prev
    }

    /// Sets or clears many records with a single `used_bounds` rescan at the end.
    pub(crate) fn set_records(
        &mut self,
        items: impl IntoIterator<Item = (CellCoord, Option<CellRecord>)>,
    ) {
        let mut hit_boundary = false;
        for (coord, record) in items {
            hit_boundary |= self.set_record_deferred_bounds(coord, record).1;
        }
        if hit_boundary {
            self.recompute_used_bounds();
        }
    }

    /// Direct cell value setter for standalone `Worksheet` usage and evaluator writes.
    pub fn set_value(&mut self, coord: CellCoord, value: CellValue) {
        let stored = match value {
            CellValue::Empty => StoredValue::Empty,
            CellValue::Number(n) => StoredValue::Number(if n == 0.0 { 0.0 } else { n }),
            CellValue::Text(s) => StoredValue::InlineText(s),
            CellValue::Bool(b) => StoredValue::Bool(b),
            CellValue::Error(e) => StoredValue::Error(e),
        };
        let style_id = self.get_record(coord).map_or(0, |r| r.style_id);
        if matches!(stored, StoredValue::Empty) && style_id == 0 {
            self.set_record(coord, None);
        } else {
            let mut rec = CellRecord::new(stored);
            rec.style_id = style_id;
            self.set_record(coord, Some(rec));
        }
    }

    /// Direct cell value getter for standalone `Worksheet` usage (inline/non-SST values).
    pub fn get_value(&self, coord: CellCoord) -> CellValue {
        match self.get_record(coord) {
            None => CellValue::Empty,
            Some(rec) => match &rec.value {
                StoredValue::Empty => CellValue::Empty,
                StoredValue::Number(n) => CellValue::Number(*n),
                StoredValue::InlineText(s) => CellValue::Text(s.clone()),
                StoredValue::SharedText(_) => CellValue::Empty,
                StoredValue::Bool(b) => CellValue::Bool(*b),
                StoredValue::Error(e) => CellValue::Error(*e),
            },
        }
    }

    pub fn set_col_width(
        &mut self,
        col: u16,
        width: Option<f64>,
    ) -> Result<Option<f64>, GridError> {
        validate_col(col)?;
        let prev = self.get_col_width_override(col)?;
        if !self.col_width_bands.is_empty() {
            band_map_set(&mut self.col_width_bands, col as u32, col as u32, None);
        }
        match width {
            Some(w) => {
                validate_dimension(w)?;
                self.col_widths.insert(col, w);
            }
            None => {
                self.col_widths.remove(&col);
            }
        }
        Ok(prev)
    }

    pub fn set_col_widths_range(
        &mut self,
        start_col: u16,
        end_col: u16,
        width: Option<f64>,
    ) -> Result<(), GridError> {
        let (s, e) = (start_col.min(end_col), start_col.max(end_col));
        validate_col(e)?;
        if let Some(w) = width {
            validate_dimension(w)?;
        }
        if (e as u32 - s as u32 + 1) <= 256 {
            for c in s..=e {
                self.set_col_width(c, width)?;
            }
            return Ok(());
        }
        self.col_widths.retain(|&c, _| c < s || c > e);
        band_map_set(&mut self.col_width_bands, s as u32, e as u32, width);
        Ok(())
    }

    pub fn get_col_width(&self, col: u16) -> Result<f64, GridError> {
        validate_col(col)?;
        Ok(self
            .col_widths
            .get(&col)
            .copied()
            .or_else(|| band_map_get(&self.col_width_bands, col as u32))
            .unwrap_or(self.default_col_px()))
    }

    pub fn get_col_width_override(&self, col: u16) -> Result<Option<f64>, GridError> {
        validate_col(col)?;
        Ok(self
            .col_widths
            .get(&col)
            .copied()
            .or_else(|| band_map_get(&self.col_width_bands, col as u32)))
    }

    pub fn uniform_col_width_in_range(
        &self,
        start_col: u16,
        end_col: u16,
    ) -> Result<Option<f64>, GridError> {
        let (s, e) = (start_col.min(end_col), start_col.max(end_col));
        validate_col(e)?;
        let first = self.get_col_width(s)?;
        Ok(uniform_band_value(
            first,
            self.default_col_px(),
            s as u32,
            e as u32,
            self.col_widths.iter().map(|(&c, &w)| (c as u32, w)),
            &self.col_width_bands,
        ))
    }

    pub fn set_row_height(
        &mut self,
        row: u32,
        height: Option<f64>,
    ) -> Result<Option<f64>, GridError> {
        validate_row(row)?;
        let prev = self.get_row_height_override(row)?;
        if !self.row_height_bands.is_empty() {
            band_map_set(&mut self.row_height_bands, row, row, None);
        }
        match height {
            Some(h) => {
                validate_dimension(h)?;
                self.row_heights.insert(row, h);
            }
            None => {
                self.row_heights.remove(&row);
            }
        }
        if height == Some(0.0) {
            self.manual_hidden_rows.insert(row);
            self.rebuild_hidden_rows_union();
        } else if prev == Some(0.0) {
            self.manual_hidden_rows.remove(&row);
            if !self.manual_hidden_row_bands.is_empty() {
                band_set_set(&mut self.manual_hidden_row_bands, row, row, false);
            }
            self.rebuild_hidden_rows_union();
        }
        Ok(prev)
    }

    pub fn set_row_heights_range(
        &mut self,
        start_row: u32,
        end_row: u32,
        height: Option<f64>,
    ) -> Result<bool, GridError> {
        let (s, e) = (start_row.min(end_row), start_row.max(end_row));
        validate_row(e)?;
        if let Some(h) = height {
            validate_dimension(h)?;
        }
        if (e - s + 1) <= 256 {
            let mut vis_changed = false;
            for r in s..=e {
                let was_h = self.is_row_hidden(r)?;
                self.set_row_height(r, height)?;
                if self.is_row_hidden(r)? != was_h {
                    vis_changed = true;
                }
            }
            return Ok(vis_changed);
        }
        let mut vis_changed = false;
        if height == Some(0.0) {
            vis_changed = true;
            self.manual_hidden_rows.retain(|&r| r < s || r > e);
            band_set_set(&mut self.manual_hidden_row_bands, s, e, true);
        } else {
            let mut zero_subs: Vec<(u32, u32)> = Vec::new();
            for &(a, b, v) in &self.row_height_bands {
                if v == 0.0 && a <= e && b >= s {
                    zero_subs.push((a.max(s), b.min(e)));
                }
            }
            let zero_pts: Vec<u32> = self
                .row_heights
                .iter()
                .filter_map(|(&r, &v)| (r >= s && r <= e && v == 0.0).then_some(r))
                .collect();
            for r in zero_pts {
                if self.manual_hidden_rows.remove(&r) {
                    vis_changed = true;
                }
                if !self.manual_hidden_row_bands.is_empty() {
                    band_set_set(&mut self.manual_hidden_row_bands, r, r, false);
                    vis_changed = true;
                }
            }
            for (zs, ze) in zero_subs {
                vis_changed = true;
                self.manual_hidden_rows.retain(|&r| r < zs || r > ze);
                band_set_set(&mut self.manual_hidden_row_bands, zs, ze, false);
            }
        }
        self.row_heights.retain(|&r, _| r < s || r > e);
        band_map_set(&mut self.row_height_bands, s, e, height);
        if vis_changed {
            self.rebuild_hidden_rows_union();
        }
        Ok(vis_changed)
    }

    pub fn get_row_height(&self, row: u32) -> Result<f64, GridError> {
        validate_row(row)?;
        Ok(self
            .row_heights
            .get(&row)
            .copied()
            .or_else(|| band_map_get(&self.row_height_bands, row))
            .unwrap_or(self.default_row_px()))
    }

    pub fn get_row_height_override(&self, row: u32) -> Result<Option<f64>, GridError> {
        validate_row(row)?;
        Ok(self
            .row_heights
            .get(&row)
            .copied()
            .or_else(|| band_map_get(&self.row_height_bands, row)))
    }

    pub fn uniform_row_height_in_range(
        &self,
        start_row: u32,
        end_row: u32,
    ) -> Result<Option<f64>, GridError> {
        let (s, e) = (start_row.min(end_row), start_row.max(end_row));
        validate_row(e)?;
        let first = self.get_row_height(s)?;
        Ok(uniform_band_value(
            first,
            self.default_row_px(),
            s,
            e,
            self.row_heights.iter().map(|(&r, &h)| (r, h)),
            &self.row_height_bands,
        ))
    }

    pub fn col_widths(&self) -> &HashMap<u16, f64> {
        &self.col_widths
    }

    pub fn row_heights(&self) -> &HashMap<u32, f64> {
        &self.row_heights
    }

    pub fn col_width_bands(&self) -> &[(u32, u32, f64)] {
        &self.col_width_bands
    }

    pub fn row_height_bands(&self) -> &[(u32, u32, f64)] {
        &self.row_height_bands
    }

    pub fn manual_hidden_row_bands(&self) -> &[(u32, u32)] {
        &self.manual_hidden_row_bands
    }

    pub fn manual_hidden_col_bands(&self) -> &[(u32, u32)] {
        &self.manual_hidden_col_bands
    }

    pub(crate) fn set_row_height_bands(&mut self, bands: Vec<(u32, u32, f64)>) {
        self.row_height_bands = bands;
    }

    pub(crate) fn set_col_width_bands(&mut self, bands: Vec<(u32, u32, f64)>) {
        self.col_width_bands = bands;
    }

    pub(crate) fn set_manual_hidden_row_bands(&mut self, bands: Vec<(u32, u32)>) {
        self.manual_hidden_row_bands = bands;
        self.rebuild_hidden_rows_union();
    }

    pub fn is_row_manually_hidden_in_band(&self, row: u32) -> bool {
        band_set_contains(&self.manual_hidden_row_bands, row)
    }

    /// Computes effective row visibility changes relative to a prior `(hidden_rows, manual_hidden_row_bands)` snapshot.
    pub fn effective_row_visibility_diff(
        &self,
        prev_hidden_pts: &HashSet<u32>,
        prev_hidden_bands: &[(u32, u32)],
    ) -> (Vec<u32>, Vec<(u32, u32)>) {
        let eff_before =
            |r: u32| prev_hidden_pts.contains(&r) || band_set_contains(prev_hidden_bands, r);
        let eff_after = |r: u32| {
            self.hidden_rows.contains(&r) || band_set_contains(&self.manual_hidden_row_bands, r)
        };
        let mut pts: Vec<u32> = prev_hidden_pts
            .symmetric_difference(&self.hidden_rows)
            .copied()
            .filter(|&r| eff_before(r) != eff_after(r))
            .collect();
        pts.sort_unstable();
        let band_diffs = if prev_hidden_bands == self.manual_hidden_row_bands.as_slice() {
            Vec::new()
        } else {
            diff_band_intervals(prev_hidden_bands, &self.manual_hidden_row_bands)
        };
        (pts, band_diffs)
    }

    pub fn next_visible_row_in_range(&self, start_row: u32, end_exclusive: u32) -> Option<u32> {
        let limit = end_exclusive.min(MAX_ROWS);
        let mut r = start_row;
        while r < limit {
            if let Some(&(_, b_end)) = self
                .manual_hidden_row_bands
                .iter()
                .find(|&&(a, b)| r >= a && r <= b)
            {
                r = b_end.saturating_add(1);
                continue;
            }
            if !self.hidden_rows.contains(&r) {
                return Some(r);
            }
            r += 1;
        }
        None
    }

    pub fn next_visible_col_in_range(&self, start_col: u16, end_exclusive: u16) -> Option<u16> {
        let limit = end_exclusive.min(MAX_COLS) as u32;
        let mut c = start_col as u32;
        while c < limit {
            if let Some(&(_, b_end)) = self
                .manual_hidden_col_bands
                .iter()
                .find(|&&(a, b)| c >= a && c <= b)
            {
                c = b_end.saturating_add(1);
                continue;
            }
            if !self.hidden_cols.contains(&(c as u16)) {
                return Some(c as u16);
            }
            c += 1;
        }
        None
    }

    pub(crate) fn set_row_heights_map(&mut self, map: HashMap<u32, f64>) {
        self.row_heights = map;
    }

    pub(crate) fn set_col_widths_map(&mut self, map: HashMap<u16, f64>) {
        self.col_widths = map;
    }

    pub(crate) fn set_row_styles_map(&mut self, map: HashMap<u32, u32>) {
        self.row_styles = map;
    }

    pub(crate) fn set_col_styles_map(&mut self, map: HashMap<u16, u32>) {
        self.col_styles = map;
    }

    pub(crate) fn set_manual_hidden_col_bands(&mut self, bands: Vec<(u32, u32)>) {
        self.manual_hidden_col_bands = bands;
        self.rebuild_hidden_cols_union();
    }

    pub(crate) fn restore_manual_hidden_cols(&mut self, manual: HashSet<u16>) {
        self.manual_hidden_cols = manual;
        self.rebuild_hidden_cols_union();
    }

    pub(crate) fn set_manual_hidden_rows(&mut self, rows: HashSet<u32>) {
        self.manual_hidden_rows = rows;
        self.rebuild_hidden_rows_union();
    }

    pub fn set_row_hidden(&mut self, row: u32, hidden: bool) -> Result<bool, GridError> {
        validate_row(row)?;
        let was_hidden = self.is_row_hidden(row)?;
        if !self.manual_hidden_row_bands.is_empty() {
            band_set_set(&mut self.manual_hidden_row_bands, row, row, false);
        }
        if hidden {
            self.manual_hidden_rows.insert(row);
            self.hidden_rows.insert(row);
        } else {
            self.manual_hidden_rows.remove(&row);
            self.filter_hidden_rows.remove(&row);
            self.outline_hidden_rows.remove(&row);
            self.hidden_rows.remove(&row);
            if self.get_row_height_override(row)? == Some(0.0) {
                self.set_row_height(row, None)?;
            }
        }
        Ok(was_hidden)
    }

    pub fn set_rows_hidden_range(
        &mut self,
        start_row: u32,
        end_row: u32,
        hidden: bool,
    ) -> Result<bool, GridError> {
        let (s, e) = (start_row.min(end_row), start_row.max(end_row));
        validate_row(e)?;
        if (e - s + 1) <= 256 {
            let mut changed = false;
            for r in s..=e {
                let prev = self.set_row_hidden(r, hidden)?;
                if prev != hidden {
                    changed = true;
                }
            }
            return Ok(changed);
        }
        self.manual_hidden_rows.retain(|&r| r < s || r > e);
        if !hidden {
            self.filter_hidden_rows.retain(|&r| r < s || r > e);
            self.outline_hidden_rows.retain(|&r| r < s || r > e);
            self.row_heights
                .retain(|&r, &mut h| !(h == 0.0 && r >= s && r <= e));
            let zero_bands: Vec<(u32, u32)> = self
                .row_height_bands
                .iter()
                .filter_map(|&(a, b, h)| {
                    (h == 0.0 && a <= e && b >= s).then_some((a.max(s), b.min(e)))
                })
                .collect();
            for (zs, ze) in zero_bands {
                band_map_set(&mut self.row_height_bands, zs, ze, None);
            }
        }
        band_set_set(&mut self.manual_hidden_row_bands, s, e, hidden);
        self.rebuild_hidden_rows_union();
        Ok(true)
    }

    pub(crate) fn set_manual_row_hidden(
        &mut self,
        row: u32,
        hidden: bool,
    ) -> Result<(), GridError> {
        validate_row(row)?;
        if !self.manual_hidden_row_bands.is_empty() {
            band_set_set(&mut self.manual_hidden_row_bands, row, row, false);
        }
        if hidden {
            self.manual_hidden_rows.insert(row);
        } else {
            self.manual_hidden_rows.remove(&row);
        }
        self.rebuild_hidden_rows_union();
        Ok(())
    }

    pub fn is_row_hidden(&self, row: u32) -> Result<bool, GridError> {
        validate_row(row)?;
        Ok(
            self.hidden_rows.contains(&row)
                || band_set_contains(&self.manual_hidden_row_bands, row),
        )
    }

    pub fn is_row_manually_hidden(&self, row: u32) -> Result<bool, GridError> {
        validate_row(row)?;
        Ok(self.manual_hidden_rows.contains(&row)
            || band_set_contains(&self.manual_hidden_row_bands, row))
    }

    pub fn is_row_filter_hidden(&self, row: u32) -> Result<bool, GridError> {
        validate_row(row)?;
        Ok(self.filter_hidden_rows.contains(&row))
    }

    pub fn is_row_outline_hidden(&self, row: u32) -> Result<bool, GridError> {
        validate_row(row)?;
        Ok(self.outline_hidden_rows.contains(&row))
    }

    pub fn hidden_rows(&self) -> &HashSet<u32> {
        &self.hidden_rows
    }

    pub fn manual_hidden_rows(&self) -> &HashSet<u32> {
        &self.manual_hidden_rows
    }

    pub fn filter_hidden_rows(&self) -> &HashSet<u32> {
        &self.filter_hidden_rows
    }

    pub fn outline_hidden_rows(&self) -> &HashSet<u32> {
        &self.outline_hidden_rows
    }

    pub(crate) fn set_filter_hidden_rows(&mut self, rows: HashSet<u32>) {
        self.filter_hidden_rows = rows;
        self.rebuild_hidden_rows_union();
    }

    pub(crate) fn set_outline_hidden_rows(&mut self, rows: HashSet<u32>) {
        self.outline_hidden_rows = rows;
        self.rebuild_hidden_rows_union();
    }

    pub(crate) fn restore_hidden_row_sets(&mut self, manual: HashSet<u32>, filtered: HashSet<u32>) {
        self.manual_hidden_rows = manual;
        self.filter_hidden_rows = filtered;
        self.rebuild_hidden_rows_union();
    }

    pub(crate) fn promote_row_to_filter_hidden(&mut self, row: u32) {
        if self.hidden_rows.contains(&row) {
            self.manual_hidden_rows.remove(&row);
            self.filter_hidden_rows.insert(row);
        }
    }

    fn rebuild_hidden_rows_union(&mut self) {
        self.hidden_rows.clear();
        self.hidden_rows
            .extend(self.manual_hidden_rows.iter().copied());
        self.hidden_rows
            .extend(self.filter_hidden_rows.iter().copied());
        self.hidden_rows
            .extend(self.outline_hidden_rows.iter().copied());
    }

    fn rebuild_hidden_cols_union(&mut self) {
        self.hidden_cols.clear();
        self.hidden_cols
            .extend(self.manual_hidden_cols.iter().copied());
        self.hidden_cols
            .extend(self.outline_hidden_cols.iter().copied());
    }

    pub fn auto_filter(&self) -> Option<&AutoFilterState> {
        self.auto_filter.as_ref()
    }

    pub fn auto_filter_mut(&mut self) -> Option<&mut AutoFilterState> {
        self.auto_filter.as_mut()
    }

    pub fn set_auto_filter(&mut self, af: Option<AutoFilterState>) -> Option<AutoFilterState> {
        std::mem::replace(&mut self.auto_filter, af)
    }

    pub fn sort_state(&self) -> Option<&SortSpec> {
        self.sort_state.as_ref()
    }

    pub fn set_sort_state(&mut self, ss: Option<SortSpec>) -> Option<SortSpec> {
        std::mem::replace(&mut self.sort_state, ss)
    }

    pub fn cf_rules(&self) -> &[ConditionalFormatRule] {
        &self.cf_rules
    }

    pub(crate) fn set_cf_rules(&mut self, rules: Vec<ConditionalFormatRule>) {
        self.cf_rules = rules;
    }

    pub fn cf_rule_by_id(&self, id: u32) -> Option<&ConditionalFormatRule> {
        self.cf_rules.iter().find(|r| r.id == id)
    }

    pub fn next_cf_rule_id(&self) -> u32 {
        self.cf_rules.iter().map(|r| r.id).max().unwrap_or(0) + 1
    }

    pub fn next_cf_priority(&self) -> u32 {
        self.cf_rules.iter().map(|r| r.priority).max().unwrap_or(0) + 1
    }

    pub fn validation_rules(&self) -> &[ValidationRule] {
        &self.validation_rules
    }

    pub(crate) fn set_validation_rules(&mut self, rules: Vec<ValidationRule>) {
        self.validation_rules = rules;
    }

    pub fn validation_rule_at(&self, row: u32, col: u16) -> Option<&ValidationRule> {
        self.validation_rules.iter().find(|r| r.contains(row, col))
    }

    pub fn drawings(&self) -> &[DrawingObject] {
        &self.drawings
    }

    pub(crate) fn set_drawings(&mut self, mut drawings: Vec<DrawingObject>) {
        if self
            .drawings
            .iter()
            .chain(drawings.iter())
            .any(|d| matches!(d.kind, crate::grid::DrawingKind::FormControl { .. }))
        {
            self.form_controls_dirty = true;
        }
        normalize_drawing_z_orders(&mut drawings);
        self.drawings = drawings;
    }

    pub fn drawing_by_id(&self, id: u32) -> Option<&DrawingObject> {
        self.drawings.iter().find(|d| d.id == id)
    }

    pub fn next_drawing_id(&self) -> u32 {
        self.drawings.iter().map(|d| d.id).max().unwrap_or(0) + 1
    }

    pub fn sparkline_groups(&self) -> &[SparklineGroup] {
        &self.sparkline_groups
    }

    pub fn sparkline_groups_mut(&mut self) -> &mut Vec<SparklineGroup> {
        &mut self.sparkline_groups
    }

    pub(crate) fn set_sparkline_groups(&mut self, groups: Vec<SparklineGroup>) {
        self.sparkline_groups = groups;
    }

    pub fn sparkline_group_by_id(&self, id: u32) -> Option<&SparklineGroup> {
        self.sparkline_groups.iter().find(|g| g.id == id)
    }

    pub fn next_sparkline_group_id(&self) -> u32 {
        self.sparkline_groups
            .iter()
            .map(|g| g.id)
            .max()
            .unwrap_or(0)
            + 1
    }

    pub fn resolve_drawing_rect_by_id(
        &self,
        drawing_id: u32,
        default_col_px: f64,
        default_row_px: f64,
    ) -> Result<(f64, f64, f64, f64), GridError> {
        let obj = self
            .drawing_by_id(drawing_id)
            .ok_or(GridError::DrawingNotFound(drawing_id))?;
        Ok(resolve_drawing_rect(
            self,
            obj,
            default_col_px,
            default_row_px,
        ))
    }

    pub fn set_col_hidden(&mut self, col: u16, hidden: bool) -> Result<bool, GridError> {
        validate_col(col)?;
        let was_hidden = self.is_col_hidden(col)?;
        if !self.manual_hidden_col_bands.is_empty() {
            band_set_set(
                &mut self.manual_hidden_col_bands,
                col as u32,
                col as u32,
                false,
            );
        }
        if hidden {
            self.manual_hidden_cols.insert(col);
            self.hidden_cols.insert(col);
        } else {
            self.manual_hidden_cols.remove(&col);
            self.outline_hidden_cols.remove(&col);
            self.hidden_cols.remove(&col);
        }
        Ok(was_hidden)
    }

    pub fn set_cols_hidden_range(
        &mut self,
        start_col: u16,
        end_col: u16,
        hidden: bool,
    ) -> Result<(), GridError> {
        let (s, e) = (start_col.min(end_col), start_col.max(end_col));
        validate_col(e)?;
        if (e as u32 - s as u32 + 1) <= 256 {
            for c in s..=e {
                self.set_col_hidden(c, hidden)?;
            }
            return Ok(());
        }
        self.manual_hidden_cols.retain(|&c| c < s || c > e);
        if !hidden {
            self.outline_hidden_cols.retain(|&c| c < s || c > e);
        }
        band_set_set(
            &mut self.manual_hidden_col_bands,
            s as u32,
            e as u32,
            hidden,
        );
        self.rebuild_hidden_cols_union();
        Ok(())
    }

    pub(crate) fn set_outline_hidden_cols(&mut self, cols: HashSet<u16>) {
        self.outline_hidden_cols = cols;
        self.rebuild_hidden_cols_union();
    }

    pub fn manual_hidden_cols(&self) -> &HashSet<u16> {
        &self.manual_hidden_cols
    }

    pub fn outline_hidden_cols(&self) -> &HashSet<u16> {
        &self.outline_hidden_cols
    }

    pub fn is_col_outline_hidden(&self, col: u16) -> Result<bool, GridError> {
        validate_col(col)?;
        Ok(self.outline_hidden_cols.contains(&col))
    }

    pub fn get_row_outline_level(&self, row: u32) -> u8 {
        self.row_outline_levels.get(&row).copied().unwrap_or(0)
    }

    pub fn set_row_outline_level(&mut self, row: u32, level: u8) -> Result<(), GridError> {
        validate_row(row)?;
        let clamped = level.min(8);
        if clamped == 0 {
            self.row_outline_levels.remove(&row);
        } else {
            self.row_outline_levels.insert(row, clamped);
        }
        Ok(())
    }

    pub fn row_outline_levels(&self) -> &HashMap<u32, u8> {
        &self.row_outline_levels
    }

    pub(crate) fn set_row_outline_levels(&mut self, levels: HashMap<u32, u8>) {
        self.row_outline_levels = levels;
    }

    pub fn get_col_outline_level(&self, col: u16) -> u8 {
        self.col_outline_levels.get(&col).copied().unwrap_or(0)
    }

    pub fn set_col_outline_level(&mut self, col: u16, level: u8) -> Result<(), GridError> {
        validate_col(col)?;
        let clamped = level.min(8);
        if clamped == 0 {
            self.col_outline_levels.remove(&col);
        } else {
            self.col_outline_levels.insert(col, clamped);
        }
        Ok(())
    }

    pub fn col_outline_levels(&self) -> &HashMap<u16, u8> {
        &self.col_outline_levels
    }

    pub(crate) fn set_col_outline_levels(&mut self, levels: HashMap<u16, u8>) {
        self.col_outline_levels = levels;
    }

    pub fn max_row_outline_level(&self) -> u8 {
        self.row_outline_levels.values().copied().max().unwrap_or(0)
    }

    pub fn max_col_outline_level(&self) -> u8 {
        self.col_outline_levels.values().copied().max().unwrap_or(0)
    }

    pub fn collapsed_outline_rows(&self) -> &HashSet<u32> {
        &self.collapsed_outline_rows
    }

    pub fn set_row_outline_collapsed(
        &mut self,
        row: u32,
        collapsed: bool,
    ) -> Result<(), GridError> {
        validate_row(row)?;
        if collapsed {
            self.collapsed_outline_rows.insert(row);
        } else {
            self.collapsed_outline_rows.remove(&row);
        }
        Ok(())
    }

    pub(crate) fn set_collapsed_outline_rows(&mut self, rows: HashSet<u32>) {
        self.collapsed_outline_rows = rows;
    }

    pub fn collapsed_outline_cols(&self) -> &HashSet<u16> {
        &self.collapsed_outline_cols
    }

    pub fn set_col_outline_collapsed(
        &mut self,
        col: u16,
        collapsed: bool,
    ) -> Result<(), GridError> {
        validate_col(col)?;
        if collapsed {
            self.collapsed_outline_cols.insert(col);
        } else {
            self.collapsed_outline_cols.remove(&col);
        }
        Ok(())
    }

    pub(crate) fn set_collapsed_outline_cols(&mut self, cols: HashSet<u16>) {
        self.collapsed_outline_cols = cols;
    }

    pub fn outline_summary_below(&self) -> bool {
        self.outline_summary_below
    }

    pub fn set_outline_summary_below(&mut self, val: bool) {
        self.outline_summary_below = val;
    }

    pub fn outline_summary_right(&self) -> bool {
        self.outline_summary_right
    }

    pub fn set_outline_summary_right(&mut self, val: bool) {
        self.outline_summary_right = val;
    }

    /// Recomputes `outline_hidden_rows` and `outline_hidden_cols` from collapsed summary markers.
    pub fn recompute_outline_visibility(&mut self) {
        let mut hidden_rows = HashSet::new();
        let max_r = self
            .row_outline_levels
            .keys()
            .copied()
            .chain(self.collapsed_outline_rows.iter().copied())
            .max()
            .unwrap_or(0);
        if self.outline_summary_below {
            let mut summary_rows: Vec<u32> = self.collapsed_outline_rows.iter().copied().collect();
            summary_rows.sort_unstable();
            for sr in summary_rows {
                let s_lvl = self.get_row_outline_level(sr);
                let mut r = sr;
                while r > 0 {
                    r -= 1;
                    let lvl = self.get_row_outline_level(r);
                    if lvl <= s_lvl {
                        break;
                    }
                    hidden_rows.insert(r);
                }
            }
        } else {
            let mut summary_rows: Vec<u32> = self.collapsed_outline_rows.iter().copied().collect();
            summary_rows.sort_unstable();
            for sr in summary_rows {
                let s_lvl = self.get_row_outline_level(sr);
                for r in (sr + 1)..=max_r {
                    let lvl = self.get_row_outline_level(r);
                    if lvl <= s_lvl {
                        break;
                    }
                    hidden_rows.insert(r);
                }
            }
        }
        self.set_outline_hidden_rows(hidden_rows);

        let mut hidden_cols = HashSet::new();
        let max_c = self
            .col_outline_levels
            .keys()
            .copied()
            .chain(self.collapsed_outline_cols.iter().copied())
            .max()
            .unwrap_or(0);
        if self.outline_summary_right {
            let mut summary_cols: Vec<u16> = self.collapsed_outline_cols.iter().copied().collect();
            summary_cols.sort_unstable();
            for sc in summary_cols {
                let s_lvl = self.get_col_outline_level(sc);
                let mut c = sc;
                while c > 0 {
                    c -= 1;
                    let lvl = self.get_col_outline_level(c);
                    if lvl <= s_lvl {
                        break;
                    }
                    hidden_cols.insert(c);
                }
            }
        } else {
            let mut summary_cols: Vec<u16> = self.collapsed_outline_cols.iter().copied().collect();
            summary_cols.sort_unstable();
            for sc in summary_cols {
                let s_lvl = self.get_col_outline_level(sc);
                for c in (sc + 1)..=max_c {
                    let lvl = self.get_col_outline_level(c);
                    if lvl <= s_lvl {
                        break;
                    }
                    hidden_cols.insert(c);
                }
            }
        }
        self.set_outline_hidden_cols(hidden_cols);
    }

    pub(crate) fn reconcile_outline_hidden_after_load(&mut self) {
        self.recompute_outline_visibility();
        for &r in &self.outline_hidden_rows {
            self.manual_hidden_rows.remove(&r);
        }
        for &c in &self.outline_hidden_cols {
            self.manual_hidden_cols.remove(&c);
        }
        self.rebuild_hidden_rows_union();
        self.rebuild_hidden_cols_union();
    }

    pub fn is_col_hidden(&self, col: u16) -> Result<bool, GridError> {
        validate_col(col)?;
        Ok(self.hidden_cols.contains(&col)
            || band_set_contains(&self.manual_hidden_col_bands, col as u32))
    }

    pub fn hidden_cols(&self) -> &HashSet<u16> {
        &self.hidden_cols
    }

    pub fn tab_color_rgb(&self) -> Option<u32> {
        self.tab_color_rgb
    }

    pub fn set_tab_color_rgb(&mut self, rgb: Option<u32>) -> Result<Option<u32>, GridError> {
        if let Some(color) = rgb {
            validate_rgb(color)?;
        }
        let prev = self.tab_color_rgb;
        self.tab_color_rgb = rgb;
        Ok(prev)
    }

    pub fn visibility(&self) -> SheetVisibility {
        self.visibility
    }

    pub fn set_visibility(&mut self, visibility: SheetVisibility) -> SheetVisibility {
        let prev = self.visibility;
        self.visibility = visibility;
        prev
    }

    pub fn set_comment(
        &mut self,
        coord: CellCoord,
        comment: Option<CellComment>,
    ) -> Option<CellComment> {
        self.comments_dirty = true;
        match comment {
            Some(c) => self.comments.insert(coord, c),
            None => self.comments.remove(&coord),
        }
    }

    pub fn comments_dirty(&self) -> bool {
        self.comments_dirty
    }

    pub fn mark_comments_clean(&mut self) {
        self.comments_dirty = false;
    }

    pub fn form_controls_dirty(&self) -> bool {
        self.form_controls_dirty
    }

    pub fn mark_form_controls_clean(&mut self) {
        self.form_controls_dirty = false;
    }

    pub fn get_comment(&self, coord: CellCoord) -> Option<&CellComment> {
        self.comments.get(&coord)
    }

    pub fn comments(&self) -> &HashMap<CellCoord, CellComment> {
        &self.comments
    }

    pub fn clear_comments(&mut self) -> HashMap<CellCoord, CellComment> {
        self.comments_dirty = true;
        std::mem::take(&mut self.comments)
    }

    pub fn restore_comments(&mut self, comments: HashMap<CellCoord, CellComment>) {
        self.comments_dirty = true;
        self.comments = comments;
    }

    pub fn threaded_comments(&self) -> &[ThreadedComment] {
        &self.threaded_comments
    }

    pub fn set_threaded_comments(&mut self, items: Vec<ThreadedComment>) -> Vec<ThreadedComment> {
        std::mem::replace(&mut self.threaded_comments, items)
    }

    pub fn upsert_threaded_comment(&mut self, item: ThreadedComment) {
        if let Some(slot) = self.threaded_comments.iter_mut().find(|c| c.id == item.id) {
            *slot = item;
        } else {
            self.threaded_comments.push(item);
        }
    }

    pub fn ink_strokes(&self) -> &[InkStroke] {
        &self.ink_strokes
    }

    pub fn set_ink_strokes(&mut self, strokes: Vec<InkStroke>) -> Vec<InkStroke> {
        std::mem::replace(&mut self.ink_strokes, strokes)
    }

    pub fn add_ink_stroke(&mut self, stroke: InkStroke) {
        self.ink_strokes.push(stroke);
    }

    pub fn remove_ink_stroke(&mut self, id: u32) -> Option<InkStroke> {
        let pos = self.ink_strokes.iter().position(|s| s.id == id)?;
        Some(self.ink_strokes.remove(pos))
    }

    pub fn hidden_rows_cols_count(&self) -> usize {
        self.manual_hidden_rows.len()
            + self.manual_hidden_cols.len()
            + self.outline_hidden_rows.len()
            + self.outline_hidden_cols.len()
    }

    pub fn has_hidden_rows(&self) -> bool {
        !self.manual_hidden_rows.is_empty() || !self.outline_hidden_rows.is_empty()
    }

    pub fn has_hidden_cols(&self) -> bool {
        !self.manual_hidden_cols.is_empty() || !self.outline_hidden_cols.is_empty()
    }

    pub fn capture_hidden_snapshot(&self) -> SheetHiddenSnapshot {
        SheetHiddenSnapshot {
            manual_hidden_rows: self.manual_hidden_rows.clone(),
            manual_hidden_row_bands: self.manual_hidden_row_bands.clone(),
            filter_hidden_rows: self.filter_hidden_rows.clone(),
            outline_hidden_rows: self.outline_hidden_rows.clone(),
            hidden_rows: self.hidden_rows.clone(),
            manual_hidden_cols: self.manual_hidden_cols.clone(),
            manual_hidden_col_bands: self.manual_hidden_col_bands.clone(),
            outline_hidden_cols: self.outline_hidden_cols.clone(),
            hidden_cols: self.hidden_cols.clone(),
            collapsed_outline_rows: self.collapsed_outline_rows.clone(),
            collapsed_outline_cols: self.collapsed_outline_cols.clone(),
        }
    }

    pub fn restore_hidden_snapshot(&mut self, snap: &SheetHiddenSnapshot) {
        self.manual_hidden_rows = snap.manual_hidden_rows.clone();
        self.manual_hidden_row_bands = snap.manual_hidden_row_bands.clone();
        self.filter_hidden_rows = snap.filter_hidden_rows.clone();
        self.outline_hidden_rows = snap.outline_hidden_rows.clone();
        self.hidden_rows = snap.hidden_rows.clone();
        self.manual_hidden_cols = snap.manual_hidden_cols.clone();
        self.manual_hidden_col_bands = snap.manual_hidden_col_bands.clone();
        self.outline_hidden_cols = snap.outline_hidden_cols.clone();
        self.hidden_cols = snap.hidden_cols.clone();
        self.collapsed_outline_rows = snap.collapsed_outline_rows.clone();
        self.collapsed_outline_cols = snap.collapsed_outline_cols.clone();
    }

    pub fn unhide_all_rows_and_cols(&mut self) {
        self.manual_hidden_rows.clear();
        self.manual_hidden_row_bands.clear();
        self.outline_hidden_rows.clear();
        self.collapsed_outline_rows.clear();
        self.manual_hidden_cols.clear();
        self.manual_hidden_col_bands.clear();
        self.outline_hidden_cols.clear();
        self.collapsed_outline_cols.clear();
        self.rebuild_hidden_rows_union();
        self.rebuild_hidden_cols_union();
    }

    pub fn set_hyperlink(
        &mut self,
        coord: CellCoord,
        link: Option<CellHyperlink>,
    ) -> Option<CellHyperlink> {
        match link {
            Some(l) => self.hyperlinks.insert(coord, l),
            None => self.hyperlinks.remove(&coord),
        }
    }

    pub fn get_hyperlink(&self, coord: CellCoord) -> Option<&CellHyperlink> {
        self.hyperlinks.get(&coord)
    }

    pub fn hyperlinks(&self) -> &HashMap<CellCoord, CellHyperlink> {
        &self.hyperlinks
    }

    /// Iterates all stored tile records (`!rec.is_empty()`), including empty styled cells.
    pub fn iter_records(&self) -> impl Iterator<Item = (CellCoord, &CellRecord)> {
        self.tiles.iter().flat_map(|(&(tile_row, tile_col), tile)| {
            tile.cells
                .iter()
                .enumerate()
                .filter_map(move |(idx, slot)| {
                    slot.as_ref().map(|rec| {
                        let row = tile_row * TILE_ROWS + (idx / (TILE_COLS as usize)) as u32;
                        let col = tile_col * TILE_COLS + (idx % (TILE_COLS as usize)) as u16;
                        (CellCoord { row, col }, rec)
                    })
                })
        })
    }

    /// Iterates all cells that contain a non-empty value or formula (`rec.has_content()`).
    pub fn iter_non_empty(&self) -> impl Iterator<Item = (CellCoord, &CellRecord)> {
        self.iter_records().filter(|(_, rec)| rec.has_content())
    }

    /// Visits all stored tile records (`!rec.is_empty()`, including empty styled cells) within
    /// `[min_row..=max_row, min_col..=max_col]` in deterministic row-major order.
    pub fn visit_range_records<B, F>(
        &self,
        min_row: u32,
        max_row: u32,
        min_col: u16,
        max_col: u16,
        mut f: F,
    ) -> ControlFlow<B>
    where
        F: FnMut(CellCoord, &CellRecord) -> ControlFlow<B>,
    {
        let Some(((ur0, uc0), (ur1, uc1))) = self.used_bounds else {
            return ControlFlow::Continue(());
        };
        let r0 = min_row.max(ur0);
        let r1 = max_row.min(ur1);
        let c0 = min_col.max(uc0);
        let c1 = max_col.min(uc1);
        if r0 > r1 || c0 > c1 {
            return ControlFlow::Continue(());
        }

        let area_cells = (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64;
        if area_cells <= 256 {
            for r in r0..=r1 {
                for c in c0..=c1 {
                    let coord = CellCoord { row: r, col: c };
                    if let Some(rec) = self.get_record(coord) {
                        f(coord, rec)?;
                    }
                }
            }
            return ControlFlow::Continue(());
        }

        let tr0 = r0 / TILE_ROWS;
        let tr1 = r1 / TILE_ROWS;
        let tc0 = c0 / TILE_COLS;
        let tc1 = c1 / TILE_COLS;

        let mut bands: BTreeMap<u32, Vec<(u16, &Tile)>> = BTreeMap::new();
        for (&(tr, tc), tile) in &self.tiles {
            if tr >= tr0 && tr <= tr1 && tc >= tc0 && tc <= tc1 {
                bands.entry(tr).or_default().push((tc, tile.as_ref()));
            }
        }

        for (tr, mut cols) in bands {
            cols.sort_by_key(|&(tc, _)| tc);
            let tile_base_row = tr * TILE_ROWS;
            let lr0 = r0.saturating_sub(tile_base_row).min(TILE_ROWS - 1);
            let lr1 = (r1 - tile_base_row).min(TILE_ROWS - 1);

            for lr in lr0..=lr1 {
                let abs_row = tile_base_row + lr;
                let row_off = (lr as usize) * (TILE_COLS as usize);
                for &(tc, tile) in &cols {
                    let tile_base_col = tc * TILE_COLS;
                    let lc0 = c0.saturating_sub(tile_base_col).min(TILE_COLS - 1);
                    let lc1 = (c1 - tile_base_col).min(TILE_COLS - 1);
                    for lc in lc0..=lc1 {
                        if let Some(rec) = &tile.cells[row_off + lc as usize] {
                            f(
                                CellCoord {
                                    row: abs_row,
                                    col: tile_base_col + lc,
                                },
                                rec,
                            )?;
                        }
                    }
                }
            }
        }

        ControlFlow::Continue(())
    }

    /// Visits non-empty content records (`rec.has_content()`) within
    /// `[min_row..=max_row, min_col..=max_col]` in deterministic row-major order.
    pub fn visit_range_non_empty<B, F>(
        &self,
        min_row: u32,
        max_row: u32,
        min_col: u16,
        max_col: u16,
        mut f: F,
    ) -> ControlFlow<B>
    where
        F: FnMut(CellCoord, &CellRecord) -> ControlFlow<B>,
    {
        self.visit_range_records(min_row, max_row, min_col, max_col, |coord, rec| {
            if rec.has_content() {
                f(coord, rec)
            } else {
                ControlFlow::Continue(())
            }
        })
    }

    fn expand_used_bounds(&mut self, coord: CellCoord) {
        match &mut self.used_bounds {
            Some((min_rc, max_rc)) => {
                min_rc.0 = min_rc.0.min(coord.row);
                min_rc.1 = min_rc.1.min(coord.col);
                max_rc.0 = max_rc.0.max(coord.row);
                max_rc.1 = max_rc.1.max(coord.col);
            }
            None => {
                self.used_bounds = Some(((coord.row, coord.col), (coord.row, coord.col)));
            }
        }
    }

    fn recompute_used_bounds(&mut self) {
        if self.tiles.is_empty() {
            self.used_bounds = None;
            return;
        }
        let mut next: Option<CellBounds> = None;
        for (c, _) in self.iter_records() {
            match &mut next {
                Some((min_rc, max_rc)) => {
                    min_rc.0 = min_rc.0.min(c.row);
                    min_rc.1 = min_rc.1.min(c.col);
                    max_rc.0 = max_rc.0.max(c.row);
                    max_rc.1 = max_rc.1.max(c.col);
                }
                None => next = Some(((c.row, c.col), (c.row, c.col))),
            }
        }
        self.used_bounds = next;
    }

    /// Sparse Excel `Range.End(direction)` ray query without scanning empty tiles.
    pub fn find_end_coord(
        &self,
        start: CellCoord,
        dir: EndDirection,
    ) -> Result<CellCoord, GridError> {
        validate_row(start.row)?;
        validate_col(start.col)?;
        let max_r = crate::MAX_ROWS - 1;
        let max_c = crate::MAX_COLS - 1;
        let has_content = |r: u32, c: u16| -> bool {
            self.get_record(CellCoord { row: r, col: c })
                .is_some_and(CellRecord::has_content)
        };

        let start_filled = has_content(start.row, start.col);
        match dir {
            EndDirection::Down => {
                if start.row >= max_r {
                    return Ok(start);
                }
                let next_filled = has_content(start.row + 1, start.col);
                let tc = start.col / TILE_COLS;
                let lc = (start.col % TILE_COLS) as usize;
                let min_tr = start.row / TILE_ROWS;
                let mut rows: Vec<u32> = Vec::new();
                for (&(tr, tile_c), tile) in &self.tiles {
                    if tile_c != tc || tr < min_tr {
                        continue;
                    }
                    let base_r = tr * TILE_ROWS;
                    for lr in 0..TILE_ROWS {
                        let abs_r = base_r + lr;
                        if abs_r > start.row {
                            let idx = (lr as usize) * (TILE_COLS as usize) + lc;
                            if tile.cells[idx]
                                .as_ref()
                                .is_some_and(CellRecord::has_content)
                            {
                                rows.push(abs_r);
                            }
                        }
                    }
                }
                rows.sort_unstable();
                let target_row = if start_filled && next_filled {
                    let mut cur = start.row;
                    for r in rows {
                        if r == cur + 1 {
                            cur = r;
                        } else {
                            break;
                        }
                    }
                    cur
                } else {
                    rows.into_iter().next().unwrap_or(max_r)
                };
                Ok(CellCoord {
                    row: target_row,
                    col: start.col,
                })
            }
            EndDirection::Up => {
                if start.row == 0 {
                    return Ok(start);
                }
                let next_filled = has_content(start.row - 1, start.col);
                let tc = start.col / TILE_COLS;
                let lc = (start.col % TILE_COLS) as usize;
                let max_tr = start.row / TILE_ROWS;
                let mut rows: Vec<u32> = Vec::new();
                for (&(tr, tile_c), tile) in &self.tiles {
                    if tile_c != tc || tr > max_tr {
                        continue;
                    }
                    let base_r = tr * TILE_ROWS;
                    for lr in 0..TILE_ROWS {
                        let abs_r = base_r + lr;
                        if abs_r < start.row {
                            let idx = (lr as usize) * (TILE_COLS as usize) + lc;
                            if tile.cells[idx]
                                .as_ref()
                                .is_some_and(CellRecord::has_content)
                            {
                                rows.push(abs_r);
                            }
                        }
                    }
                }
                rows.sort_unstable_by(|a, b| b.cmp(a));
                let target_row = if start_filled && next_filled {
                    let mut cur = start.row;
                    for r in rows {
                        if r + 1 == cur {
                            cur = r;
                        } else {
                            break;
                        }
                    }
                    cur
                } else {
                    rows.into_iter().next().unwrap_or(0)
                };
                Ok(CellCoord {
                    row: target_row,
                    col: start.col,
                })
            }
            EndDirection::ToRight => {
                if start.col >= max_c {
                    return Ok(start);
                }
                let next_filled = has_content(start.row, start.col + 1);
                let tr = start.row / TILE_ROWS;
                let lr = (start.row % TILE_ROWS) as usize;
                let min_tc = start.col / TILE_COLS;
                let row_off = lr * (TILE_COLS as usize);
                let mut cols: Vec<u16> = Vec::new();
                for (&(tile_r, tc), tile) in &self.tiles {
                    if tile_r != tr || tc < min_tc {
                        continue;
                    }
                    let base_c = tc * TILE_COLS;
                    for lc in 0..TILE_COLS {
                        let abs_c = base_c + lc;
                        if abs_c > start.col
                            && tile.cells[row_off + lc as usize]
                                .as_ref()
                                .is_some_and(CellRecord::has_content)
                        {
                            cols.push(abs_c);
                        }
                    }
                }
                cols.sort_unstable();
                let target_col = if start_filled && next_filled {
                    let mut cur = start.col;
                    for c in cols {
                        if c == cur + 1 {
                            cur = c;
                        } else {
                            break;
                        }
                    }
                    cur
                } else {
                    cols.into_iter().next().unwrap_or(max_c)
                };
                Ok(CellCoord {
                    row: start.row,
                    col: target_col,
                })
            }
            EndDirection::ToLeft => {
                if start.col == 0 {
                    return Ok(start);
                }
                let next_filled = has_content(start.row, start.col - 1);
                let tr = start.row / TILE_ROWS;
                let lr = (start.row % TILE_ROWS) as usize;
                let max_tc = start.col / TILE_COLS;
                let row_off = lr * (TILE_COLS as usize);
                let mut cols: Vec<u16> = Vec::new();
                for (&(tile_r, tc), tile) in &self.tiles {
                    if tile_r != tr || tc > max_tc {
                        continue;
                    }
                    let base_c = tc * TILE_COLS;
                    for lc in 0..TILE_COLS {
                        let abs_c = base_c + lc;
                        if abs_c < start.col
                            && tile.cells[row_off + lc as usize]
                                .as_ref()
                                .is_some_and(CellRecord::has_content)
                        {
                            cols.push(abs_c);
                        }
                    }
                }
                cols.sort_unstable_by(|a, b| b.cmp(a));
                let target_col = if start_filled && next_filled {
                    let mut cur = start.col;
                    for c in cols {
                        if c + 1 == cur {
                            cur = c;
                        } else {
                            break;
                        }
                    }
                    cur
                } else {
                    cols.into_iter().next().unwrap_or(0)
                };
                Ok(CellCoord {
                    row: start.row,
                    col: target_col,
                })
            }
        }
    }
}

/// Direction for sparse `Range.End(direction)` matching Excel `XlDirection`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum EndDirection {
    Down,
    Up,
    ToLeft,
    ToRight,
}

impl EndDirection {
    pub fn from_typelib_i32(code: i32) -> Option<Self> {
        match code {
            -4121 => Some(Self::Down),
            -4162 => Some(Self::Up),
            -4159 => Some(Self::ToLeft),
            -4161 => Some(Self::ToRight),
            _ => None,
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim().to_ascii_lowercase();
        match norm.as_str() {
            "down" | "xldown" => Ok(Self::Down),
            "up" | "xlup" => Ok(Self::Up),
            "left" | "toleft" | "to_left" | "xltoleft" => Ok(Self::ToLeft),
            "right" | "toright" | "to_right" | "xltoright" => Ok(Self::ToRight),
            _ => Err(GridError::InvalidSearchOption(format!(
                "unknown XlDirection '{s}'"
            ))),
        }
    }
}

pub fn resolve_parent_style(row_opt: Option<u32>, col_opt: Option<u32>, def_sid: u32) -> u32 {
    row_opt.or(col_opt).unwrap_or(def_sid)
}

pub fn ranges_overlap(a: (CellCoord, CellCoord), b: (CellCoord, CellCoord)) -> bool {
    a.0.row <= b.1.row && a.1.row >= b.0.row && a.0.col <= b.1.col && a.1.col >= b.0.col
}

fn validate_dimension(value: f64) -> Result<(), GridError> {
    if !value.is_finite() || value < 0.0 {
        return Err(GridError::InvalidDimension(value));
    }
    Ok(())
}

fn band_map_get(bands: &[(u32, u32, f64)], idx: u32) -> Option<f64> {
    bands
        .iter()
        .find_map(|&(a, b, v)| (idx >= a && idx <= b).then_some(v))
}

fn band_map_set(bands: &mut Vec<(u32, u32, f64)>, s: u32, e: u32, val: Option<f64>) {
    let mut out = Vec::with_capacity(bands.len() + 2);
    let mut inserted = val.is_none();
    for &(a, b, v) in bands.iter() {
        if b < s {
            out.push((a, b, v));
        } else if a > e {
            if let Some(nv) = val.filter(|_| !inserted) {
                out.push((s, e, nv));
                inserted = true;
            }
            out.push((a, b, v));
        } else {
            if a < s {
                out.push((a, s - 1, v));
            }
            if let Some(nv) = val.filter(|_| !inserted) {
                out.push((s, e, nv));
                inserted = true;
            }
            if b > e {
                out.push((e + 1, b, v));
            }
        }
    }
    if let Some(nv) = val.filter(|_| !inserted) {
        out.push((s, e, nv));
    }
    let mut merged: Vec<(u32, u32, f64)> = Vec::with_capacity(out.len());
    for (a, b, v) in out {
        if let Some(last) = merged.last_mut() {
            if last.1.checked_add(1) == Some(a) && last.2.to_bits() == v.to_bits() {
                last.1 = b;
                continue;
            }
        }
        merged.push((a, b, v));
    }
    *bands = merged;
}

fn band_set_contains(bands: &[(u32, u32)], idx: u32) -> bool {
    bands.iter().any(|&(a, b)| idx >= a && idx <= b)
}

fn band_set_set(bands: &mut Vec<(u32, u32)>, s: u32, e: u32, present: bool) {
    let mut out = Vec::with_capacity(bands.len() + 2);
    let mut inserted = !present;
    for &(a, b) in bands.iter() {
        if b < s {
            out.push((a, b));
        } else if a > e {
            if !inserted {
                out.push((s, e));
                inserted = true;
            }
            out.push((a, b));
        } else {
            if a < s {
                out.push((a, s - 1));
            }
            if !inserted {
                out.push((s, e));
                inserted = true;
            }
            if b > e {
                out.push((e + 1, b));
            }
        }
    }
    if !inserted {
        out.push((s, e));
    }
    let mut merged: Vec<(u32, u32)> = Vec::with_capacity(out.len());
    for (a, b) in out {
        if let Some(last) = merged.last_mut() {
            if last.1.saturating_add(1) >= a {
                last.1 = last.1.max(b);
                continue;
            }
        }
        merged.push((a, b));
    }
    *bands = merged;
}

fn uniform_band_value(
    first: f64,
    default_dim: f64,
    s: u32,
    e: u32,
    points: impl Iterator<Item = (u32, f64)>,
    bands: &[(u32, u32, f64)],
) -> Option<f64> {
    let mut covered: u64 = 0;
    for (idx, dim) in points {
        if idx >= s && idx <= e {
            if (dim - first).abs() > 1e-6 {
                return None;
            }
            covered += 1;
        }
    }
    for &(a, b, dim) in bands {
        if a <= e && b >= s {
            if (dim - first).abs() > 1e-6 {
                return None;
            }
            covered += (b.min(e) - a.max(s) + 1) as u64;
        }
    }
    let total = (e - s + 1) as u64;
    if covered < total && (first - default_dim).abs() > 1e-6 {
        return None;
    }
    Some(first)
}

fn diff_band_intervals(a: &[(u32, u32)], b: &[(u32, u32)]) -> Vec<(u32, u32)> {
    let mut bounds: Vec<u32> = Vec::with_capacity((a.len() + b.len()) * 2);
    for &(s, e) in a.iter().chain(b.iter()) {
        bounds.push(s);
        bounds.push(e.saturating_add(1));
    }
    bounds.sort_unstable();
    bounds.dedup();
    let mut out: Vec<(u32, u32)> = Vec::new();
    for pair in bounds.windows(2) {
        let seg_s = pair[0];
        let seg_e_excl = pair[1];
        if seg_s >= seg_e_excl {
            continue;
        }
        let in_a = band_set_contains(a, seg_s);
        let in_b = band_set_contains(b, seg_s);
        if in_a != in_b {
            let seg_e = seg_e_excl - 1;
            if let Some(last) = out.last_mut() {
                if last.1.checked_add(1) == Some(seg_s) {
                    last.1 = seg_e;
                    continue;
                }
            }
            out.push((seg_s, seg_e));
        }
    }
    out
}
