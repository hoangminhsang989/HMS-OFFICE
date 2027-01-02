use thiserror::Error;

pub mod cell;
pub mod coord;
pub mod search;
#[macro_use]
pub mod style;
pub mod cf;
pub mod chart;
pub mod data_model;
pub mod data_tools;
pub mod dax;
pub mod drawing;
pub mod filter_sort;
pub use hms_shared::office_chart_engine;
pub mod page_setup;
pub mod pivot;
pub mod protection;
mod screen_font;
pub mod sheet;
pub mod sparkline;
pub mod table;
pub mod validation;
pub mod workbook;

pub use cell::{ArrayExtent, CellRecord, CellValue, ExcelError, StoredValue, StringId};
pub use cf::{
    evaluate_cf_viewport, format_sqref_str, normalize_sqref, parse_sqref_str, parse_sqref_token,
    subtract_rect_from_sqref, validate_cf_rule, CfCellVisual, CfIconSetType, CfOperator,
    CfRuleKind, CfTextOperator, CfTimePeriod, CfType, Cfvo, CfvoType, ConditionalFormatRule,
    DataBarVisual, IconSetVisual,
};
pub use chart::{
    compute_trendline, create_chart_from_selection, evaluate_chart_snapshot, evaluate_chart_spec,
    format_sheet_range_formula, BoxWhiskerGroup, ChartAxisGroup, ChartAxisSnapshot, ChartAxisSpec,
    ChartAxisType, ChartDataLabels, ChartDisplayBlanksAs, ChartErrorBarDirection,
    ChartErrorBarType, ChartErrorBars, ChartExSource, ChartFamily, ChartLegendPos,
    ChartManualLayout, ChartRowCol, ChartSeries, ChartSeriesSnapshot, ChartSnapshot, ChartSource,
    ChartSpec, ChartTickLabelPos, ChartTickMark, ChartTrendline, ChartTrendlineSnapshot,
    ChartTrendlineType, ChartType, ChartUpdate, HistogramBin, ParetoPoint, PivotChartSource,
    WaterfallStep, WaterfallStepKind,
};
pub use coord::{col_to_letters, letters_to_col, try_col_to_letters, CellBounds, CellCoord};
pub use data_model::{
    DataModel, DataModelColumn, DataModelRelationship, DataModelTable, DataModelValue, DaxMeasure,
    HMS_DATA_MODEL_PART,
};
pub use data_tools::{
    break_external_link, consolidate_ranges, create_scenario_summary_sheet, delete_scenario,
    flash_fill, get_outline_info, goal_seek, insert_subtotal_groups, remove_duplicates,
    save_scenario, set_data_table, show_scenario, ConsolidateResult, DataTableSpec,
    ExternalWorkbookLink, FlashFillEdit, GoalSeekResult, OutlineInfo, RemoveDuplicatesResult,
    ScenarioInputCell, ScenarioSpec, ScenarioSummaryResult, SubtotalResult,
};
pub use drawing::{
    anchor_point_to_px, bring_forward, bring_to_front, col_x_px, content_type_for_extension,
    detect_media_format, normalize_drawing_z_orders, px_to_anchor_point, rect_to_anchor,
    reorder_drawings, resolve_drawing_rect, row_y_px, send_backward, send_to_back,
    sheet_scroll_geometry, AnchorKind, AnchorPlacement, AnchorPoint, DrawingKind, DrawingObject,
    DrawingReorderOp, DrawingSource, DrawingSourceRel, DrawingUpdate, FormControlKind, MediaAsset,
    ShapePreset, ShapeStyle, ShapeTextAnchor, EMU_PER_PT, EMU_PER_PX, EMU_ROT_PER_DEG,
};
pub use filter_sort::{
    detect_current_region, AutoFilterOperator, AutoFilterState, ColumnFilterOptions,
    ColumnUniqueValueOption, CustomFilterCriterion, CustomFilterOp, DateGroupItem,
    DynamicFilterCriteria, FilterColumnRule, FilterDateDayOption, FilterDateGroup,
    FilterDateMonthOption, FilterDateYearOption, SortKey, SortOn, SortOrder, SortSpec,
};
pub use page_setup::{
    compose_header_footer_sections, compute_print_pages, compute_print_pages_with_areas,
    default_cell_size, format_header_footer_sections, format_header_footer_sections_with_sequence,
    format_print_area_formula, format_print_titles_formula, generate_custom_view_guid,
    normalize_custom_view_guid, parse_header_footer_sections, parse_print_area_for_sheet,
    parse_print_area_formula, parse_print_titles_formula, screen_digit_px, CustomSheetViewSpec,
    CustomWorkbookViewSpec, FormattedHeaderFooter, FormattedHeaderFooterLine, HeaderFooterPatch,
    HeaderFooterRun, HeaderFooterSpec, HeaderFooterTimestamp, ManualPageBreak, PageMarginsPatch,
    PageMarginsSpec, PageOrientation, PageSetupPatch, PageSetupSpec, PaperSize, PrintCommentsMode,
    PrintErrorsMode, PrintOptionsPatch, PrintOptionsSpec, PrintOrder, PrintPageSpec,
    PrintPaginationResult, PrintTitlesSpec, WindowViewMode,
};
pub use pivot::{
    build_pivot_chart_series, extract_pivot_drilldown, format_ymd_iso, is_date_num_format,
    parse_pivot_item_date_ymd, parse_ymd_iso, pivot_field_items, pivot_manner, pivot_style_names,
    refresh_pivot_cache, refresh_pivot_table, resolve_getpivotdata, set_pivot_manner,
    slicer_items_snapshot, timeline_snapshot, ConsolidationFunction, PivotCache, PivotCacheField,
    PivotCacheValue, PivotCalculatedField, PivotCalculatedItem, PivotCellEntry, PivotColumn,
    PivotDataField, PivotDateGroupingKind, PivotDrillDownResult, PivotExpandButton,
    PivotFieldCalculation, PivotFieldFilter, PivotFieldOrientation, PivotFieldSpec,
    PivotFilterType, PivotGroupingSpec, PivotItem, PivotLine, PivotLook, PivotManner, PivotPlan,
    PivotReportLayout, PivotSlicer, PivotSlicerItemState, PivotSlicerUpdate, PivotTable,
    PivotTableSourceType, PivotTableStyleInfo, PivotTableUpdate, PivotTimeline,
    PivotTimelineBucket, PivotTimelineSnapshot, PivotTimelineUpdate, PivotWords,
    SlicerCrossFilterType, SlicerSort, TimelineGranularity, PIVOT_ENGLISH, PIVOT_VIETNAMESE,
};
pub use protection::{
    format_legacy_password_hash, legacy_sheet_password_hash, parse_legacy_password_hash,
    EnableSelection, FileSharingSpec, PasswordVerifier, ProtectedRange, SheetPermission,
    SheetProtection, WorkbookProtection, DEFAULT_PROTECT_SPIN_COUNT,
};
pub use search::{FindLookIn, FindMatch, FindOptions, XlCellType};
pub(crate) use sheet::PART_OF_ARRAY;
pub use sheet::{
    ranges_overlap, resolve_parent_style, CellComment, CellHyperlink, DataConsolidateRef,
    DataConsolidateSpec, EndDirection, HeaderFooterPictureSpec, IgnoredErrorEntry, InkPenKind,
    InkStroke, PersonRecord, RichTextRun, SheetHiddenSnapshot, SheetVisibility, ThreadedComment,
    ThreadedMention, Tile, WebPublishItemSpec, Worksheet, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT,
    TILE_CELLS, TILE_COLS, TILE_ROWS,
};
pub use sparkline::{
    build_sparkline_items, evaluate_sparkline_viewport, rewrite_sparkline_sheet_refs,
    SparklineCellVisual, SparklineColors, SparklineGroup, SparklineGroupUpdate, SparklineItem,
    SparklineOrientation, SparklinePointVisual, SparklineScale, SparklineType,
};
pub use style::{
    AlignmentPatch, AlignmentStyle, BorderEdge, BorderEdgePatch, BorderLineStyle, BorderWeight,
    BordersPatch, BordersStyle, CellStyle, DxfBorderEdge, DxfBorders, DxfFill, DxfFont, DxfStyle,
    DxfTable, FillPatch, FillPattern, FillStyle, FontPatch, FontScheme, FontStyle, FontVertAlign,
    HorizontalAlign, ProtectionPatch, ProtectionStyle, StylePatch, StyleTable, UnderlineStyle,
    VerticalAlign, XlBordersIndex,
};
pub use table::{
    disambiguate_header_names, resolve_table_style_palette, validate_table_name, ExcelTable,
    TableCellVisual, TableColumn, TableStylePalette, TotalsCalculation,
};
pub use validation::{
    find_invalid_cells, get_validation_dropdown_items, normalize_and_validate_rule,
    validate_cell_input, validate_validation_rule, ValidationAlertStyle, ValidationCheckResult,
    ValidationRule, ValidationType,
};
pub use workbook::{
    is_valid_webservice_url, validate_defined_name, validate_sheet_name, CalcMode, DefinedName,
    NonEmptyCellEntry, SharedStringTable, ShowObjectsMode, SmartTagShowMode, StyledCellEntry,
    TargetScreenSize, TextExtras, UpdateLinksMode, WebFetchFn, Workbook, WorkbookOptions,
    WorkbookWindowVisibility, MAX_WEBSERVICE_RESPONSE_CHARS,
};
pub use workbook::{
    CalcChainEntry, ChangeLogEntry, ChangeReviewStatus, CustomPropertyValue,
    DocumentInspectSummary, ImageViewportEntry, NamedCellStyleSpec, SmartTagTypeSpec,
    WebPublishObjectSpec, WorkbookDocumentProperties, HMS_CUSTOM_VIEWS_PART,
    HMS_INK_ANNOTATIONS_PART, HMS_TRACK_CHANGES_PART,
};

#[derive(Debug, Error, Clone, PartialEq)]
pub enum GridError {
    #[error("row index {row} out of bounds (max {max})")]
    RowOutOfBounds { row: u32, max: u32 },

    #[error("column index {col} out of bounds (max {max})")]
    ColOutOfBounds { col: u16, max: u16 },

    #[error("invalid A1 coordinate: '{0}'")]
    InvalidA1(String),

    #[error("invalid column letters: '{0}'")]
    InvalidColumn(String),

    #[error("sheet '{0}' not found")]
    SheetNotFound(String),

    #[error("sheet '{0}' already exists")]
    DuplicateSheet(String),

    #[error("invalid sheet name: '{0}'")]
    InvalidSheetName(String),

    #[error("cannot delete the last remaining sheet")]
    CannotDeleteLastSheet,

    #[error("invalid axis size: {0}")]
    InvalidDimension(f64),

    #[error("invalid calculation mode: '{0}'")]
    InvalidCalcMode(String),

    #[error("invalid cell style: {0}")]
    InvalidStyle(String),

    #[error("merge range {requested:?} overlaps existing merged range {existing:?}")]
    MergeOverlap {
        existing: CellBounds,
        requested: CellBounds,
    },

    #[error("invalid search option: {0}")]
    InvalidSearchOption(String),

    #[error("invalid undo group state: {0}")]
    InvalidUndoGroup(String),

    #[error("invalid defined name: {0}")]
    InvalidDefinedName(String),

    #[error("defined name '{0}' not found")]
    DefinedNameNotFound(String),

    #[error("invalid table name: '{0}'")]
    InvalidTableName(String),

    #[error("table '{0}' already exists")]
    DuplicateTable(String),

    #[error("table '{0}' not found")]
    TableNotFound(String),

    #[error("table range {requested:?} overlaps existing table range {existing:?}")]
    TableOverlap {
        existing: CellBounds,
        requested: CellBounds,
    },

    #[error("range {requested:?} conflicts with merged range or table {merge:?}")]
    TableMergeConflict {
        requested: CellBounds,
        merge: CellBounds,
    },

    #[error("invalid table range: {0}")]
    InvalidTableRange(String),

    #[error("column '{column}' not found in table '{table}'")]
    TableColumnNotFound { table: String, column: String },

    #[error("invalid totals calculation: '{0}'")]
    InvalidTotalsCalculation(String),

    #[error("invalid AutoFilter range: {0}")]
    InvalidAutoFilterRange(String),

    #[error("invalid AutoFilter column: {0}")]
    InvalidAutoFilterColumn(String),

    #[error("invalid filter rule: {0}")]
    InvalidFilterRule(String),

    #[error("invalid sort specification: {0}")]
    InvalidSortSpec(String),

    #[error("invalid conditional formatting rule: {0}")]
    InvalidConditionalFormat(String),

    #[error("conditional formatting rule {0} not found")]
    CfRuleNotFound(u32),

    #[error("invalid data validation rule: {0}")]
    InvalidDataValidation(String),

    #[error("invalid data tool operation: {0}")]
    InvalidDataTool(String),

    #[error("invalid drawing: {0}")]
    InvalidDrawing(String),

    #[error("drawing {0} not found")]
    DrawingNotFound(u32),

    #[error("invalid chart: {0}")]
    InvalidChart(String),

    #[error("chart {0} not found")]
    ChartNotFound(u32),

    #[error("invalid pivot table: {0}")]
    InvalidPivotTable(String),

    #[error("pivot table {0} not found")]
    PivotTableNotFound(u32),

    #[error("pivot cache {0} not found")]
    PivotCacheNotFound(u32),

    #[error("pivot slicer {0} not found")]
    PivotSlicerNotFound(u32),

    #[error("pivot timeline {0} not found")]
    PivotTimelineNotFound(u32),

    #[error("invalid sparkline: {0}")]
    InvalidSparkline(String),

    #[error("sparkline group {0} not found")]
    SparklineNotFound(u32),

    #[error("pivot table overlaps existing range {existing:?} (requested {requested:?})")]
    PivotOverlap {
        existing: ((u32, u16), (u32, u16)),
        requested: ((u32, u16), (u32, u16)),
    },

    #[error("media asset {0} not found")]
    MediaNotFound(u32),

    #[error("invalid page setup: {0}")]
    InvalidPageSetup(String),

    #[error("sheet protection error: {0}")]
    SheetProtected(String),

    #[error("workbook protection error: {0}")]
    WorkbookProtected(String),

    #[error("password required to open encrypted workbook")]
    PasswordRequired,

    #[error("invalid password")]
    InvalidPassword,

    #[error("unsupported encryption or protection: {0}")]
    UnsupportedCrypto(String),

    #[error("invalid protection specification: {0}")]
    InvalidProtection(String),

    #[error("I/O error: {0}")]
    Io(String),

    #[error("invalid OOXML package: {0}")]
    Ooxml(String),

    #[error("VBA project error: {0}")]
    VbaError(String),

    #[error("VBA security error: {0}")]
    VbaSecurityError(String),

    #[error("XLL add-in error: {0}")]
    XllError(String),
}

impl From<std::io::Error> for GridError {
    fn from(err: std::io::Error) -> Self {
        GridError::Io(err.to_string())
    }
}
